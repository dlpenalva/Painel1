"""Integração da nova modalidade na memória canônica; ainda sem entrada XLS."""
from copy import deepcopy

import pytest

from _objeto_processo_reajuste import _montar_memoria_por_ciclo
from _consumo_pagamento_pendente import OPCOES_PENDENCIA


def leitura(pago=90000, tipo=OPCOES_PENDENCIA[0], glosa=None, taxa=.08, ajuste=True):
    item = {
        "item": "I1", "qtd_contratada": 1500, "vu_original": 100,
        "qtd_total": 1000, "check": "OK",
        "consumos": {"C1": {"qtd": 1000, "valor": round(100000 * (1 + taxa), 2)}},
    }
    bloco = {"itens": [item]}
    if ajuste:
        bloco["ajustes_execucao"] = {"C1": {
            "tipo": tipo, "tipo_bruto": tipo, "valor_bruto": pago,
            "valor_vazio": pago is None or pago == "", "glosa_bruta": glosa,
        }}
    return {
        "controle": {"modo": "d", "ciclo_vigente": "C1"},
        "parametros_v10": {"por_ciclo": {
            "C0": {"fator_acumulado": 1.0},
            "C1": {"fator_acumulado": 1 + taxa, "percentual_reajuste": taxa,
                   "computar_nesta_apuracao": "Sim",
                   "data_inicio": "2024-01-01", "inicio_efeito_financeiro": "2024-01-01"},
        }},
        "itens_consumidos_v10": bloco,
    }


def calcular(dados):
    return _montar_memoria_por_ciclo(dados, {}, [], {})


def conferencia(m, metodo="consumidos"):
    return next(c for c in m["conferencias_metodologicas"] if c["metodo"] == metodo)


@pytest.mark.parametrize("pago,tipo,glosa,principal,rr,rp,esperado", [
    (90000, OPCOES_PENDENCIA[0], None, 10000, 7200, 800, 162000),
    (85000, OPCOES_PENDENCIA[1], 5000, 10000, 6800, 800, 156600),
    (0, OPCOES_PENDENCIA[0], None, 100000, 0, 8000, 162000),
    (100000, OPCOES_PENDENCIA[0], None, 0, 8000, 0, 162000),
])
def test_composicao_canonica(pago,tipo,glosa,principal,rr,rp,esperado):
    dados = leitura(pago, tipo, glosa)
    original = deepcopy(dados)
    m = calcular(dados)
    registro = m["ajustes_execucao_por_ciclo"]["C1"]
    resumo = m["ajustes_execucao_resumo"]["pagamento_pendente"]
    c = conferencia(m)
    assert registro["status"] == "AJUSTE APLICADO"
    assert registro["principal_pendente"] == principal
    assert registro["retroativo"] == rr
    assert registro["retroativo_potencial_apurado"] == rp
    assert resumo["retroativo_potencial_apurado"] == rp
    assert c["executado_atualizado"] == pago + rr + principal + rp
    assert c["potencial_restante_atualizado"] == 54000
    assert c["valor_total_atualizado"] == esperado
    assert m["vta"]["valor_total_atualizado"] == esperado
    assert dados == original
    assert m["ciclos"][1]["retroativo"]["consumidos"]["retroativo"] == rr


@pytest.mark.parametrize("tipo,valor", [("Valor pago", 90000), ("Glosa", 10000)])
def test_semantica_legada(tipo,valor):
    m = calcular(leitura(valor,tipo))
    assert m["vta"]["valor_total_atualizado"] == 151200
    assert m["ajustes_execucao_por_ciclo"]["C1"]["glosa"] == 10000
    assert "pagamento_pendente" not in m["ajustes_execucao_resumo"]


def test_sem_ajuste_preserva_baseline():
    m = calcular(leitura(ajuste=False))
    assert m["vta"]["valor_total_atualizado"] == 162000
    assert "pagamento_pendente" not in m["ajustes_execucao_resumo"]


def test_entrada_invalida_nao_permite_fallback():
    dados = leitura(95000, OPCOES_PENDENCIA[1], 10000)
    dados["vta_sombra"] = {"parcelas_computadas": [{
        "fonte_parcela": "Financeiro", "ciclo": "C1",
        "valor": 5000, "valor_atualizado": 5400,
    }]}
    m = calcular(dados)
    assert not conferencia(m)["disponivel"]
    assert m["vta"]["metodo"] == "consumidos"
    assert m["vta"]["valor_total_atualizado"] is None
    assert m["ajustes_execucao_resumo"]["status"] == "REVISAR"


def test_potencial_negativo_nao_define_vta_sem_homologacao():
    m = calcular(leitura(taxa=-.05))
    p = m["ajustes_execucao_resumo"]["pagamento_pendente"]
    assert p["retroativo_potencial_apurado"] == -500
    assert p["potencial_negativo_pendente_decisao"]
    assert m["vta"]["valor_total_atualizado"] is None


def test_sem_reajuste():
    m = calcular(leitura(taxa=0))
    assert m["vta"]["valor_total_atualizado"] == 150000
    assert m["ajustes_execucao_resumo"]["pagamento_pendente"]["principal_pendente"] == 10000


def test_composicao_pc_residual_nao_substitui_consumidos():
    dados = leitura()
    dados["composicao_vta"] = {"metodo": "pc", "disponivel": True, "vta_composicao": 1}
    m = calcular(dados)
    assert m["vta"]["metodo"] == "consumidos"
    assert m["vta"]["valor_total_atualizado"] == 162000


def _objeto_documental(dados):
    return {
        "tipo": "OBJETO_PROCESSO_REAJUSTE",
        "disponivel": True,
        "dados_operacionais": {"controle": dados["controle"],
                              "parametros_v10": dados["parametros_v10"]},
        "memoria_por_ciclo": calcular(dados),
    }


@pytest.mark.parametrize("pago,principal,retro,potencial", [
    (90000, 10000, 7200, 800),
    (0, 100000, 0, 8000),
    (100000, 0, 8000, 0),
])
def test_previa_documental_segrega_parcelas(pago, principal, retro, potencial):
    from _sumario_executivo import montar_dados_sumario_executivo, gerar_sumario_executivo_pdf
    obj = _objeto_documental(leitura(pago=pago))
    dados = montar_dados_sumario_executivo(obj)
    pendencia = dados["pagamento_pendente_experimental"]
    assert pendencia["disponivel"]
    linha = pendencia["linhas"][0]
    assert linha["principal_pendente"] == principal
    assert linha["retroativo"] == retro
    assert linha["retroativo_potencial_apurado"] == potencial
    assert gerar_sumario_executivo_pdf(dados).startswith(b"%PDF")


@pytest.mark.parametrize("entrada", [
    leitura(),
    leitura(pago=95000, tipo=OPCOES_PENDENCIA[1], glosa=10000),
    leitura(taxa=-.05),
])
def test_emissao_formal_bloqueada_sem_homologacao(entrada):
    from test_minutas_pagamento_pendente import conferir_saneador_com_ressalvas
    from _templates_documentos import gerar_termo_apostila
    obj = _objeto_documental(entrada)
    with pytest.raises(ValueError, match="Emissão bloqueada"):
        gerar_termo_apostila(obj)
    conferir_saneador_com_ressalvas(obj)


def test_previa_invalida_nao_publica_zero():
    from _sumario_executivo import montar_dados_sumario_executivo
    obj = _objeto_documental(leitura(pago=95000, tipo=OPCOES_PENDENCIA[1], glosa=10000))
    pendencia = montar_dados_sumario_executivo(obj)["pagamento_pendente_experimental"]
    assert not pendencia["disponivel"]
    assert pendencia["principal_pendente"] is None
    assert pendencia["retroativo_potencial_apurado"] is None
    assert "retroativo" not in pendencia["linhas"][0]


def test_documentacao_legada_sem_nova_modalidade():
    from _sumario_executivo import montar_dados_sumario_executivo
    from _templates_documentos import gerar_modelo_branco_termo, gerar_modelo_branco_despacho
    obj = _objeto_documental(leitura(pago=90000, tipo="Valor pago"))
    assert "pagamento_pendente_experimental" not in montar_dados_sumario_executivo(obj)
    assert gerar_modelo_branco_termo().startswith(b"PK")
    assert gerar_modelo_branco_despacho().startswith(b"PK")


@pytest.mark.parametrize("campo,valor", [
    ("QTD_REM_OFICIAL", 1500),
    ("REM_BASE_OFICIAL", 150000),
    ("REM_ATUALIZADO_OFICIAL", 162000),
    ("QTD_REM_OFICIAL", None),
])
def test_conferencia_saldo_pos_consumo_recusa_divergencia(campo, valor):
    from _reconciliacao_xls_python import reconciliar_xls_python
    dados = leitura()
    m = calcular(dados)
    # Abertura é uma fotografia válida, mas não é o saldo pós-consumo.
    m["ciclos"][1]["residuais"] = {
        "itens": 1, "quantidade": 1500, "valor_original": 150000,
        "valor_atualizado": 162000,
    }
    assert m["saldo_consumidos_pendente"] == {
        "quantidade": 500, "valor_original": 50000,
        "valor_atualizado": 54000, "itens": 1,
    }
    dados["objeto_processo"] = {"memoria_por_ciclo": m}
    valores = {"QTD_REM_OFICIAL": 500, "REM_BASE_OFICIAL": 50000,
               "REM_ATUALIZADO_OFICIAL": 54000, "VTA_FINAL": 162000}
    dados["resultados_xls"] = {"disponivel": True, "nomes_presentes": list(valores),
                              "valores": valores}
    assert not reconciliar_xls_python(dados)["divergencias_relevantes"]
    valores[campo] = valor
    assert [x["campo"] for x in reconciliar_xls_python(dados)["divergencias_relevantes"]] == [campo]
    del m["saldo_consumidos_pendente"]
    assert reconciliar_xls_python(dados)["divergencias_relevantes"]


def test_saldo_pendente_nao_muda_metodos_legados():
    assert "saldo_consumidos_pendente" not in calcular(leitura(ajuste=False))
    assert "saldo_consumidos_pendente" not in calcular(leitura(95000, OPCOES_PENDENCIA[1], 10000))
