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
                   "computar_nesta_apuracao": "Sim"},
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
