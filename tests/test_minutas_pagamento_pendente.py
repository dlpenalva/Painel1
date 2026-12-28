"""Exercita as minutas em memória com prova e gate simulados; não substitui Excel real."""
from copy import deepcopy
from io import BytesIO
import pytest
from docx import Document
from _validacao_pagamento_pendente import avaliar_liberacao_documental_pendente, projetar_composicao_pendente
from _sumario_executivo import montar_dados_sumario_executivo, gerar_sumario_executivo_pdf
from _templates_documentos import _renderizar_termo_apostila as gerar_termo_apostila, gerar_despacho_saneador
from test_consumo_pendente_integracao import leitura, _objeto_documental
from test_templates_documentos import CAMPOS_TERMO, CAMPOS_SANEADOR
from _consumo_pagamento_pendente import OPCOES_PENDENCIA


def _objeto(status="VALIDADO", bloqueios=None):
    obj=_objeto_documental(leitura(85000,OPCOES_PENDENCIA[1],5000))
    comp=projetar_composicao_pendente(obj["memoria_por_ciclo"])
    obj["liberacao_documental_pagamento_pendente"]=avaliar_liberacao_documental_pendente(
        {"valido":True,"composicao":comp},
        {"pode_confirmar":not bloqueios,"bloqueios":bloqueios or []},status)
    return obj


def _texto(raw):
    doc=Document(BytesIO(raw))
    return " ".join([p.text for p in doc.paragraphs]+[c.text for t in doc.tables for r in t.rows for c in r.cells])


def test_minutas_com_parcelas_segregadas():
    obj=_objeto()
    antes=deepcopy(obj)
    assert obj["liberacao_documental_pagamento_pendente"]["liberada"]
    dados=montar_dados_sumario_executivo(obj)
    assert "pagamento_pendente_experimental" not in dados
    assert dados["pagamento_pendente_documental"]["total"]==156600
    assert gerar_sumario_executivo_pdf(dados).startswith(b"%PDF")
    for gerador,campos in ((gerar_termo_apostila,CAMPOS_TERMO),(gerar_despacho_saneador,CAMPOS_SANEADOR)):
        texto=_texto(gerador(obj,campos_manuais=campos))
        for valor in ("85.000,00","5.000,00","10.000,00","6.800,00","800,00","156.600,00"):
            assert valor in texto
        assert "principal pendente" in texto.lower()
        assert "retroativo potencial" in texto.lower()
        assert "não integra o valor reconhecido a pagar" in texto.lower()
        assert "SANEADO PARA FORMALIZAÇÃO" not in texto
    assert obj==antes


def conferir_saneador_com_ressalvas(obj):
    """12.45: o Saneador sai para análise, com as pendências à vista e sem declarar regularidade."""
    documento=gerar_despacho_saneador(obj,campos_manuais=CAMPOS_SANEADOR)
    texto=_texto(documento)
    assert "VALORES NÃO VALIDADOS" in texto and "Motivo:" in texto and "Providência:" in texto
    for indevido in ("SANEADO PARA FORMALIZAÇÃO","Não existem pendências","são reconhecidos a partir",
                     "Retroativo a pagar"):
        assert indevido not in texto
    return texto


@pytest.mark.parametrize("status,bloqueios", [("REVISE",[]),(None,[]),("VALIDADO",["Divergência material"])])
def test_gate_nao_contorna_bloqueios(status,bloqueios):
    obj=_objeto(status,bloqueios)
    assert not obj["liberacao_documental_pagamento_pendente"]["liberada"]
    assert montar_dados_sumario_executivo(obj)["pagamento_pendente_experimental"]
    with pytest.raises(ValueError,match="Emissão bloqueada"):
        gerar_termo_apostila(obj)
    conferir_saneador_com_ressalvas(obj)


def test_gate_recusa_ciclo_sem_evidencia_e_memoria_desatualizada():
    from _validacao_pagamento_pendente import obter_composicao_documental_pendente
    obj = _objeto()
    comp = obj["liberacao_documental_pagamento_pendente"]["composicao"]
    gate = avaliar_liberacao_documental_pendente(
        {"valido":True, "composicao":comp},
        {"pode_confirmar":True, "retroativo":{"ciclos_sem_evidencia":["C2"]}},
        "VALIDADO")
    assert not gate["liberada"]
    obj["memoria_por_ciclo"]["vta"]["valor_total_atualizado"] += 1
    assert obter_composicao_documental_pendente(obj) is None


def test_painel_usa_mesma_composicao_documental():
    from _resultado_consolidado import montar_resultado_consolidado
    obj = _objeto()
    resultado = {"objeto_processo":obj, "memoria_por_ciclo":obj["memoria_por_ciclo"],
                 "controle":{"modo":"d"}}
    comp = montar_resultado_consolidado(resultado)["pagamento_pendente_documental"]
    assert comp == obj["liberacao_documental_pagamento_pendente"]["composicao"]
    resultado["formalizacao_bloqueada"] = True
    bloqueado = montar_resultado_consolidado(resultado)
    assert "pagamento_pendente_documental" not in bloqueado
    assert bloqueado["pagamento_pendente_experimental"]


def test_candidata_tem_quadro_informativo_e_trava_emissao_direta():
    obj=_objeto()
    obj["dados_operacionais"]["financeiro_pendente"]={"ativo":True,"disponivel":True}
    obj["memoria_por_ciclo"]["classificacao_economica"]={
        "disponivel":True,"pago":3000,"principal_pendente":1000,
        "retroativo_reconhecido":200,"retroativo_potencial_apurado":100,
        "retroativo_potencial_vta":100,"saldo_remanescente":6600,
        "saldo_comprometido":1000,"saldo_disponivel":5600,"glosa":0}
    dados=montar_dados_sumario_executivo(obj)
    quadro=dados["parcelas_candidatas"]
    assert quadro["bloqueia_formalizacao"] and quadro["disponivel"]
    assert "não somável" in quadro["nota"]
    valores={r["campo"]:r["valor"] for r in quadro["linhas"]}
    assert valores["retroativo_potencial_apurado"]==100 and valores["saldo_comprometido"]==1000
    assert gerar_sumario_executivo_pdf(dados).startswith(b"%PDF")
    with pytest.raises(ValueError,match="Emissão bloqueada"):
        gerar_termo_apostila(obj)
    texto=conferir_saneador_com_ressalvas(obj)
    # Valores calculados aparecem, sempre como não validados.
    assert "Valor não validado" in texto and "6.600,00" in texto
