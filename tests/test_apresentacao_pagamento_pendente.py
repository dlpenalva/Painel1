"""Projeção experimental e gate de documentos sem alterar saídas legadas."""
from copy import deepcopy
import pytest
from _apresentacao_pagamento_pendente import projetar_pagamento_pendente, bloquear_saidas_experimentais
from _resultado_consolidado import montar_resultado_consolidado
from test_consumo_pendente_integracao import leitura, calcular
from _consumo_pagamento_pendente import OPCOES_PENDENCIA


@pytest.mark.parametrize("pago,glosa,principal,retro,potencial", [
    (85000,5000,10000,6800,800),
    (0,0,100000,0,8000),
])
def test_painel_projeta_memoria_sem_recalcular(pago,glosa,principal,retro,potencial):
    m = calcular(leitura(pago,OPCOES_PENDENCIA[1],glosa))
    antes = deepcopy(m)
    r = montar_resultado_consolidado({"memoria_por_ciclo":m,"controle":{"modo":"d"},
                                     "valor_atualizado_contrato":m["vta"]["valor_total_atualizado"]})
    p = r["pagamento_pendente_experimental"]
    assert p["disponivel"]
    assert p["principal_pendente"] == principal
    assert p["retroativo_potencial_apurado"] == potencial
    assert p["linhas"][0]["retroativo"] == retro
    assert p["linhas"][0]["glosa"] == glosa
    assert r["retroativo_reconhecido"] is None
    assert r["formalizacao"]["bloqueada"]
    assert m == antes


def test_divergencia_ou_entrada_invalida_mascara_valores():
    invalida = calcular(leitura(95000,OPCOES_PENDENCIA[1],10000))
    valida = calcular(leitura())
    for m,campos in ((invalida,[]),(valida,["VTA_FINAL"])):
        p = projetar_pagamento_pendente(m,campos)
        assert not p["disponivel"]
        assert p["principal_pendente"] is None
        assert "retroativo" not in p["linhas"][0]


def test_potencial_negativo_separado():
    m = calcular(leitura(taxa=-.05))
    p = projetar_pagamento_pendente(m,[])
    assert p["potencial_negativo_pendente_decisao"]
    assert p["retroativo_potencial_apurado"] == -500
    assert m["vta"]["valor_total_atualizado"] is None


@pytest.mark.parametrize("sumario_liberado",[True,False])
def test_gate_experimental_preserva_bloqueios_anteriores(sumario_liberado):
    c={"documentos":{k:{"habilitado":True} for k in ("termo_apostila","despacho_saneador","adequacao_orcamentaria","sumario_executivo","infos_previas")},"resumo":{}}
    c["documentos"]["sumario_executivo"]["habilitado"]=sumario_liberado
    antes=deepcopy(c)
    bloquear_saidas_experimentais(c,calcular(leitura(ajuste=False)))
    assert c == antes
    bloquear_saidas_experimentais(c,calcular(leitura()))
    for k in ("termo_apostila","adequacao_orcamentaria"):
        assert not c["documentos"][k]["habilitado"]
    # 12.45: o Saneador é documento de análise e segue disponível, com ressalvas.
    saneador=c["documentos"]["despacho_saneador"]
    assert saneador["habilitado"] and saneador["rotulo"]=="Disponível com ressalvas"
    assert c["documentos"]["sumario_executivo"]["habilitado"] == sumario_liberado
    assert c["documentos"]["infos_previas"]["habilitado"]
    assert not c["resumo"]["apuracao_integral"]
