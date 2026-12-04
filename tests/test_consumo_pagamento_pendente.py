import pytest

from _consumo_pagamento_pendente import conciliar_consumo_pendente, OPCOES_PENDENCIA


def calcular(**kwargs):
    return conciliar_consumo_pendente(**dict(base=100000, pago=90000,
        fator_novo=1.08, tipo=OPCOES_PENDENCIA[0], **{}) | kwargs)


@pytest.mark.parametrize("pago,glosa,tipo,principal,rr,rp,execucao", [
    (90000, None, 0, 10000, 7200, 800, 108000),
    (85000, 5000, 1, 10000, 6800, 800, 102600),
    (0, None, 0, 100000, 0, 8000, 108000),
    (100000, None, 0, 0, 8000, 0, 108000),
    (90000, 10000, 1, 0, 7200, 0, 97200),
    (0, 100000, 1, 0, 0, 0, 0),
])
def test_cenarios(pago, glosa, tipo, principal, rr, rp, execucao):
    r = calcular(pago=pago, glosa=glosa, tipo=OPCOES_PENDENCIA[tipo])
    assert r["status"] == "OK"
    assert r["principal_pendente"] == principal
    assert r["retroativo_reconhecido"] == rr
    assert r["retroativo_potencial_apurado"] == rp
    assert r["retroativo_total_apurado"] == rr + rp
    assert r["execucao_atualizada_apurada"] == execucao
    assert r["pago"] + r["glosa"] + principal == r["base"]
    assert r["pago_atualizado"] + r["pendente_atualizado"] == execucao


@pytest.mark.parametrize("entrada", [
    {"pago": None}, {"pago": "90000"}, {"pago": True}, {"pago": -1},
    {"pago": float("nan")}, {"pago": 100001}, {"base": None},
    {"base": -1}, {"fator_novo": None}, {"fator_novo": 0},
    {"fator_novo": -1}, {"tipo": "Valor pago"}, {"glosa": 0},
    {"tipo": OPCOES_PENDENCIA[1]},
    {"tipo": OPCOES_PENDENCIA[1], "glosa": 10001},
    {"tipo": OPCOES_PENDENCIA[1], "glosa": -1},
    {"tipo": OPCOES_PENDENCIA[1], "glosa": "0"},
])
def test_invalido_sem_resultado_parcial(entrada):
    r = calcular(**entrada)
    assert set(r) == {"status", "motivo"}
    assert r["status"] == "REVISAR"


def test_sem_reajuste():
    r = calcular(fator_novo=1)
    assert r["principal_pendente"] == 10000
    assert r["retroativo_total_apurado"] == 0
    assert r["execucao_atualizada_apurada"] == 100000


def test_negativo_preserva_sinal_sem_decidir_vta():
    r = calcular(fator_novo=.95)
    assert r["retroativo_reconhecido"] == -4500
    assert r["retroativo_potencial_apurado"] == -500
    assert r["retroativo_total_apurado"] == -5000
    assert "vta" not in r


def test_arredondamento_por_parcela():
    r = calcular(base=1, pago=.5, fator_novo=1.01)
    assert r["pago_atualizado"] == .51
    assert r["pendente_atualizado"] == .51
    assert r["retroativo_total_apurado"] == .02


def test_fator_novo_nao_acumulado():
    r = calcular(base=108000, pago=98000, fator_novo=1.08)
    assert r["retroativo_reconhecido"] == 7840
    assert r["retroativo_potencial_apurado"] == 800
    assert r["execucao_atualizada_apurada"] == 116640
