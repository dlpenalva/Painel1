"""PD-5 — duplicidade econômica: detecção, alertas e saldo ausente (dados sintéticos)."""
from datetime import date

import pytest

from _conferencia_incremental_1243 import ADITIVO, DUPLICIDADE, HISTORICO, MOTIVOS, OK, alertas_incremental
from _previa_vta_formalizado import ler_previa_base_formalizada
from test_incremental_homologado_1243 import COMPLETO, _wb

BASE = 12000000  # base da fixture; o impacto do reajuste é de 440.000,00


def _ler(ch6=OK, **celulas):
    w = _wb(ch6, **celulas)
    return w, ler_previa_base_formalizada(w)


def test_calculo_legitimo_permanece_oficial_e_informa_o_risco():
    w, r = _ler()
    assert r["homologada"] and r["base"] == BASE
    (alerta,) = alertas_incremental(w, r)
    assert alerta.startswith("ATENÇÃO À DUPLICIDADE") and "440.000,00" in alerta


def _com_teto(quantidade):
    w = _wb(DUPLICIDADE)
    for r in range(2, 201):
        if w["itens_Remanesc"].cell(r, 1).value not in (None, ""):
            w["itens_Remanesc"].cell(r, 2).value = quantidade
    return w, ler_previa_base_formalizada(w)


def test_base_acima_do_contrato_inteiro_aos_precos_anteriores():
    w, r = _com_teto(1)
    # Quantidade irrisória: a base supera o contrato, salvo se o saldo elegível já a superar.
    assert not r["homologada"] and r["divergencia"] == MOTIVOS[DUPLICIDADE]
    assert alertas_incremental(w, r)[0].startswith("ALERTA DE DUPLICIDADE")


def test_teto_sem_quantidade_original_nao_conclui():
    w = _wb(OK)
    for r in range(2, 201):
        w["itens_Remanesc"].cell(r, 2).value = None
    assert ler_previa_base_formalizada(w)["homologada"]


@pytest.mark.parametrize("historico, conclusao", [(BASE, DUPLICIDADE), (BASE + 1, HISTORICO)])
def test_historico_igual_a_base_revela_o_reajuste_repetido(historico, conclusao):
    celulas = dict(COMPLETO, MEMORIA_RESULTADOS__W66=historico - 1000000)
    _, r = _ler(conclusao, **celulas)
    assert not r["homologada"] and r["divergencia"] == MOTIVOS[conclusao]


@pytest.mark.parametrize("dias, ch6, homologada", [(-1, ADITIVO, False), (0, ADITIVO, False), (1, OK, True)])
def test_aditivo_registrado_e_tambem_em_g19(dias, ch6, homologada):
    from datetime import timedelta
    w = _wb(ch6)
    w["CONTROLE"]["G19"] = 1000
    base = w["CONTROLE"]["G14"].value
    base = base.date() if hasattr(base, "date") else base
    w["aditivos"]["A2"], w["aditivos"]["B2"] = "I1", base + timedelta(days=dias)
    w["MEMORIA_RESULTADOS"]["AT2"] = w["MEMORIA_RESULTADOS"]["B26"] = 12441000
    r = ler_previa_base_formalizada(w)
    assert r["disponivel"], r
    assert r["homologada"] is homologada
    assert any(a.startswith("SUSPEITA DE ADITIVO DUPLICADO") and "1.000,00" in a for a in alertas_incremental(w, r))


def _pc(saldo):
    itens = [{"ITEM": "I1", "VU_ORIGINAL": 10, "QTD_REM_ABERTURA_C0": 100, "QTD_REM_ABERTURA_C1": None}]
    return {
        "controle": {"ciclo_vigente": "C1"}, "posicao_contratual": {"itens": itens},
        "historico_vu": {"itens": [{"item": "I1", "vu_ciclos": {"VU_C0": 10, "VU_C1": 11}}]},
        "itens_pc_v10": {"itens": [
            {"ciclo": c, "data_pc": d, "valor_pc": v, "valor_historico_considerado": v, "dentro_do_corte": True}
            for c, d, v in (("C0", date(2023, 5, 1), 200), ("C1", date(2024, 5, 1), 110), ("C1", date(2024, 9, 1), 55))]},
        "prova_posicao_pc_1214": {"abertura_completa": False, "atual": False, "ramo_legado": True},
        "ciclo_em_execucao": {"data_posicao": date(2024, 6, 30)}, "saldo_posicao_pc": saldo}


def test_saldo_ausente_nunca_vira_zero_na_web():
    from _motor_composicao_vta import _composicao_vta_pc
    r = _composicao_vta_pc(_pc(None), {}, [])
    assert r["disponivel"] is False and "não é tratado como zero" in r["motivo"]


def test_sem_abertura_compoe_com_pcs_ate_a_posicao_e_saldo_fisico():
    from _motor_composicao_vta import _composicao_vta_pc
    r = _composicao_vta_pc(_pc({"saldo_remanescente_base": 700, "valor_atualizado_vigente": 770}), {}, [])
    # O PC posterior à posição já está no saldo físico: não entra de novo.
    assert r["vta_composicao"] == 200 + 110 + 770
