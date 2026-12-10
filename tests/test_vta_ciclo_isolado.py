from datetime import date
from decimal import Decimal

import pytest

from _vta_ciclo_isolado import (
    apurar_vta_por_base_formalizada, apurar_execucao_financeira_antes,
)


def _base(**alteracoes):
    dados = dict(
        anterior=12000000,
        data_base=date(2025, 8, 1),
        data_efeito=date(2026, 8, 1),
        data_quantidades=date(2026, 8, 1),
        data_corte=date(2026, 12, 7),
        escopo_confirmado=True, precos_confirmados=True,
        movimentos_confirmados=True, movimentos_nao_incluidos=0,
        parcelas=[dict(item="1", quantidade=1000000, vu_anterior=10, vu_novo=10.44)],
    )
    dados.update(alteracoes)
    return apurar_vta_por_base_formalizada(**dados)


def test_ciclo_isolado_sem_reconstruir_execucao_anterior():
    r = _base()
    assert r["valor"] == Decimal("12440000.00")
    assert r["impacto"] == Decimal("440000.00")
    assert r["base"] == Decimal("12000000.00")


@pytest.mark.parametrize("alteracoes", [
    {"data_quantidades": date(2026, 8, 13)},
    {"data_base": date(2026, 8, 2)},
    {"escopo_confirmado": False},
    {"precos_confirmados": False},
    {"movimentos_confirmados": False},
    {"movimentos_nao_incluidos": None},
    {"parcelas": []},
    {"anterior": None},
])
def test_base_incremental_incompleta_nao_fabrica_vta(alteracoes):
    r = _base(**alteracoes)
    assert not r["disponivel"] and r["valor"] is None


def test_zero_e_movimento_negativo_comprovados():
    r = _base(parcelas=[dict(item="1", quantidade=0, vu_anterior=10, vu_novo=11)],
              movimentos_nao_incluidos=-100)
    assert r["valor"] == Decimal("11999900.00")
    assert r["impacto"] == Decimal("0.00")


def test_item_duplicado_nao_compoe_duas_vezes():
    p = dict(item="1", quantidade=10, vu_anterior=10, vu_novo=11)
    assert _base(parcelas=[p,p])["valor"] is None


def _fin(posicao=date(2026, 8, 1), **alteracoes):
    dados = dict(
        competencias=[
            dict(competencia=date(2026,6,1), valor_atualizado=100),
            dict(competencia=date(2026,7,1), valor_atualizado=0),
            dict(competencia=date(2026,8,1), valor_atualizado=200),
        ],
        data_posicao=posicao, inicio_contrato=date(2026,6,1),
        cobertura_confirmada_desde=date(2026,6,1),
        cobertura_confirmada_ate=date(2026,8,31),
    )
    dados.update(alteracoes)
    return apurar_execucao_financeira_antes(**dados)


def test_abertura_nao_inclui_competencia_do_ciclo():
    assert _fin()["valor"] == Decimal("100.00")


def test_fotografia_em_meados_do_mes_sem_detalhe_diario():
    assert _fin(date(2026,8,13))["valor"] is None


def test_competencia_nao_preenchida_sob_cobertura_confirmada_e_zero():
    assert _fin(competencias=[dict(competencia=date(2026,6,1),valor_atualizado=100)])["valor"] == Decimal("100.00")


def test_fotografia_de_outra_data_confirmada_sem_movimentos():
    assert _base(data_quantidades=date(2026,8,13),sem_movimentos_entre_datas=True)["valor"] == Decimal("12440000.00")


def test_cobertura_ate_data_anterior_insuficiente():
    assert _fin(cobertura_confirmada_ate=date(2026,7,15))["valor"] is None


def test_posicao_posterior_sem_sobreposicao():
    assert _fin(date(2026,9,1))["valor"] == Decimal("300.00")
