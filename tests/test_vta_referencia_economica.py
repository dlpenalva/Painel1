"""Identidades econômicas e bloqueios; cenários sintéticos sem dados contratuais."""
from decimal import Decimal
import pytest
from tools.vta_referencia_economica import (
    valor_posicao, impacto_parcela, reconstruir, por_ultimo_vta, comparar,
)


@pytest.mark.parametrize("consumido", [0, 1, 300000, 999999, 1000000])
def test_independencia_do_ritmo_de_consumo(consumido):
    abertura = reconstruir(execucao=2000000, saldo=10000000,
                            movimentos=0, referencias_compativeis=True)
    atual = reconstruir(execucao=2000000 + valor_posicao(consumido, 10),
                         saldo=valor_posicao(1000000-consumido, 10),
                         movimentos=0, referencias_compativeis=True)
    assert abertura == atual == Decimal("12000000.00")


def test_ultimo_vta_equivale_reconstrucao_sem_reaplicar_retroativo():
    delta = impacto_parcela(1000000, 10, 10.44)
    assert delta == Decimal("440000.00")
    assert por_ultimo_vta(anterior=12000000, impactos=[delta], movimentos=0,
                          base_confirmada=True) == reconstruir(
        execucao=2000000, saldo=10440000, movimentos=0,
        referencias_compativeis=True)
    # Retroativo da parte já executada está dentro dos 440 mil.


def test_movimento_aditivo_uma_unica_vez():
    assert por_ultimo_vta(anterior=1000, impactos=[100], movimentos=-50,
                          base_confirmada=True) == Decimal("1050.00")


def test_pagamentos_e_consumo_nao_equivalentes():
    a = reconstruir(execucao=200, saldo=1000, movimentos=0,
                     referencias_compativeis=True)
    b = reconstruir(execucao=450, saldo=700, movimentos=0,
                     referencias_compativeis=True)
    assert comparar(a,b) == {"status":"CONFERIR", "diferenca": Decimal("-50.00")}


def test_ausencia_nao_e_zero():
    assert reconstruir(execucao=None, saldo=100, movimentos=0,
                        referencias_compativeis=True) is None
    assert reconstruir(execucao=0, saldo=100, movimentos=0,
                        referencias_compativeis=True) == Decimal("100.00")
    assert comparar(None, 100)["status"] == "BASE_INSUFICIENTE"


def test_datas_incompativeis_e_base_nao_confirmada_bloqueiam():
    assert reconstruir(execucao=100, saldo=200, movimentos=0,
                        referencias_compativeis=False) is None
    assert por_ultimo_vta(anterior=1000, impactos=[100], movimentos=0,
                          base_confirmada=False) is None
    assert por_ultimo_vta(anterior=1000, impactos=[None], movimentos=0,
                          base_confirmada=True) is None


def test_centavos_e_valores_invalidos():
    assert valor_posicao("1.5", "1.01") == Decimal("1.52")
    assert impacto_parcela("1.5", "1.00", "1.01") == Decimal("0.02")
    with pytest.raises(ValueError):
        valor_posicao(None, 10)
