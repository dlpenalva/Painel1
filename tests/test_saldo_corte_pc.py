from datetime import date
import pytest
from _saldo_corte_pc import descontar_pedidos
from _adequacao_ui import saldo_elegivel_da_apuracao

A = date(2026, 1, 1)
C = date(2026, 6, 30)


def test_intervalo_inclusivo_sem_consumo_duplicado():
    dados = [("1", date(2025, 12, 31), "C4", 1000), ("2", A, "C4", 900),
             ("3", C, "C4", 1600), ("4", date(2026, 7, 1), "C4", 600)]
    teto = descontar_pedidos(14000, dados, A, C)
    assert teto["valor"] == 11500
    res = {"teto_pc_corte": teto, "remanescente_original": 14000,
           "suficiencia_resultados": {"resultados": {"saldo": {"valido": True}}}}
    assert saldo_elegivel_da_apuracao(res)["valor"] == 11500
    res["suficiencia_resultados"]["resultados"]["saldo"]["valido"] = False
    assert saldo_elegivel_da_apuracao(res)["valor"] is None


@pytest.mark.parametrize("valores", [[], [None], [-1], [1001], [100, 100]])
def test_sem_prova_ou_pedido_duplicado(valores):
    linhas = [("1", A, "C4", valor) for valor in valores]
    assert descontar_pedidos(1000, linhas, A, C)["valor"] is None


@pytest.mark.parametrize("valor", [0, 1000])
def test_zero_declarado_e_esgotamento(valor):
    assert descontar_pedidos(1000, [("1", A, "C4", valor)], A, C)["valor"] == 1000 - valor


def test_posicao_oficial_nao_desconta_pc_novamente():
    from openpyxl import Workbook
    from _saldo_corte_pc import saldo_pc_no_corte
    wb = Workbook()
    wb.active.title = "MEMORIA_RESULTADOS"
    wb.active["T49"] = 1
    assert saldo_pc_no_corte(wb, "C4", 11500) is None


def test_sem_data_nao_ignora_pedido():
    assert descontar_pedidos(1000, [("1", None, "C4", 200)], A, C)["valor"] is None
