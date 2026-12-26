"""Cl8us 12.43 (RP-12) — início do contrato fora do dia 1º, abertura e corte no meio
do mês.

Oráculo sintético, calculado à mão: contrato 1.000 x R$ 10,00; abertura do ciclo com
900; saldo 600 no corte; R$ 500,00 pagos no mês da abertura; reajuste vigente 10%."""
from __future__ import annotations

import io
import os
from datetime import date, datetime
from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

from _abertura_intermediaria_1243 import contrato_a_precos_originais
from _conferencia_vta_financeiro import execucao_na_referencia
from test_conferencia_mr_1243 import _cenario

nativo = pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION") != "1",
                            reason="defina RUN_EXCEL_INTEGRATION=1 para executar o Excel COM")


def test_inicio_em_qualquer_dia_e_competencia_e_o_mes():
    regs = [(date(2026, 7, 1), 100, 100), (date(2026, 8, 1), 200, 210)]
    r = execucao_na_referencia(regs, date(2026, 7, 15), date(2026, 8, 31), None, abertura=False)
    assert r == {"pago": Decimal("300.00"), "atualizado": Decimal("310.00")}
    # A posição continua não podendo anteceder a data contratual real.
    assert execucao_na_referencia(regs, date(2026, 7, 15), date(2026, 7, 10), None, abertura=False) is None


def test_contrato_a_precos_originais_so_conta_movimentos_ate_o_corte():
    wb = Workbook()
    ir, ad = wb.create_sheet("itens_Remanesc"), wb.create_sheet("aditivos")
    ir["A2"], ir["B2"], ir["C2"] = "I1", 1000, 10
    for r, dia, qtd in ((2, date(2024, 6, 1), 100), (3, date(2025, 6, 1), 50)):
        ad.cell(r, 1, "I1"), ad.cell(r, 2, dia), ad.cell(r, 14, qtd)
    assert contrato_a_precos_originais(wb, date(2024, 12, 31)) == Decimal("11000.00")


def _datas(wb, *, abertura=None, inicio=None, corte=None, pago_abertura=None):
    p, f = wb["parametros"], wb["financeiro"]
    k = max(r for r in range(3, 7) if p.cell(r, 9).value)  # última abertura física
    mes = p.cell(k, 9).value
    if abertura:
        p.cell(k, 9).value = date(mes.year, mes.month, abertura)
    if inicio:
        p["C2"], p["I2"] = inicio, inicio
    if corte:
        wb["CONTROLE"]["B3"], wb["CICLO_EM_EXECUCAO"]["D5"] = corte, corte
    if pago_abertura is not None:
        r = next(r for r in range(2, 74) if isinstance(f.cell(r, 1).value, (date, datetime))
                 and (f.cell(r, 1).value.year, f.cell(r, 1).value.month) == (mes.year, mes.month))
        f.cell(r, 3).value = pago_abertura
    return wb


@nativo
@pytest.mark.parametrize("kw,datas,vta,aviso", [
    (dict(pago=2500), dict(inicio=date(2023, 1, 15), abertura=15, pago_abertura=500), 1000 + 3300 + 6600, None),
    (dict(pago=2400), dict(abertura=15, pago_abertura=500), None, "Diferença"),
    (dict(n=2, anterior=.05, pago=2625), dict(abertura=15, pago_abertura=525), None, "INFORMAÇÃO INSUFICIENTE"),
    (dict(M=1000), dict(corte=date(2024, 12, 15)), 1000 + 2200 + 1100 + 6600, None),
    (dict(M=1000, confirmado=date(2024, 12, 31)), dict(corte=date(2024, 12, 15)), None, None),
], ids=["inicio_dia_15", "divergencia", "insuficiente", "corte_dia_15_mr", "declaracao_posterior_com_pagamento"])
def test_excel_e_python(tmp_path, kw, datas, vta, aviso):
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _excel_com import recalcular

    destino = tmp_path / "coleta.xlsx"
    _datas(_cenario(**kw), **datas).save(destino)
    recalcular(destino)
    wb = load_workbook(destino, data_only=True)
    assert wb["MEMORIA_RESULTADOS"]["B26"].value in ((None, "") if vta is None else (pytest.approx(vta, abs=.001),))
    if aviso:
        assert aviso in wb["RESULTADOS"]["C13"].value
    resultado, _ = processar_coleta_oficial_runtime(destino.read_bytes())
    assert resultado["valor_atualizado_contrato"] == (None if vta is None else pytest.approx(vta, abs=.001))
