"""Conferências do VTA na mesma base: preço, período e posição (12.43)."""
from datetime import date

import pytest
from openpyxl import Workbook

from _mesma_base_1243 import MARCA, execucao_ao_preco_pago, execucao_c0


@pytest.fixture
def wb():
    w = Workbook()
    w.remove(w.active)
    for nome in ("CONTROLE", "parametros", "financeiro", "itens_Remanesc", "posicao_contratual",
                 "MEMORIA_RESULTADOS"):
        w.create_sheet(nome)
    w["CONTROLE"]["B2"], w["MEMORIA_RESULTADOS"]["B4"] = "C4", "Financeiro"
    w["MEMORIA_RESULTADOS"]["CH13"] = MARCA
    p = w["parametros"]
    for k in range(5):
        p.cell(k + 2, 1, "Sim")
        p.cell(k + 2, 3, date(2020 + k, 1, 1))
        p.cell(k + 2, 4, date(2020 + k, 12, 31))
        p.cell(k + 2, 5, 0.05)
        p.cell(k + 2, 8, date(2020 + k, 1, 1))
        p.cell(k + 2, 9, date(2020 + k, 1, 1))
    ir = w["itens_Remanesc"]
    ir["A2"], ir["C2"], ir["AC2"] = "I1", 10.33, 867.72
    for c in "MOQ":
        ir[f"{c}2"] = 84
    for c in "NPR":
        ir[f"{c}2"] = 912.24          # ao preço reajustado: já não é a base comparada
    w["posicao_contratual"]["Y2"] = 0
    for k in range(4):
        for m in range(12):
            r = 2 + 12 * k + m
            w["financeiro"].cell(r, 1, date(2020 + k, m + 1, 1))
            w["financeiro"].cell(r, 2, f"c{k}")
            w["financeiro"].cell(r, 3, 72.31)
    return w


def _status(w):
    from _conferencias_execucao import conferir_workbook
    return [r["status"] for r in conferir_workbook(w)[:4]]


def test_reajuste_em_apuracao_nao_e_diferenca_de_execucao(wb):
    assert _status(wb) == ["VALIDADO"] * 4


@pytest.mark.parametrize("ciclo", [1, 2, 3])
def test_diferenca_real_continua_apontada(wb, ciclo):
    wb["itens_Remanesc"][f"{'MOQ'[ciclo - 1]}2"] = 85
    esperado = ["VALIDADO"] * 4
    esperado[ciclo] = "CONFERIR"
    assert _status(wb) == esperado


def test_reajuste_ja_concedido_integra_o_preco_pago(wb):
    wb["parametros"]["A3"] = "Nao"
    assert execucao_ao_preco_pago(wb, 1) == pytest.approx(84 * 10.85)
    wb["parametros"]["H3"] = date(2021, 6, 1)   # efeito no meio de C1: dois preços no ciclo
    assert execucao_ao_preco_pago(wb, 1) is None
    assert _status(wb)[1] == "BASE INSUFICIENTE"


def test_item_incluido_por_aditivo_so_tem_execucao_depois_de_existir(wb):
    ir, pc = wb["itens_Remanesc"], wb["posicao_contratual"]
    ir["A3"], ir["C3"], pc["Y3"] = "I2", 20, 3
    assert execucao_c0(wb) == 867.72
    assert execucao_ao_preco_pago(wb, 2) == 867.72
    assert execucao_ao_preco_pago(wb, 3) is None        # sem a abertura seguinte não há consumo
    pc["S3"], pc["V3"] = 200, 155
    assert execucao_ao_preco_pago(wb, 3) == 1767.72


def test_consumo_desconhecido_nao_vira_zero(wb):
    ir, pc = wb["itens_Remanesc"], wb["posicao_contratual"]
    ir["A3"], ir["C3"], pc["Y3"] = "I2", 20, 0
    assert execucao_c0(wb) is None and execucao_ao_preco_pago(wb, 1) is None
    ir["M3"], ir["AC3"] = 0, 0
    assert execucao_c0(wb) == 867.72 and execucao_ao_preco_pago(wb, 1) == 867.72


def test_formulas_da_coleta_gerada():
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from io import BytesIO
    from openpyxl import load_workbook
    w = load_workbook(BytesIO(gerar_coleta_oficial_preenchida({})))
    d, m = w["RESULTADOS_DETALHE"], w["MEMORIA_RESULTADOS"]
    assert m["CH13"].value == MARCA
    # Diferença de até meio centavo; posição no corte exigida; item a item (BB2) nos Itens.
    assert 'IF(N(D77)=0,"VALIDADO","CONFERIR")' in d["E77"].value
    assert "$BD$8=TRUE" in d["E77"].value
    assert 'IF(AND(MEMORIA_RESULTADOS!$B$4="Itens",MEMORIA_RESULTADOS!$BB$2=1,CICLO_EM_EXECUCAO!$D$5=CONTROLE!$B$3,' \
        in d["H24"].value and d["H24"].value.count('"REVISE"') == 1
    assert "ABS(ROUND(N($W$50)-N($CH$9),2))<=$D$4" in m["W52"].value
    assert m["W52"].value.count("REVISE — DECOMPOSICOES DO VTA DIVERGENTES") == 1
    for celula in [d[f"{c}{r}"] for c in "CE" for r in range(73, 78)] + [m["W52"], m["CH9"], d["H24"]]:
        assert len(celula.value) <= 8192 and celula.value.count("(") == celula.value.count(")")
