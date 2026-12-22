"""F1 (12.36) — Financeiro com acréscimos e supressões: estrutura e prova dupla.

Os valores (Excel nativo/LibreOffice × oráculo) estão nos casos F1_* de
test_economia_independente_libreoffice.py. Aqui: BD7 só ganha o ramo novo
quando a prova BH3 é verdadeira; a prova Python é independente das colunas
calculadas e só vale quando concorda com o cache do Excel.
"""
from __future__ import annotations

import io
from datetime import date

import pytest
from openpyxl import Workbook, load_workbook

import _financeiro_aditivos_1236 as fa
from _coleta_oficial import obter_coleta_oficial_bytes


@pytest.fixture(scope="module")
def gerada():
    return load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))


def test_bd7_preserva_o_ramo_homologado(gerada):
    m = gerada["MEMORIA_RESULTADOS"]
    assert m["BH1"].value == fa.MARCADOR and m.column_dimensions["BH"].hidden
    bd7 = m["BD7"].value
    # 12.42: o ramo direto do C1 (BT2) envolve a forma homologada, e a prévia de
    # GRAFICOS dá lugar ao espelho MEMORIA_RESULTADOS!BV:BZ (mesma prova).
    from _vta_financeiro_sem_graficos import redirecionar
    assert "IF($BH$3,$BH$4," + redirecionar(fa._PREFIXO_BD7)[1:] in bd7
    # A prova exige registros válidos, conferência da posição e a confirmação R77.
    for termo in ('COUNTIF($AO$2:$AO$200,"INVALIDO")=0', "$AL$18=1", 'financeiro!$R$77="Sim"',
                  '$B$24=""', '$B$25=""', 'aditivos!$P$2:$P$200,">0")=0'):
        assert termo in m["BH3"].value
    assert "GRAFICOS!$J$65" not in m["BH4"].value


def test_instalacao_idempotente_e_forma_homologada_exigida(gerada):
    antes = gerada["MEMORIA_RESULTADOS"]["BD7"].value
    fa.instalar_financeiro_aditivos(gerada)
    assert gerada["MEMORIA_RESULTADOS"]["BD7"].value == antes
    with pytest.raises(ValueError):
        fa._formulas("=TRUE")


def _pasta(r77="Sim", cache=True, tipo="Acréscimo", base="C0", n=40, periodo=40):
    wb = Workbook()
    wb.active.title = "CONTROLE"
    m = wb.create_sheet("MEMORIA_RESULTADOS")
    m["B4"], m["BH1"], m["BH3"], m["T48"], m["N263"] = "Financeiro", fa.MARCADOR, cache, 0, 0
    ad = wb.create_sheet("aditivos")
    ad["A2"], ad["B2"], ad["D2"], ad["E2"], ad["G2"] = "I1", date(2026, 3, 10), tipo, 40, base
    ad["N2"], ad["O2"] = n, "OK"
    ir = wb.create_sheet("itens_Remanesc")
    ir["A2"] = "I1"
    wb.create_sheet("parametros")["C2"] = date(2023, 1, 1)
    wb.create_sheet("financeiro")["R77"] = r77
    cee = wb.create_sheet("CICLO_EM_EXECUCAO")
    cee["D5"], cee["A13"], cee["I13"], cee["Q13"] = date(2026, 6, 30), "I1", periodo, date(2026, 1, 1)
    wb.create_sheet("RESULTADOS_DETALHE")
    return wb


def test_prova_dupla_com_movimentos_conferidos():
    p = fa.prova_financeiro_aditivos(_pasta())
    assert p["ativo"] and p["provado"] and not p["motivos"]
    assert p["eventos"][0]["delta"] == 40.0


@pytest.mark.parametrize("kw,trecho", [
    ({"r77": "Nao"}, "R77"),
    ({"periodo": 35}, "divergem dos aditivos"),
    ({"n": 41}, "memória do aditivo"),
    ({"tipo": "Acréscimo - novo item", "base": "C2"}, "E6"),
    ({"cache": False}, "BH3"),
])
def test_sem_prova_especifica_continua_bloqueado(kw, trecho):
    p = fa.prova_financeiro_aditivos(_pasta(**kw))
    assert p["ativo"] and not p["provado"]
    assert any(trecho in m for m in p["motivos"]), p["motivos"]


def test_excel_aceita_e_python_recusa_fecha():
    p = fa.prova_financeiro_aditivos(_pasta(r77="Nao", cache=True))
    assert not p["provado"] and any("divergente" in m for m in p["motivos"])


def test_supressao_e_conferida_com_sinal():
    assert fa.prova_financeiro_aditivos(_pasta(tipo="Supressao", n=-40, periodo=-40))["provado"]
    assert not fa.prova_financeiro_aditivos(_pasta(tipo="Supressao", n=-40, periodo=40))["provado"]


def test_sem_aditivos_nada_muda():
    wb = _pasta()
    for c in "ABDEGNO":
        wb["aditivos"][f"{c}2"] = None
    assert fa.prova_financeiro_aditivos(wb) == {"ativo": False, "provado": False, "motivos": [], "eventos": []}
