"""Cl8us 12.43 / Coleta 12.24 — precisão das quantidades, saldo indisponível com
motivo, possível inversão, conferência opcional, bloco M:R e CONTROLE.

Dados sintéticos (nenhum dado de contrato real)."""
from __future__ import annotations

import io
import os
import re
from datetime import datetime
from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

import _orientacao_saldos_1243 as os43
import _precisao_quantidades as pq
from _coleta_oficial import obter_coleta_oficial_bytes
from _financeiro_complementar_1243 import ROTULOS, TITULO, identificador
from _financeiro_pendente_1214 import HEADERS
from _layout_controle_1243 import coordenada_controle, deslocar_formula
from _precisao_literal_1243 import CELULAS, TABELA, conferir, precisao

nativo = pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION") != "1",
                            reason="defina RUN_EXCEL_INTEGRATION=1 para executar o Excel COM")


@pytest.fixture(scope="module")
def bruto():
    return obter_coleta_oficial_bytes()


@pytest.fixture(scope="module")
def coleta(bruto):
    return load_workbook(io.BytesIO(bruto))


# ------------------------------------------------------------- precisão
def test_quantidade_conserva_as_casas_informadas():
    assert pq.quantidade(0.085, 10) == Decimal("0.085")
    assert pq.quantidade(0.085, 10) * Decimal("131560") == Decimal("11182.60")
    assert pq.quantidade(0.1 + 0.2, 10) == Decimal("0.3")  # só o resíduo binário sai
    assert pq.texto_quantidade(0.085) == "0,085" and pq.texto_quantidade(1000.0) in ("1000", "1.000")


def test_nenhuma_quantidade_arredondada_a_duas_casas(coleta):
    p, c = coleta["posicao_contratual"], coleta["CICLO_EM_EXECUCAO"]
    for ws, cols, linha in ((p, "GKOSW", 2), (c, "BDIJ", 13)):
        for col in cols:
            assert not re.search(r",2\)", ws[f"{col}{linha}"].value), (ws.title, col)
    assert pq.precisao_integral(coleta) and pq.tolerancia_quantidade(coleta) == pq.RESIDUO_QTD
    for ws, a in ((coleta["itens_Remanesc"], "E2"), (c, "C13"), (p, "K2")):
        assert ws[a].number_format == "#,##0.00########"
    # Valores em reais continuam ao centavo, literalmente.
    assert precisao(coleta["itens_Remanesc"]["F2"].value) == ("2", "")
    assert precisao(c["G13"].value) == ("2", "") and precisao(c["F13"].value) == ("2", "")


def test_precisao_literal_de_cada_celula(coleta):
    for (aba, col), (ini, fim, casas, folgas) in TABELA.items():
        for r in range(ini, fim + 1):
            assert precisao(coleta[aba][f"{col}{r}"].value) == (casas, folgas), (aba, col, r)
    for (aba, cel), declarada in CELULAS.items():
        assert precisao(coleta[aba][cel].value) == declarada, (aba, cel)


@pytest.mark.parametrize("aba,cel,de,para", [
    ("MEMORIA_RESULTADOS", "BB2", "0.0000001", "0.005"), ("MEMORIA_RESULTADOS", "BG2", "0.0000001", "0.005"),
    ("itens_Remanesc", "BK2", ",10)", ",2)"), ("itens_Remanesc", "BL2", ",2)", ",10)"),
    ("MEMORIA_RESULTADOS", "B33", ",10)", ",2)"), ("MEMORIA_RESULTADOS", "T52", ",10)", ",4)")])
def test_conferencia_literal_detecta_regressao(coleta, aba, cel, de, para):
    """A normalização anterior aprovava todas estas trocas."""
    original = coleta[aba][cel].value
    conferir(aba, cel, original, original)
    with pytest.raises(AssertionError):
        conferir(aba, cel, original.replace(de, para, 1), original)


def test_coleta_anterior_mantem_a_folga_de_duas_casas():
    wb = Workbook()
    wb.create_sheet("MEMORIA_RESULTADOS")
    assert pq.casas_quantidade(wb) == 2 and pq.tolerancia_quantidade(wb) == .005


# ------------------------------------------------------------- CONTROLE
def test_controle_linha_vazia_e_orientador_na_21(coleta):
    ws = coleta["CONTROLE"]
    # 12.45: a linha 20 só mostra texto quando as casas do preço mudam o valor; fora disso continua vazia.
    for c in range(1, 9):
        valor = ws.cell(20, c).value
        if ws.cell(20, c).coordinate in ("A20", "D20"):
            assert valor.startswith("=IF(MEMORIA_RESULTADOS!$B$321,") and valor.endswith(',"")')
        else:
            assert valor is None
    assert ws["A21"].value.startswith("ORIENTADOR DA COLETA")
    assert ws["A21"].fill.fgColor.rgb != ws["A5"].fill.fgColor.rgb
    assert coordenada_controle(ws, "G29") == "G30" and coordenada_controle(ws, "B16") == "B16"
    antiga = Workbook().active
    antiga["A20"] = ws["A21"].value
    assert coordenada_controle(antiga, "G29") == "G29"
    for aba in coleta.worksheets:
        for linha in aba.iter_rows():
            for c in linha:
                assert "#REF!" not in str(c.value), (aba.title, c.coordinate)


def test_deslocamento_de_referencias():
    assert deslocar_formula('=IF($A$41="A41",J20+$K$56,B3)', True) == '=IF($A$42="A41",J20+$K$56,B3)'
    assert deslocar_formula("=CONTROLE!$G$28+A28+aditivos!A28", False) == "=CONTROLE!$G$29+A28+aditivos!A28"
    assert deslocar_formula("=SUM(D32:D38)", True) == "=SUM(D33:D39)"


# ------------------------------------------------------- itens_Remanesc
def test_itens_remanesc_protegida_com_entradas_livres(coleta):
    ws = coleta["itens_Remanesc"]
    assert ws.protection.sheet and not ws.protection.password
    for col in os43.EDITAVEIS:
        assert not ws[f"{col}2"].protection.locked and not ws[f"{col}200"].protection.locked, col
    for col in ("D", "F", "H", "J", "L"):
        assert ws[f"{col}2"].protection.locked, col


def test_coleta_nao_depende_de_sistema_externo(coleta):
    """PD-2: sem campo, atalho, orientação ou fórmula de saldo externo."""
    ws = coleta["itens_Remanesc"]
    assert ws.max_column == 70 and not any(c.hyperlink for linha in ws.iter_rows() for c in linha)
    termo = re.compile(r"\bSAP\b|outro sistema|SALDO FINANCEIRO INFORMADO", re.I)
    for aba in coleta.worksheets:
        textos = [c.value for linha in aba.iter_rows() for c in linha if isinstance(c.value, str)]
        textos += [t for dv in aba.data_validations.dataValidation for t in (dv.promptTitle, dv.prompt, dv.error) if t]
        assert not [t for t in textos if termo.search(t)], aba.title


# ----------------------------------------------------------- financeiro
def test_bloco_opcional_identificado_e_lido(coleta):
    ws = coleta["financeiro"]
    assert ws["M1"].value.startswith(TITULO)
    assert tuple(identificador(ws.cell(1, c).value) for c in range(13, 19)) == tuple(HEADERS)
    assert all(ROTULOS[h] in ws.cell(1, c).value for c, h in enumerate(HEADERS, 13))
    assert ws["M1"].fill.fgColor.rgb != ws["A1"].fill.fgColor.rgb
    assert "não é parcela adicional do VTA" in ws["M75"].value
    assert ws.max_row <= 78 and ws["M74"].value.startswith("=IF(MEMORIA_RESULTADOS!$AL$2=0")


# --------------------------------------------------- diagnóstico Python
def _ciclo(itens, erros, data=datetime(2027, 1, 31)):
    return {"utilizado": True, "data_posicao": data, "erros": erros, "itens": [
        {"item": i, "remanescente_inicio": a, "alteracoes_liquidas_periodo": d, "remanescente_atual": c}
        for i, a, d, c in itens]}


def _wb(contratado, aditivos=()):
    wb = Workbook()
    ir = wb.create_sheet("itens_Remanesc")
    for r, (i, q) in enumerate(contratado.items(), 2):
        ir[f"A{r}"], ir[f"B{r}"] = i, q
    ad = wb.create_sheet("aditivos")
    for r, (i, d, q) in enumerate(aditivos, 2):
        ad[f"A{r}"], ad[f"B{r}"], ad[f"N{r}"] = i, d, q
    return wb


def test_possivel_inversao_so_quando_cabe_no_contratado():
    wb = _wb({"A": 1, "B": 1})
    d = os43.diagnosticar_saldo(wb, _ciclo([("A", .085, 0, .83), ("B", .5, 0, 7)], [
        "A:REMANESCENTE_ATUAL_SUPERA_DISPONIVEL", "B:REMANESCENTE_ATUAL_SUPERA_DISPONIVEL"]))
    assert not d["disponivel"] and "itens A e B" in d["motivo"]
    assert [x["item"] for x in d["inversao"]["itens"]] == ["A"]  # B excede o contrato: outro erro
    assert "0,085 na referência e 0,83 na posição atual" in d["inversao"]["mensagem"]


def test_acrescimo_registrado_nao_e_inversao():
    # O aditivo já compõe o disponível; o motor não acusa excesso.
    d = os43.diagnosticar_saldo(_wb({"A": 1}, [("A", datetime(2027, 1, 5), 1)]),
                                _ciclo([("A", .5, 1, 1.2)], []))
    assert d == {"disponivel": True, "motivo": "", "inversao": None}


def test_motivos_distintos():
    f = lambda **k: os43.diagnosticar_saldo(_wb({"A": 1}), _ciclo([("A", 1, 0, None)], **k))["motivo"]
    assert "Informe a data" in f(erros=[], data=None)
    assert "preenchimento incompleto. Confira o item A" in f(erros=["A:REMANESCENTE_ATUAL_NAO_INFORMADO"])
    assert os43.diagnosticar_saldo(_wb({}), {"utilizado": False})["motivo"] == ""


def test_valor_digitado_em_coluna_automatica_e_apontado_sem_alterar():
    wb = _wb({"A": 1})
    pos, vu = wb.create_sheet("posicao_contratual"), wb.create_sheet("historico_VU")
    pos["K2"], vu["D2"], wb["itens_Remanesc"]["F2"] = .09, 100, 8.5
    assert os43.valores_digitados(wb) == [
        {"celula": "F2", "item": "A", "ciclo": "C1", "informado": 8.5, "calculado": 9.0}]
    assert wb["itens_Remanesc"]["F2"].value == 8.5


# ------------------------------------------------------------- Excel real
@nativo
def test_excel_saldo_invertido_fica_indisponivel_com_motivo(bruto, tmp_path):
    from _excel_com import recalcular

    wb = load_workbook(io.BytesIO(bruto))
    p, ir, c, f = wb["parametros"], wb["itens_Remanesc"], wb["CICLO_EM_EXECUCAO"], wb["financeiro"]
    wb["CONTROLE"]["B1"], wb["CONTROLE"]["B3"] = "Financeiro (Mensalidade)", datetime(2026, 12, 31)
    p["A2"], p["A3"] = "Nao", "Sim"
    for a, v in {"C2": datetime(2025, 9, 1), "D2": datetime(2026, 8, 31), "C3": datetime(2026, 9, 1),
                 "D3": datetime(2027, 8, 31), "H3": datetime(2026, 10, 1), "I3": datetime(2026, 10, 1)}.items():
        if not str(p[a].value or "").startswith("="):
            p[a] = v
    for r, (i, q, vu, ref, atual) in enumerate((("A", 1, 131560, .085, .83), ("B", 1, 1000, .5, .4)), 2):
        ir[f"A{r}"], ir[f"B{r}"], ir[f"C{r}"], ir[f"E{r}"] = i, q, vu, ref
        c[f"C{r + 11}"] = atual
    c["D5"] = datetime(2026, 12, 31)
    destino = tmp_path / "inversao.xlsx"
    wb.save(destino)
    recalcular(destino)
    v = load_workbook(destino, data_only=True)
    r, c = v["RESULTADOS"], v["CICLO_EM_EXECUCAO"]
    assert c["B13"].value == .085
    assert c["A9"].value in (None, "") and not isinstance(r["F9"].value, (int, float))
    assert r["F8"].value == "Saldo indisponível"
    assert "item A" in r["F10"].value and "POSSÍVEL INVERSÃO DE SALDOS" in r["C13"].value
    assert "0,085 na referência e 0,83 na posição atual" in c["A10"].value
