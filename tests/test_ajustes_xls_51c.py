# -*- coding: utf-8 -*-
"""Etapa 51C — ajustes visuais/estruturais das abas da Coleta oficial.

Protege os quatro ajustes de APRESENTACAO (nenhuma formula/valor/nome muda):
parametros!I integrada ao quadro; financeiro TOTAL (ancora na linha 74)
destacado e aproximado da grade por ocultacao das linhas de capacidade nao
usadas (runtime); aditivos linha 1 com altura suficiente para o texto de
orientacao; cobertura_temporal padronizada preservando os fills funcionais.
"""
from io import BytesIO
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "templates" / "COLETA_REAJUSTE_OFICIAL.xlsx"


@pytest.fixture(scope="module")
def wb():
    return openpyxl.load_workbook(TEMPLATE, data_only=False)


# ------------------------------------------------------------- parametros!I

def test_parametros_coluna_i_integrada_ao_quadro(wb):
    ws = wb["parametros"]
    # Endereco e conteudo intactos: a coluna continua vazia no template
    # (o runtime da Etapa 48 escreve cabecalho e datas).
    assert all(ws[f"I{r}"].value is None for r in range(1, 7))
    # Cabecalho com a MESMA linguagem visual de A1:H1.
    i1, h1 = ws["I1"], ws["H1"]
    assert i1.fill.fgColor.rgb == h1.fill.fgColor.rgb == "FF1F4E79"
    assert i1.font.bold and i1.font.size == 10
    assert i1.font.color.rgb == "FFFFFFFF"
    assert i1.border.left.style == "thin" and i1.border.bottom.style == "thin"
    # Corpo com o padrao do quadro; H é competência e I preserva data exata.
    assert ws["I3"].fill.fgColor.rgb == "FFEDEDED"
    assert ws["H3"].number_format == "mm/yyyy;@"
    assert ws["I3"].number_format == "dd/mm/yyyy;@"
    assert ws["I2"].border.left.style == "thin"


# ------------------------------------------------------------- financeiro TOTAL

def test_financeiro_total_ancora_intacta_e_destacada(wb):
    ws = wb["financeiro"]
    # Ancora canonica: NADA se move (linhas 62:73 sao capacidade estrutural).
    assert ws["B74"].value == "TOTAL"
    assert ws["C74"].value == "=ROUND(SUM(C2:C73),2)"  # Coleta 12.4
    assert ws["E74"].value == "=ROUND(SUM(E2:E73),2)"
    assert ws["F74"].value == "=ROUND(SUM(F2:F73),2)"
    assert str(ws["B64"].value).startswith("=IF(A64")   # grade viva na linha 64
    # Destaque visual: linha inteira em negrito com fill institucional.
    for col in range(1, 8):
        cel = ws.cell(row=74, column=col)
        assert cel.font.bold, f"coluna {col} do TOTAL sem negrito"
        assert cel.fill.fgColor.rgb == "FFD6E4F0"


def test_financeiro_gerado_oculta_capacidade_nao_usada():
    """Runtime: 60 competencias escritas -> linhas 62:73 ocultas e o TOTAL
    (linha 74) aparece visualmente junto da grade. Valor do TOTAL intacto."""
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from test_coleta_oficial_integracao import _dados_calculadora

    conteudo = gerar_coleta_oficial_preenchida(_dados_calculadora())
    ws = openpyxl.load_workbook(BytesIO(conteudo))["financeiro"]
    ativas = [r for r in range(2, 62) if ws.cell(row=r, column=1).value is not None]
    assert len(ativas) == 60
    assert all(not ws.row_dimensions[r].hidden for r in range(2, 62))
    assert all(ws.row_dimensions[r].hidden for r in range(62, 74))
    assert not ws.row_dimensions[74].hidden
    assert ws["B74"].value == "TOTAL"
    assert ws["C74"].value == "=ROUND(SUM(C2:C73),2)"  # Coleta 12.4


# ------------------------------------------------------------- aditivos linha 1

def test_aditivos_linha1_altura_suficiente(wb):
    # Coleta 12.1: A1 e so "ITEM" (a orientacao longa foi para a validacao de
    # A2:A200); a linha 1 precisa caber os cabecalhos de ate 3 linhas.
    ws = wb["aditivos"]
    assert (ws.row_dimensions[1].height or 0) >= 50
    a1 = ws["A1"]
    assert a1.alignment.wrap_text is True
    assert str(a1.value).startswith("ITEM")


# ------------------------------------------------------------- cobertura_temporal
# Coleta 11.8 (tools/aplicar_coleta_118_ajustes_em_uso.py, docstring:
# "legenda A25:C29 excluida (sem dependentes)") apagou as linhas 25:29 da
# legenda FISCAL/GCC/AUTOMATICO/PROJECAO. Os testes abaixo mantem a
# padronizacao de fontes e os fills funcionais das celulas que continuam
# existindo, e passam a travar a exclusao da legenda (nada pode reaparecer
# abaixo da linha 23 sem nova decisao).
LINHAS_LEGENDA_EXCLUIDA_118 = range(24, 31)


def _linhas_vazias(ws, linhas):
    return all(ws.cell(r, c).value is None for r in linhas for c in range(1, 4))

def test_cobertura_fontes_padronizadas(wb):
    ws = wb["cobertura_temporal"]
    for endereco in ("B4", "B13", "B15", "C8", "C14", "C17"):
        f = ws[endereco].font
        assert f.name == "Calibri" and f.size == 10, endereco
    # Ex-legenda (A26:B29): removida na Coleta 11.8.
    assert _linhas_vazias(ws, LINHAS_LEGENDA_EXCLUIDA_118)


def test_cobertura_fills_funcionais_preservados(wb):
    ws = wb["cobertura_temporal"]
    esperados = {
        "B13": "FFFEF9C3", "B15": "FFFEF9C3",   # entrada GCC
        "B16": "FFFCE4D6", "B23": "FFFCE4D6",   # projecao
    }
    for endereco, rgb in esperados.items():
        assert ws[endereco].fill.fgColor.rgb == rgb, endereco
    # Os swatches da legenda (A26:A29) sairam com a legenda (Coleta 11.8).
    assert _linhas_vazias(ws, LINHAS_LEGENDA_EXCLUIDA_118)


def test_cobertura_formatos_residuais_saneados(wb):
    ws = wb["cobertura_temporal"]
    for endereco in ("B2", "B5", "B19", "B20", "B22", "B23",
                     "A26", "A27", "A28", "A29"):
        assert ws[endereco].number_format == "General", endereco


def test_cobertura_legenda_emoldurada_e_formulas_intactas(wb):
    ws = wb["cobertura_temporal"]
    # Coleta 11.8: a legenda emoldurada (A25:C29) foi excluida de proposito;
    # as linhas 24:30 ficam vazias e nenhum texto de legenda pode sobrar.
    assert _linhas_vazias(ws, LINHAS_LEGENDA_EXCLUIDA_118)
    assert not any("LEGENDA" in str(c.value or "")
                   for row in ws.iter_rows() for c in row)
    formulas = sum(1 for row in ws.iter_rows()
                   for cel in row
                   if isinstance(cel.value, str) and cel.value.startswith("="))
    assert formulas == 16
