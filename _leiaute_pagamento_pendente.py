"""Acabamento visual local: Itens Consumidos e histórico de CONTROLE.

Não move coordenadas, não altera fórmulas, proteção, filtros ou validações.
O estilo é uma aplicação das diretrizes aprovadas, não cópia pixel a pixel.
"""
from copy import copy
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

_AZUL = "25465C"
_AZUL_CLARO = "EAF1F6"
_AMARELO = "FFF4D6"
_AMBAR = "FFEBC6"
_BORDA = "D7E0E7"


def _pintar(cel, fundo, cor, *, negrito=False, tamanho=10, horizontal=None):
    cel.fill = PatternFill("solid", fgColor=fundo)
    cel.font = Font(name="Calibri", size=tamanho, color=cor, bold=negrito)
    a = copy(cel.alignment)
    a.vertical = "center"
    if horizontal is not None:
        a.horizontal = horizontal
    cel.alignment = a


def aplicar_leiaute_pagamento_pendente(wb):
    ws = wb["itens_Consumidos"]
    editaveis = {"Z", "AA", "AM"}
    pendentes = {"AN", "AO", "AP"}
    colunas = ("X","Y","Z","AA","AB","AC","AD","AE","AF","AG","AM","AN","AO","AP")
    larguras = {"X": 10,"Y": 19,"Z": 31,"AA": 20,"AB": 19,"AC": 18,"AD": 14,
                "AE": 21,"AF": 20,"AG": 42,"AM": 22,"AN": 20,"AO": 23,"AP": 22}
    for col in colunas:
        cab = ws[f"{col}1"]
        _pintar(cab, _AZUL, "FFFFFF", negrito=True, horizontal="center")
        a = copy(cab.alignment)
        a.wrap_text = True
        cab.alignment = a
        ws.column_dimensions[col].width = larguras[col]
        for r in range(2,7):
            cel = ws[f"{col}{r}"]
            fundo = _AMARELO if col in editaveis else _AMBAR if col in pendentes else _AZUL_CLARO
            _pintar(cel, fundo, _AZUL, negrito=col in pendentes,
                    horizontal="center" if col in ("X","Z","AG") else "right")
            borda = copy(cel.border)
            borda.bottom = Side(style="thin", color=_BORDA)
            cel.border = borda
            if col == "AG":
                a = copy(cel.alignment)
                a.wrap_text = True
                cel.alignment = a
    ws.row_dimensions[1].height = max(ws.row_dimensions[1].height or 15, 34)
    for r in range(7,13):
        cel = ws[f"AM{r}"]
        _pintar(cel, _AMBAR if r==7 else "F7F9FB",
                "9A5B00" if r==7 else "C00000" if r==8 else _AZUL,
                negrito=r in (7,8))
        a = copy(cel.alignment)
        a.wrap_text = True
        a.indent = 1
        cel.alignment = a
    controle = wb["CONTROLE"]
    _pintar(controle["D5"], _AZUL, "FFFFFF", negrito=True, tamanho=11)
    for r in (7,8,9):
        _pintar(controle[f"D{r}"], "F2F6F9", _AZUL)
        _pintar(controle[f"G{r}"], _AMARELO, _AZUL, negrito=True)
    _pintar(controle["D10"], "F7F9FB", "536675")
