"""CONTROLE em dois blocos — Cl8us 12.43 / Coleta 12.24.

Uma linha vazia (20) separa o resumo do ORIENTADOR DA COLETA, que passa a começar
na linha 21, com cabeçalho em cor própria. Só ``A20:H49`` desce uma linha; as
auxiliares ocultas ``J:L`` ficam onde estão (mesmo critério da montagem original).
Fórmulas, validações, formatação condicional, mesclas e referências das demais
abas acompanham o deslocamento. A leitura reconhece as duas posições.
"""
from __future__ import annotations

import re

TITULO = "ORIENTADOR DA COLETA — O QUE PEDIR AO FISCAL"
PRIMEIRA, ULTIMA = 20, 49
VERDE, VERDE_CLARO, VERDE_FUNDO = "FF1F6F6B", "FFD9ECEA", "FFF4FAF9"
_REF = re.compile(r"(\$?)([A-H])(\$?)(\d+)")


def coordenada_controle(ws, coordenada: str) -> str:
    """Endereço homologado (12.23) -> endereço no layout do arquivo lido."""
    m = re.fullmatch(r"([A-H])(\d+)", coordenada)
    if m and int(m.group(2)) >= PRIMEIRA and ws["A21"].value == TITULO:
        return f"{m.group(1)}{int(m.group(2)) + 1}"
    return coordenada


def _descer(ref: str) -> str:
    return _REF.sub(lambda m: f"{m[1]}{m[2]}{m[3]}"
                    f"{int(m[4]) + (PRIMEIRA <= int(m[4]) <= ULTIMA)}", ref)


def deslocar_formula(formula: str, na_controle: bool) -> str:
    """Desce as referências a CONTROLE!A20:H49; textos e outras abas intactos."""
    from openpyxl.formula import Tokenizer

    tok = Tokenizer(formula)
    for t in tok.items:
        if t.type != "OPERAND" or t.subtype != "RANGE":
            continue
        aba, sep, ref = t.value.rpartition("!")
        if (aba.strip("'") == "CONTROLE") if sep else na_controle:
            if re.fullmatch(r"\$?[A-Z]{1,3}\$?\d+(:\$?[A-Z]{1,3}\$?\d+)?", ref):
                t.value = aba + sep + _descer(ref)
    return "=" + "".join(t.value for t in tok.items)


def separar_orientador(wb) -> None:
    from copy import copy
    from openpyxl.styles import Font, PatternFill
    from openpyxl.worksheet.cell_range import MultiCellRange

    ws = wb["CONTROLE"]
    if ws["A21"].value == TITULO:
        return
    if ws["A20"].value != TITULO:
        raise ValueError("Orientador da Coleta fora da posição homologada (CONTROLE!A20).")
    if any(ws.cell(ULTIMA + 1, c).value is not None for c in range(1, 9)):
        raise ValueError("Linha de destino do Orientador ocupada.")

    dados = {(r, c): (ws.cell(r, c).value, copy(ws.cell(r, c)._style))
             for r in range(PRIMEIRA, ULTIMA + 1) for c in range(1, 9)}
    alturas = {r: ws.row_dimensions[r].height for r in range(PRIMEIRA, ULTIMA + 1)}
    mesclas = [str(m) for m in ws.merged_cells.ranges if m.min_row >= PRIMEIRA and m.max_col <= 8]
    for m in mesclas:
        ws.unmerge_cells(m)
    for r in range(PRIMEIRA, ULTIMA + 2):
        for c in range(1, 9):
            ws._cells.pop((r, c), None)
    for (r, c), (valor, _estilo) in dados.items():
        ws.cell(r + 1, c).value = valor
    for m in mesclas:
        ws.merge_cells(_descer(m))
    for (r, c), (_valor, estilo) in dados.items():
        ws.cell(r + 1, c)._style = copy(estilo)
    for r, altura in alturas.items():
        ws.row_dimensions[r + 1].height = altura
    ws.row_dimensions[PRIMEIRA].height = 14

    for aba in wb.worksheets:
        for cel in aba._cells.values():
            v = cel.value
            if (isinstance(v, str) and v.startswith("=")
                    and (aba is ws or "CONTROLE" in v)):
                nova = deslocar_formula(v, aba is ws)
                if nova != v:
                    cel.value = nova
    for dv in ws.data_validations.dataValidation:
        dv.sqref = MultiCellRange(_descer(str(dv.sqref)))
    for faixa in list(ws.conditional_formatting):
        antiga = str(faixa.sqref)
        nova = _descer(antiga)
        if nova != antiga:  # a âncora relativa ($J17) acompanha a primeira célula
            regras = list(faixa.rules)
            del ws.conditional_formatting[antiga]
            for regra in regras:
                ws.conditional_formatting.add(nova, regra)

    def pintar(linha, fundo, fonte, colunas=range(1, 9)):
        for c in colunas:
            cel = ws.cell(linha, c)
            cel.fill = PatternFill("solid", fgColor=fundo)
            f = copy(cel.font)
            cel.font = Font(name=f.name, size=f.sz, bold=f.b, italic=f.i, color=fonte)

    pintar(21, VERDE, "FFFFFFFF")
    pintar(22, VERDE_FUNDO, VERDE)
    for linha in (23, 31, 32):
        pintar(linha, VERDE_CLARO, "FF174F4C")
