"""Precisão das quantidades — Cl8us 12.43 / Coleta 12.24.

Quantidade não é dinheiro. Até a Coleta 12.23 as fórmulas intermediárias
arredondavam quantidades a duas casas (0,085 virava 0,09); com valores unitários
altos, isso alterava saldos e fazia comparações físicas falharem.

* quantidade: conserva o que foi informado. ``ROUND(x,10)`` só remove o resíduo
  binário das somas (0,1 + 0,2), sem limitar as casas informadas pelo fiscal;
* dinheiro e preço unitário: seguem em duas casas (regra monetária/contratual);
* exibição: ``FORMATO_QTD`` mostra as casas relevantes sem sequência de zeros.

Coletas anteriores trazem quantidades já arredondadas no próprio arquivo; por
isso a leitura usa a precisão do modelo que as gerou (marcador na memória).
"""
from __future__ import annotations

import re
from decimal import Decimal, ROUND_HALF_UP
from typing import Any

CASAS_QTD = 10
CASAS_QTD_ANTERIOR = 2
FORMATO_QTD = "#,##0.00########"
ABA_MARCADOR, CELULA_MARCADOR = "MEMORIA_RESULTADOS", "CB1"
MARCADOR = "QTD_PRECISAO_INTEGRAL_1243"
# Folga apenas para resíduo binário da comparação; nunca de regra de negócio.
RESIDUO_QTD = 0.0000001
TOLERANCIA_ANTERIOR = 0.005


def precisao_integral(wb) -> bool:
    return (ABA_MARCADOR in wb.sheetnames
            and wb[ABA_MARCADOR][CELULA_MARCADOR].value == MARCADOR)


def casas_quantidade(wb) -> int:
    return CASAS_QTD if precisao_integral(wb) else CASAS_QTD_ANTERIOR


def tolerancia_quantidade(wb) -> float:
    """Meia unidade da última casa que o modelo da Coleta conserva."""
    return RESIDUO_QTD if precisao_integral(wb) else TOLERANCIA_ANTERIOR


def quantidade(valor: Any, casas: int = CASAS_QTD) -> Decimal:
    """Quantidade canônica (Decimal). Vazio, texto e lógico são inválidos."""
    if isinstance(valor, bool) or not isinstance(valor, (int, float, Decimal)):
        raise ValueError("Quantidade ausente ou inválida.")
    numero = Decimal(str(valor))
    if not numero.is_finite():
        raise ValueError("Quantidade inválida.")
    return numero.quantize(Decimal(1).scaleb(-casas), rounding=ROUND_HALF_UP)


def texto_quantidade(valor: Any) -> str:
    """Quantidade em português, sem zeros à direita: 0.085 -> "0,085"."""
    texto = f"{float(valor):.{CASAS_QTD}f}".rstrip("0").rstrip(".")
    return (texto if texto not in ("-0", "") else "0").replace(".", ",")


# ------------------------------------------------------------- fórmulas XLSX

# (aba, colunas, linhas) cujas fórmulas ROUND(...) são de QUANTIDADE. Colunas
# monetárias ficam fora de propósito.
_L200 = (2, 200)
ESCOPO: tuple[tuple[str, str, tuple[int, int]], ...] = (
    ("posicao_contratual",
     "D E G H I K L M O P Q S T U W AB AC AD AE AF AG AH AI AJ AK", (2, 201)),
    ("itens_Remanesc", "M O Q S AB AO AP AS AT AW AX BA BB BE BF BK", (2, 201)),
    ("aditivos", "N", _L200),
    ("posicao_referencia", "C M N", _L200),
    ("MEMORIA_RESULTADOS", "AP AQ BA BN BO", _L200),
    ("MEMORIA_RESULTADOS", "AL", (13, 13)),
    ("MEMORIA_RESULTADOS", "B", (32, 33)),
    ("MEMORIA_RESULTADOS", "B", (273, 273)),
    ("MEMORIA_RESULTADOS", "T", (52, 52)),
    ("MEMORIA_RESULTADOS", "E F G", (258, 262)),
    ("GRAFICOS", "E", (60, 65)),
)
# Comparações físicas (quantidade x quantidade) com folga de meia centésima.
ESCOPO_TOLERANCIA: tuple[tuple[str, str, tuple[int, int]], ...] = (
    ("MEMORIA_RESULTADOS", "AI AP BG", (2, 210)),
    ("MEMORIA_RESULTADOS", "BB", (2, 2)),
    ("MEMORIA_RESULTADOS", "BF", (11, 11)),
)
# Colunas exibidas como quantidade.
FORMATOS: tuple[tuple[str, str, tuple[int, int]], ...] = (
    ("itens_Remanesc", "B E G I K M O Q S AB AD AE AF AG AH AI AJ AK AL AM AO AP AS AT AW AX"
                       " BA BB BE BF BJ BK BM BN BO BP", (2, 201)),
    ("itens_Consumidos", "B E G I K M O AQ AR AS AT", _L200),
    ("aditivos", "E N", _L200),
    ("posicao_referencia", "B C D L M N", _L200),
    ("posicao_contratual", "C D E F G H I J K L M N O P Q R S T U V W AB AC AD AE AF AG AH AI AJ AK",
     (2, 201)),
    ("CICLO_EM_EXECUCAO", "B C D", (13, 211)),
    ("itens_RC", "C F I L O S T U AC", (3, 203)),
    ("GRAFICOS", "E", (60, 65)),
)


def _fim_args(formula: str, inicio: int) -> tuple[int, int]:
    """Posições da última vírgula de nível 0 e do ')' que fecha a chamada."""
    nivel, aspas, virgula, i = 0, None, -1, inicio
    while i < len(formula):
        ch = formula[i]
        if aspas:
            if ch == aspas:
                aspas = None
        elif ch in "\"'":
            aspas = ch
        elif ch in "({":
            nivel += 1
        elif ch in ")}":
            if nivel == 0:
                return virgula, i
            nivel -= 1
        elif ch == "," and nivel == 0:
            virgula = i
        i += 1
    raise ValueError("Fórmula com parênteses desbalanceados.")


def ampliar_round(formula: str, casas: int = CASAS_QTD) -> str:
    """ROUND(x,2) e ROUND(x,4) -> ROUND(x,casas), em qualquer nível."""
    pos = 0
    while True:
        m = re.compile(r"(?<![A-Z.])ROUND\(").search(formula, pos)
        if not m:
            return formula
        virgula, fim = _fim_args(formula, m.end())
        if formula[virgula + 1:fim].strip() in ("2", "4"):
            formula = formula[:virgula + 1] + str(casas) + formula[fim:]
        pos = m.end()


def _celulas(wb, escopo):
    for aba, colunas, (ini, fim) in escopo:
        ws = wb[aba]
        for col in colunas.split():
            for r in range(ini, min(fim, ws.max_row) + 1):
                yield ws, ws[f"{col}{r}"]


def instalar_precisao_quantidades(wb) -> None:
    """Última camada de fórmulas (idempotente; não toca dinheiro nem preço)."""
    from openpyxl.cell.cell import MergedCell

    mem = wb[ABA_MARCADOR]
    if mem[CELULA_MARCADOR].value == MARCADOR:
        return
    if mem[CELULA_MARCADOR].value is not None:
        raise ValueError("Área técnica da precisão de quantidades ocupada.")
    for _ws, c in _celulas(wb, ESCOPO):
        if isinstance(c.value, str) and c.value.startswith("="):
            c.value = ampliar_round(c.value)
    residuo = f"{RESIDUO_QTD:.7f}"
    for _ws, c in _celulas(wb, ESCOPO_TOLERANCIA):
        if isinstance(c.value, str) and c.value.startswith("="):
            c.value = re.sub(r"0\.005(?!\d)", residuo, c.value)
    # AO confere o movimento (quantidade) e o valor (dinheiro) na mesma fórmula;
    # AH confere consumo (quantidade) e valor. Só a parte física muda.
    for r in range(2, 201):
        c = mem[f"AO{r}"]
        if isinstance(c.value, str):
            c.value = re.sub(r"ROUND\((-?ABS\(aditivos!\$E\$\d+\)),2\)", rf"ROUND(\1,{CASAS_QTD})", c.value)
        c = mem[f"AH{r}"]
        if isinstance(c.value, str) and "0.005" in c.value:
            a, b = c.value.split("0.005", 1)
            c.value = a + residuo + b
    for ws, c in _celulas(wb, FORMATOS):
        if not isinstance(c, MergedCell):
            c.number_format = FORMATO_QTD
    mem[CELULA_MARCADOR] = MARCADOR
    mem.column_dimensions["CB"].hidden = True
