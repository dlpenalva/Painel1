"""Deduções definitivas (financeiro!O): confirmação condicional — 12.43 / 12.24.

A coluna O não entra no VTA. Ela só explica, na conferência M:R, por que a execução
paga é menor que o consumo físico. Isso vale apenas para dedução sobre serviço
EXECUTADO, cuja quantidade já saiu do saldo. Dedução de serviço não executado não
pertence à coluna: a quantidade continua no saldo e já está contada nele.

Nenhum tratamento é presumido: havendo valor em O, o fiscal confirma em ``K11``.
Sem dedução, nada é pedido. Coletas anteriores não têm o campo e são lidas como
foram emitidas; a premissa não confirmada vira aviso.
"""
from __future__ import annotations

CELULA = "K11"
TITULO = "DEDUÇÕES DEFINITIVAS (coluna O) — responda somente se houver valor na coluna O"
DECLARACAO = ("Confirmo que os valores da coluna O são deduções definitivas de serviços já executados, cuja quantidade "
              "já saiu do saldo físico. (Sim/Nao)")


def instalar_confirmacao_deducao(wb) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
    from openpyxl.worksheet.datavalidation import DataValidation

    f = wb["financeiro"]
    if f["H10"].value == TITULO:
        return
    if any(f.cell(r, c).value is not None for r in range(10, 17) for c in range(8, 12)):
        raise ValueError("Área da confirmação de deduções ocupada.")
    f["H10"], f["H11"] = TITULO, DECLARACAO
    f["H14"] = (
        f'=IF(SUM($O$2:$O$73)=0,"NÃO SE APLICA: nenhuma dedução informada.",IF(${CELULA[0]}${CELULA[1:]}="Sim","CONFIRMADO.",'
        f'IF(OR(${CELULA[0]}${CELULA[1:]}="Nao",${CELULA[0]}${CELULA[1:]}="Não"),"RETIRE DA COLUNA O o valor de serviço não executado: a quantidade continua no saldo e não deve ser contada de novo.",'
        '"PENDENTE: há dedução informada. Responda ao lado para que ela seja considerada na conferência.")))')
    for faixa in ("H10:K10", "H11:J13", "K11:K13", "H14:K16"):
        f.merge_cells(faixa)
    lado = Side(style="thin", color="FF1F6F6B")
    for r in range(10, 17):
        for c in range(8, 12):
            cel = f.cell(r, c)
            cel.fill = PatternFill("solid", fgColor="FFD9ECEA")
            cel.border = Border(left=lado if c == 8 else None, right=lado if c == 11 else None,
                                top=lado if r == 10 else None, bottom=lado if r == 16 else None)
            cel.font = Font(name="Calibri", size=10, bold=r != 11, color="FF174F4C")
            cel.alignment = Alignment(wrap_text=True, vertical="center")
    k = f[CELULA]
    k.fill = PatternFill("solid", fgColor="FFFFF2CC")
    k.alignment = Alignment(horizontal="center", vertical="center")
    for r in (11, 12, 13):
        f.cell(r, 11).protection = Protection(locked=False)
        f.cell(r, 11).border = Border(left=lado, right=lado, top=lado if r == 11 else None, bottom=lado if r == 13 else None)
    dv = DataValidation(type="list", formula1='"Sim,Nao"', allow_blank=True, showErrorMessage=True,
                        showInputMessage=True, errorStyle="stop")
    dv.promptTitle = "Só se houver dedução"
    dv.prompt = ("Sim: o serviço foi executado e a quantidade já saiu do saldo. Nao: a quantidade continua no saldo; "
                 "nesse caso, retire o valor da coluna O.")
    f.add_data_validation(dv)
    dv.add(CELULA)


def confirmacao(wb) -> str | None:
    """"Sim", "Nao", "" (pendente) ou None (Coleta anterior, sem o campo)."""
    f = wb["financeiro"]
    if f["H10"].value != TITULO:
        return None
    v = str(f[CELULA].value or "").strip().casefold()
    return "Sim" if v == "sim" else "Nao" if v in ("nao", "não") else ""


def aviso_coleta_anterior(wb) -> str:
    """Coleta sem o campo: a premissa sobre a coluna O não foi confirmada."""
    f = wb["financeiro"]
    if confirmacao(wb) is not None or f["O1"].value in (None, ""):
        return ""
    if not str(f["O1"].value).strip().endswith("DEDUCAO_DEFINITIVA"):
        return ""
    if not any(isinstance(f[f"O{r}"].value, (int, float)) and f[f"O{r}"].value for r in range(2, 74)):
        return ""
    return ("Deduções definitivas (financeiro, coluna O): esta Coleta não tem o campo de confirmação. Confira se são de "
            "serviço já executado, cuja quantidade saiu do saldo físico. O valor não integra o VTA.")
