"""Confirmação do histórico financeiro na própria aba financeiro — 12.43 / 12.24.

``financeiro!J3`` recebe a DATA até a qual o fiscal declara ter conferido todo o
histórico. ``cobertura_temporal!B13`` passa a ser o reflexo dessa data: fonte
única, mesmos consumidores e mesmas regras. É data, e não Sim/Não: se a data de
corte mudar, a declaração permanece como foi feita e deixa de alcançar o corte.
Nada é preenchido automaticamente e nenhum mês vazio vira zero.

Coletas anteriores (B13 digitada) continuam lidas em B13.
"""
from __future__ import annotations

from datetime import date, datetime
from typing import Any

CELULA = "J3"
ROTULO = "HISTÓRICO FINANCEIRO INTEGRALMENTE CONFERIDO ATÉ (dd/mm/aaaa):"
DECLARACAO = ("Ao confirmar, você declara que todos os pagamentos realizados até a data indicada foram informados "
              "e que as competências deixadas em branco não possuem pagamentos.")
ALTERNATIVAS = "R$ 0,00 em cada competência sem pagamento ou, após conferir todo o histórico, a data em financeiro!J3"
COBERTURA = "Automático: data informada em financeiro!J3. Para alterar, use essa célula."


def _fmt(ref: str) -> str:
    return f'RIGHT("0"&DAY({ref}),2)&"/"&RIGHT("0"&MONTH({ref}),2)&"/"&YEAR({ref})'


def instalar_confirmacao_cobertura(wb) -> None:
    from copy import copy
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
    from openpyxl.worksheet.datavalidation import DataValidation

    f, cob = wb["financeiro"], wb["cobertura_temporal"]
    if f["H3"].value == ROTULO:
        return
    if any(f.cell(r, c).value is not None for r in range(3, 9) for c in range(8, 12)):
        raise ValueError("Área da confirmação do histórico financeiro ocupada.")
    if cob["B13"].value is not None or cob["C13"].value is not None:
        raise ValueError("cobertura_temporal!B13 fora do formato homologado.")
    dvs = cob.data_validations.dataValidation
    antiga = [d for d in dvs if str(d.sqref) == "B13"]
    if len(antiga) != 1 or antiga[0].type != "date":
        raise ValueError("Validação de cobertura_temporal!B13 fora do formato homologado.")

    corte = "CONTROLE!$B$3"
    f["H3"] = ROTULO
    f["K3"] = f'=IF(ISNUMBER({corte}),"Data de corte: "&{_fmt(corte)},"Data de corte não informada (CONTROLE!B3)")'
    f["H4"] = DECLARACAO
    f["H7"] = (
        f'=IF($J$3="","NÃO CONFIRMADO. Dispensável quando todas as competências até o corte têm valor (inclusive R$ 0,00); "&'
        '"exigido se houver competência em branco ou se o bloco complementar (M a R) for usado.",'
        f'IF(NOT(ISNUMBER($J$3)),"DATA INVÁLIDA: use dd/mm/aaaa.",IF(NOT(ISNUMBER({corte})),"Confirmado até "&{_fmt("$J$3")}&". Informe a data de corte em CONTROLE.",'
        f'IF($J$3<{corte},"ATENÇÃO: confirmado até "&{_fmt("$J$3")}&", antes da data de corte. O período seguinte não está confirmado: confira os pagamentos e atualize a data.",'
        f'IF($J$3>{corte},"Confirmado até "&{_fmt("$J$3")}&", depois da data de corte. O bloco complementar (M a R), se usado, exige a mesma data do corte.",'
        '"CONFIRMADO até a data de corte.")))))')
    f.merge_cells("H3:I3")
    f.merge_cells("H4:K6")
    f.merge_cells("H7:K8")
    lado = Side(style="thin", color="FF1F6F6B")
    for r in range(3, 9):
        for c in range(8, 12):
            cel = f.cell(r, c)
            cel.fill = PatternFill("solid", fgColor="FFD9ECEA")
            cel.border = Border(left=lado if c == 8 else None, right=lado if c == 11 else None,
                                top=lado if r == 3 else None, bottom=lado if r == 8 else None)
            cel.font = Font(name="Calibri", size=10, bold=r != 4, color="FF174F4C")
            cel.alignment = Alignment(wrap_text=True, vertical="center")
    f.row_dimensions[3].height = max(f.row_dimensions[3].height or 0, 30)
    j = f[CELULA]
    j.fill = PatternFill("solid", fgColor="FFFFF2CC")
    j.border = Border(left=lado, right=lado, top=lado, bottom=lado)
    j.number_format = "dd/mm/yyyy"
    j.alignment = Alignment(horizontal="center", vertical="center")
    j.protection = Protection(locked=False)
    dv = copy(antiga[0])
    dv.sqref = type(antiga[0].sqref)(CELULA)
    dv.allow_blank = dv.showInputMessage = dv.showErrorMessage = True
    dv.promptTitle = "Histórico conferido até"
    dv.prompt = ("Opcional. Data até a qual todos os pagamentos foram informados; competências em branco até ela não têm "
                 "pagamento. Normalmente, a data de corte. Se o corte mudar, confira de novo e atualize.")
    f.add_data_validation(dv)

    cob["B13"] = f'=IF(ISNUMBER(financeiro!${CELULA[0]}${CELULA[1:]}),financeiro!${CELULA[0]}${CELULA[1:]},"")'
    cob["B13"].number_format = "dd/mm/yyyy"
    cob["B13"].protection = Protection(locked=True)
    cob["C13"] = COBERTURA
    cob["C13"]._style = copy(cob["C14"]._style)
    dvs.remove(antiga[0])
    trava = DataValidation(type="custom", formula1="FALSE", allow_blank=False, showErrorMessage=True,
                           showInputMessage=True, errorStyle="stop")
    trava.errorTitle, trava.error = "Campo automático", COBERTURA
    trava.promptTitle, trava.prompt = "Campo automático", COBERTURA
    cob.add_data_validation(trava)
    trava.add("B13")


def _data(v: Any) -> date | None:
    return v.date() if isinstance(v, datetime) else v if isinstance(v, date) else None


def data_confirmada(wb) -> date | None:
    """Data da declaração. Duas fontes divergentes não confirmam nada."""
    b13 = _data(wb["cobertura_temporal"]["B13"].value) if "cobertura_temporal" in wb.sheetnames else None
    f = wb["financeiro"] if "financeiro" in wb.sheetnames else None
    if f is None or f["H3"].value != ROTULO:
        return b13  # Coleta anterior: B13 digitada
    declarada = _data(f[CELULA].value)
    return declarada if declarada == b13 else None


def conflito_confirmacao(wb) -> str:
    f = wb["financeiro"] if "financeiro" in wb.sheetnames else None
    if f is None or f["H3"].value != ROTULO or "cobertura_temporal" not in wb.sheetnames:
        return ""
    if _data(f[CELULA].value) == _data(wb["cobertura_temporal"]["B13"].value):
        return ""
    return ("financeiro!J3 e cobertura_temporal!B13 trazem confirmações diferentes do histórico financeiro; nenhuma foi "
            "considerada. Informe a data somente em financeiro!J3 e recalcule a Coleta.")
