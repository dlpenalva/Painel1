"""Saldos: indisponibilidade com motivo, possível inversão, conferência opcional
com outro sistema e proteção das colunas automáticas — Cl8us 12.43 / Coleta 12.24.

Só apresentação e conferência. Nenhuma quantidade informada é alterada, nenhum
saldo externo substitui a posição física e nenhuma trava econômica é criada: a
inconsistência já era detectada por ``CICLO_EM_EXECUCAO`` (coluna K); faltava não
exibir como saldo a estimativa que dependia dela e dizer ao usuário o motivo.
"""
from __future__ import annotations

from datetime import date, datetime
from typing import Any

from _precisao_quantidades import FORMATO_QTD, texto_quantidade

M = "MEMORIA_RESULTADOS!"
C = "CICLO_EM_EXECUCAO!"
SUPERA = "ERRO: REMANESCENTE SUPERA DISPONIVEL"
FORA = "ERRO: DATA FORA DO CICLO"
TITULO_INVERSAO = "POSSÍVEL INVERSÃO DE SALDOS"
SALDO_ATUAL = ("SALDO ATUAL: informe quanto ainda resta de cada item na data desta posição, "
               "após os consumos realizados.")
SALDO_REFERENCIA = ("SALDO DE REFERÊNCIA: informe a quantidade disponível na data de referência "
                    "indicada, antes dos consumos posteriores.")
DATA_POSICAO = ("DATA DA POSIÇÃO: informe a data à qual pertencem as quantidades apresentadas, "
                "independentemente da data de envio da planilha. Não precisa ser fim de mês nem "
                "coincidir com as demais datas. Formato dd/mm/aaaa.")
BASES = ("Original - referência", "Original - posição atual",
         "Atualizado - referência", "Atualizado - posição atual")
COL_INFORMADO, COL_BASE, COL_CALCULADO, COL_DIFERENCA = "BQ", "BR", "BS", "BT"
ROTULO_INFORMADO = "SALDO FINANCEIRO INFORMADO PARA CONFERÊNCIA (OPCIONAL)"
# Valor remanescente (automático) -> quantidade ajustada / VU do mesmo ciclo.
AUTOMATICAS = {"F": ("K", "D", "C1"), "H": ("O", "E", "C2"), "J": ("S", "F", "C3"), "L": ("W", "G", "C4")}
EDITAVEIS = ("A", "B", "C", "E", "G", "I", "K", "BJ", "BM", "BN", "BO", "BP", COL_INFORMADO, COL_BASE)


# ------------------------------------------------------------------ fórmulas

def _t(texto: str) -> str:
    """Literal do Excel, dividido para respeitar o limite de 255 caracteres."""
    partes = [texto[i:i + 240] for i in range(0, len(texto), 240)]
    return "&".join('"' + p.replace('"', '""') + '"' for p in partes)


def _lista(ref: str) -> str:
    """"3, 4, 5" -> "3, 4 e 5"."""
    n = f'((LEN({ref})-LEN(SUBSTITUTE({ref},", ","")))/2)'
    return f'IF({n}=0,{ref},SUBSTITUTE({ref},", "," e ",{n}))'


def _itens(ref: str, um: str, varios: str) -> str:
    return f'IF(ISNUMBER(SEARCH(", ",{ref})),"{varios} ","{um} ")&{_lista(ref)}'


def _acumular(col: str, r: int, cond: str) -> str:
    ant = '""' if r == 2 else f"{col}{r - 1}"
    return f'=IF({cond},{ant}&IF({ant}="","",", ")&{C}$A${r + 11},{ant})'


def _memoria(wb) -> None:
    m = wb["MEMORIA_RESULTADOS"]
    if any(m[f"{c}{r}"].value is not None for c in ("CB", "CC", "CD", "CE") for r in range(2, 201)):
        raise ValueError("Área técnica das orientações de saldo ocupada.")
    for col in ("CB", "CC", "CD", "CE"):
        m.column_dimensions[col].hidden = True
    m["CC1"], m["CD1"], m["CE1"] = "ITENS_INCOMPLETOS", "ITENS_OUTROS_ERROS", "ITENS_POSSIVEL_INVERSAO"
    for r in range(2, 201):
        k = f"{C}$K${r + 11}"
        m[f"CC{r}"] = _acumular("CC", r, f'LEFT({k},11)="INCOMPLETO:"')
        m[f"CD{r}"] = _acumular("CD", r, f'AND(LEFT({k},5)="ERRO:",{k}<>"{SUPERA}",{k}<>"{FORA}")')
        # O disponível (B + I) já inclui os aditivos do período. Só é possível
        # inversão se a quantidade "atual" cabe no total contratado do item até
        # a data; acima dele, o erro é outro (quantidade ou aditivo a conferir).
        contratada = (f'ROUND(N(itens_Remanesc!$B${r})+SUMIFS(aditivos!$N$2:$N$200,aditivos!$A$2:$A$200,'
                      f'itens_Remanesc!$A${r},aditivos!$B$2:$B$200,"<="&{C}$D$5),10)')
        m[f"CE{r}"] = _acumular("CE", r, f'IF({k}="{SUPERA}",{C}$C${r + 11}<={contratada},FALSE)')
    preenchidas = f"COUNT({C}$C$13:$C$211)"
    m["CB2"] = f'=SUMPRODUCT(--({C}$A$13:$A$211<>""))'
    ind = "Saldo indisponível. "
    m["CB3"] = (
        f'=IF($CB$2=0,{_t("Não se aplica: nenhum item cadastrado em itens_Remanesc.")},'
        f'IF(AND({C}$D$5="",{preenchidas}=0),"Posição atual ainda não informada.",'
        f'IF({C}$D$5="",{_t(ind + "Informe a data da posição atual.")},'
        f'IF(COUNTIF({C}$K$13:$K$211,"{FORA}")>0,{_t(ind + "A data da posição está fora do ciclo em execução. Confira a data da posição e a data de corte.")},'
        f'IF($BU$200<>"",{_t(ind + "Existem quantidades remanescentes superiores às disponíveis. Confira as quantidades ")}&{_itens("$BU$200", "do item", "dos itens")}&".",'
        f'IF($CD$200<>"",{_t(ind + "Confira as quantidades e os dados ")}&{_itens("$CD$200", "do item", "dos itens")}&".",'
        f'IF(AND($CC$200<>"",{preenchidas}=0),{_t("Saldo ainda não calculado. Informe a quantidade atual de cada item (zero somente se o saldo acabou).")},'
        f'IF($CC$200<>"",{_t(ind + "Existem itens com preenchimento incompleto. Confira ")}&{_itens("$CC$200", "o item", "os itens")}&".",'
        f'IF(NOT(ISNUMBER({C}$A$9)),{_t(ind + "Confira a data e as quantidades desta aba.")},'
        f'IF({C}$A$9=0,"Saldo zero confirmado pelas quantidades informadas.",""))))))))))')
    det = "RESULTADOS_DETALHE!"
    # CB5: motivo pelo qual o cartão de saldo não pode exibir valor. Posição não
    # informada mantém a estimativa pela abertura; estimativa negativa não é saldo.
    m["CB5"] = (
        f'=IF(AND(OR({C}$D$5<>"",{preenchidas}>0),NOT(ISNUMBER({C}$A$9))),$CB$3,'
        f'IF($T$49=1,"",IF(AND(ISNUMBER({det}$B$36),ISNUMBER({det}$B$37)),IF(ROUND({det}$B$37-{det}$B$36,2)<0,'
        f'{_t(ind + "A execução atualizada supera o saldo da abertura. Confira os pagamentos, as quantidades e as datas de referência.")},""),"")))')
    m["CB6"] = (f'=IF($CB$5="","",IF($BU$200<>"",IF(LEN($BU$200)<=24,"Confira "&{_itens("$BU$200", "o item", "os itens")}&" em CICLO_EM_EXECUCAO.",'
                f'"Confira as quantidades em CICLO_EM_EXECUCAO."),IF(ISNUMBER(SEARCH("supera o saldo",$CB$5)),"Execução supera a abertura: confira.",'
                f'"Veja o motivo em CICLO_EM_EXECUCAO.")))')
    m["CB8"] = '=IFERROR(MATCH(TRUE,INDEX(LEN($CE$2:$CE$200)>0,0),0),0)'
    ix = lambda aba_col: f"INDEX({aba_col},$CB$8)"
    ref = f'ROUND({ix(C + "$B$13:$B$211")}+{ix(C + "$I$13:$I$211")},10)'
    m["CB7"] = (
        f'=IF($CB$8=0,"","{TITULO_INVERSAO}"&CHAR(10)&{_itens("$CE$200", "No item", "Nos itens")}&'
        f'{_t(", o saldo informado como atual supera a quantidade disponível na referência anterior. Exemplo: item ")}'
        f'&{ix(C + "$A$13:$A$211")}&": "&{ref}&" na referência e "&{ix(C + "$C$13:$C$211")}&" na posição atual."&CHAR(10)&'
        f'{_t("Verifique se as quantidades mais recentes foram inseridas em itens_Remanesc e as quantidades anteriores permaneceram em CICLO_EM_EXECUCAO.")}&CHAR(10)&'
        f'{_t("Confira as datas e as quantidades das duas abas. Caso tenha ocorrido alteração contratual, devolução, estorno ou outro movimento que justifique o aumento, confira o respectivo registro.")})')


def _resultados(wb) -> None:
    m, det, res = wb["MEMORIA_RESULTADOS"], wb["RESULTADOS_DETALHE"], wb["RESULTADOS"]
    antes = det["B38"].value
    if not isinstance(antes, str) or not antes.startswith("="):
        raise ValueError("RESULTADOS_DETALHE!B38 fora do formato homologado.")
    det["B38"] = f'=IF({M}$CB$5<>"","",{antes[1:]})'
    det["C38"] = f'=IF({M}$CB$5<>"",{M}$CB$5,{det["C38"].value[1:]})'
    res["F10"] = f'=IF(AND({M}$CB$6<>"",NOT(ISNUMBER(F9))),{M}$CB$6,{res["F10"].value[1:]})'
    # A possível inversão explica o excesso e traz itens e exemplo; sem ela,
    # segue o aviso 12.42 (item, saldo informado e disponível).
    aviso = m["BT8"].value
    if not isinstance(aviso, str) or not aviso.startswith("="):
        raise ValueError("MEMORIA_RESULTADOS!BT8 fora do formato homologado.")
    restricao = _t(" A restrição alcança o saldo e o VTA; o retroativo calculado permanece disponível para conferência.")
    m["BT8"] = (f'=IF(OR($B$4<>"Financeiro",$BT$7=0),"",IF($CB$7<>"","CORREÇÃO NECESSÁRIA — "&$CB$7,'
                f'{aviso[1:]})&{restricao})')
    res["C13"] = f'{res["C13"].value}&IF(AND({M}$B$4<>"Financeiro",{M}$CB$7<>""),CHAR(10)&{M}$CB$7,"")'
    res.row_dimensions[13].height = max(res.row_dimensions[13].height or 0, 145)


def _ciclo(wb) -> None:
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    ws = wb["CICLO_EM_EXECUCAO"]
    ws.unmerge_cells("A9:G10")
    ws.merge_cells("A9:G9")
    ws.merge_cells("A10:G10")
    lado = Side(style="thin", color="FFBFCAD6")
    ws["A10"] = (f'=IF({M}$CB$3<>"",{M}$CB$3,"Saldo na data da posição, após os consumos realizados.")'
                 f'&IF({C}$D$5="",CHAR(10)&{_t(SALDO_ATUAL)},"")&IF({M}$CB$7<>"",CHAR(10)&{M}$CB$7,"")')
    ws["A10"].font = Font(name="Calibri", size=10, bold=True, color="FF44546A")
    ws["A10"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for c in range(1, 8):
        for r in (9, 10):
            ws.cell(r, c).border = Border(left=lado if c == 1 else None, right=lado if c == 7 else None,
                                          top=lado, bottom=lado)
        ws.cell(10, c).fill = PatternFill("solid", fgColor="FFF2F2F2")
    ws.row_dimensions[9].height, ws.row_dimensions[10].height = 34, 88
    for cond, fundo, fonte in (
        (f'LEFT($A$10,18)="Saldo indisponível"', "FFFBE5E8", "FF9B2C3F"),
        (f'OR(LEFT($A$10,13)="Posição atual",LEFT($A$10,11)="Saldo ainda")', "FFFFF2CC", "FF7F6000")):
        ws.conditional_formatting.add("A10:G10", FormulaRule(
            formula=[cond], fill=PatternFill("solid", fgColor=fundo, bgColor=fundo), font=Font(color=fonte)))
    ws["A8"] = ws["A8"].value.replace("Data da posicao fisica", "Data da posição física")
    for dv in ws.data_validations.dataValidation:
        if str(dv.sqref) == "D5":
            dv.prompt = DATA_POSICAO
        elif str(dv.sqref) == "C13:C211":
            dv.prompt = SALDO_ATUAL + " Vazio: ainda não confirmado. Zero: o saldo do item acabou. Use todas as casas decimais da quantidade."


def _dv(ws, faixa: str, titulo: str, texto: str, **regra) -> None:
    from openpyxl.worksheet.datavalidation import DataValidation

    if len(titulo) > 32 or len(texto) > 255:
        raise ValueError(f"Orientação de {ws.title}!{faixa} excede o limite do Excel.")
    dv = DataValidation(allow_blank=True, showInputMessage=True, showErrorMessage=bool(regra), **regra)
    dv.promptTitle, dv.prompt = titulo, texto
    ws.add_data_validation(dv)
    dv.add(faixa)


def _itens_remanesc(wb) -> None:
    from copy import copy
    from openpyxl.styles import Alignment, Font, PatternFill, Protection

    ws = wb["itens_Remanesc"]
    novas = (COL_INFORMADO, COL_BASE, COL_CALCULADO, COL_DIFERENCA)
    if any(ws[f"{c}{r}"].value is not None for c in novas for r in range(1, 202)):
        raise ValueError("Área da conferência de saldo informado ocupada.")
    for col in ("E", "G", "I", "K"):
        ws[f"{col}1"] = ws[f"{col}1"].value[:-1] + '&CHAR(10)&"(antes dos consumos posteriores)")'
        _dv(ws, f"{col}2:{col}200", "SALDO DE REFERÊNCIA", SALDO_REFERENCIA
            + " A data está no título da coluna. Não use aqui o saldo atual: ele vai em CICLO_EM_EXECUCAO.")
    for col, (_q, _v, ciclo) in AUTOMATICAS.items():
        ws[f"{col}1"] = (f'="VALOR REMANESCENTE - {ciclo}"&CHAR(10)&"Calculado automaticamente"'
                         f'&CHAR(10)&"(não digite)"' + ('&CHAR(10)&"► CLIQUE: conferir com o SAP (opcional, coluna BQ)"' if col == "F" else ""))
        _dv(ws, f"{col}2:{col}200", "Cálculo automático",
            "Quantidade de referência x valor unitário atualizado do ciclo. Não digite aqui. Para comparar com o "
            f"saldo do SAP ou de outro sistema, use a coluna {COL_INFORMADO} e indique a base de preço.")
        for r in range(2, 201):
            f = copy(ws[f"{col}{r}"].font)
            ws[f"{col}{r}"].font = Font(name=f.name, size=f.sz, bold=f.b, italic=True, color="FF5F6B76")
    ws.row_dimensions[1].height = max(ws.row_dimensions[1].height or 0, 118)

    def soma(col):
        return f'IF(COUNT(${col}$2:${col}$200)=0,"",CHAR(10)&"Total: R$ "&TEXT(SUM(${col}$2:${col}$200),"#.##0,00"))'
    ws[f"{COL_INFORMADO}1"] = f'="{ROTULO_INFORMADO}"&{soma(COL_INFORMADO)}'
    ws[f"{COL_BASE}1"] = "BASE DE PREÇO E DATA DO SALDO INFORMADO"
    ws[f"{COL_CALCULADO}1"] = f'="SALDO CALCULADO NA MESMA BASE (AUTOMÁTICO)"&{soma(COL_CALCULADO)}'
    ws[f"{COL_DIFERENCA}1"] = f'="DIFERENÇA: INFORMADO MENOS CALCULADO (AUTOMÁTICO)"&{soma(COL_DIFERENCA)}'
    for col in novas:
        auto = col in (COL_CALCULADO, COL_DIFERENCA)
        c = ws[f"{col}1"]
        c.font = Font(name="Calibri", bold=True, color="FFFFFFFF")
        c.fill = PatternFill("solid", fgColor="FF5F7F7D" if auto else "FF1F6F6B")
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[col].width = 28
        for r in range(2, 201):
            c = ws[f"{col}{r}"]
            c._style = copy(ws[f"{'F' if auto else 'C'}{r}"]._style)
            if col == COL_BASE:
                c.number_format = "General"
    n = f"{M}$T$20"
    for r in range(2, 201):
        b, a = f"${COL_BASE}{r}", f"$A{r}"
        atual = (f'IF(ISNUMBER({C}$A$9),INDEX({C}$C$13:$C$211,MATCH({a},{C}$A$13:$A$211,0)),"")')
        qtd = f'IF(RIGHT({b},5)="atual",{atual},INDEX(posicao_contratual!$G{r}:$W{r},4*{n}+1))'
        preco = f'IF(LEFT({b},8)="Original",$C{r},INDEX(historico_VU!$C{r}:$G{r},{n}+1))'
        ws[f"{COL_CALCULADO}{r}"] = (
            f'=IF(OR({a}="",${COL_INFORMADO}{r}=""),"",IF({b}="","INFORME A BASE",'
            f'IFERROR(IF(OR({qtd}="",{preco}=""),"INDISPONÍVEL",ROUND({qtd}*{preco},2)),"INDISPONÍVEL")))')
        ws[f"{COL_DIFERENCA}{r}"] = (f'=IF(ISNUMBER(${COL_CALCULADO}{r}),'
                                     f'ROUND(${COL_INFORMADO}{r}-${COL_CALCULADO}{r},2),"")')
    _dv(ws, f"{COL_INFORMADO}2:{COL_INFORMADO}200", "Conferência opcional",
        "Saldo em R$ do SAP ou de outro sistema, por item. Serve só para comparar: não substitui a quantidade "
        "física nem altera o VTA. Informe ao lado a base de preço e a data do saldo.",
        type="decimal", operator="greaterThanOrEqual", formula1="0")
    _dv(ws, f"{COL_BASE}2:{COL_BASE}200", "Base do saldo informado",
        "Original: sem os reajustes. Atualizado: com o reajuste do ciclo vigente. Referência: data do título da "
        "coluna de quantidade do ciclo vigente. Posição atual: data informada em CICLO_EM_EXECUCAO.",
        type="list", formula1='"' + ",".join(BASES) + '"')

    # Mesmo padrão de itens_PC: proteção sem senha, entradas liberadas.
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for c in row:
            c.protection = Protection(locked=True, hidden=c.protection.hidden)
    for col in EDITAVEIS:
        for r in range(2, 201):
            ws[f"{col}{r}"].protection = Protection(locked=False)
    p = ws.protection
    p.sheet = True
    p.selectLockedCells = p.selectUnlockedCells = False
    p.formatColumns = p.formatRows = False


def _navegacao(wb) -> None:
    """Atalhos internos (sem macro): F1 -> BQ1 e BU1 -> F1. Não move colunas."""
    from copy import copy
    from openpyxl.worksheet.hyperlink import Hyperlink

    ws = wb["itens_Remanesc"]
    if ws["BU1"].value is not None:
        raise ValueError("itens_Remanesc!BU1 ocupada; atalho de retorno não aplicado.")
    ws["BU1"] = "◄ CLIQUE: voltar às quantidades (coluna F)"
    ws["BU1"]._style = copy(ws["BT1"]._style)
    ws.column_dimensions["BU"].width = 24
    for origem, destino, dica in (("F1", "BQ1", "Ir para a conferência opcional do saldo do SAP"),
                                  ("BU1", "F1", "Voltar às quantidades do ciclo")):
        estilo = copy(ws[origem]._style)
        ws[origem].hyperlink = Hyperlink(ref=origem, location=f"itens_Remanesc!{destino}", tooltip=dica)
        ws[origem]._style = estilo


def _parametros(wb) -> None:
    ws = wb["parametros"]
    _dv(ws, "I2:I6", "Abertura física do ciclo",
        "Data em que foi levantado o saldo de referência do ciclo (quantidades de itens_Remanesc), antes dos "
        "consumos posteriores. Pode ser diferente do início do ciclo e do início dos efeitos. dd/mm/aaaa.")
    _dv(ws, "H3:H6", "Início dos efeitos financeiros",
        "Data a partir da qual o reajuste do ciclo passa a valer nos pagamentos. Não é a data do levantamento "
        "do saldo nem a data de corte. dd/mm/aaaa.")


def instalar_orientacao_saldos(wb) -> None:
    if wb["MEMORIA_RESULTADOS"]["CC1"].value == "ITENS_INCOMPLETOS":
        return
    _memoria(wb)
    _resultados(wb)
    _ciclo(wb)
    _itens_remanesc(wb)
    _navegacao(wb)
    _parametros(wb)


# -------------------------------------------------------------------- Python

def _data(v: Any) -> date | None:
    return v.date() if isinstance(v, datetime) else v if isinstance(v, date) else None


def _num(v: Any) -> float | None:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _enumerar(itens: list[str], um: str, varios: str) -> str:
    if len(itens) == 1:
        return f"{um} {itens[0]}"
    return f"{varios} {', '.join(itens[:-1])} e {itens[-1]}"


def _unicos(valores) -> list[str]:
    return list(dict.fromkeys(str(v) for v in valores))


def diagnosticar_saldo(wb, ciclo: dict[str, Any]) -> dict[str, Any]:
    """Motivo do saldo indisponível e possível inversão, a partir das entradas.

    Vale para qualquer versão da Coleta. Não altera quantidade nem validação."""
    saida: dict[str, Any] = {"disponivel": True, "motivo": "", "inversao": None}
    if not ciclo.get("utilizado"):
        return saida
    itens = ciclo.get("itens") or []
    posicao = _data(ciclo.get("data_posicao"))
    excesso, incompletos, outros = [], [], []
    for x in itens:
        nome = str(x["item"])
        erros = [e.split(":", 1)[1] for e in ciclo.get("erros") or [] if e.startswith(nome + ":")]
        if any("SUPERA_DISPONIVEL" in e or SUPERA in e for e in erros):
            excesso.append(x)
        elif any("NAO_INFORMADO" in e or "INCOMPLETO" in e for e in erros):
            incompletos.append(nome)
        elif erros and not all(FORA in e for e in erros):
            outros.append(nome)
    ind = "Saldo indisponível. "
    if posicao is None:
        motivo = ind + "Informe a data da posição atual."
    elif "DATA_DA_POSICAO_FORA_DO_CICLO" in (ciclo.get("erros") or []):
        motivo = ind + "A data da posição está fora do ciclo em execução. Confira a data da posição e a data de corte."
    elif excesso:
        motivo = (ind + "Existem quantidades remanescentes superiores às disponíveis. Confira as quantidades "
                  + _enumerar(_unicos(x["item"] for x in excesso), "do item", "dos itens") + ".")
    elif outros:
        motivo = ind + "Confira as quantidades e os dados " + _enumerar(_unicos(outros), "do item", "dos itens") + "."
    elif incompletos:
        motivo = (ind + "Existem itens com preenchimento incompleto. Confira "
                  + _enumerar(_unicos(incompletos), "o item", "os itens") + ".")
    else:
        motivo = ""
    saida.update(disponivel=not motivo, motivo=motivo)

    contratada: dict[str, float] = {}
    if "itens_Remanesc" in wb.sheetnames:
        for a, b in wb["itens_Remanesc"].iter_rows(min_row=2, max_row=200, max_col=2, values_only=True):
            if a not in (None, ""):
                contratada[str(a).strip()] = _num(b) or 0.0
    if "aditivos" in wb.sheetnames and posicao:
        for linha in wb["aditivos"].iter_rows(min_row=2, max_row=200, max_col=14, values_only=True):
            nome, efeito = str(linha[0] or "").strip(), _data(linha[1])
            if nome in contratada and efeito and efeito <= posicao:
                contratada[nome] += _num(linha[13]) or 0.0
    inv = []
    for x in excesso:
        atual, antes = _num(x.get("remanescente_atual")), _num(x.get("remanescente_inicio"))
        if atual is None or antes is None:
            continue
        referencia = antes + (_num(x.get("alteracoes_liquidas_periodo")) or 0.0)
        if atual <= round(contratada.get(str(x["item"]), 0.0), 10):
            inv.append({"item": str(x["item"]), "referencia": referencia, "atual": atual})
    if inv:
        ex = inv[0]
        saida["inversao"] = {"itens": inv, "mensagem": (
            f"{TITULO_INVERSAO} — {_enumerar([i['item'] for i in inv], 'No item', 'Nos itens')}, o saldo informado como "
            "atual supera a quantidade disponível na referência anterior. Exemplo: item "
            f"{ex['item']}: {texto_quantidade(ex['referencia'])} na referência e {texto_quantidade(ex['atual'])} na posição atual. "
            "Verifique se as quantidades mais recentes foram inseridas em itens_Remanesc e as quantidades anteriores "
            "permaneceram em CICLO_EM_EXECUCAO. Confira as datas e as quantidades das duas abas. Caso tenha ocorrido "
            "alteração contratual, devolução, estorno ou outro movimento que justifique o aumento, confira o respectivo registro.")}
    return saida


def _reais(v: float) -> str:
    return ("-" if v < 0 else "") + "R$ " + f"{abs(v):,.2f}".translate(str.maketrans(",.", ".,"))


def valores_digitados(wb) -> list[dict[str, Any]]:
    """Valores remanescentes que não correspondem à fórmula (Coletas sem proteção).

    O dado original é preservado e listado; o cálculo oficial usa quantidade x VU."""
    if not all(a in wb.sheetnames for a in ("itens_Remanesc", "posicao_contratual", "historico_VU")):
        return []
    ir, pos, vu = wb["itens_Remanesc"], wb["posicao_contratual"], wb["historico_VU"]
    saida = []
    for col, (cq, cv, ciclo) in AUTOMATICAS.items():
        for r in range(2, 201):
            item = ir[f"A{r}"].value
            valor, q, p = _num(ir[f"{col}{r}"].value), _num(pos[f"{cq}{r}"].value), _num(vu[f"{cv}{r}"].value)
            if item in (None, "", "TOTAL") or valor is None or q is None or p is None:
                continue
            esperado = round(q * p, 2)
            if abs(valor - esperado) > 0.0100001:
                saida.append({"celula": f"{col}{r}", "item": str(item), "ciclo": ciclo,
                              "informado": valor, "calculado": esperado})
    return saida


def conferir_saldo_informado(wb) -> dict[str, Any]:
    ws = wb["itens_Remanesc"] if "itens_Remanesc" in wb.sheetnames else None
    if ws is None or not str(ws[f"{COL_INFORMADO}1"].value or "").startswith(ROTULO_INFORMADO):
        return {}
    linhas = []
    for r in range(2, 201):
        informado = _num(ws[f"{COL_INFORMADO}{r}"].value)
        if informado is None or ws[f"A{r}"].value in (None, ""):
            continue
        linhas.append({"item": str(ws[f"A{r}"].value), "informado": informado, "base": ws[f"{COL_BASE}{r}"].value,
                       "calculado": _num(ws[f"{COL_CALCULADO}{r}"].value),
                       "diferenca": _num(ws[f"{COL_DIFERENCA}{r}"].value)})
    return {"linhas": linhas} if linhas else {}


def avisos_saldos(wb, ciclo: dict[str, Any]) -> tuple[dict[str, Any], list[str]]:
    """Diagnóstico para a Web: (dados, avisos). Informativo, sem bloqueio próprio."""
    diag = diagnosticar_saldo(wb, ciclo)
    avisos = []
    if diag["motivo"]:
        avisos.append("CICLO_EM_EXECUCAO: " + diag["motivo"] + " A restrição alcança o saldo e o que depende dele; "
                      "o retroativo calculado permanece disponível para conferência.")
    # Na Coleta 12.24 (método Financeiro) a composição do VTA já traz este alerta.
    m = wb["MEMORIA_RESULTADOS"] if "MEMORIA_RESULTADOS" in wb.sheetnames else None
    if diag["inversao"] and not (m and TITULO_INVERSAO in str(m["BT8"].value or "")):
        avisos.append(diag["inversao"]["mensagem"])
    digitados = valores_digitados(wb)
    if digitados:
        ex = digitados[0]
        avisos.append(
            "itens_Remanesc: há valores digitados em colunas calculadas automaticamente ("
            + ", ".join(d["celula"] for d in digitados[:12]) + (", ..." if len(digitados) > 12 else "")
            + f"). Exemplo: {ex['celula']} contém {_reais(ex['informado'])}; quantidade x valor unitário atualizado resulta em "
            f"{_reais(ex['calculado'])}. Os valores digitados foram preservados no arquivo e não substituem o cálculo. "
            f"Para comparar com outro sistema, gere nova Coleta e use a coluna {COL_INFORMADO}.")
    conf = conferir_saldo_informado(wb)
    if conf:
        comparaveis = [x for x in conf["linhas"] if x["diferenca"] is not None]
        dif = round(sum(x["diferenca"] for x in comparaveis), 2)
        avisos.append(
            f"Saldo de outro sistema (conferência opcional): {len(comparaveis)} de {len(conf['linhas'])} itens comparados na "
            f"mesma base; diferença total {_reais(dif)}. Não altera a posição física nem o VTA.")
    return {**diag, "valores_digitados": digitados, "saldo_informado": conf}, avisos
