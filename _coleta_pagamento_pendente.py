"""Extensão experimental do bloco de consumo. Não altera o template binário."""
from copy import copy

from openpyxl.styles import PatternFill, Font, Protection

# Valores positivos de dedução são magnitudes no motor; o sinal é visual.
FMT_DEDUCAO = '[Red]"-"#,##0.00;[Red]-#,##0.00;0.00'
FMT_MOEDA = '#,##0.00;[Red]-#,##0.00;0.00'


def _criterio_item(celula):
    # Critério literal (inclusive identificadores contendo curingas).
    return f'"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({celula},"~","~~"),"*","~*"),"?","~?")'


def _formulas_conferencia_item(r):
    """Duas verificações escalares, por linha, sem coerção matricial do Excel."""
    l = r + 11
    ic = lambda col: f"itens_Consumidos!${col}$2:${col}$200"
    ce = lambda col: f"'CICLO_EM_EXECUCAO'!${col}$13:${col}$211"
    re = lambda col: f"itens_Remanesc!${col}$2:${col}$200"
    # A expressão é composta em Python, não em Excel matricial.
    item = f"itens_Consumidos!A{r}"
    fisico = f"'CICLO_EM_EXECUCAO'!A{l}"
    k, kf = _criterio_item(item), _criterio_item(fisico)
    b, o, vu = (f"itens_Consumidos!{col}{r}" for col in ("B", "O", "C"))
    q = lambda col: f"'CICLO_EM_EXECUCAO'!{col}{l}"
    consumo = [
        f'COUNTIF({ic("A")},{k})=1',
        f'COUNTIF({ce("A")},{k})=1',
        f'COUNTIF({re("A")},{k})=1',
        f'ISNUMBER({b})', f'ISNUMBER({o})', f'ISNUMBER({vu})',
        f'ABS({b}-{o}-SUMIF({ce("A")},{k},{ce("C")}))<=0.005',
        f'ABS({vu}-SUMIF({re("A")},{k},{re("C")}))<=0.005',
    ]
    posicao = [
        f'COUNTIF({ic("A")},{kf})=1',
        f'COUNTIF({ce("A")},{kf})=1',
        f'{q("K")}="OK"', f'{q("R")}=TRUE', f'{q("N")}=1',
        f'ISNUMBER({q("C")})', f'ISNUMBER({q("G")})',
        f'ISNUMBER({q("M")})', f'ABS({q("M")})<=0.005',
    ]
    def fechar(ident, condicoes):
        return f'=IF({ident}="","",IF(IFERROR(AND({",".join(condicoes)}),FALSE),"OK","REVISE"))'
    return fechar(item, consumo), fechar(fisico, posicao)


def _instalar_conferencia_item(mem):
    """Área técnica nova da aba oculta; não altera as abas visíveis."""
    for row in mem.iter_rows(min_row=1, max_row=200, min_col=34, max_col=35):
        if any(c.value is not None for c in row):
            raise ValueError("Área técnica AH:AI indisponível para conferência física.")
    mem["AH1"] = "CONFERENCIA_PENDENTE_CONSUMO"
    mem["AI1"] = "CONFERENCIA_PENDENTE_POSICAO"
    for r in range(2, 201):
        mem[f"AH{r}"], mem[f"AI{r}"] = _formulas_conferencia_item(r)
    mem.column_dimensions["AH"].hidden = True
    mem.column_dimensions["AI"].hidden = True


def _formula_conferencia_remanescente_pendente(original, gatilho):
    """Compara posição declarada e saldo na data de corte, preservando F36."""
    if not isinstance(original, str) or not original.startswith("=") or "DIVERGENTE" not in original:
        raise ValueError("F36 não contém a regra histórica de conferência.")
    condicoes = [
        gatilho, '$B$4="Itens"', '$F$44=0', '$H$44=0',
        'ISNUMBER($B$32)', 'ISNUMBER($C$32)', 'ISNUMBER($D$32)',
        'ISNUMBER($B$33)', 'ISNUMBER($C$33)', 'ISNUMBER($D$33)',
        'posicao_referencia!$I$10="VALIDADO"',
        "ISNUMBER('CICLO_EM_EXECUCAO'!$D$5)",
        "'CICLO_EM_EXECUCAO'!$D$5=CONTROLE!$B$3",
        "'CICLO_EM_EXECUCAO'!$C$3=$F$4",
        'COUNTIF($AH$2:$AH$200,"OK")>0',
        'COUNTIF($AH$2:$AH$200,"REVISE")=0',
        'COUNTIF($AI$2:$AI$200,"REVISE")=0',
        'COUNTIF($AH$2:$AH$200,"OK")=COUNTIF($AI$2:$AI$200,"OK")',
        'COUNTIF($AH$2:$AH$200,"OK")=COUNTIF(itens_Consumidos!$A$2:$A$200,"<>")',
        'ABS($B$33-SUM(\'CICLO_EM_EXECUCAO\'!$C$13:$C$211))<=0.005',
        'ABS($D$33-SUM(\'CICLO_EM_EXECUCAO\'!$G$13:$G$211))/MAX(ABS($D$33),1)<=$D$4',
    ]
    anterior = original[1:]
    prova = "AND(" + ",".join(condicoes) + ")"
    return (f'=IF(IFERROR(AND(ISNUMBER(SEARCH("DIVERGENTE",{anterior})),'
            f'{prova}),FALSE),"CALCULADO - CONFERIR",{anterior})')


def aplicar_pagamento_pendente(wb):
    ws = wb["itens_Consumidos"]
    mem = wb["MEMORIA_RESULTADOS"]
    from _resultados_abas import aba_resultados_tecnica
    res = wb[aba_resultados_tecnica(wb)]
    # AM:AP fica depois da área existente A:AL. Falhar se houver colisão.
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=39, max_col=42):
        if any(c.value is not None for c in row):
            raise ValueError("Área AM:AP indisponível para pagamento pendente.")
    for merged in ws.merged_cells.ranges:
        if merged.min_col <= 42 and merged.max_col >= 39:
            raise ValueError("Área AM:AP contém mesclagem preexistente.")
    for col, header in (
        ("AM", "AJUSTE_OUTROS_INFORMADOS"), ("AN", "PRINCIPAL_PENDENTE"),
        ("AO", "RETROATIVO_POTENCIAL"), ("AP", "PENDENTE_ATUALIZADO"),
    ):
        ws[f"{col}1"]._style = copy(ws["AA1"]._style if col == "AM" else ws["AE1"]._style)
        ws[f"{col}1"] = header
        ws.column_dimensions[col].width = 24
    ws["AC1"] = "AJUSTE_OUTROS"
    for r in range(2, 7):
        z, aa, am, y, ad, ag, ab, ac, an, ao, ap = (f"${col}{r}" for col in ("Z","AA","AM","Y","AD","AG","AB","AC","AN","AO","AP"))
        misto = f'OR({z}="Pago + outros + pendência",{z}="Pago + glosa + pendência")'
        novo = f'OR({z}="Pago + pendência",{misto})'
        antigo = ws[f"AG{r}"].value
        if not isinstance(antigo, str) or not antigo.startswith("=") or f'{z}<>"Glosa"' not in antigo:
            raise ValueError(f"Fórmula-base AG{r} inesperada.")
        antigo = antigo[1:].replace(f'{z}<>"Glosa"', f'AND({z}<>"Glosa",{z}<>"Outros")')
        antigo = antigo.replace(f'{z}="Glosa"', f'OR({z}="Glosa",{z}="Outros")')
        antigo = antigo.replace("GLOSA NEGATIVA", "OUTROS NEGATIVOS").replace("GLOSA MAIOR", "OUTROS MAIORES")
        def cond(teste, msg, resto):
            return f'IF({teste},"REVISAR: {msg}",{resto})'
        validacao = cond(
            f'ROUND({aa},2)+IF({misto},ROUND({am},2),0)>ROUND({y},2)',
            "PAGO MAIS OUTROS SUPERA A BASE", '"AJUSTE APLICADO"')
        for teste, msg in reversed([
            ('MEMORIA_RESULTADOS!$B$4<>"Itens"', "METODO ITENS CONSUMIDOS EXIGIDO"),
            (f'{aa}=""', "VALOR PAGO AUSENTE"),
            (f'NOT(ISNUMBER({aa}))', "VALOR PAGO NAO NUMERICO"),
            (f'{aa}<0', "VALOR PAGO NEGATIVO"),
            (f'NOT(ISNUMBER({ad}))', "SEM FATOR NOVO"),
            (f'{ad}<=0', "FATOR NOVO INVALIDO"),
            (f'NOT(ISNUMBER({y}))', "SEM BASE DE CONSUMO"),
            (f'{y}<0', "BASE DE CONSUMO NEGATIVA"),
            (f'AND({misto},{am}="")', "OUTROS AUSENTES NO TIPO MISTO"),
            (f'AND({misto},NOT(ISNUMBER({am})))', "OUTROS NAO NUMERICOS"),
            (f'AND({misto},ISNUMBER({am}),{am}<0)', "OUTROS NEGATIVOS"),
            (f'AND(NOT({misto}),{am}<>"")', "OUTROS FORA DO TIPO MISTO"),
        ]):
            validacao = cond(teste, msg, validacao)
        ws[f"AG{r}"] = f'=IF({novo},{validacao},IF({am}<>"","REVISAR: OUTROS INFORMADOS FORA DO TIPO MISTO",{antigo}))'
        # O ramo histórico mantém a expressão original e a mesma magnitude.
        antigo_ab = ws[f"AB{r}"].value
        antigo_ac = ws[f"AC{r}"].value
        if not all(isinstance(v, str) and v.startswith("=") for v in (antigo_ab, antigo_ac)):
            raise ValueError(f"Fórmula-base AB/AC{r} inesperada.")
        ws[f"AB{r}"] = f'=IF({novo},IF({ag}="AJUSTE APLICADO",ROUND({aa},2),""),{antigo_ab[1:]})'
        ws[f"AC{r}"] = f'=IF({novo},IF({ag}="AJUSTE APLICADO",IF({misto},ROUND({am},2),0),""),{antigo_ac[1:]})'
        ws[f"AC{r}"].number_format = FMT_DEDUCAO
        for col, src in (("AM", "AA"), ("AN", "AE"), ("AO", "AF"), ("AP", "AE")):
            ws[f"{col}{r}"]._style = copy(ws[f"{src}{r}"]._style)
            ws[f"{col}{r}"].number_format = FMT_MOEDA
            if col == "AM":
                ws[f"{col}{r}"].protection = Protection(locked=False)
                ws[f"{col}{r}"].fill = PatternFill("solid", fgColor="FFFFF2CC")
            else:
                ws[f"{col}{r}"].protection = Protection(locked=True)
                ws[f"{col}{r}"].fill = PatternFill("solid", fgColor="FFFFEB9C")
        ws[f"AN{r}"] = f'=IF(AND({novo},{ag}="AJUSTE APLICADO"),ROUND(ROUND({y},2)-{ab}-{ac},2),"")'
        ws[f"AP{r}"] = f'=IF(ISNUMBER({an}),ROUND({an}*{ad},2),"")'
        ws[f"AO{r}"] = f'=IF(ISNUMBER({ap}),ROUND({ap}-{an},2),"")'
    f20 = mem["F20"].value
    if not isinstance(f20,str) or not f20.startswith("="):
        raise ValueError("F20 não é a fórmula de execução homologada.")
    for r in range(2,7):
        src = f"itens_Consumidos!$AE${r}"
        if f20.count(src) != 1:
            raise ValueError(f"Dependência F20 inesperada: {src}")
        f20 = f20.replace(src, f"({src}+N(itens_Consumidos!$AP${r}))")
    # Potencial negativo ainda não possui política aprovada: sem VTA.
    mem["F20"] = '=IF(COUNTIF(itens_Consumidos!$AO$2:$AO$6,"<0")>0,"",' + f20[1:] + ')'
    t70 = mem["T70"].value
    src = "SUM(itens_Consumidos!$AC$2:$AC$6)"
    if not isinstance(t70,str) or t70.count(src) != 1:
        raise ValueError("T70 não contém a composição homologada.")
    mem["T70"] = t70.replace(src, src + "+SUM(itens_Consumidos!$AN$2:$AN$6)")
    mem["S69"] = "AJUSTES DA EXECUÇÃO — VALOR PAGO / OUTROS (Itens)"
    mem["S71"] = "Outros — total de deduções"
    # S71/T71 continua armazenando a magnitude utilizada pelos consumidores.
    mem["T71"].number_format = FMT_DEDUCAO
    ws["AM7"] = "Parcelas pendentes: conferir no Cl8us antes da formalização."
    ws["AM7"].font = Font(color="FF9A5B00", bold=True)
    ws.merge_cells("AM7:AP7")
    ws["AM8"] = '=IF(COUNTIF($AO$2:$AO$6,"<0")>0,"Potencial negativo: VTA indisponível; tratamento pendente.","")'
    ws.merge_cells("AM8:AP8")
    ws["AM8"].font = Font(color="FFC00000", bold=True)
    # O leitor oficial rejeita comentários de célula. Orientações em texto
    # ficam restritas ao novo bloco, sem alterar a altura da grade de itens.
    for linha, texto in (
        (9, "Valor pago: regra histórica; diferença excluída. Outros: dedução definitiva."),
        (10, "Pago + pendência: diferença permanece pendente; deixe AM vazio."),
        (11, "Pago + outros + pendência: informe em AM a dedução positiva, inclusive zero."),
        (12, "Outros calculados: sinal negativo apenas visual; não confundir com saldo físico."),
    ):
        ws[f"AM{linha}"] = texto
        ws.merge_cells(f"AM{linha}:AP{linha}")
        ws[f"AM{linha}"].font = Font(name="Calibri", size=10, color="FF475569")
        ws[f"AM{linha}"].protection = Protection(locked=True)
    # Preserva a conclusão homologada em todos os casos sem nova modalidade.
    status = res["B3"].value
    if not isinstance(status,str) or not status.startswith("="):
        raise ValueError("RESULTADOS_DETALHE!B3 não é a fórmula de conclusão homologada.")
    gatilho = 'OR(COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + pendência")>0,COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + outros + pendência")>0,COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + glosa + pendência")>0,COUNTA(itens_Consumidos!$AM$2:$AM$6)>0)'
    # Prova física na data de corte, em vez de comparar uma fotografia
    # de abertura com o saldo depois de executar o ciclo.
    _instalar_conferencia_item(mem)
    mem["F36"] = _formula_conferencia_remanescente_pendente(mem["F36"].value, gatilho)
    # Mantém a conclusão homologada, sem fabricar VALIDADO.
    erros = 'OR(COUNTIF(itens_Consumidos!$AG$2:$AG$6,"REVISAR*")>0,COUNTIF(itens_Consumidos!$AO$2:$AO$6,"<0")>0,NOT(ISNUMBER(MEMORIA_RESULTADOS!$B$26)))'
    res["B3"] = f'=IF(AND({gatilho},{erros}),"REVISE",{status[1:]})'
