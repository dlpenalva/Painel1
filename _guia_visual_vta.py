"""Guia visual e orientação da Coleta. Não substitui a apuração canônica."""
from openpyxl.styles import Alignment, Font, PatternFill, Protection
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

ABA_GUIA_VTA = "GRAFICOS"
ABA_GUIA_LEGADA = "GUIA_VISUAL"


def aba_graficos(wb):
    nomes=[n for n in (ABA_GUIA_VTA,ABA_GUIA_LEGADA) if n in wb.sheetnames]
    return wb[nomes[0]] if len(nomes)==1 else None
AZUL = "DCE8F6"
AMBAR = "FFF2CC"
CINZA = "EEEEEE"
ALERTA = "FCE4D6"
MARINHO = "25465C"
MOEDA = '"R$" #,##0.00;[Red]-"R$" #,##0.00'
PCT = "0.00%"

METODOS = (
    ("Financeiro (Mensalidade)", "Posição atual, se o período financeiro for compatível.",
     "Pagamento e consumo físico podem ter datas diferentes. Não somar pagamento posterior ao saldo da abertura."),
    ("PC (Pedidos de Compra)", "Abertura ou posição atual, com a mesma abrangência.",
     "Separar PCs pagos, pendentes e saldo não executado; não duplicar parcelas."),
    ("Itens Consumidos", "Abertura ou posição atual, com quantidades e preços compatíveis.",
     "Usar quantidades consumidas e remanescentes do mesmo universo e referência."),
)


def _bloco(ws, faixa, texto, *, fundo=None, cor=MARINHO, tamanho=11, negrito=False):
    ws.merge_cells(faixa)
    c = ws[faixa.split(":")[0]]
    c.value = texto
    c.font = Font(name="Calibri", size=tamanho, color=cor, bold=negrito)
    c.alignment = Alignment(vertical="center", wrap_text=True, horizontal="left", indent=1)
    if fundo:
        for row in ws[faixa]:
            for cell in row:
                cell.fill = PatternFill("solid", fgColor=fundo)
    return c


def _barra(ws, faixa, texto, fundo):
    c = _bloco(ws, faixa, texto, fundo=fundo, cor="FFFFFF", negrito=True)
    c.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)


def _espelho(origem):
    # Zero comprovado é um valor; célula sem número nunca vira zero.
    return f'=IF(ISNUMBER({origem}),{origem},"")'


def criar_guia_visual(wb):
    """Aba leve, sem desenhos externos, fórmulas somente de leitura e exemplos."""
    if ABA_GUIA_VTA in wb.sheetnames:
        raise ValueError("Guia visual já existente")
    ws = wb.create_sheet(ABA_GUIA_VTA)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.freeze_panes = "A4"
    for col in range(1, 11):
        ws.column_dimensions[get_column_letter(col)].width = 13
    for r in range(1, 57):
        ws.row_dimensions[r].height = 23
    _bloco(ws,"A1:J2","GRÁFICOS | REAJUSTES E VTA",fundo=MARINHO,cor="FFFFFF",tamanho=20,negrito=True)
    _bloco(ws,"A3:J3","Dados da própria Coleta. Confira a apuração e as ressalvas em RESULTADOS.",fundo=CINZA)
    _bloco(ws,"A5:J5","01   Percentual de reajuste de cada ciclo",fundo=AZUL,negrito=True)
    def barras(r,rotulo,v,escala,formato):
        _bloco(ws,f"A{r}:B{r}",rotulo,negrito=True)
        for faixa,teste,cor,alinhamento in ((f"C{r}:D{r}","<0","B45309","right"),
                                           (f"E{r}:H{r}",">0","527BA5","left")):
            cel=_bloco(ws,faixa,f'=IFERROR(IF(ISNUMBER({v}),IF({v}{teste},REPT("█",MAX(1,ROUND(16*ABS({v})/MAX({escala}),0))),""),""),"")')
            cel.font=Font(name="Consolas",size=11,color=cor,bold=True)
            cel.alignment=Alignment(horizontal=alinhamento,vertical="center")
        cel=_bloco(ws,f"I{r}:J{r}",f'=IF(ISNUMBER({v}),{v},"—")',negrito=True)
        cel.number_format=formato
        cel.alignment=Alignment(horizontal="right",vertical="center")
        ws.row_dimensions[r].height=24
    def escalar(refs):
        return ",".join(f'IF(ISNUMBER({v}),ABS({v}),0)' for v in refs)
    refs=[f"parametros!$E${k}" for k in range(3,7)]
    for r,k,v in zip(range(6,10),range(3,7),refs):
        rotulo=f'="C{k-2}"&IF(parametros!A{k}="Sim"," • atual","")'
        barras(r,rotulo,v,escalar(refs),PCT)
    _bloco(ws,"A10:J10","Azul: positivo. Âmbar: negativo. • atual: ciclo selecionado nesta apuração. Traço: não informado.",fundo=CINZA)
    _bloco(ws,"A12:J12","02   Evolução do saldo remanescente valorizado",fundo=AZUL,negrito=True)
    refs=[f"RESULTADOS!$D${k}" for k in range(67,73)]
    for r,k,v in zip(range(13,19),range(67,73),refs):
        barras(r,"Atual" if k==72 else f"C{k-67}",v,escalar(refs),MOEDA)
    _bloco(ws,"A19:J19","Saldos em datas distintas: não somar. Saldo de abertura não é o VTA.",fundo=CINZA)
    _bloco(ws,"A20:J20","03   Impacto monetário de cada reajuste na data de efeito",fundo=AZUL,negrito=True)
    refs=["MEMORIA_RESULTADOS!$AT$6"]+[f"MEMORIA_RESULTADOS!${col}$201" for col in ("AU","AV","AW","AX")]
    for r,k,v in zip(range(21,26),range(5),refs):
        barras(r,"C0 (base)" if k==0 else f"C{k}",v,escalar(refs),MOEDA)
    _bloco(ws,"A26:J26","Traço: base elegível não demonstrada. Não some os impactos novamente ao VTA. Movimentos contratuais são parcelas distintas.",fundo=CINZA)
    _bloco(ws,"A27:J27",'=IF(ISNUMBER(RESULTADOS!D9),"Retroativo potencial apurado/considerado: R$ "&TEXT(RESULTADOS!D9,"#,##0.00")&". Não é pagamento reconhecido.",IF(ISNUMBER(RESULTADOS!B9),"Consulte RESULTADOS para a composição do VTA.","VTA ainda não demonstrado."))',fundo=AMBAR)
    ws["A27"].value += '&IF(MEMORIA_RESULTADOS!$AL$9="OK"," Saldo comprometido: R$ "&TEXT(MEMORIA_RESULTADOS!$AL$6,"#,##0.00"),IF(MEMORIA_RESULTADOS!$AN$2="OK"," Saldo comprometido: R$ "&TEXT(MEMORIA_RESULTADOS!$AN$3,"#,##0.00"),""))'
    ws.row_dimensions[27].height=38
    _bloco(ws, "A29:J29", "5. Dados da própria Coleta — evolução do saldo (não é VTA)", fundo=AZUL, negrito=True)
    for faixa, t in (("A30:C30","Referência"),("D30:E30","Data"),("F30:H30","Saldo valorizado"),("I30:J30","Situação")):
        _bloco(ws, faixa, t, fundo=MARINHO, cor="FFFFFF", negrito=True)
    for row, origem in enumerate(range(67, 73), 31):
        _bloco(ws, f"A{row}:C{row}", f"=RESULTADOS!B{origem}")
        _bloco(ws, f"D{row}:E{row}", _espelho(f"RESULTADOS!C{origem}")).number_format = "dd/mm/yyyy"
        _bloco(ws, f"F{row}:H{row}", _espelho(f"RESULTADOS!D{origem}")).number_format = MOEDA
        _bloco(ws, f"I{row}:J{row}", f"=RESULTADOS!E{origem}")
    _bloco(ws, "A38:J39", "Saldo de abertura não é o VTA na abertura. Para apurar o VTA em cada ciclo é indispensável conhecer a execução econômica anterior ou o valor formalizado naquela referência.", fundo=CINZA)
    _bloco(ws, "A41:J41", "6. Conferência das referências existentes", fundo=AZUL, negrito=True)
    for row, (label, origem) in enumerate((
        ("VTA apresentado em RESULTADOS", "MEMORIA_RESULTADOS!B26"),
        ("Referência pela última abertura (a conferir)", "MEMORIA_RESULTADOS!W48"),
        ("Referência pela posição atual (a conferir)", "MEMORIA_RESULTADOS!W50"),
        ("Diferença entre as referências", "MEMORIA_RESULTADOS!W51"),
    ), 42):
        _bloco(ws, f"A{row}:F{row}", label)
        _bloco(ws, f"G{row}:J{row}", _espelho(origem), fundo="F4F7FA").number_format = MOEDA
    _bloco(ws, "A46:J47", '=IF(AND(ISNUMBER(G43),ISNUMBER(G44)),IF(ABS(G45)<=MEMORIA_RESULTADOS!D4,"Diferença dentro da tolerância; confira datas, escopo e fontes.","CONFERIR: referências divergentes. Não adotar automaticamente nenhuma delas."),"BASE INSUFICIENTE: uma ou ambas as referências não estão disponíveis.")', fundo=AMBAR, negrito=True)
    _bloco(ws, "A49:J50", "Último VTA formalizado: somar somente o impacto econômico elegível ainda não incorporado e movimentos posteriores comprovados. A informação histórica, por si só, não comprova a base elegível.")
    _bloco(ws, "A52:J53", "A execução dos ciclos anteriores só poderá ser dispensada no modo último VTA quando a base formalizada e seu alcance forem comprovados. No cálculo vigente, o campo histórico ainda é comparativo.", fundo=CINZA)
    ws.protection.sheet = True
    ws.print_options.horizontalCentered = True
    ws.print_area = "A1:J27"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 2
    return ws


# Gráfico 04 (12.14): linhas 69-80. A aba segue delimitada (sem objetos de
# gráfico, A:J) e o limite de linhas da segurança acompanha esta constante.
LINHA_FINAL_GRAFICOS = 80
LINHAS_VU = range(73, 78)
CELULA_ITEM_VU = "C70"


def _vu_do_item(coluna_historico):
    # Fonte canônica: historico_VU (mesma cadeia de fatores da Coleta). Sem
    # recálculo próprio: o gráfico só localiza o VU do item selecionado.
    return (f'IFERROR(INDEX(historico_VU!${coluna_historico}$2:${coluna_historico}$210,'
            f'MATCH(${CELULA_ITEM_VU[0]}${CELULA_ITEM_VU[1:]},historico_VU!$A$2:$A$210,0)),"")')


def instalar_grafico_vu(wb):
    """04 — Evolução do valor unitário contratual por ciclo (item selecionado).

    Representação em células, como os gráficos 01-03. VU por ciclo lido de
    historico_VU (C0..C4); percentual próprio de parametros!E; variação
    acumulada = VU do ciclo / VU de C0 − 1. Ciclo precluso: rótulo explícito e
    continuidade do preço já alcançado (o VU vem da cadeia, não é recriado).
    Vazio/ausente aparece como traço; zero é valor. Não há média entre itens.
    """
    from openpyxl.worksheet.datavalidation import DataValidation
    ws=wb[ABA_GUIA_VTA]
    if any(ws.cell(r,c).value is not None for r in range(68,LINHA_FINAL_GRAFICOS+1) for c in range(1,11)):
        raise ValueError("Área do gráfico 04 ocupada na aba GRAFICOS.")
    for r in range(69,LINHA_FINAL_GRAFICOS+1):
        ws.row_dimensions[r].height=23
    _bloco(ws,"A69:J69","04   Evolução do valor unitário contratual por ciclo",fundo=AZUL,negrito=True)
    _bloco(ws,"A70:B70","Item",negrito=True)
    sel=ws[CELULA_ITEM_VU]
    ws.merge_cells("C70:E70")
    sel.value='=IF(itens_Remanesc!$A$2="","",itens_Remanesc!$A$2)'
    sel.font=Font(name="Calibri",size=11,color=MARINHO,bold=True)
    sel.fill=PatternFill("solid",fgColor=AMBAR)
    sel.alignment=Alignment(horizontal="left",vertical="center",indent=1)
    sel.protection=Protection(locked=False)
    dv=DataValidation(type="list",formula1="itens_Remanesc!$A$2:$A$200",allow_blank=True,
                      showErrorMessage=True,errorStyle="stop",showInputMessage=True)
    dv.promptTitle="Item"
    dv.prompt="Selecione o item cadastrado em itens_Remanesc. Cada item tem a sua própria evolução."
    ws.add_data_validation(dv); dv.add(CELULA_ITEM_VU)
    _bloco(ws,"F70:J70","Selecione um item: preços de itens diferentes não são somados nem combinados.",fundo=CINZA,tamanho=9)
    for faixa,t in (("A71:B71","Ciclo"),("C71:F71","Variação acumulada"),("G71:H71","VU"),("I71","% próprio"),("J71","Acumulada")):
        if ":" in faixa:
            _bloco(ws,faixa,t,fundo=MARINHO,cor="FFFFFF",negrito=True)
        else:
            c=ws[faixa]; c.value=t
            c.font=Font(name="Calibri",size=10,color="FFFFFF",bold=True)
            c.fill=PatternFill("solid",fgColor=MARINHO)
            c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    _bloco(ws,"A72:J72",'=IF($C$70="","Nenhum item cadastrado.","VU original (C0): "&IF(ISNUMBER(G73),"R$ "&TEXT(G73,"#,##0.00"),"não informado"))',fundo=CINZA,tamanho=10)
    vu0=f"$G${LINHAS_VU[0]}"
    for k,(r,col) in enumerate(zip(LINHAS_VU,"CDEFG")):
        vu=f"G{r}"
        precluso=f'ISNUMBER(SEARCH("PRECLUSO",parametros!$G${k+2}))'
        rotulo=(f'="C{k}"&IF(CONTROLE!$B$2="C{k}"," • vigente","")&IF({precluso}," • precluso","")'
                if k else '="C0 (original)"&IF(CONTROLE!$B$2="C0"," • vigente","")')
        _bloco(ws,f"A{r}:B{r}",rotulo,negrito=True,tamanho=10)
        acum=(f'IF(AND(ISNUMBER({vu}),ISNUMBER({vu0}),{vu0}<>0),{vu}/{vu0}-1,"")')
        escala=",".join(f'IF(AND(ISNUMBER(G{x}),ISNUMBER({vu0}),{vu0}<>0),ABS(G{x}/{vu0}-1),0)' for x in LINHAS_VU)
        barra=_bloco(ws,f"C{r}:F{r}",
                     f'=IFERROR(IF(ISNUMBER({acum}),IF({acum}=0,"│",REPT(IF({acum}>0,"█","▒"),MAX(1,ROUND(14*ABS({acum})/MAX({escala}),0)))),""),"")')
        barra.font=Font(name="Consolas",size=11,color="527BA5",bold=True)
        c=_bloco(ws,f"G{r}:H{r}",f'=IF(ISNUMBER({_vu_do_item(col)}),{_vu_do_item(col)},"—")',negrito=True)
        c.number_format=MOEDA; c.alignment=Alignment(horizontal="right",vertical="center")
        proprio=ws[f"I{r}"]
        proprio.value=f'=IF(ISNUMBER(parametros!$E${k+2}),parametros!$E${k+2},"—")' if k else "—"
        ws[f"J{r}"].value=f'=IF(ISNUMBER({acum}),{acum},"—")'
        for cel in (proprio,ws[f"J{r}"]):
            cel.number_format=PCT
            cel.font=Font(name="Calibri",size=10,color=MARINHO)
            cel.alignment=Alignment(horizontal="right",vertical="center")
    alvo=",".join(f"G{x}" for x in LINHAS_VU)
    _bloco(ws,"A78:F78","VU vigente (ciclo selecionado em CONTROLE)",negrito=True)
    c=_bloco(ws,"G78:H78",f'=IFERROR(IF(ISNUMBER(CHOOSE(MATCH(CONTROLE!$B$2,{{"C0","C1","C2","C3","C4"}},0),{alvo})),CHOOSE(MATCH(CONTROLE!$B$2,{{"C0","C1","C2","C3","C4"}},0),{alvo}),"—"),"—")',negrito=True,fundo="F4F7FA")
    c.number_format=MOEDA; c.alignment=Alignment(horizontal="right",vertical="center")
    ws["J78"].value=f'=IFERROR(IF(AND(ISNUMBER(G78),ISNUMBER({vu0}),{vu0}<>0),G78/{vu0}-1,"—"),"—")'
    ws["J78"].number_format=PCT
    ws["J78"].alignment=Alignment(horizontal="right",vertical="center")
    _bloco(ws,"A79:J80","Fonte: historico_VU (cadeia de fatores da Coleta). Ciclo precluso não adquire reajuste próprio e conserva o preço já alcançado. Traço: não informado; zero é valor. Item novo por aditivo começa no ciclo de inclusão.",fundo=CINZA,tamanho=9)


def finalizar_painel_visual(wb):
    """Preserva caches legados da prévia, mas retira todas as tabelas da vista."""
    ws=wb[ABA_GUIA_VTA]
    for r in range(28,68):
        ws.row_dimensions[r].hidden=True
    instalar_grafico_vu(wb)
    # Linhas ocultas não são impressas: a página reúne os gráficos 01-04.
    ws.print_area=f"A1:J{LINHA_FINAL_GRAFICOS}"
    ws.page_setup.fitToHeight=1
    ws.sheet_properties.pageSetUpPr.fitToPage=True


def orientar_parametros(wb):
    ws = wb["parametros"]
    for r in range(3, 7):
        ws[f"E{r}"].number_format = PCT
    for r in range(12, 16):
        ws[f"C{r}"].number_format = PCT
    # A entrada manual é percentual Excel (4,44% = 0,0444), não pontos soltos.
    regra = 'OR(E3="",AND(ISNUMBER(E3),ABS(E3-ROUND(E3,4))<0.0000000001))'
    dv = DataValidation(type="custom", formula1=regra, allow_blank=True,
                        showErrorMessage=True, showInputMessage=True)
    dv.errorTitle = "Percentual oficial"
    dv.error = "Informe o percentual formalizado com até duas casas, por exemplo 4,44%."
    dv.promptTitle = "Percentual do ciclo"
    dv.prompt = "Histórico: percentual formalizado. Atual: percentual desta apuração. Digite com %."
    dv.errorStyle = "stop"
    ws.add_data_validation(dv)
    dv.add("E3:E6")
    # Regras em E somente: não sobrescrever situação negocial de toda a linha.
    regras = (
        ('AND(ISNUMBER($E3),ABS($E3-ROUND($E3,4))>=0.0000000001)', ALERTA),
        ('AND($A3="Nao",$C3<>"",$E3="",COUNTIF($A4:$A$6,"Sim")>0)', ALERTA),
        ('$A3="Sim"', AMBAR),
        ('AND($A3="Nao",COUNTIF($A4:$A$6,"Sim")>0,ISNUMBER($E3))', AZUL),
    )
    # Precedência sobre o destaque genérico de tempestividade.
    existentes = [rule for faixa in ws.conditional_formatting for rule in faixa.rules]
    for rule in existentes:
        rule.priority += len(regras)
    for prioridade, (formula, cor) in enumerate(regras, 1):
        rule = FormulaRule(formula=[formula], stopIfTrue=True, fill=PatternFill("solid", fgColor=cor))
        rule.priority = prioridade
        ws.conditional_formatting.add("E3:E6", rule)


def alertar_resultados(wb):
    ws = wb["RESULTADOS"]
    from _conferencias_execucao import FORMULAS_MENSAGENS_1243
    ws["C13"] = formula_alerta_vta(FORMULAS_MENSAGENS_1243["C13"])
    ws.row_dimensions[13].height = max(ws.row_dimensions[13].height or 0, 56)
    for r in (6, 9):
        ws[f"{'F' if r == 6 else 'G'}{r}"].number_format = PCT
    for r in range(38, 43):
        ws[f"E{r}"].number_format = PCT



def formula_alerta_vta(base):
    # W51 não considera o executado e não pago; com a conferência M:R aprovada
    # (AL9 = OK), a comparação não se aplica (12.43, PD-4). Também não se aplica ao
    # cálculo pelo último VTA formalizado, que não usa a decomposição histórica.
    return base + '&IF(AND(MEMORIA_RESULTADOS!$AL$9<>"OK",MEMORIA_RESULTADOS!$BF$8<>"INCREMENTAL",ISNUMBER(MEMORIA_RESULTADOS!$W$51),IFERROR(ABS(MEMORIA_RESULTADOS!$W$51)>MEMORIA_RESULTADOS!$D$4,FALSE))," VTA: as referências temporais divergem; confira execução e saldo na mesma data antes da formalização. Ver GRAFICOS.","")'


def formula_observacao_vta():
    """Descreve a regra realmente usada em B26, não a referência preferida."""
    mem = "MEMORIA_RESULTADOS!"
    data_atual = 'TEXT(CICLO_EM_EXECUCAO!$D$5,"dd/mm/yyyy")'
    foto = 'INDEX(parametros!$I$2:$I$6,MATCH(CONTROLE!$B$2,parametros!$B$2:$B$6,0))'
    data_abertura = f'IFERROR(IF(AND(ISNUMBER({foto}),{foto}>0),TEXT({foto},"dd/mm/yyyy"),"não informada"),"não informada")'
    atual = f'"Posição atual ("&{data_atual}&", CICLO_EM_EXECUCAO)"'
    abertura = f'"Abertura de "&CONTROLE!$B$2&" ("&{data_abertura}&", itens_Remanesc)"'
    fonte = f'IF({mem}$T$49=1,{atual},{abertura})'
    fin = (f'"Financeiro: pagamentos informados + reajuste ainda devido + saldo de "&{fonte}'
           f'&IF({mem}$T$49=1,". Confira se a execução corresponde à data da posição.",'
           '". Confira se pagamentos posteriores à abertura já integram o saldo; não formalize com sobreposição.")')
    pc = (f'"PCs: execução considerada pelo método + saldo de "&{fonte}'
          '&" + parcela potencial, quando aplicável. Confira o alcance dos PCs e a referência."')
    itens = '"Itens Consumidos: execução valorizada e remanescente calculado na própria aba itens_Consumidos. A fotografia atual é comparativa nesta regra."'
    adicionais = f'&IF(OR(ISNUMBER({mem}$B$24),N({mem}$N$263)<>0)," Há ajustes adicionais na composição; confira a memória.","")'
    return (f'=IF(NOT(ISNUMBER({mem}$B$26)),"VTA não determinado; confira as bases.",'
            f'IF({mem}$AT$4="OK","Último VTA formalizado + impacto elegível + movimentos líquidos não incorporados. Confira a decomposição antes da formalização.",'
            f'IF({mem}$AL$2>0,"Financeiro: principal pago e pendente + retroativos + saldo na mesma data. Comprometido é parte do saldo.",'
            f'IF(ISNUMBER({mem}$B$25),"VTA informado por ajuste manual substitutivo; confira a justificativa.",'
            f'IF({mem}$B$4="Financeiro",{fin},IF({mem}$B$4="PCs",{pc},IF({mem}$B$4="Itens",{itens},"Consulte a memória de composição.")))'
            + adicionais + '))))')


def observar_vta_resultados(wb):
    ws = wb["RESULTADOS"]
    if ws["D20"].data_type != "f":
        raise ValueError("RESULTADOS!D20 não reconhecida")
    ws["D20"] = formula_observacao_vta()
    ws["D20"].alignment = Alignment(vertical="center",wrap_text=True)
    ws.row_dimensions[20].height = max(ws.row_dimensions[20].height or 0,76)


def aplicar_guia_e_orientacao_vta(wb):
    criar_guia_visual(wb)
    orientar_parametros(wb)
    alertar_resultados(wb)
    observar_vta_resultados(wb)
