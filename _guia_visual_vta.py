"""Guia visual e orientação da Coleta. Não substitui a apuração canônica."""
from openpyxl.styles import Alignment, Font, PatternFill, Protection
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

ABA_GUIA_VTA = "GUIA_VISUAL"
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
    ws = wb.create_sheet(ABA_GUIA_VTA, wb.sheetnames.index("RESULTADOS"))
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.freeze_panes = "A4"
    for col in range(1, 11):
        ws.column_dimensions[get_column_letter(col)].width = 13
    for r in range(1, 57):
        ws.row_dimensions[r].height = 23
    _bloco(ws, "A1:J2", "GUIA VISUAL DO VTA", fundo=MARINHO, cor="FFFFFF", tamanho=20, negrito=True)
    _bloco(ws, "A3:J3", "Apoio à leitura. Exemplos ilustrativos; a apuração oficial permanece em RESULTADOS.", fundo=CINZA)
    _bloco(ws, "A5:J5", "1. Abertura do ciclo e posição atual", fundo=AZUL, negrito=True)
    _bloco(ws, "A6:J6", "Exemplo: 1 milhão de unidades a R$ 10,00. Consumo não precisa ser uniforme.")
    _barra(ws, "A7:J7", "Abertura — saldo R$ 10.000.000", "527BA5")
    _barra(ws, "A9:C9", "Consumido R$ 3 mi", "64748B")
    _barra(ws, "D9:J9", "Saldo atual R$ 7 mi", "527BA5")
    _bloco(ws, "A10:J11", "Na mesma base econômica, executar parte do saldo não muda o VTA. Aditivos, reajustes e outros movimentos podem mudar o total.", fundo=CINZA)
    _bloco(ws, "A13:J13", "2. Dois fatores, duas finalidades", fundo=AZUL, negrito=True)
    for faixa, texto in (("A14:B14", "C1: histórico"), ("C14:D14", "C2: histórico"),
                         ("E14:F14", "C3: histórico"), ("G14:J14", "C4: apuração atual")):
        _bloco(ws, faixa, texto, fundo=AZUL if faixa[0] != "G" else AMBAR, negrito=True)
    _bloco(ws, "A15:J16", "Os fatores históricos formam os preços unitários. O fator da apuração atual incide apenas sobre as parcelas elegíveis. Não reaplicar os ciclos já formalizados.")
    _bloco(ws, "A18:J18", "3. Retroativo não é sinônimo de impacto no VTA", fundo=AZUL, negrito=True)
    _barra(ws, "A19:C19", "Retroativo R$ 30", "64748B")
    _barra(ws, "D19:J19", "Impacto futuro R$ 70", "527BA5")
    _bloco(ws, "A20:J21", "Exemplo: impacto total R$ 100. Se o último VTA for R$ 1.000, o novo será R$ 1.100 (sem outros movimentos). Não somar o retroativo de novo.", fundo=CINZA)
    _bloco(ws, "A23:J23", "4. Referência temporal por método", fundo=AZUL, negrito=True)
    for faixa, t in (("A24:C24","Método"),("D24:F24","Referência"),("G24:J24","Cuidado")):
        _bloco(ws, faixa, t, fundo=MARINHO, cor="FFFFFF", negrito=True)
    for row, (metodo, ref, cuidado) in enumerate(METODOS, 25):
        ws.row_dimensions[row].height = 67
        fundo = "F4F7FA" if row % 2 else "FFFFFF"
        _bloco(ws, f"A{row}:C{row}", metodo, fundo=fundo, negrito=True)
        _bloco(ws, f"D{row}:F{row}", ref, fundo=fundo)
        _bloco(ws, f"G{row}:J{row}", cuidado, fundo=fundo)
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
    ws.print_area = "A1:J53"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 2
    return ws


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
    from _conferencias_execucao import FORMULAS_MENSAGENS_RESULTADOS
    ws["C13"] = formula_alerta_vta(FORMULAS_MENSAGENS_RESULTADOS["C13"])
    ws.row_dimensions[13].height = max(ws.row_dimensions[13].height or 0, 56)
    for r in (6, 9):
        ws[f"{'F' if r == 6 else 'G'}{r}"].number_format = PCT
    for r in range(38, 43):
        ws[f"E{r}"].number_format = PCT



def formula_alerta_vta(base):
    return base + '&IF(AND(ISNUMBER(MEMORIA_RESULTADOS!$W$51),IFERROR(ABS(MEMORIA_RESULTADOS!$W$51)>MEMORIA_RESULTADOS!$D$4,FALSE))," VTA: as referências temporais divergem; confira execução e saldo na mesma data antes da formalização. Ver GUIA_VISUAL.","")'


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
            f'IF(ISNUMBER({mem}$B$25),"VTA informado por ajuste manual substitutivo; confira a justificativa.",'
            f'IF({mem}$B$4="Financeiro",{fin},IF({mem}$B$4="PCs",{pc},IF({mem}$B$4="Itens",{itens},"Consulte a memória de composição.")))'
            + adicionais + '))')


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
