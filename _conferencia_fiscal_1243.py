"""Apresentação da identidade de abertura BQ, da posição no corte BT e do bloco CF."""
from _confirmacao_cobertura_1243 import data_confirmada
from _conferencia_vta_financeiro import _data, _formula_execucao, execucao_na_referencia, valor_financeiro_comprovado

TITULO = "CONFERÊNCIA ENTRE O CONSUMO DOS ITENS E O FINANCEIRO"
FISICO = "O consumo dos itens supera o financeiro. Confira pagamentos em C, serviço executado ainda não pago em M, dedução definitiva em O e quantidades em itens_Remanesc ou CICLO_EM_EXECUCAO."
FINANCEIRO = "O financeiro supera o consumo dos itens. Confira duplicidades em C, competência, preços e quantidades em itens_Remanesc ou CICLO_EM_EXECUCAO."
DATAS = "O pagamento do mês da fotografia não separa os dias. Informe em CICLO_EM_EXECUCAO a data de corte (D5) e o saldo de cada item nessa data."
COBERTURA = "Confira a competência indicada em financeiro, coluna C. Informe zero onde não houve pagamento ou confirme o histórico conferido em J3."
FALTA_FOTO = "Complete a quantidade da fotografia em itens_Remanesc, coluna E, e o preço original em C."
ANALISE = "A origem da diferença ainda não foi identificada. Esclareça-a antes de formalizar o VTA."
VTA_OFICIAL_VALIDADO = "VTA OFICIAL VALIDADO"
VTA_PRELIMINAR_NAO_VALIDADO = "VTA PRELIMINAR — NÃO VALIDADO"
VTA_INDISPONIVEL_BASE = "VTA INDISPONÍVEL — BASE INSUFICIENTE"
MARCA = "CONFERENCIA_FISCAL_C1"
AMBAR_ANTERIOR = 'AND(LEFT($C$12,4)="APUR",OR(STATUS_RESULTADOS="CONFERIR",STATUS_RESULTADOS="BASE INSUFICIENTE"))'
AMBAR_SITUACAO = 'OR($C$12="CONFERIR",$C$12="PENDENTE DE CONFIRMAÇÃO",$C$12="BASE INSUFICIENTE")'
CORRESPONDEM = "Consumo físico e execução financeira correspondem."


def descrever_diferenca(fisico, informado):
    """Mesma frase de MEMORIA_RESULTADOS!BQ38: as duas bases e a diferença, sem causa presumida."""
    from _conferencias_execucao import _moeda_br
    dif = round(informado - fisico, 2)
    return "" if not dif else (
        f"Foi identificada uma diferença de {_moeda_br(abs(dif))} entre a execução apurada pelos itens "
        f"({_moeda_br(fisico)}) e o valor informado no financeiro ({_moeda_br(informado)}). ")


def escopo_abertura(wb, foto, corte):
    """Abertura de C1 com execução acumulada sem movimento financeiro em mês posterior."""
    m, c = wb["MEMORIA_RESULTADOS"], wb["CONTROLE"]
    f = wb["financeiro"]
    if not foto or not corte or foto > corte:
        return False
    inicio = _data(wb["parametros"]["C2"].value)
    posicao = "CICLO_EM_EXECUCAO" in wb.sheetnames and _data(wb["CICLO_EM_EXECUCAO"]["D5"].value)
    for r in range(2, 74):
        data = _data(f.cell(r, 1).value)
        # Pagamento desde o mês da fotografia, com posição no corte: vale a prova do corte (BT/CG).
        if posicao and data and data >= foto.replace(day=1) and f.cell(r, 3).value not in (0, None, ""):
            return False
        if f.cell(r, 3).value not in (0, None, "") and (not data or not inicio or
                not inicio.replace(day=1) <= data <= foto.replace(day=1)):
            return False
    return bool(c["B2"].value == "C1" and m["B4"].value == "Financeiro"
                and c["G17"].value != "Último VTA formalizado"
                and wb["parametros"]["A3"].value == "Sim"
                and not any(m[k].value for k in ("AL2", "BH2", "T48", "N263"))
                and all(m[k].value in (None, "") for k in ("B24", "B25"))
                and not any(any(wb["aditivos"].cell(r, j).value not in (None, "") for j in (1, 2, 4))
                            for r in range(2, 201))
                and not any(wb["financeiro"].cell(r, j).value not in (None, "") for r in range(2,74) for j in range(13,17)))


def cobertura_abertura(wb, foto, corte):
    """Usa a mesma prova mensal da execução. A data da declaração nunca é inferida."""
    f = wb["financeiro"]
    inicio = _data(wb["parametros"]["C2"].value)
    confirmado = data_confirmada(wb)
    registros = []
    for r in range(2, 74):
        d, pago, fator, atual, delta, efeito = (f.cell(r, j).value for j in (1, 3, 4, 5, 6, 7))
        valor = valor_financeiro_comprovado(pago, fator, efeito, atual, delta) if pago not in (None, "") else (
            None if atual in (None, "", 0) and delta in (None, "", 0) else "inválido")
        registros.append((_data(d), pago, valor))
    ate_foto = execucao_na_referencia(registros, inicio, foto, confirmado, abertura=True)
    ate_corte = execucao_na_referencia(registros, inicio, corte, confirmado, abertura=False, corte_mensal=True)
    return ate_foto, ate_corte


def instalar(wb):
    m, d, rs = (wb[n] for n in ("MEMORIA_RESULTADOS", "RESULTADOS_DETALHE", "RESULTADOS"))
    if m["BQ24"].value is not None:
        raise ValueError("Área da conferência fiscal já ocupada.")
    m["BQ24"] = ('=IFERROR(AND($B$4="Financeiro",CONTROLE!$B$2="C1",parametros!$A$3="Sim",'
                 'CONTROLE!$G$17<>"Último VTA formalizado",$AL$2=0,$BH$2=0,$T$48=0,$B$24="",$B$25="",'
                 'N($N$263)=0,ISNUMBER($BQ$4),$BQ$4<=CONTROLE!$B$3,ISNUMBER(parametros!C2),'
                 'COUNTIFS(financeiro!$A$2:$A$73,"<"&DATE(YEAR(parametros!C2),MONTH(parametros!C2),1),'
                 'financeiro!$C$2:$C$73,"<>0",financeiro!$C$2:$C$73,"<>")=0,'
                 'COUNTIFS(financeiro!$A$2:$A$73,">"&EOMONTH($BQ$4,0),financeiro!$C$2:$C$73,"<>0",financeiro!$C$2:$C$73,"<>")=0,'
                 'COUNTIFS(financeiro!$A$2:$A$73,"",financeiro!$C$2:$C$73,"<>0",financeiro!$C$2:$C$73,"<>")=0),FALSE)')
    m["BQ25"] = _formula_execucao(0, True, "C", data="$BQ$4")
    m["BQ26"] = ('=IF(NOT($BQ$24),"",IF(OR($BQ$13>0,NOT(ISNUMBER($BQ$6))),"ITENS",'
                 'IF($BQ$19>0,"BLOQUEADO",IF(NOT(ISNUMBER($BT$3)),"COBERTURA",'
                 'IF(NOT(ISNUMBER($BQ$25)),"DATAS",IF($BQ$20<>0,"DIFERENCA","OK"))))))')
    m["BQ27"] = MARCA
    # A mensagem de C13 usa o mesmo valor absoluto, mesmo quando as datas exigem confirmação.
    m["BQ38"] = ('=IF(AND(ISNUMBER($BQ$32),$BQ$32<>0),"Foi identificada uma diferença de R$ "&TEXT(ABS($BQ$32),"#.##0,00")&'
                 '" entre a execução apurada pelos itens (R$ "&TEXT($BQ$30,"#.##0,00")&'
                 '") e o valor informado no financeiro (R$ "&TEXT($BQ$31,"#.##0,00")&"). ","")')
    antes = m["BQ16"].value
    # Com posição física no corte, a prova é a do corte: a fotografia intermediária não a derruba.
    m["BQ16"] = ('=IF(AND($BQ$24,$BQ$29="BQ"),IF($BQ$26="BLOQUEADO","BLOQUEADO",IF($BQ$26="OK","VALIDADO",'
                 'IF(OR($BQ$26="DIFERENCA",$BQ$26="DATAS"),"PENDENTE","NAO_CONFERIVEL"))),' + antes[1:] + ')')
    # Prova integral que alcança o corte; uma abertura anterior a execução posterior não a substitui.
    m["BQ28"] = ('=OR(AND($BQ$26="OK",ISNUMBER($D$20),$BQ$10=$D$20,$BT$9=0),'
                 'AND($BD$2="ATUAL",OR($BT$2,$CG$2)),AND($AL$9="OK",$CF$2="CONTRATO"))')
    m["BQ29"] = ('=IF(AND($CF$2="CONTRATO",ISNUMBER($CF$6),$CF$12=""),"CF",'
                  'IF(AND($BT$2,$BD$2<>"INATIVO",ISNUMBER(CICLO_EM_EXECUCAO!$D$5)),"BT",'
                  'IF(AND($CG$2,$BD$2<>"INATIVO",ISNUMBER(CICLO_EM_EXECUCAO!$D$5)),"CG",IF($BQ$24,"BQ",""))))')
    fonte = "$BQ$29"
    m["BQ30"] = f'=IF({fonte}="CF",$CF$5-$CF$4,IF(OR({fonte}="BT",{fonte}="CG"),IF({fonte}="BT",$B$20-$BT$4,$CG$3-$CG$4),IF(AND({fonte}="BQ",ISNUMBER($BQ$6)),$BQ$6,"")))'
    m["BQ31"] = f'=IF({fonte}="CF",$CF$3,IF(OR({fonte}="BT",{fonte}="CG"),$D$20,IF(AND({fonte}="BQ",OR($BQ$15>0,ISNUMBER($BQ$25))),$BQ$9,"")))'
    m["BQ32"] = '=IF(AND(ISNUMBER($BQ$30),ISNUMBER($BQ$31)),ROUND($BQ$31-$BQ$30,2),"")'
    m["BQ33"] = (f'=IF({fonte}="","",IF(AND({fonte}="BQ",$BQ$26="ITENS"),"{FALTA_FOTO}",'
                 f'IF(AND({fonte}="BQ",$BQ$26="COBERTURA"),$BQ$38&"{COBERTURA} "&$BQ$37,'
                 f'IF(AND(ISNUMBER($BQ$32),$BQ$32<>0),$BQ$38&IF($BQ$32<0,"{FISICO}","{FINANCEIRO}")&" {ANALISE}",'
                 f'IF(AND({fonte}="BQ",$BQ$26="DATAS"),"",IF(OR($BQ$28,AND({fonte}="BQ",$BQ$26="OK")),'
                 f'"{CORRESPONDEM}","Confira a cobertura, as datas e as confirmações do financeiro.")))))'
                 f'&IF(AND({fonte}="BQ",$BQ$26="DATAS")," {DATAS}",""))')
    anterior = m["BQ22"].value
    m["BQ22"] = f'=IF(AND($BQ$24,$BQ$29="BQ"),$BQ$33,{anterior[1:]})'
    m["BQ34"] = f'=IF({fonte}="BQ",$BQ$4,IF(OR({fonte}="BT",{fonte}="CF",{fonte}="CG"),CICLO_EM_EXECUCAO!D5,""))'
    m["BQ35"] = f'=IF({fonte}="CF",$AL$10,IF(OR({fonte}="BT",{fonte}="CG"),$D$20,IF(AND({fonte}="BQ",OR($BQ$15>0,ISNUMBER($BQ$25))),$BQ$10,"")))'
    m["BQ36"] = f'=IF({fonte}="CF",$CF$4,IF(OR({fonte}="BT",{fonte}="CG"),IF({fonte}="BT",$BT$4,$CG$4),IF(AND({fonte}="BQ",ISNUMBER($BQ$6)),ROUND($B$20-$BQ$6,2),"")))'
    m["BQ39"] = f'=IF({fonte}="CG",$CG$3,IF({fonte}="CF",$CF$5,IF({fonte}<>"",$B$20,"")))'
    m["BQ37"] = ('=IF($BQ$29="","",IF(ISNUMBER($BT$3),"Competências conferidas até o corte",'
                 'IF(ISNUMBER($BT$13),"Confira financeiro!C na competência "&RIGHT("0"&MONTH($BT$13),2)&"/"&YEAR($BT$13)&".","Cobertura a confirmar em financeiro!C ou J3")))')
    # Estado impeditivo e avisos específicos do motor precedem o texto da comparação.
    cond = 'AND(MEMORIA_RESULTADOS!$BQ$24,MEMORIA_RESULTADOS!$BQ$29="BQ")'
    status = d["B3"].value
    # Uma divergência já calculada (qualquer ciclo ou método) não pode ficar atrás de ESTIMADO.
    est = 'IF($H$33="ESTIMADO","ESTIMADO",'
    status = status.replace(est, 'IF(MEMORIA_RESULTADOS!$BQ$16="BLOQUEADO","REVISE",IF(MEMORIA_RESULTADOS!$BQ$16="PENDENTE","PENDENTE DE CONFIRMAÇÃO",'
                            f'IF(AND({cond},OR(MEMORIA_RESULTADOS!$BQ$26="ITENS",MEMORIA_RESULTADOS!$BQ$26="COBERTURA")),"BASE INSUFICIENTE",'
                            # Estimativa secundária do saldo não rebaixa a identidade integral provada até o corte.
                            f'IF(AND($H$33="ESTIMADO",NOT(AND({cond},MEMORIA_RESULTADOS!$BQ$28))),"ESTIMADO",') + ')))'
    antigo = 'OR(COUNTIF($E$73:$E$77,"BASE INSUFICIENTE")>0,COUNTIF($E$73:$E$77,"COMPARAÇÃO NÃO APLICÁVEL")>0)'
    if antigo not in status:
        raise ValueError("Status da apuração fora do formato esperado.")
    d["B3"] = status.replace(antigo,'COUNTIF($E$73:$E$77,"BASE INSUFICIENTE")>0')
    # B16:B17 só aceitavam execução zero mediante declaração. A prova mensal também
    # demonstra os zeros explícitos de um ciclo sem exigir uma segunda declaração.
    for ciclo, linha in enumerate((16, 17)):
        cel = d[f"B{linha}"]
        cel.value = (f'=IF(AND(OR(MEMORIA_RESULTADOS!$BQ$28,MEMORIA_RESULTADOS!$BQ$24),ISNUMBER(MEMORIA_RESULTADOS!$BT$3),'
                     f'COUNTIFS(financeiro!$B$2:$B$73,"c{ciclo}",financeiro!$C$2:$C$73,">0")=0,'
                     f'COUNTIFS(financeiro!$B$2:$B$73,"c{ciclo}",financeiro!$C$2:$C$73,0,'
                     'MEMORIA_RESULTADOS!$AK$2:$AK$73,"VALIDO",financeiro!$A$2:$A$73,"<="&CONTROLE!$B$3)>0),0,'
                     + cel.value[1:] + ')')
    for linha in (73, 74):
        antes = d[f"E{linha}"].value
        d[f"E{linha}"] = (f'=IF(AND(OR(MEMORIA_RESULTADOS!$BQ$28,MEMORIA_RESULTADOS!$BQ$24),OR(N(MEMORIA_RESULTADOS!W{207+linha})=0,'
                           f'MEMORIA_RESULTADOS!V{207+linha}<>MEMORIA_RESULTADOS!T{207+linha},'
                           f'MEMORIA_RESULTADOS!W{207+linha}<>MEMORIA_RESULTADOS!U{207+linha})),"COMPARAÇÃO NÃO APLICÁVEL",{antes[1:]})')
    rs["C12"] = ('=IF(OR(G6="BASE INSUFICIENTE",G6="CONFERIR",G6="PENDENTE DE CONFIRMAÇÃO"),G6,' + rs["C12"].value[1:] + ')')
    rs["C13"] = (f'=IF(AND({cond},G6<>"REVISE"),MEMORIA_RESULTADOS!$BQ$33&" Veja as parcelas no quadro de conferência (linha 85).",'
                 + rs["C13"].value[1:] + ')')
    _situacao_vta(m, rs)
    from _mesma_base_1243 import instalar as comparar_na_mesma_base
    comparar_na_mesma_base(wb)
    from _posicao_fisica_1243 import instalar as conferir_posicao
    conferir_posicao(wb)
    link = rs["B14"]
    link.value = "Ver conferência física e financeira ↓"
    from openpyxl.worksheet.hyperlink import Hyperlink
    link.hyperlink = Hyperlink(ref="B14", location="'RESULTADOS'!B85")
    link.style = "Hyperlink"
    rs.row_dimensions[14].height = 19
    _quadro(rs)


H24_HOMOLOGADA = '=IF(ISNUMBER(SEARCH("CONFERIR",MEMORIA_RESULTADOS!$F$36)),"VALIDADO","REVISE")'


def _situacao_vta(m, rs):
    """RP-13 no Excel: CH5 guarda a situação única lida por B8, C14, B20, D27 e C13."""
    status, selo = "RESULTADOS_DETALHE!$B$3", "RESULTADOS_DETALHE!$H$8"
    identidade = ('IFERROR(AND($BQ$28,ISNUMBER($BQ$32),$BQ$32=0,ISNUMBER($BQ$39),'
                  'ROUND($BQ$30+$BQ$36-$BQ$39,2)=0),FALSE)')
    from _conferencia_incremental_1243 import (
        formula_conferencia, formula_consumo_zero, formula_saldo_item, formula_saldo_itens)
    m["CH6"], m["CH7"], m["CH8"] = formula_conferencia(), formula_saldo_itens(), formula_consumo_zero()
    # Consumo zero comprovado (CH8) dá retroativo zero no ciclo vigente, em vez de "sem base".
    # A aba do método vazia só é pendência quando o zero não está comprovado.
    vazia = "IF($T$57=0,1,"
    if m["T58"].value.count(vazia) != 1:
        raise ValueError("MEMORIA_RESULTADOS!T58 fora do formato homologado.")
    m["T58"] = m["T58"].value.replace(vazia, "IF(AND($T$57=0,$CH$8<>TRUE),1,")
    detalhe = rs.parent["RESULTADOS_DETALHE"]
    for n in range(1, 5):
        for coluna, metodo in zip("BCD", ("Financeiro", "PCs", "Itens")):
            celula = m[f"{coluna}{10 + n}"]
            celula.value = f'=IF(AND($CH$8=TRUE,$B$4="{metodo}",$T$20={n}),0,{celula.value[1:]})'
        celula = detalhe[f"B{16 + n}"]
        celula.value = (f'=IF(AND(MEMORIA_RESULTADOS!$CH$8=TRUE,MEMORIA_RESULTADOS!$T$20={n}),0,'
                        f'{celula.value[1:]})')
    # Provada a posição, ela é o remanescente oficial: contratado menos consumo só do ciclo
    # vigente daria um saldo falso quando os ciclos anteriores não foram informados.
    for celula, posicao in (("B35", "ROUND(SUM($AQ$2:$AQ$200),10)"), ("C35", "$AL$12"), ("D35", "$AL$11")):
        trava = '=IF($BF$11="BLOQUEADO","",'
        if not m[celula].value.startswith(trava):
            raise ValueError(f"MEMORIA_RESULTADOS!{celula} fora do formato homologado.")
        m[celula] = f"{trava}IF($CH$7=TRUE,{posicao},{m[celula].value[len(trava):-1]}))"
    if any(m[f"CL{r}"].value is not None for r in range(1, 201)):
        raise ValueError("MEMORIA_RESULTADOS!CL ocupada.")
    m["CL1"] = "INCREMENTAL_ITENS_DIFERENCA"
    for r in range(2, 201):
        m[f"CL{r}"] = formula_saldo_item(r)
    m.column_dimensions["CL"].hidden = True
    # No método Itens, F36 compara a abertura com o contratado menos o consumo de TODOS os
    # ciclos. Partindo do último VTA formalizado, a prova é a de CL, item a item.
    h24 = rs.parent["RESULTADOS_DETALHE"]["H24"]
    if h24.value != H24_HOMOLOGADA:
        raise ValueError("RESULTADOS_DETALHE!H24 fora do formato homologado.")
    h24.value = f'=IF(AND($CH$6="OK",$B$4="Itens"),"VALIDADO",{H24_HOMOLOGADA[1:]})'.replace(
        "$CH$6", "MEMORIA_RESULTADOS!$CH$6").replace("$B$4", "MEMORIA_RESULTADOS!$B$4")
    m["CH5"] = (f'=IF(AND(ISNUMBER($B$26),{selo}="VALIDADO",OR($CH$6="INATIVO",$CH$6="OK"),$BQ$16<>"PENDENTE",$BQ$16<>"BLOQUEADO",'
                f'OR({status}="VALIDADO",{status}="VALIDADO COM RESSALVAS",'
                f'AND({status}="BASE INSUFICIENTE",OR($CH$6="OK",{identidade})))),"OFICIAL",'
                'IF(OR(ISNUMBER($B$26),ISNUMBER($CH$3)),"PRELIMINAR","INDISPONIVEL"))')
    situacao = "MEMORIA_RESULTADOS!$CH$5"
    def conforme(oficial, preliminar, indisponivel):
        return f'=IF({situacao}="OFICIAL",{oficial},IF({situacao}="PRELIMINAR","{preliminar}","{indisponivel}"))'
    rs["B8"] = conforme(f'"{VTA_OFICIAL_VALIDADO}"', VTA_PRELIMINAR_NAO_VALIDADO, VTA_INDISPONIVEL_BASE)
    rs["C14"] = conforme('"VTA validado. A formalização ainda depende das verificações documentais do Cl8us."',
                         "Valor para análise. Não use em Termo de Apostila, minuta ou DOU.",
                         "Sem VTA nesta apuração. Complete as informações indicadas acima.")
    rs.merge_cells("C14:G14")
    rs["B20"] = conforme(rs["B20"].value[1:], "(=) VTA preliminar, não validado", "(=) VTA indisponível")
    rs["D27"] = conforme(rs["D27"].value[1:], "Valor preliminar, não validado. Confira a situação da apuração.",
                         "VTA indisponível. Faltam informações para o cálculo.")
    from _conferencias_execucao import FORMULAS_MENSAGENS_1243, FORMULAS_MENSAGENS_RESULTADOS
    if rs["D32"].value != FORMULAS_MENSAGENS_RESULTADOS["D32"]:
        raise ValueError("RESULTADOS!D32 fora do formato homologado.")
    rs["D32"] = FORMULAS_MENSAGENS_1243["D32"]
    # A aba técnica repete os rótulos: também não pode chamar de oficial o que não foi validado.
    d = rs.parent["RESULTADOS_DETALHE"]
    for addr in ("A4", "A86"):
        d[addr] = conforme(d[addr].value[1:] if d[addr].value.startswith("=") else f'"{d[addr].value}"',
                           VTA_PRELIMINAR_NAO_VALIDADO, VTA_INDISPONIVEL_BASE)
    rs.row_dimensions[8].height = max(rs.row_dimensions[8].height or 0, 48)


def _quadro(ws):
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.formatting.rule import FormulaRule
    from _financeiro_pendente_1214 import FMT
    m = "MEMORIA_RESULTADOS!"
    def campo(linha, intervalo, valor, cor, formato=None):
        ws.merge_cells(f"{intervalo[0]}{linha}:{intervalo[1]}{linha}")
        c = ws[f"{intervalo[0]}{linha}"]
        c.value = valor
        c.fill = PatternFill("solid", fgColor=cor)
        c.font = Font(name="Calibri", size=11, bold=cor=="235568", color="FFFFFF" if cor=="235568" else "163A48")
        c.alignment = Alignment(vertical="center",wrap_text=True)
        if formato:
            c.number_format = formato
    campo(85,"BG",TITULO,"235568")
    ws.row_dimensions[85].height=28
    for r, (a, ref, b, ref2) in enumerate((
            ("Contrato ou base adotada","BQ39","Pagamentos informados","BQ35"),
            ("Saldo antes do reajuste","BQ36","Executado e ainda não pago","AL4"),
            ("Consumo físico","BQ30","Deduções confirmadas","AL7"),
            ("Comprometido (incluído no saldo)","AL6","Total financeiro considerado","BQ31"),
            ("Posição física","BQ34","Diferença (financeiro menos consumo)","BQ32"),
            ("Data de corte",None,"Cobertura financeira","BQ37")),86):
        for label,col,key,dest in [(a,"BC",ref,"DD"),(b,"EF",ref2,"GG")]:
            campo(r,col,label,"E0ECEE")
            source = m+key if key else "CONTROLE!B3"
            teste=f'ISNUMBER({source})' if key!="BQ37" else f'{source}<>""'
            if key in ("AL4","AL6","AL7"):
                col_ent={"AL4":"M","AL6":"P","AL7":"O"}[key]
                teste=f'AND({teste},COUNT(financeiro!{col_ent}2:{col_ent}73)>0)'
            formula=f'=IF(AND({m}BQ29<>"",{teste}),{source},"—")'
            cell = ws[f"{dest[0]}{r}"]
            cell.value = formula
            cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right")
            cell.number_format = "dd/mm/yyyy" if key in ("BQ34", None) else FMT if key != "BQ37" else "General"
        ws.row_dimensions[r].height = 35
    campo(92,"BG",f'=IF({m}BQ29="", "Consulte a conferência aplicável ao método e à referência selecionados.",{m}BQ33)',"E0ECEE")
    ws.row_dimensions[92].height=62
    ws.print_area="B1:G92"
    # C12 passa a mostrar o próprio status: a faixa âmbar homologada lê esse texto, na mesma prioridade.
    ambar=[x for cf in ws.conditional_formatting if str(cf.sqref)=="B12:G13" for x in cf.rules
           if x.formula==[AMBAR_ANTERIOR]]
    if len(ambar)!=1:
        raise ValueError("Cores da situação da apuração fora do formato esperado.")
    ambar[0].formula=[AMBAR_SITUACAO]
    regra=FormulaRule(formula=['OR($G$6="CONFERIR",$G$6="BASE INSUFICIENTE")'],
                      fill=PatternFill("solid",fgColor="FFFFEB9C",bgColor="FFFFEB9C"),font=Font(color="FF9C5700"))
    regra.priority=1+max(x.priority for cf in ws.conditional_formatting for x in cf.rules)
    ws.conditional_formatting.add("G6",regra)

