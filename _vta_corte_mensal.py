"""Reconciliação da posição atual em base original, antes do primeiro reajuste."""
from _conferencia_vta_financeiro import _formula_execucao


def instalar_corte_mensal(wb):
    m = wb["MEMORIA_RESULTADOS"]
    r = wb["RESULTADOS"]
    m.column_dimensions["BT"].hidden = True
    m["BT1"] = "POSICAO_CORTE_MENSAL"
    m["BT2"] = ('=IFERROR(AND($B$4="Financeiro",CONTROLE!$B$2="C1",$BE$201=1,'
                '$BH$2=0,$B$24="",$B$25="",N($N$263)=0,$T$48=0,$AL$2=0,'
                'SUM(financeiro!$O$2:$O$73)=0,$BD$8,$BD$9),FALSE)')
    m["BT3"] = _formula_execucao(65, False, "E", data="CONTROLE!$B$3", corte_mensal=True)
    m["BT4"] = ('=IF($BT$2,ROUND(SUMPRODUCT(CICLO_EM_EXECUCAO!$C$13:$C$211,'
                'itens_Remanesc!$C$2:$C$200),2),"")')
    m["BT5"] = '=IF($BT$2,ROUND($D$20+$BT$4-$B$20,2),"")'
    original = m["BD7"].value
    m["BD7"] = ('=IF($BT$2,IFERROR(AND(ISNUMBER($BT$3),$BT$5=0,'
                'ROUND($D$20+$B$21-$BT$3,2)=0),FALSE),' + original[1:] + ')')
    def dinheiro(ref):
        return f'"R$ "&TEXT({ref},"#.##0,00")'
    m["BT6"] = ('=IF(AND($BT$2,$BD$2="BLOQUEADO",$BT$5<>0,$BT$9=0,ISNUMBER($BT$3)),'
                '"CORREÇÃO NECESSÁRIA — VTA indisponível. Pagamentos: "&' + dinheiro("$D$20") +
                '&". Saldo físico a preços originais: "&' + dinheiro("$BT$4") +
                '&". Contrato original: "&' + dinheiro("$B$20") +
                '&". Diferença (soma menos contrato): "&' + dinheiro("$BT$5") +
                '&". Confira financeiro e CICLO_EM_EXECUCAO para a mesma data de corte. "'
                '&IF(ISNUMBER($W$50),"Valor demonstrativo pela posição atual: "&' + dinheiro("$W$50") +
                '&". ","")&"Retroativo calculado: "&' + dinheiro("$B$21") + '&". Confira antes de formalizar.","")')
    m["BT7"] = '=IFERROR(MATCH("ERRO*SUPERA DISPONIVEL*",CICLO_EM_EXECUCAO!$K$13:$K$211,0),0)'
    qtd = 'INDEX(CICLO_EM_EXECUCAO!$C$13:$C$211,$BT$7)'
    disp = '(INDEX(CICLO_EM_EXECUCAO!$B$13:$B$211,$BT$7)+INDEX(CICLO_EM_EXECUCAO!$I$13:$I$211,$BT$7))'
    m["BT8"] = ('=IF(OR($B$4<>"Financeiro",$BT$7=0),"","CORREÇÃO NECESSÁRIA — Confira o item "&'
                'INDEX(CICLO_EM_EXECUCAO!$A$13:$A$211,$BT$7)&" em CICLO_EM_EXECUCAO. Saldo informado: "&'
                + qtd + '&". Disponível após aditivos: "&' + disp +
                '&". Confira as quantidades em itens_Remanesc e os movimentos em aditivos. '
                'A posição atual não comprova o saldo para formalização.")')
    datas = 'financeiro!$A$2:$A$73'
    pagos = 'financeiro!$C$2:$C$73'
    m["BT9"] = (f'=IFERROR(_xlfn.AGGREGATE(15,6,ROW({datas})/(({datas}>EOMONTH(CONTROLE!$B$3,0))*'
                f'({pagos}<>0)*ISNUMBER({pagos})),1),0)')
    m["BT10"] = ('=IF(OR($B$4<>"Financeiro",$BT$9=0),"","ATENÇÃO — Na aba financeiro, a competência "&'
                 'TEXT(INDEX(financeiro!A:A,$BT$9),"mm/aaaa")&" tem pagamento de "&'
                 + dinheiro('INDEX(financeiro!C:C,$BT$9)') +
                 '&", posterior ao corte de "&TEXT(CONTROLE!B3,"dd/mm/aaaa")&". '
                 'O desembolso acumulado inclui o pagamento e o retroativo inclui seu reajuste aplicável. A posição demonstrativa no corte exclui ambos. Confira a competência e a data de corte.")')
    m["BT13"] = (f'=IFERROR(_xlfn.AGGREGATE(15,6,{datas}/(({datas}>=DATE(YEAR(parametros!C2),MONTH(parametros!C2),1))*'
                 f'({datas}<=CONTROLE!B3)*($AK$2:$AK$73<>"VALIDO")),1),"")')
    m["BT11"] = ('=IF(AND($BD$2="BLOQUEADO",NOT(ISNUMBER($BT$3))),'
                 '"CORREÇÃO NECESSÁRIA — VTA sem cobertura financeira comprovada. Confira as competências desde '
                 'o início do contrato em financeiro: informe R$ 0,00 em cada competência sem pagamento ou, após conferir todo o histórico, a data em financeiro!J3. "&'
                 'IF(ISNUMBER($BT$13),"Confira a competência "&TEXT($BT$13,"mm/aaaa")&". ","")&"'
                 'Se houver VTA já formalizado, confira a opção correspondente em CONTROLE.","")')
    m["BT14"] = ('=IF(AND($BT$9>0,$BD$2="BLOQUEADO"),'
                 '"CORREÇÃO NECESSÁRIA — VTA indisponível. A execução acumulada alcança competências posteriores ao saldo físico.", "")')
    m["BT12"] = ('=IF(AND(OR($BT$2,$CG$2=TRUE),$BD$2="ATUAL",ISNUMBER($B$26),$BQ$17="COMPETENCIA"),'
                 '"VALIDADO — VTA pela execução acumulada e pelo saldo físico no corte. ATENÇÃO — A fotografia de "&'
                 'TEXT($BQ$4,"dd/mm/aaaa")&" é intermediária. A comparação com a abertura é informativa.","")')
    # Lista completa dos itens com excesso, inclusive descontinuidades no cadastro.
    m.column_dimensions["BU"].hidden = True
    for linha in range(2, 201):
        pos = linha + 11
        anterior_lista = '""' if linha == 2 else f'BU{linha-1}'
        m[f"BU{linha}"] = (f'=IF(CICLO_EM_EXECUCAO!K{pos}="ERRO: REMANESCENTE SUPERA DISPONIVEL",'
                           f'{anterior_lista}&IF({anterior_lista}="","",", ")&CICLO_EM_EXECUCAO!A{pos},{anterior_lista})')
    m["BT8"] = m["BT8"].value[:-1] + '&IF(AND($B$4="Financeiro",$BT$7>0)," Itens a conferir: "&$BU$200&".",""))'
    anterior = r["C13"].value
    ref = "MEMORIA_RESULTADOS!"
    principal = anterior[1:]
    for linha in (12, 11, 6, 14, 8):
        msg = f"{ref}$BT${linha}"
        principal = f'IF({msg}<>"",{msg},{principal})'
    r["C13"] = f'={principal}&IF({ref}$BT$10<>"",CHAR(10)&{ref}$BT$10,"")'
    r.row_dimensions[13].height = max(110, r.row_dimensions[13].height or 0)
    # Sem formatação condicional própria em C13:G13: a faixa homologada
    # B12:G13 (cor pela situação em C12, sempre APURAÇÃO ou REVISE) já cobre
    # a mensagem e tem precedência sobre qualquer regra acrescentada depois.
    # BT6/BT11/BT14 exigem BD2 = BLOQUEADO (VTA vazio, H8 e C12 em REVISE,
    # vermelho); BT8 fecha BD9 (item fora de "OK") com a referência ativa;
    # BT12 (VALIDADO) exige BD2 = ATUAL. Uma faixa nova divergiria do template.
