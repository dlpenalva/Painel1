"""Conferência temporal do Financeiro com referências de abertura e atual.

Não promove o resultado durante a homologação. A cobertura confirmada na
aba cobertura_temporal é evidência do alcance dos dados, não uma presunção
de consumo físico. Sem detalhamento diário, não ratear competências.
"""
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from calendar import monthrange

from _vta_referencia_temporal import selecionar_fotografia, observar_composicao

LINHAS = tuple(range(60,66))


def _data(x):
    return x.date() if isinstance(x,datetime) else x if isinstance(x,date) else None


def _num(x):
    return isinstance(x,(int,float,Decimal)) and not isinstance(x,bool)


def valor_financeiro_comprovado(pago, fator, efeito, atualizado, delta, fator_anterior=1):
    """Recompõe o valor econômico de C/D/G e confere E/F a centavos.

    Zero explícito não exige fator ou efeito; um pagamento positivo com
    efeito inválido não se torna nominal por conveniência. Sem reajuste
    próprio (efeito "Não") vale o ``fator_anterior`` (12.14): os reajustes
    já adquiridos em ciclos anteriores computados nesta apuração. ``None``
    significa fator anterior não comprovado — resultado indisponível.
    """
    if not _num(pago):
        return None
    try:
        base=Decimal(str(pago))
        if not base.is_finite() or base<0:
            return None
        centavo=Decimal(".01")
        if base==0:
            if atualizado not in (None,"",0) or delta not in (None,"",0):
                return None
            return Decimal("0.00")
        marca=str(efeito or "").casefold()
        if marca=="sim":
            if not _num(fator) or not _num(delta):
                return None
            fat=Decimal(str(fator))
            if not fat.is_finite() or fat<=0:
                return None
            esperado=(base*fat).quantize(centavo,rounding=ROUND_HALF_UP)
        elif marca in ("nao","não"):
            if not _num(fator_anterior) or Decimal(str(fator_anterior))<=0:
                return None
            anterior=Decimal(str(fator_anterior))
            esperado=(base if anterior==1 else base*anterior).quantize(centavo,rounding=ROUND_HALF_UP)
        else:
            return None
        if not _num(atualizado):
            return None
        cache=Decimal(str(atualizado))
        if not cache.is_finite() or abs(cache-esperado)>Decimal(".005"):
            return None
        if delta not in (None,"") or marca=="sim":
            if not _num(delta):
                return None
            d=Decimal(str(delta))
            if not d.is_finite() or abs(d-(esperado-base).quantize(centavo,rounding=ROUND_HALF_UP))>Decimal(".005"):
                return None
        return esperado
    except (InvalidOperation,ValueError,TypeError):
        return None


def _mes(x):
    return x.replace(day=1)


def _proximo(x):
    return x.replace(year=x.year+(x.month==12),month=1 if x.month==12 else x.month+1)


def execucao_na_referencia(registros, inicio, foto, confirmado_ate, *, abertura, corte_mensal=False):
    """Valor econômico (E) e pago (C) na mesma data da fotografia.

    Abertura no primeiro dia: inclui apenas meses anteriores. Demais datas:
    mês integral no último dia, ou parcial comprovado por conferência até a
    própria data; se há valor no mês e a conferência abrange data posterior,
    não é possível separá-lo. Confirmação permite zeros em competências vazias,
    mas não corrige valor pago cuja atualização não foi apurada.
    """
    if not inicio or not foto or foto<inicio:
        return None
    # 12.43: o contrato pode começar em qualquer dia; a primeira competência é o
    # mês do início. A data contratual não muda e nada é rateado.
    inicio=_mes(inicio)
    limite=_mes(foto)
    ultimo=monthrange(foto.year,foto.month)[1]
    inclui_mes=not (abertura and foto.day==1)
    parcial=inclui_mes and foto.day!=ultimo
    fim=_proximo(limite) if inclui_mes else limite
    mapa={}
    for d,pago,atual in registros:
        if not d or not inicio<=d<fim:
            continue
        if d.day!=1 or d in mapa:
            return None
        mapa[d]=(pago,atual)
    e=p=Decimal(0)
    comp=inicio
    while comp<fim:
        pago,atual=mapa.get(comp,(None,None))
        if comp==limite and parcial:
            zero_explicito=_num(pago) and _num(atual) and pago==0 and atual==0
            if (not corte_mensal or (confirmado_ate and confirmado_ate > foto)) and not zero_explicito:
                if not confirmado_ate or confirmado_ate<foto:
                    return None
                if (pago not in (None,"",0) or atual not in (None,"",0)) and confirmado_ate!=foto:
                    return None
            fim_cobertura=foto
        else:
            fim_cobertura=_proximo(comp)-timedelta(days=1)
        if pago in (None,""):
            if atual not in (None,"",0) or not confirmado_ate or confirmado_ate<fim_cobertura:
                return None
            pago=atual=0
        elif not _num(pago) or not _num(atual):
            return None
        try:
            dp,da=Decimal(str(pago)),Decimal(str(atual))
            if not dp.is_finite() or not da.is_finite() or min(dp,da)<0:
                return None
        except (InvalidOperation,ValueError):
            return None
        p+=dp
        e+=da
        comp=_proximo(comp)
    return dict(pago=p.quantize(Decimal(".01"),rounding=ROUND_HALF_UP),
                atualizado=e.quantize(Decimal(".01"),rounding=ROUND_HALF_UP))


def _formulas_competencia(r):
    """Validação escalar: não aplicar DAY/ROUND a intervalos com vazios."""
    a,c,d,e,f,g=(f"financeiro!${col}${r}" for col in "ACDEFG")
    data=(f'=IFERROR(IF(ISNUMBER({a}),IF(AND(DAY({a})=1,'
          f'COUNTIF(financeiro!$A$2:$A$73,{a})=1),1,0),""),0)')
    vazios=f'AND(OR({e}="",AND(ISNUMBER({e}),{e}=0)),OR({f}="",AND(ISNUMBER({f}),{f}=0)))'
    sim=(f'IFERROR(AND({g}="Sim",ISNUMBER({d}),{d}>0,ISNUMBER({f}),'
         f'ABS(ROUND({c}*{d},2)-{e})<=0.005,ABS(ROUND({e}-{c},2)-{f})<=0.005),FALSE)')
    from _fator_anterior_preservado import expressao_fator_anterior
    anterior=expressao_fator_anterior(a,f"financeiro!$B${r}")
    # Sem reajuste próprio o valor econômico mantém o fator anterior (12.14).
    nao=(f'IFERROR(AND(OR({g}="Nao",{g}="Não"),ABS(IF({anterior}=1,ROUND({c},2),ROUND({c}*{anterior},2))-{e})<=0.005,'
         f'IF({f}="",TRUE,AND(ISNUMBER({f}),ABS(ROUND({e}-{c},2)-{f})<=0.005))),FALSE)')
    pago=(f'=IFERROR(IF({c}="",IF({vazios},"VAZIO","INVALIDO"),'
          f'IF(AND(ISNUMBER({c}),{c}>=0),IF({c}=0,IF({vazios},"VALIDO","INVALIDO"),'
          f'IF(AND(ISNUMBER({e}),{e}>=0,OR({sim},{nao})),"VALIDO","INVALIDO")),"INVALIDO")),"INVALIDO")')
    return data,pago


def _instalar_conferencia_competencias(wb):
    m=wb["MEMORIA_RESULTADOS"]
    for col,rotulo in (("AJ","FIN_DATA_COMPETENCIA_VALIDA"),("AK","FIN_VALOR_COMPETENCIA_VALIDO")):
        if any(m[f"{col}{r}"].value is not None for r in range(1,74)):
            raise ValueError(f"Área técnica {col} ocupada.")
        m[f"{col}1"]=rotulo
        m.column_dimensions[col].hidden=True
    for r in range(2,74):
        m[f"AJ{r}"],m[f"AK{r}"]=_formulas_competencia(r)


def _formula_execucao(row, abertura, coluna, *, data=None, corte_mensal=False, dispensa=None):
    """Agrega somente competências verificadas individualmente."""
    a='financeiro!$A$2:$A$73'
    c='financeiro!$C$2:$C$73'
    e='financeiro!$E$2:$E$73'
    datas='MEMORIA_RESULTADOS!$AJ$2:$AJ$73'
    valores='MEMORIA_RESULTADOS!$AK$2:$AK$73'
    inicio='DATE(YEAR(parametros!$C$2),MONTH(parametros!$C$2),1)'
    conf='cobertura_temporal!$B$13'
    d=data or f'$D{row}'
    mes=f'DATE(YEAR({d}),MONTH({d}),1)'
    fim=f'IF(DAY({d})=1,{mes},EDATE({mes},1))' if abertura else f'EDATE({mes},1)'
    parcial=f'AND(DAY({d})<>DAY(EOMONTH({d},0)),{fim}>{mes})'
    janela=f'{a},">="&{inicio},{a},"<"&{fim}'
    meses=f'12*(YEAR({fim})-YEAR({inicio}))+MONTH({fim})-MONTH({inicio})'
    data_invalida=f'COUNTIFS({janela},{datas},0)'
    erro_pago=f'COUNTIFS({janela},{valores},"INVALIDO")'
    validos=f'COUNTIFS({janela},{valores},"VALIDO")'
    fim_cob=f'IF({parcial},{d},{fim}-1)'
    cobertura=f'OR({meses}=0,{validos}={meses},AND(ISNUMBER({conf}),{conf}>={fim_cob}))'
    pagamento_mes=f'OR(SUMIF({a},{mes},{c})<>0,SUMIF({a},{mes},{e})<>0)'
    zero_explicito=f'COUNTIFS({a},{mes},{c},0,{valores},"VALIDO")=1'
    gate_parcial=f'OR(NOT({parcial}),{zero_explicito},AND(ISNUMBER({conf}),{conf}>={d},OR(NOT({pagamento_mes}),{conf}={d})))'
    gates=[f'ISNUMBER({d})',f'ISNUMBER(parametros!$C$2)',f'{d}>=parametros!$C$2',
           f'{d}<=CONTROLE!$B$3',f'{data_invalida}=0',f'{erro_pago}=0',cobertura]
    # A separação do mês parcial é dispensada onde a igualdade ao centavo entre
    # pagamentos e consumo físico até a mesma data também é exigida.
    if corte_mensal or dispensa:
        # Uma declaração posterior abrange pagamentos que podem estar depois
        # do corte na própria competência. O total mensal não separa as datas.
        gates.append(f'OR(NOT({parcial}),N({conf})<={d},NOT({pagamento_mes}))')
    if not corte_mensal:
        gates.append(f'OR({dispensa},{gate_parcial})' if dispensa else gate_parcial)
    fonte=c if coluna=="C" else e
    return '=IFERROR(IF(AND('+','.join(gates)+f'),ROUND(SUMIFS({fonte},{janela}),2),""),"")'


def comparar_consumo_financeiro(fisico, financeiro):
    """Diferença assinada, sem converter ausência em zero nem ajustar o VTA."""
    if not _num(fisico) or not _num(financeiro):
        return {"disponivel":False,"diferenca":None}
    try:
        a,b=(Decimal(str(x)) for x in (fisico,financeiro))
        if not a.is_finite() or not b.is_finite() or min(a,b)<0:
            return {"disponivel":False,"diferenca":None}
        a,b=(x.quantize(Decimal(".01"),rounding=ROUND_HALF_UP) for x in (a,b))
        return {"disponivel":True,"fisico":float(a),"financeiro":float(b),
                "diferenca":float(a-b)}
    except (InvalidOperation,ValueError,TypeError):
        return {"disponivel":False,"diferenca":None}


def fator_base_pagamento(wb, ciclo, foto):
    """Fator dos ciclos já formalizados na abertura, independente do cache.

    Se não é possível comprovar uma base de pagamento única no intervalo,
    não há prova A1. Os ciclos computados agora não integram o preço pago.
    """
    if ciclo not in ("C1","C2","C3","C4") or not isinstance(foto,date) or "parametros" not in wb.sheetnames:
        return None
    p=wb["parametros"]
    fator=Decimal(1)
    for k in range(1,int(ciclo[1])+1):
        r=k+2
        marca=str(p.cell(r,1).value or "").strip().casefold()
        if marca=="sim":
            continue
        pct=p.cell(r,5).value
        if marca not in ("nao","não") or not _num(pct):
            return None
        d=Decimal(str(pct))
        if not d.is_finite() or d<=-1:
            return None
        if d==0:
            continue
        efeito=_data(p.cell(r,8).value)
        if not efeito or efeito>foto or "PRECLUSO" in str(p.cell(r,7).value or "").upper():
            return None
        fator*=1+d
    return fator


def _comparacao_consumo(wb, abertura, atual):
    """Só compara execução do intervalo quando todas as referências estão provadas."""
    if not abertura or not atual or atual["data"]<abertura["data"]:
        return {"disponivel":False,"diferenca":None}
    ws=wb["CICLO_EM_EXECUCAO"]
    ir=wb["itens_Remanesc"] if "itens_Remanesc" in wb.sheetnames else None
    valores=[]
    originais=[]
    fator_pago=fator_base_pagamento(wb,abertura['ciclo'],abertura['data'])
    # 12.37 (E6 Financeiro): item nascido após a fotografia, com abertura zero
    # comprovada, integra o intervalo pela própria inclusão (mesma prova de BD6).
    from _vta_referencia_financeiro_segura import _nascido_apos_foto
    corte=_data(wb["CONTROLE"]["B3"].value)
    k=int(str(abertura["ciclo"])[1]) if str(abertura.get("ciclo") or "")[1:2].isdigit() else None
    for row in ws.iter_rows(min_row=13,max_row=211,min_col=1,max_col=17):
        if row[0].value in (None,""):
            continue
        f, ciclo, data=row[5].value,row[15].value,_data(row[16].value)
        if (not _num(f) or ciclo!=abertura["ciclo"] or data!=abertura["data"]):
            if not (_num(f) and k is not None
                    and _nascido_apos_foto(wb,row[0].row-11,row[0].row,k,abertura["data"],corte)):
                return {"disponivel":False,"diferenca":None}
        valores.append(Decimal(str(f)))
        # A1: preço de pagamento, sem reajuste ainda em apuração.
        vu0=ir.cell(row[0].row-11,3).value if ir is not None else None
        if ir is not None and str(ir.cell(row[0].row-11,1).value or "").strip()==str(row[0].value).strip() \
                and _num(row[3].value) and _num(vu0) and fator_pago is not None:
            preco=Decimal(str(vu0))
            if fator_pago!=1:
                preco=(preco*fator_pago).quantize(Decimal(".01"),rounding=ROUND_HALF_UP)
            originais.append(Decimal(str(row[3].value))*preco)
        else:
            ir=None  # sem prova item a item: diferença original indisponível
    if not valores:
        return {"disponivel":False,"diferenca":None}
    financeiro=(atual["executado"]+atual["ajustes"]-abertura["executado"]-abertura["ajustes"])
    r=comparar_consumo_financeiro(sum(valores,Decimal(0)),financeiro)
    if r["disponivel"]:
        r.update(data_abertura=abertura["data"].isoformat(),data_posicao=atual["data"].isoformat(),ciclo=abertura["ciclo"])
        # A chave histórica diferenca_original é mantida por compatibilidade.
        # Compara pagamentos e consumo na mesma base, incluindo somente os
        # reajustes já formalizados antes da abertura do intervalo.
        if ir is not None and originais:
            o=comparar_consumo_financeiro(sum(originais,Decimal(0)),atual["executado"]-abertura["executado"])
            if o["disponivel"]:
                r.update(fisico_original=o["fisico"],financeiro_original=o["financeiro"],
                         diferenca_original=o["diferenca"],fator_base_pagamento=float(fator_pago))
    return r


def aplicar_conferencia_financeira(wb):
    from _guia_visual_vta import _bloco,AZUL,AMBAR,CINZA,MARINHO,MOEDA
    _instalar_conferencia_competencias(wb)
    g=wb["GRAFICOS"]
    _bloco(g,"A58:J58","8. VTA Financeiro por referência — conferência em homologação",fundo=AZUL,negrito=True)
    for faixa,rot in (("A59:C59","Referência"),("D59:E59","Data"),("F59:G59","Execução atualizada"),
                      ("H59:I59","Saldo atualizado"),("J59:J59","VTA")):
        _bloco(g,faixa,rot,fundo=MARINHO,cor="FFFFFF",negrito=True)
    g.column_dimensions["J"].width=23
    g.row_dimensions[59].height=35
    sem_mov='AND(COUNTA(aditivos!$A$2:$A$200,aditivos!$B$2:$B$200,aditivos!$D$2:$D$200)=0,MEMORIA_RESULTADOS!$T$48=0,MEMORIA_RESULTADOS!$B$24="",MEMORIA_RESULTADOS!$B$25="",N(MEMORIA_RESULTADOS!$N$263)=0)'
    for r in LINHAS:
        atual=r==65
        fonte=72 if atual else 67+r-60
        _bloco(g,f"A{r}:C{r}","Posição atual" if atual else f"Abertura C{r-60}")
        _bloco(g,f"D{r}:E{r}",f'=IF(ISNUMBER(RESULTADOS!C{fonte}),RESULTADOS!C{fonte},"")').number_format="dd/mm/yyyy"
        _bloco(g,f"F{r}:G{r}",_formula_execucao(r,not atual,"E",corte_mensal=atual)).number_format=MOEDA
        _bloco(g,f"H{r}:I{r}",f'=IF(ISNUMBER(RESULTADOS!D{fonte}),RESULTADOS!D{fonte},"")').number_format=MOEDA
        valida = 'AND(MEMORIA_RESULTADOS!$W$49=1,CICLO_EM_EXECUCAO!$C$3=CONTROLE!$B$2)' if atual else f'MEMORIA_RESULTADOS!$W${41+r-60}=1'
        g[f"J{r}"]=f'=IF(AND(MEMORIA_RESULTADOS!$B$4="Financeiro",{sem_mov},{valida},ISNUMBER(F{r}),ISNUMBER(H{r})),ROUND(F{r}+H{r},2),"")'
        g[f"J{r}"].number_format=MOEDA
        g.row_dimensions[r].height=24
    _bloco(g,"A66:F66","Referência preferencial do ciclo vigente",fundo=CINZA,negrito=True)
    # Uma abertura de ciclo anterior é histórico comparativo: não é possível
    # representar o VTA vigente sem incorporar movimentos e reajustes seguintes.
    atual='AND(ISNUMBER(J65),MEMORIA_RESULTADOS!$W$49=1,CICLO_EM_EXECUCAO!$C$3=CONTROLE!$B$2)'
    abertura='INDEX($J$60:$J$64,MATCH(CONTROLE!$B$2,parametros!$B$2:$B$6,0))'
    _bloco(g,"G66:J66",f'=IFERROR(IF({atual},J65,IF(ISNUMBER({abertura}),{abertura},"")),"")',fundo=CINZA,negrito=True).number_format=MOEDA
    _bloco(g,"A67:J67",f'=IF(NOT(ISNUMBER(G66)),"BASE INSUFICIENTE: confira a cobertura financeira, a fotografia do ciclo e movimentos. Uma abertura anterior não substitui o VTA vigente sem reconstrução.",IF({atual},"Prévia: execução financeira atualizada até a posição em CICLO_EM_EXECUCAO + saldo na mesma data.","Prévia: execução financeira anterior à abertura de "&CONTROLE!$B$2&" + saldo naquela referência."))',fundo=AMBAR)
    # A diferença física/financeira é informativa, nunca parcela adicional do VTA.
    idx='MATCH(CONTROLE!$B$2,parametros!$B$2:$B$6,0)'
    abertura_data=f'INDEX($D$60:$D$64,{idx})'
    abertura_exec=f'INDEX($F$60:$F$64,{idx})'
    ids='CICLO_EM_EXECUCAO!$A$13:$A$211'
    fs='CICLO_EM_EXECUCAO!$F$13:$F$211'
    ps='CICLO_EM_EXECUCAO!$P$13:$P$211'
    qs='CICLO_EM_EXECUCAO!$Q$13:$Q$211'
    n=f'COUNTIF({ids},"<>")'
    comp=f'AND(ISNUMBER(J65),ISNUMBER({abertura}),D65>={abertura_data},{n}>0,SUMPRODUCT(--({ids}<>""),--ISNUMBER({fs}),--({ps}=CONTROLE!$B$2),--({qs}={abertura_data}))={n},F65>={abertura_exec})'
    fin=f'ROUND(F65-{abertura_exec},2)'
    fis=f'ROUND(SUM({fs}),2)'
    g["A67"].value += (f'&IFERROR(IF({comp}," Consumo físico: R$ "&TEXT({fis},"#,##0.00")'
                       f'&"; execução financeira: R$ "&TEXT({fin},"#,##0.00")'
                       f'&"; diferença físico menos financeiro: R$ "&TEXT(ROUND({fis}-{fin},2),"#,##0.00")'
                       '&". Diferença não é ajuste do VTA; confira as fontes.",""),"")')
    g.row_dimensions[67].height=90
    g.print_area="A1:J67"


def ler_conferencia_financeira(wb):
    from _guia_visual_vta import aba_graficos
    from _vta_financeiro_sem_graficos import MARCADOR as SEM_GRAFICOS, CELULA_PREFERENCIAL
    g=aba_graficos(wb)
    if "MEMORIA_RESULTADOS" not in wb.sheetnames:
        return {}
    m=wb["MEMORIA_RESULTADOS"]
    # 12.42: com o espelho BV:BZ, a referência oficial não lê a prévia de GRAFICOS.
    # Coletas anteriores mantêm a conferência pelo G66 (sem GRAFICOS, indisponível).
    sem_graficos=m["BV1"].value==SEM_GRAFICOS
    if (g is None and not sem_graficos) or m["B4"].value!="Financeiro":
        return {}
    c=wb["CONTROLE"]
    p=wb["parametros"]
    f=wb["financeiro"]
    a=wb["aditivos"]
    movimentos=bool(any(a.cell(r,k).value not in (None,"") for r in range(2,201) for k in (1,2,4)) or m["B24"].value not in (None,"") or m["B25"].value not in (None,"") or m["T48"].value!=0 or m["N263"].value!=0)
    # Comparar as bases econômicas não requer transformar os movimentos
    # em um segundo VTA. O bloqueio da composição não apaga a evidência.
    inicio=_data(p["C2"].value)
    corte=_data(c["B3"].value)
    from _confirmacao_cobertura_1243 import data_confirmada
    conf=data_confirmada(wb)
    regs=[]
    from _fator_anterior_preservado import fatores_da_apuracao, fator_anterior
    base_fatores=fatores_da_apuracao(wb)
    for r in range(2,74):
        d,pago,fator,atualizado,delta,efeito=(f.cell(r,k).value for k in (1,3,4,5,6,7))
        if pago in (None,""):
            considerado=None if atualizado in (None,"",0) and delta in (None,"",0) else "inconsistente"
        else:
            considerado=valor_financeiro_comprovado(pago,fator,efeito,atualizado,delta,fator_anterior(base_fatores,d,f.cell(r,2).value))
        regs.append((_data(d),pago,considerado))
    rs=wb["RESULTADOS"]
    ciclo=c["B2"].value
    pos=[]
    atual=None
    detalhes=[]
    for r in LINHAS:
        corrente=r==65
        n=r-60
        origem=72 if corrente else 67+n
        d=_data(rs.cell(origem,3).value)
        saldo=rs.cell(origem,4).value
        execucao=execucao_na_referencia(regs,inicio,d,conf,abertura=not corrente,corte_mensal=corrente) if corte and d and d<=corte else None
        valida_foto=(m["W49"].value==1 and "CICLO_EM_EXECUCAO" in wb.sheetnames and wb["CICLO_EM_EXECUCAO"]["C3"].value==ciclo) if corrente else m.cell(41+n,23).value==1
        if not valida_foto or not _num(saldo) or execucao is None:
            detalhes.append({"referencia":"atual" if corrente else f"C{n}","valor":None})
            continue
        item=dict(data=d,ciclo=ciclo if corrente else f"C{n}",saldo=saldo,executado=execucao["pago"],
                  ajustes=execucao["atualizado"]-execucao["pago"],movimentos=0,
                  completa=True,execucao_compativel=True)
        detalhes.append({"referencia":"atual" if corrente else f"C{n}","valor":float(execucao["atualizado"]+Decimal(str(saldo))),
                         "execucao":float(execucao["atualizado"])})  # R2 (12.37): fotografias
        if corrente:
            atual=item
        elif item["ciclo"]==ciclo:
            pos.append(item)
    r=selecionar_fotografia(metodo="Financeiro",corte=corte,atual=atual,aberturas=pos)
    prova_mov=None
    if movimentos:
        # 12.36: aditivos comprovados na posição atual (prova independente +
        # BH3) mantêm a referência da posição; qualquer outra combinação de
        # movimentos/ajustes continua sem conferência promovível.
        from _financeiro_aditivos_1236 import prova_financeiro_aditivos
        prova_mov=prova_financeiro_aditivos(wb)
        if not (prova_mov["provado"] and r.get("disponivel") and r.get("fonte")=="CICLO_EM_EXECUCAO"):
            r={"disponivel":False,"valor":None,"motivo":"Aditivos e ajustes requerem validação específica da composição; a comparação das execuções permanece informativa.",
               "prova_aditivos":prova_mov}
            detalhes=[]
    if r.get("disponivel"):
        if m["BT1"].value == "POSICAO_CORTE_MENSAL" and m["BT2"].value is True and atual:
            # Cache da execução no corte e saldo da fonte física. A prévia gráfica
            # de abertura não participa desta reconciliação.
            execucao_corte = m["BT3"].value
            saldo_corte = wb["CICLO_EM_EXECUCAO"]["A9"].value
            cache = (Decimal(str(execucao_corte)) + Decimal(str(saldo_corte))
                     if _num(execucao_corte) and _num(saldo_corte) else None)
        else:
            preferencial=m[CELULA_PREFERENCIAL].value if sem_graficos else g["G66"].value
            cache=preferencial if prova_mov is None else m["BH5"].value
        if not _num(cache) or abs(Decimal(str(cache))-r["valor"])>Decimal(".005"):
            r={"disponivel":False,"valor":None,"motivo":"Conferência Excel × Python divergente ou cache ausente."}
    r["observacao"]=observar_composicao(r)
    r["referencias"]=detalhes
    r["comparacao_consumo"]=_comparacao_consumo(wb,pos[0] if pos else None,atual)
    r["oficial"]=False
    return {k:float(v) if isinstance(v,Decimal) else v for k,v in r.items()}
