"""VTA temporal: não adotar abertura antiga somada a execução posterior.
Correção restrita ao ramo histórico Financeiro com fotografia de abertura.
Outras modalidades preservam seus próprios gates. Sem prova, fecha o VTA.
"""
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation

MARCADOR = 'VTA_REFERENCIA_SEGURA_1214'
MODO = 'Último VTA formalizado'
CENT = Decimal('0.01')
MOTIVO_T = ('VTA Financeiro: pagamento em competência alcançada pela fotografia de abertura; '
            'execução e saldo na mesma referência não comprovados. Não somar datas distintas. '
            'Confira a cobertura, a posição física e as parcelas pagas/pendentes ou a base formalizada.')
MOTIVO_P = ('C4 isolado: cadeia histórica dos preços incompleta ou divergente. '
            'Comprove C1/C2/C3 (zero explícito se não houve reajuste) e confira o preço vigente antes de formalizar.')

def _data(v):
    return v.date() if isinstance(v,datetime) else v if isinstance(v,date) else None

def _d(v):
    if not isinstance(v,(int,float,Decimal)) or isinstance(v,bool):
        raise ValueError('número não comprovado')
    d=Decimal(str(v))
    if not d.is_finite(): raise ValueError('número inválido')
    return d

def _q(v): return _d(v).quantize(CENT,rounding=ROUND_HALF_UP)

def _n(v):
    try: _d(v); return True
    except (ValueError,InvalidOperation): return False

def _sim(v): return str(v or '').strip().casefold()=='sim'

def _id(v): return str(v if v is not None else '').strip().casefold()

def _mes(d): return d.replace(day=1)

def risco_temporal(wb):
    if not all(x in wb.sheetnames for x in ('CONTROLE','parametros','MEMORIA_RESULTADOS','financeiro')):
        return False, None, None, []
    m,c,p,f=(wb[x] for x in ('MEMORIA_RESULTADOS','CONTROLE','parametros','financeiro'))
    if m['B4'].value!='Financeiro' or m['T26'].value!=0:
        return False,None,None,[]
    if c['G17'].value==MODO:
        return False,None,None,[]  # gate incremental existente
    if m['AL1'].value=='FINANCEIRO_PENDENTE_1214' and _n(m['AL2'].value) and m['AL2'].value>0:
        return False,None,None,[]  # gate de pendências existente
    ciclo=c['B2'].value
    if ciclo not in ('C1','C2','C3','C4'): return False,None,None,[]
    foto=_data(p.cell(int(ciclo[1])+2,9).value); corte=_data(c['B3'].value)
    if not foto or not corte: return False,foto,corte,[]
    linhas=[]
    for r in range(2,74):
        d=_data(f.cell(r,1).value); v=f.cell(r,3).value
        if d and d>=_mes(foto) and _n(v) and v!=0:
            linhas.append(r)
    return bool(linhas),foto,corte,linhas

def _preco_c4(wb):
    c,p,ir,h=(wb[x] for x in ('CONTROLE','parametros','itens_Remanesc','historico_VU'))
    if c['B2'].value!='C4' or not _sim(p['A6'].value) or sum(_sim(p.cell(r,1).value) for r in range(3,7))!=1:
        return {'status':'INATIVO'}
    valores=[p.cell(r,5).value for r in range(3,7)]
    historico=_sim(c['G7'].value) or any(_sim(p.cell(r,7).value) for r in range(13,16)) or any(_n(v) and v!=0 for v in valores[:3])
    if not historico: return {'status':'INATIVO'}
    if not all(_n(v) and v>-1 for v in valores): return {'status':'BLOQUEADO','motivo':MOTIVO_P,'percentuais':valores}
    # Um índice teórico de ciclo expressamente precluso não é prova de concessão.
    if 'PRECLUSO' in str(p['G5'].value or '').upper() and p['H5'].value in (None,'') and valores[2]!=0:
        return {'status':'BLOQUEADO','motivo':MOTIVO_P,'percentuais':valores}
    fatores=[]; f=Decimal(1)
    for v in valores:
        f*=Decimal(1)+_d(v); fatores.append(f)
    # Item original (nascimento C0) mantém base econômica C0 mesmo com aditivo.
    # Itens nascidos depois de C0 continuam sob as regras próprias do motor.
    pos=wb['posicao_contratual']; itens=[]; falhas=[]
    for r in range(2,201):
        item=ir.cell(r,1).value
        if item in (None,'') or pos.cell(r,25).value!=0: continue
        try:
            original=_d(ir.cell(r,3).value)
            esperado=[_q(original*f) for f in fatores]
            real=[_q(h.cell(r,k).value) for k in range(4,8)]
            itens.append({'item':str(item),'esperado':[float(v) for v in esperado],'cache':[float(v) for v in real]})
            if _id(h.cell(r,1).value)!=_id(item) or esperado!=real: falhas.append(str(item))
        except (ValueError,InvalidOperation): falhas.append(str(item))
    return {'status':'BLOQUEADO' if falhas else 'OK','motivo':MOTIVO_P if falhas else '',
            'percentuais':valores,'fator_historico':float(fatores[-1]),'itens':itens,'falhas':falhas}

def _nascido_apos_foto(wb, r, j, k, foto, corte):
    """12.37 (E6 Financeiro): abertura zero comprovada de item incluído após a fotografia.

    Mesma prova de BD6, a partir das fontes: o item não existia na fotografia
    do ciclo vigente, nasceu nele por aditivo com data efetiva entre a
    fotografia e o corte, e os movimentos do período são esses aditivos.
    """
    pos=wb['posicao_contratual']; w=wb['CICLO_EM_EXECUCAO']
    try:
        inclusao=_data(pos.cell(r,27).value)
        return (_id(pos.cell(r,1).value)==_id(w.cell(j,1).value)
                and _n(w.cell(j,2).value) and _d(w.cell(j,2).value)==0
                and _n(pos.cell(r,25).value) and int(pos.cell(r,25).value)==k
                and _n(pos.cell(r,33+k).value) and _d(pos.cell(r,33+k).value)==0
                and inclusao is not None and foto is not None and corte is not None and foto<inclusao<=corte
                and _n(w.cell(j,9).value) and _n(pos.cell(r,28+k).value)
                and _d(w.cell(j,9).value)==_d(pos.cell(r,28+k).value))
    except (ValueError,InvalidOperation,TypeError):
        return False

def auditar_referencia(wb, conferencia=None):
    # Somente estrutura oficial reconhecível; outros leitores têm seus gates.
    if not all(x in wb.sheetnames for x in ('CONTROLE','parametros','MEMORIA_RESULTADOS','financeiro','itens_Remanesc','historico_VU','posicao_contratual','aditivos')):
        return {'bloqueado':False,'temporal':{'status':'INATIVO'},'preco':{'status':'INATIVO'},'motivos':[]}
    preco=_preco_c4(wb); risco,foto,corte,linhas=risco_temporal(wb)
    temporal={'status':'INATIVO','foto':foto.isoformat() if foto else None,'corte':corte.isoformat() if corte else None,'linhas':linhas}
    if risco:
        temporal.update(status='BLOQUEADO',motivo=MOTIVO_T)
        m=wb['MEMORIA_RESULTADOS']; c=wb['CONTROLE']; conf=conferencia or {}; comp=conf.get('comparacao_consumo') or {}
        direta = m['BT1'].value == 'POSICAO_CORTE_MENSAL' and m['BT2'].value is True and c['B2'].value == 'C1'
        if m['BT1'].value == 'POSICAO_CORTE_MENSAL':
            for addr in ('BT8', 'BT14', 'BT11', 'BT6', 'CG9'):
                if m[addr].value:
                    temporal['motivo'] = str(m[addr].value)
                    if m['BT10'].value:
                        temporal['motivo'] += ' ' + str(m['BT10'].value)
                    break
        # 12.43: abertura no meio do mês com pagamentos a preços originais: a prova é o
        # contrato inteiro (igualdade ao centavo), recalculada aqui das entradas.
        contrato = False
        if m['CG1'].value == 'ABERTURA_INTERMEDIARIA_1243' and m['CG2'].value is True and foto.day != 1:
            from _conferencia_vta_financeiro import fator_base_pagamento
            contrato = fator_base_pagamento(wb, c['B2'].value, foto) == 1
        comparavel = (comp.get('disponivel') and _n(comp.get('diferenca_original'))
                      and _q(comp['diferenca_original']) == 0 and comp.get('data_abertura') == foto.isoformat()
                      and comp.get('data_posicao') == corte.isoformat() and comp.get('ciclo') == c['B2'].value)
        try:
            if not (m['BD1'].value==MARCADOR and m['BD2'].value=='ATUAL' and m['T49'].value==1
                    and conf.get('disponivel') and conf.get('fonte')=='CICLO_EM_EXECUCAO'
                    and corte and conf.get('data')==corte.isoformat() and (direta or contrato or comparavel)
                    and 'CICLO_EM_EXECUCAO' in wb.sheetnames and 'cobertura_temporal' in wb.sheetnames):
                raise ValueError('prova temporal insuficiente')
            w=wb['CICLO_EM_EXECUCAO']; ir=wb['itens_Remanesc']; h=wb['historico_VU']
            if _data(w['D5'].value)!=corte or w['C3'].value!=c['B2'].value: raise ValueError('data ou ciclo')
            total=base=qtd=Decimal(0); n=0; vistos=set(); detalhes=[]; k=int(c['B2'].value[1])+3
            # 12.36: efeito do ciclo vigente posterior ao corte — o preço vigente
            # no corte é o VU do ciclo anterior (avaliação independente das entradas).
            from _travas_temporais_1236 import _avaliar_pe
            pe=_avaliar_pe(wb,int(c['B2'].value[1]),corte)
            if pe.get('risco'): raise ValueError('efeito posterior ao corte sem valorização')
            if pe.get('ativo'): k-=1
            for r in range(2,201):
                i=ir.cell(r,1).value
                if i in (None,''): continue
                j=r+11; ident=_id(i)
                na_foto=w.cell(j,16).value==c['B2'].value and _data(w.cell(j,17).value)==foto
                if ident in vistos or _id(w.cell(j,1).value)!=ident or _id(h.cell(r,1).value)!=ident or w.cell(j,11).value!='OK' or not (na_foto or _nascido_apos_foto(wb,r,j,int(c['B2'].value[1]),foto,corte)):
                    raise ValueError('item ou referência divergente')
                vistos.add(ident); n+=1
                q,vu,original=(_d(v) for v in (w.cell(j,3).value,w.cell(j,5).value,ir.cell(r,3).value))
                if min(q,vu,original)<0 or _q(vu)!=_q(h.cell(r,k).value): raise ValueError('preço ou quantidade')
                qtd+=q; base+=q*original; total+=_q(q*vu)
                detalhes.append({'item':i,'qtd_remanescente':float(q),'valor_original':float(_q(q*original)),'valor_atualizado':float(_q(q*vu)),'ciclo':c['B2'].value,'origem':'CICLO_EM_EXECUCAO'})
            if not n or { _id(w.cell(r,1).value) for r in range(13,212) if w.cell(r,1).value not in (None,'')}!=vistos: raise ValueError('cadastro incompleto')
            pago=_q(conf['executado']); ajuste=_q(conf['ajustes']); saldo=_q(total); base=_q(base)
            if direta or contrato:
                from _abertura_intermediaria_1243 import contrato_a_precos_originais
                referencia = contrato_a_precos_originais(wb, corte)
                temporal["quadro_fiscal"] = dict(quadro_fiscal=True, fisico=float(referencia-base),
                    base_original=float(referencia), saldo_original=float(base), execucao=float(pago),
                    pago=float(pago), pendente=None, deducao=None, comprometido=None,
                    diferenca=float(pago+base-referencia), corte=corte.isoformat(),
                    cobertura=corte.isoformat(), data_referencia=corte.isoformat())
            if direta and _q(pago + base) != _q(m['B20'].value):
                raise ValueError('Execução e saldo divergem do contrato original')
            if contrato:
                from _abertura_intermediaria_1243 import contrato_a_precos_originais
                if _q(pago + base) != contrato_a_precos_originais(wb, corte):
                    raise ValueError('Execução e saldo divergem do contrato e dos movimentos')
            if _q(m['D20'].value)!=pago or _q(m['B21'].value)!=ajuste or _q(conf['saldo'])!=saldo or _q(conf['valor'])!=_q(pago+ajuste+saldo): raise ValueError('execução divergente')
            for addr,val in (('B35',_q(qtd)),('C35',base),('D35',saldo),('B26',_q(pago+ajuste+saldo))):
                if _q(m[addr].value)!=val: raise ValueError('Excel × Python divergente em '+addr)
            temporal.update(status='ATUAL',motivo='',quantidade=float(qtd),saldo_base=float(base),saldo=float(saldo),pago=float(pago),ajustes=float(ajuste),vta=float(_q(pago+ajuste+saldo)),itens=detalhes)
        except (ValueError,InvalidOperation,TypeError,KeyError): pass
    motivos=[x['motivo'] for x in (temporal,preco) if x.get('status')=='BLOQUEADO']
    return {'bloqueado':bool(motivos),'temporal':temporal,'preco':preco,'motivos':motivos}

def instalar_referencia_segura(wb):
    """Camada técnica no XLS gerado; sem editar o template binário."""
    m=wb['MEMORIA_RESULTADOS']; det=wb['RESULTADOS_DETALHE']
    if any(m[f'BD{r}'].value is not None for r in range(1,209)): raise ValueError('Área BD ocupada')
    m.column_dimensions['BD'].hidden=True; m['BD1']=MARCADOR
    foto='INDEX(parametros!$I$2:$I$6,$T$20+1)'; corte='CONTROLE!$B$3'; c='CICLO_EM_EXECUCAO!'; g='GRAFICOS!'
    mes=f'DATE(YEAR({foto}),MONTH({foto}),1)'
    janela=f'COUNTIFS(financeiro!$A$2:$A$73,">="&{mes},financeiro!$C$2:$C$73,"<>",financeiro!$C$2:$C$73,"<>0")'
    risco=f'AND($B$4="Financeiro",$T$26=0,ISNUMBER($T$26),$T$20>=1,$T$20<=4,ISNUMBER({foto}),ISNUMBER({corte}),CONTROLE!$G$17<>"{MODO}",$AL$2=0,{janela}>0)'
    jopen=f'INDEX({g}$J$60:$J$64,$T$20+1)'; fopen=f'INDEX({g}$F$60:$F$64,$T$20+1)'
    ids=c+'$A$13:$A$211'; fs=c+'$F$13:$F$211'; ps=c+'$P$13:$P$211'; qs=c+'$Q$13:$Q$211'; ks=c+'$K$13:$K$211'
    # Contar resultados não vazios, não a presença de fórmulas nas linhas.
    # As seis células reservadas deixam cada etapa verificável no Excel.
    # F65/Fabertura já demonstram a cobertura de competências: B13 só é
    # necessário quando a própria prova de cobertura o exige.
    m['BD4']=f'=SUMPRODUCT(--({ids}<>""))'
    m['BD5']='=SUMPRODUCT(--(itens_Remanesc!$A$2:$A$200<>""))'
    # T20 pode retornar texto vazio antes de definir o ciclo. Não executar
    # INDEX nessa condição; a ausência não é prova de referência.
    sem_ciclo = 'AND(NOT(ISNUMBER($T$20)),$T$20="")'
    # 12.37 (E6 Financeiro): item nascido DEPOIS da fotografia do ciclo vigente.
    # Abertura zero só com prova: sem quantidade na referência (B=0), nascimento
    # no ciclo vigente (Y), inexistente na abertura (QTD_CONTRATUAL_ABERTURA=0),
    # inclusão efetiva entre a fotografia e o corte (AA) e movimentos do período
    # (I) iguais aos aditivos posteriores à abertura. Sem isso, continua fechando.
    pcx='posicao_contratual!'
    bs=c+'$B$13:$B$211'; is_=c+'$I$13:$I$211'
    abertura_pc=f'INDEX({pcx}$AG$2:$AK$200,0,$T$20+1)'
    posterior_pc=f'INDEX({pcx}$AB$2:$AF$200,0,$T$20+1)'
    inclusao=f'{pcx}$AA$2:$AA$200'
    nasc=(f'ISNUMBER({bs})*({bs}=0)*({pcx}$A$2:$A$200={ids})*({pcx}$Y$2:$Y$200=$T$20)'
          f'*ISNUMBER({abertura_pc})*({abertura_pc}=0)*ISNUMBER({inclusao})*({inclusao}>{foto})'
          f'*({inclusao}<={corte})*ISNUMBER({is_})*ISNUMBER({posterior_pc})*({is_}={posterior_pc})')
    m['BD6']=(f'=IF({sem_ciclo},"",SUMPRODUCT(--({ids}<>""),--ISNUMBER({fs}),--({ks}="OK"),'
              f'--((({ps}=CONTROLE!$B$2)*({qs}={foto})+{nasc})>0)))')
    # A1: comparar na base econômica efetivamente paga, sem o reajuste
    # em apuração. Ciclos anteriormente formalizados (COMPUTA=Não)
    # já integram C da aba financeiro. Não presumir fator de ciclo
    # sem percentual/efeito comprovado na abertura, nem ratear mudança
    # de base dentro do intervalo de consumo.
    if any(m[f'BE{r}'].value is not None for r in range(1,202)):
        raise ValueError('Área BE ocupada')
    m['BE1']='A1_CONSUMO_BASE_PAGAMENTO_1233'
    m.column_dimensions['BE'].hidden=True
    fatores=[]
    for k in range(1,5):
        r=k+2
        marca=f'parametros!$A$${r}'.replace('$$','$')
        pct=f'parametros!$E$${r}'.replace('$$','$')
        efeito=f'parametros!$H$${r}'.replace('$$','$')
        situacao=f'parametros!$G$${r}'.replace('$$','$')
        fatores.append(
            f'IF($T$20>={k},IF({marca}="Sim",1,'
            f'IF(AND(OR({marca}="Nao",{marca}="Não"),ISNUMBER({pct}),{pct}>-1),'
            f'IF({pct}=0,1,IF(AND(ISNUMBER({efeito}),{efeito}<={foto},'
            f'NOT(ISNUMBER(SEARCH("PRECLUSO",{situacao})))),1+{pct},NA())),NA())),1)'
        )
    # Ausência de ciclo: vazio e não numérico. Ciclo conhecido com fator
    # não comprovado: preservar NA() para que BD7 nunca aceite a prova.
    m['BE201']=f'=IF({sem_ciclo},"",'+ '*'.join(fatores)+')'
    for r in range(2,201):
        d_=f'{c}$D${r+11}'; vu0=f'itens_Remanesc!$C${r}'
        m[f'BE{r}']=(f'=IF(AND(ISNUMBER({d_}),ISNUMBER({vu0})),'
                     f'IF(ISNUMBER($BE$201),{d_}*IF($BE$201=1,{vu0},ROUND({vu0}*$BE$201,2)),NA()),0)')
    dopen=f'INDEX({g}$D$60:$D$64,$T$20+1)'
    mopen=f'DATE(YEAR({dopen}),MONTH({dopen}),1)'
    ini=f'IF(DAY({dopen})=1,{mopen},EDATE({mopen},1))'
    fim=f'EDATE(DATE(YEAR({g}$D$65),MONTH({g}$D$65),1),1)'
    pago_cv=f'SUMIFS(financeiro!$C$2:$C$73,financeiro!$A$2:$A$73,">="&{ini},financeiro!$A$2:$A$73,"<"&{fim})'
    m['BD7']=(f'=IFERROR(AND(ISNUMBER({g}$J$65),ISNUMBER({jopen}),ISNUMBER({g}$F$65),ISNUMBER({fopen}),'
               f'ISNUMBER({dopen}),ISNUMBER({g}$D$65),ISNUMBER($BE$201),'
               f'ABS(ROUND(SUM($BE$2:$BE$200)-{pago_cv},2))<0.005,ABS(ROUND({g}$F$65-$D$20-$B$21,2))<0.005),FALSE)')
    m['BD8']=(f'=IFERROR(AND($W$49=1,{c}$C$3=CONTROLE!$B$2,ISNUMBER({c}$D$5),'
               f'{c}$D$5={corte},ISNUMBER({c}$A$9)),FALSE)')
    m['BD9']='=IFERROR(AND($BD$4>0,$BD$4=$BD$5,$BD$4=$BD$6),FALSE)'
    prova='AND($BD$7,$BD$8,$BD$9)'
    # IFERROR separado: arquivo incompleto em ramo não aplicável não vira bloqueio.
    m['BD2']=f'=IF($B$4<>"Financeiro","INATIVO",IFERROR(IF({risco},IF(IFERROR({prova},FALSE),"ATUAL","BLOQUEADO"),"INATIVO"),"INATIVO"))'
    escopo='AND(CONTROLE!$B$2="C4",parametros!$A$6="Sim",COUNTIF(parametros!$A$3:$A$6,"Sim")=1,OR(CONTROLE!$G$7="Sim",COUNTIF(parametros!$G$13:$G$15,"Sim")>0,COUNTIF(parametros!$E$3:$E$5,">0")>0,COUNTIF(parametros!$E$3:$E$5,"<0")>0))'
    for r in range(2,201):
        item=f'itens_Remanesc!A{r}'; orig=f'itens_Remanesc!C{r}'; prod=orig; cond=[]
        for j,col in zip(range(3,7),'DEFG'):
            prod+=f'*(1+parametros!$E${j})'; val=f'historico_VU!{col}{r}'
            cond.extend([f'ISNUMBER({val})',f'ABS({val}-ROUND({prod},2))<0.005'])
        m[f'BD{r+8}']=(f'=IFERROR(IF(OR({item}="",posicao_contratual!Y{r}<>0),"",'
                       f'IF(AND(ISNUMBER({orig}),historico_VU!A{r}={item},'+','.join(cond)+'),"OK","ERRO")),"ERRO")')
    m['BD3']=(f'=IFERROR(IF({escopo},IF(AND(COUNT(parametros!$E$3:$E$6)=4,MIN(parametros!$E$3:$E$6)>-1,'
               'NOT(AND(ISNUMBER(SEARCH("PRECLUSO",parametros!$G$5)),parametros!$H$5="",parametros!$E$5<>0)),'
               'COUNTIF($BD$10:$BD$208,"ERRO")=0),"OK","BLOQUEADO"),"INATIVO"),"BLOQUEADO")')
    def envolver(ws,addr,cond,novo):
        antigo=ws[addr].value
        if not isinstance(antigo,str) or not antigo.startswith('='): raise ValueError('Fórmula não reconhecida: '+addr)
        ws[addr]=f'=IF({cond},{novo},{antigo[1:]})'
    envolver(m,'T49','$BD$2="ATUAL"','1')
    gate='OR($BD$2="BLOQUEADO",$BD$3="BLOQUEADO")'
    envolver(m,'B26',gate,'""')
    envolver(m,'E26',gate,'"REVISE - REFERENCIA/CADEIA HISTORICA"')
    envolver(det,'B3','OR(MEMORIA_RESULTADOS!$BD$2="BLOQUEADO",MEMORIA_RESULTADOS!$BD$3="BLOQUEADO")','"REVISE"')
    envolver(m,'W52','$BD$2="ATUAL"','"POSICAO ATUAL - REFERENCIA FINANCEIRA COMPROVADA"')
