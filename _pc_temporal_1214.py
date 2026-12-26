"""Reconstrução PC explícita: posição e execução física no mesmo corte.
Não usa pagamento para estimar quantidade nem altera o histórico por PC.
"""
from decimal import Decimal
from _saldo_financeiro_temporal import _data, _id, _numero_exato
from _classificacao_economica import moeda

def instalar_pc_temporal(wb):
    from openpyxl.styles import Protection
    m=wb["MEMORIA_RESULTADOS"]; d=wb["RESULTADOS_DETALHE"]
    if any(m[f"AY{r}"].value is not None for r in range(1,203)):
        raise ValueError("Área de memória PC temporal ocupada.")
    m.column_dimensions["AY"].hidden=True
    m["AY1"]="PC_EXECUCAO_FISICA_NO_CORTE"
    foto='INDEX(parametros!$I$2:$I$6,MATCH(CONTROLE!$B$2,parametros!$B$2:$B$6,0))'
    for r in range(2,201):
        k=r+11
        ident=f'itens_Remanesc!A{r}'
        cons=f'CICLO_EM_EXECUCAO!D{k}'
        vu=f'CICLO_EM_EXECUCAO!E{k}'
        extra=f'itens_Remanesc!BO{r}'
        cond=(f'AND(CICLO_EM_EXECUCAO!A{k}={ident},CICLO_EM_EXECUCAO!P{k}=CONTROLE!$B$2,'
              f'CICLO_EM_EXECUCAO!Q{k}={foto},ISNUMBER({cons}),{cons}>=0,'
              f'ISNUMBER({vu}),{vu}>=0,ISNUMBER({extra}),{extra}>=0,ISNUMBER(AQ{r}))')
        m[f"AY{r}"]=f'=IFERROR(IF({ident}="","",IF({cond},ROUND(({cons}+{extra})*{vu},2),"INVALIDO")),"INVALIDO")'
    ativo='AND($B$4="PCs",CONTROLE!$G$29="Sim")'
    n='COUNTIF(itens_Remanesc!$A$2:$A$200,"<>")'
    gates=('$W$49=1,ISNUMBER($T$26),$T$26=0,$T$48=0,$T$58<>1,$AL$18=1,$AL$19=1,'
           'ISNUMBER(CICLO_EM_EXECUCAO!$D$5),ISNUMBER(CICLO_EM_EXECUCAO!$H$3),'
           'ISNUMBER(CONTROLE!$B$3),CICLO_EM_EXECUCAO!$C$3=CONTROLE!$B$2,'
           'CICLO_EM_EXECUCAO!$D$5<CONTROLE!$B$3,CONTROLE!$B$3<=CICLO_EM_EXECUCAO!$H$3,'
           'COUNTIFS(aditivos!$A$2:$A$200,"<>",aditivos!$B$2:$B$200,">"&CONTROLE!$B$3)=0,'
           f'ISNUMBER({foto}),{foto}>0,{n}>0,COUNT($AY$2:$AY$200)={n}')
    m["AY202"]=f'=IF({ativo},IFERROR(IF(AND({gates}),"OK","REVISAR"),"REVISAR"),"INATIVO")'
    m["AY201"]='=IF(AY202="OK",ROUND(SUM(AY2:AY200),2),"")'
    for r in range(1,203):
        m[f"AY{r}"].protection=Protection(locked=True)
    def envolve(addr,cond,expr):
        old=m[addr].value
        if not isinstance(old,str) or not old.startswith("="):
            raise ValueError("Fórmula PC não reconhecida: "+addr)
        m[addr]=f'=IF({cond},{expr},{old[1:]})'
    envolve("T49",ativo,'IF($AY$202="OK",1,0)')
    selecionado=f'AND({ativo},$T$49=1)'
    for addr,expr in (("T50","$AY$201"),("T51","$AL$11"),("T52","$AL$13"),("T53","$AL$12")):
        envolve(addr,selecionado,expr)
    invalido=f'AND({ativo},$AY$202<>"OK")'
    envolve("T25",invalido,'"CALCULO MANUAL REQUERIDO"')
    envolve("T40",invalido,'""')
    trecho='IFERROR(SUM(INDIRECT("CICLO_EM_EXECUCAO!G13:G211")),0)'
    old=m["W50"].value
    if old.count(trecho)!=1:
        raise ValueError("Conferência W50 fora da forma conhecida.")
    m["W50"]=old.replace(trecho,f'IF({selecionado},$T$51,{trecho})')
    d["A39"]='=IF(AND(MEMORIA_RESULTADOS!$B$4="PCs",CONTROLE!$G$29="Sim",MEMORIA_RESULTADOS!$AY$202="OK"),"Posição física reconstruída no corte; execução anterior por PC e potencial separados.",'+d["A39"].value[1:]+')'
    d["B3"]='=IF(MEMORIA_RESULTADOS!$AY$202="REVISAR","REVISE",'+d["B3"].value[1:]+')'

def apurar_execucao_pc_temporal(pos,detalhes,abertura,ciclo):
    mapa={_id(x.get("item")):x for x in pos.get("itens") or []}
    if not mapa or len(mapa)!=len(pos.get("itens") or []) or len(mapa)!=len(detalhes):
        raise ValueError("Itens da execução física incompletos.")
    valores={}
    for d in detalhes:
        ident=_id(d["item"]); item=mapa.pop(ident,None)
        if not item or not abertura or _data(item.get("data_referencia"))!=abertura or item.get("ciclo_referencia")!=ciclo:
            raise ValueError("Referência física diferente da abertura do ciclo.")
        cons=_numero_exato(item.get("quantidade_consumida"))
        extra=_numero_exato(d["consumo_intervalo"])
        vu=_numero_exato(item.get("vu_atualizado"))
        if min(cons,extra,vu)<0:
            raise ValueError("Quantidade ou preço inválido.")
        valores[ident]=moeda((cons+extra)*vu)
    return valores

def comprovar_pc_temporal(wb,pos,res,corte,eventos):
    from _precisao_quantidades import casas_quantidade
    m=wb["MEMORIA_RESULTADOS"]; c=wb["CONTROLE"]
    ciclo=c["B2"].value
    if ciclo not in ("C0","C1","C2","C3","C4") or m["T26"].value!=0 or m["W49"].value!=1 or m["T58"].value==1 or any(x["data"]>corte for x in eventos):
        raise ValueError("PC temporal exige abertura completa e movimentos até o corte.")
    abertura=_data(wb["parametros"].cell(int(ciclo[1])+2,9).value)
    valores=apurar_execucao_pc_temporal(pos,res["itens"],abertura,ciclo)
    soma=sum(valores.values(),Decimal(0))
    for r in range(2,201):
        ident=_id(wb["itens_Remanesc"][f"A{r}"].value)
        if ident and moeda(m[f"AY{r}"].value)!=valores[ident]:
            raise ValueError("Execução no corte divergente por item.")
    provas={"AY201":soma,"T50":soma,"T51":res["saldo"],"T53":res["saldo_base"]}
    if m["AY202"].value!="OK" or m["T49"].value!=1 or any(moeda(m[k].value)!=moeda(v) for k,v in provas.items()):
        raise ValueError("Composição PC temporal não confirmada no Excel.")
    if abs(_numero_exato(m["T52"].value)-_numero_exato(res["quantidade"]))>Decimal(".00005" if casas_quantidade(wb)==2 else ".0000001"):
        raise ValueError("Quantidade PC no corte divergente.")
    return dict(pc_aplicavel=True,execucao_fisica_atualizada=float(soma))
