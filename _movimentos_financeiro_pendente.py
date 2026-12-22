"""Eventos quantitativos já contidos no saldo e ajustes monetários explícitos.

A quantidade é aferida por item e intervalo; um aditivo não é outra parcela
do VTA se já alterou a posição. Ajustes monetários autorizados e complementos
só entram uma vez, sob confirmação expressa de não sobreposição.
"""
from datetime import date,datetime
from decimal import Decimal
from _classificacao_economica import moeda


def _data(v):
    return v.date() if isinstance(v,datetime) else v if isinstance(v,date) else None


def _vazio(v):
    return v in (None,"")


def _id(v):
    return str(v or "").strip().casefold()




def instalar_movimentos(wb):
    from openpyxl.styles import Alignment,PatternFill,Protection
    from openpyxl.worksheet.datavalidation import DataValidation
    m=wb["MEMORIA_RESULTADOS"]; f=wb["financeiro"]
    for col in ("AO","AP"):
        if any(m[f"{col}{r}"].value is not None for r in range(1,201)):
            raise ValueError("Área de movimentos ocupada: "+col)
        m.column_dimensions[col].hidden=True
    m["AO1"]="FIN_ADITIVO_VALIDO"
    m["AP1"]="FIN_MOVIMENTO_POR_ITEM_VALIDO"
    for r in range(2,201):
        a,b,c,d,e,j,l,n,o=[f"aditivos!${col}${r}" for col in "ABCDEJLNO"]
        # Testar valores, não COUNTA: fórmulas que exibem vazio não são aditivos.
        ativo=f'OR({a}<>"",{b}<>"",{d}<>"",{e}<>"",aditivos!F{r}<>"",aditivos!G{r}<>"",aditivos!H{r}<>"",aditivos!M{r}<>"")'
        tipo=f'LEFT(UPPER({d}),3)="ACR"'
        sup=f'OR(LEFT(UPPER({d}),4)="SUPR",LEFT(UPPER({d}),4)="DECR")'
        esperado=f'IF({tipo},ROUND(ABS({e}),2),ROUND(-ABS({e}),2))'
        gates=f'AND({a}<>"",COUNTIF(itens_Remanesc!$A$2:$A$200,{a})=1,ISNUMBER({b}),{b}>=parametros!$C$2,OR({tipo},{sup}),ISNUMBER({e}),{e}<>0,ISNUMBER({n}),{n}={esperado},ISNUMBER({j}),{j}>=0,ISNUMBER({l}),ABS({l}-ROUND({n}*{j},2))<=0.005,{o}="OK")'
        m[f"AO{r}"]=f'=IFERROR(IF({ativo},IF({gates},1,"INVALIDO"),""),"INVALIDO")'
        k=r+11
        ident=f'itens_Remanesc!A{r}'
        ref=f'CICLO_EM_EXECUCAO!Q{k}'
        soma=f'SUMIFS(aditivos!$N$2:$N$200,aditivos!$A$2:$A$200,{ident},aditivos!$B$2:$B$200,">"&{ref},aditivos!$B$2:$B$200,"<="&CICLO_EM_EXECUCAO!$D$5)'
        m[f"AP{r}"]=(f'=IFERROR(IF({ident}="","",IF(AND(CICLO_EM_EXECUCAO!A{k}={ident},ISNUMBER({ref}),{ref}<=CICLO_EM_EXECUCAO!$D$5,'
                      f'ISNUMBER(CICLO_EM_EXECUCAO!I{k}),ABS(ROUND({soma},2)-CICLO_EM_EXECUCAO!I{k})<=0.005),1,"INVALIDO")),"INVALIDO")')
    if any(f.cell(77,k).value is not None for k in range(13,19)):
        raise ValueError("Área de confirmação de movimentos ocupada.")
    f.merge_cells("M77:Q77")
    f["M77"]="Se houver aditivos ou ajustes: confirmo que os movimentos quantitativos já integram a posição e que ajustes/complementos monetários autorizados não estão no pago, no pendente ou no saldo."
    f["M77"].alignment=Alignment(wrap_text=True,vertical="center")
    f["R77"].fill=PatternFill("solid",fgColor="FFF2CC")
    f["R77"].protection=Protection(locked=False)
    f.row_dimensions[77].height=50
    dv=DataValidation(type="list",formula1='"Sim,Nao"',allow_blank=True,showErrorMessage=True,errorStyle="stop")
    f.add_data_validation(dv); dv.add("R77")
    m["AL14"]='=IF(ISNUMBER(B24),ROUND(B24,2),0)'
    m["AL15"]='=ROUND(N(N263),2)'
    m["AL16"]='=ROUND(SUMIFS(aditivos!$L$2:$L$200,aditivos!$B$2:$B$200,"<="&CONTROLE!$B$3),2)'
    det="RESULTADOS_DETALHE!"
    linhas=(44,46,47,48,49,50)
    provas=[f'OR(COUNTA({det}C{r}:G{r})=0,AND({det}H{r}="VALIDADO",ISNUMBER({det}C{r}),ABS({det}C{r}-ROUND({det}C{r},2))<0.00000001))' for r in linhas]
    confirmado='OR(AND(COUNT($AO$2:$AO$200)=0,COUNTA(RESULTADOS_DETALHE!C44:G44,RESULTADOS_DETALHE!C46:G50)=0),financeiro!$R$77="Sim")'
    m["AL17"]='=IFERROR(IF(AND('+confirmado+','+','.join(provas)+',COUNTA(RESULTADOS_DETALHE!C43:G43,RESULTADOS_DETALHE!C45:G45)=0,B25="",OR(B24="",ISNUMBER(B24)),ISNUMBER(N263)),1,0),0)'
    m["AL18"]='=IFERROR(IF(AND(COUNTIF($AO$2:$AO$200,"INVALIDO")=0,COUNTIF($AP$2:$AP$200,"INVALIDO")=0,COUNTIF($AP$2:$AP$200,1)=COUNTIF(itens_Remanesc!$A$2:$A$200,"<>")),1,0),0)'


def ler_movimentos(wb,pos,corte):
    """Reconstituir deltas e ajustes a partir dos dados brutos, não do total."""
    m=wb["MEMORIA_RESULTADOS"]; a=wb["aditivos"]; f=wb["financeiro"]
    eventos=ler_eventos_quantitativos(wb,pos,corte)
    det=wb["RESULTADOS_DETALHE"] if "RESULTADOS_DETALHE" in wb.sheetnames else None
    ajustes={}
    if det is not None:
        for r in (43,44,45,46,47,48,49,50):
            v=[det[f"{c}{r}"].value for c in "CDEFG"]
            if all(_vazio(x) for x in v):
                continue
            if r in (43,45):
                raise ValueError("Retroativo manual substitutivo ou VTA substitutivo exige avaliação própria; não misturar com as parcelas automáticas.")
            valor,just,respons,data,aplicar=v
            n=moeda(valor)
            if (not just or not respons or not _data(data) or aplicar!="Sim"
                    or det[f"H{r}"].value!="VALIDADO" or Decimal(str(valor))!=n or (r>=46 and n<0)):
                raise ValueError(f"Ajuste monetário não comprovado na linha {r}.")
            ajustes[r]=n
    manual=ajustes.get(44,Decimal(0))
    complemento=sum((v for r,v in ajustes.items() if r>=46),Decimal(0))
    if (eventos or ajustes) and f["R77"].value!="Sim":
        raise ValueError("Confirme a abrangência dos aditivos e ajustes na célula financeiro!R77.")
    if not _vazio(m["B25"].value):
        raise ValueError("VTA manual substitutivo não é composição automática.")
    if moeda(0 if _vazio(m["B24"].value) else m["B24"].value)!=manual or moeda(m["N263"].value)!=complemento:
        raise ValueError("Ajustes manuais divergem dos registros autorizados.")
    valor_ref=sum((x["valor"] for x in eventos if x["data"]<=corte),Decimal(0))
    if m["AO1"].value=="FIN_ADITIVO_VALIDO":
        if m["AL17"].value!=1 or m["AL18"].value!=1:
            raise ValueError("Prova Excel dos movimentos não demonstrada.")
        for addr,v in (("AL14",manual),("AL15",complemento),("AL16",valor_ref)):
            if moeda(m[addr].value)!=v:
                raise ValueError("Conferência de movimentos divergente em "+addr)
    elif eventos or ajustes:
        raise ValueError("Regere a Coleta com a nova memória de movimentos.")
    return dict(ajuste_vta=float(manual),complemento_historico=float(complemento),
                aditivos_refletidos=float(valor_ref),movimentos_liquidos=float(manual+complemento),
                quantidade_aditivos=len(eventos))


def ler_eventos_quantitativos(wb,pos,corte):
    """Valida somente a abrangência física; não classifica pagamentos ou ajustes."""
    m=wb["MEMORIA_RESULTADOS"]; a=wb["aditivos"]
    from _precisao_quantidades import casas_quantidade, quantidade
    casas=casas_quantidade(wb); eventos=[]
    por_item={_id(x.get("item")):x for x in pos.get("itens") or []}
    for r in range(2,201):
        vals=[a[f"{c}{r}"].value for c in "ABDEFGHM"]
        if all(_vazio(v) for v in vals):
            continue
        item,data,tipo,q=vals[:4]; data=_data(data)
        tipo=str(tipo or "").upper()
        if not _id(item) or _id(item) not in por_item or not data or not tipo.startswith(("ACR","SUPR","DECR")):
            raise ValueError(f"Aditivo na linha {r} sem item, data ou tipo válido.")
        if data<_data(wb["parametros"]["C2"].value):
            raise ValueError(f"Aditivo anterior ao contrato na linha {r}.")
        delta=abs(quantidade(q,casas))*(1 if tipo.startswith("ACR") else -1)
        vu=moeda(a[f"J{r}"].value); valor=moeda(delta*vu)
        if not delta or vu<0 or a[f"O{r}"].value!="OK" or quantidade(a[f"N{r}"].value,casas)!=delta or moeda(a[f"L{r}"].value)!=valor:
            raise ValueError(f"Aditivo sem comprovação quantitativa e monetária na linha {r}.")
        eventos.append(dict(linha=r,item=_id(item),data=data,delta=delta,valor=valor))
    for ident,item in por_item.items():
        ref=_data(item.get("data_referencia"))
        if eventos or m["AO1"].value=="FIN_ADITIVO_VALIDO":
            foto=_data(pos.get("data_posicao"))
            if not ref or not foto or ref>foto:
                raise ValueError("Referência física por item não comprovada.")
            delta=sum((x["delta"] for x in eventos if x["item"]==ident and ref<x["data"]<=foto),Decimal(0))
            if quantidade(item.get("alteracoes_liquidas_periodo"),casas)!=delta:
                raise ValueError("Movimentos do item divergem da posição declarada: "+ident)
    return eventos
