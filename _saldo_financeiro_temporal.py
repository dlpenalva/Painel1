"""Saldo ao corte a partir de fotografia anterior e movimentos comprovados.
Não estima consumo com base em pagamento, diferença monetária ou dias.
"""
from datetime import date,datetime
from decimal import Decimal,InvalidOperation,ROUND_HALF_UP
from _classificacao_economica import moeda

def _data(v):
    return v.date() if isinstance(v,datetime) else v if isinstance(v,date) else None

def _id(v):
    return str(v or "").strip().casefold()

def _numero_exato(v):
    if not isinstance(v,(int,float,Decimal)) or isinstance(v,bool):
        raise ValueError("Quantidade ou preço ausente.")
    d=Decimal(str(v))
    if not d.is_finite():
        raise ValueError("Quantidade ou preço inválido.")
    return d

def instalar_saldo_temporal(wb):
    from openpyxl.styles import Alignment,Font,PatternFill,Protection
    from openpyxl.worksheet.datavalidation import DataValidation
    ir=wb["itens_Remanesc"]; m=wb["MEMORIA_RESULTADOS"]; f=wb["financeiro"]
    for col in ("AQ","AR","AS"):
        if any(m[f"{col}{r}"].value is not None for r in range(1,201)):
            raise ValueError("Memória temporal ocupada: "+col)
        m.column_dimensions[col].hidden=True
    if any(ir[f"BO{r}"].value is not None for r in range(1,201)):
        raise ValueError("Área de consumo entre posição e corte ocupada.")
    ir["BO1"]="CONSUMO ENTRE POSIÇÃO E CORTE (todos os métodos)"
    ir["BO1"].font=Font(name="Calibri",bold=True,color="25465C")
    ir["BO1"].fill=PatternFill("solid",fgColor="DCE8F6")
    ir["BO1"].alignment=Alignment(wrap_text=True,vertical="center")
    ir.column_dimensions["BO"].width=25
    ir.column_dimensions["BO"].hidden=False
    dv=DataValidation(type="decimal",operator="greaterThanOrEqual",formula1="0",allow_blank=True,showErrorMessage=True,showInputMessage=True,errorStyle="stop")
    dv.promptTitle="Consumo comprovado"
    dv.prompt="Quantidade efetivamente executada após a fotografia atual e até o corte. Zero explícito se não houve. Não use pagamentos."
    ir.add_data_validation(dv);dv.add("BO2:BO200")
    for r in range(2,201):
        c=ir[f"BO{r}"]; c.protection=Protection(locked=False)
        c.fill=PatternFill("solid",fgColor="FFF2CC");c.number_format="#,##0.00"
    if any(f.cell(78,k).value is not None for k in range(13,19)):
        raise ValueError("Área de confirmação temporal ocupada.")
    f.merge_cells("M78:Q78")
    f["M78"]="Posição anterior ao corte: confirmo o consumo efetivo por item em BO de itens_Remanesc, inclusive zeros, e os aditivos no intervalo; sem alteração de preços não cadastrada."
    f["M78"].alignment=Alignment(wrap_text=True,vertical="center")
    f["R78"].protection=Protection(locked=False);f["R78"].fill=PatternFill("solid",fgColor="FFF2CC")
    f.row_dimensions[78].height=48
    dv=DataValidation(type="list",formula1='"Sim,Nao"',allow_blank=True,showErrorMessage=True,errorStyle="stop")
    f.add_data_validation(dv);dv.add("R78")
    c=wb["CONTROLE"]
    if any(x.value is not None or any(x.coordinate in r for r in c.merged_cells.ranges)
           or any(x.coordinate in dv for dv in c.data_validations.dataValidation)
           for row in c.iter_rows(min_row=29,max_row=29,min_col=1,max_col=8) for x in row):
        raise ValueError("Área de confirmação temporal comum ocupada.")
    c.merge_cells("A29:F29");c.merge_cells("G29:H29")
    c["A29"]="PCs/Itens: confirmo o consumo efetivo em BO entre a fotografia atual e o corte e os movimentos do período, sem alteração de preços não cadastrada. Conferência quantitativa."
    c["A29"].alignment=Alignment(wrap_text=True,vertical="center")
    c["G29"].protection=Protection(locked=False);c["G29"].fill=PatternFill("solid",fgColor="FFF2CC")
    c.row_dimensions[29].height=50
    dv=DataValidation(type="list",formula1='"Sim,Nao"',allow_blank=True,showErrorMessage=True,errorStyle="stop")
    c.add_data_validation(dv);dv.add("G29")
    m["AQ1"]="FIN_QTD_NO_CORTE"
    m["AR1"]="FIN_SALDO_BASE_NO_CORTE"
    m["AS1"]="FIN_SALDO_ATUALIZADO_NO_CORTE"
    foto='CICLO_EM_EXECUCAO!$D$5';corte='CONTROLE!$B$3'
    for r in range(2,201):
        k=r+11; ident=f'itens_Remanesc!A{r}'
        q=f'CICLO_EM_EXECUCAO!C{k}'; cons=f'itens_Remanesc!BO{r}'
        mov=f'SUMIFS(aditivos!$N$2:$N$200,aditivos!$A$2:$A$200,{ident},aditivos!$B$2:$B$200,">"&{foto},aditivos!$B$2:$B$200,"<="&{corte})'
        novo=f'ROUND({q}+{mov}-{cons},2)'
        confirmacao='IF($B$4="Financeiro",financeiro!$R$78="Sim",AND(OR($B$4="PCs",$B$4="Itens"),CONTROLE!$G$29="Sim"))'
        recon=f'AND({confirmacao},ISNUMBER({cons}),{cons}>=0,ABS({cons}-ROUND({cons},2))<0.00000001,{novo}>=0)'
        mesma=f'IF({cons}="",{q},"INVALIDO")'
        m[f"AQ{r}"]=f'=IFERROR(IF({ident}="","",IF(AND(CICLO_EM_EXECUCAO!A{k}={ident},ISNUMBER({q}),{q}>=0,ISNUMBER({foto}),{foto}<={corte}),IF({foto}={corte},{mesma},IF({recon},{novo},"INVALIDO")),"INVALIDO")),"INVALIDO")'
        for col,preco in (("AR",f'itens_Remanesc!C{r}'),("AS",f'CICLO_EM_EXECUCAO!E{k}')):
            m[f"{col}{r}"]=f'=IFERROR(IF({ident}="","",IF(AND(ISNUMBER(AQ{r}),ISNUMBER({preco}),{preco}>=0),ROUND(AQ{r}*{preco},2),"INVALIDO")),"INVALIDO")'
    m["AL19"]=('=IFERROR(IF(AND(ISNUMBER(CICLO_EM_EXECUCAO!$D$5),CICLO_EM_EXECUCAO!$D$5<=CONTROLE!$B$3,'
               'COUNT($AQ$2:$AQ$200)=COUNTIF(itens_Remanesc!$A$2:$A$200,"<>"),'
               'COUNT($AR$2:$AR$200)=COUNT($AQ$2:$AQ$200),COUNT($AS$2:$AS$200)=COUNT($AQ$2:$AQ$200),'
               'COUNT($AQ$2:$AQ$200)>0),1,0),0)')
    m["AL11"]='=IF($AL$19=1,ROUND(SUM(AS2:AS200),2),"")'
    m["AL12"]='=IF($AL$19=1,ROUND(SUM(AR2:AR200),2),"")'
    m["AL13"]='=IF($AL$19=1,ROUND(SUM(AQ2:AQ200),4),"")'

def recompor_saldo_ao_corte(wb,pos,corte,*,confirmacao_comum=False,detalhar=False):
    """Python independente: quantidade + eventos efetivos − execução comprovada."""
    from _layout_controle_1243 import coordenada_controle
    foto=_data(pos.get("data_posicao"))
    if not foto or foto>corte:
        raise ValueError("Fotografia posterior ao corte ou não informada.")
    ir=wb["itens_Remanesc"]; m=wb["MEMORIA_RESULTADOS"]; f=wb["financeiro"]
    nova=m["AQ1"].value=="FIN_QTD_NO_CORTE"
    confirmada=(wb["CONTROLE"][coordenada_controle(wb["CONTROLE"],"G29")].value=="Sim" if confirmacao_comum else f["R78"].value=="Sim")
    if foto<corte and (not nova or not confirmada):
        raise ValueError("Consumo entre fotografia e corte não confirmado.")
    itens={_id(x.get("item")):x for x in pos.get("itens") or []}
    if len(itens)!=len(pos.get("itens") or []) or not itens:
        raise ValueError("Itens da fotografia ausentes ou duplicados.")
    total=base=qtd=Decimal(0); vistos=set(); detalhes=[]; por_item={}
    a=wb["aditivos"]
    from _precisao_quantidades import casas_quantidade, quantidade
    casas=casas_quantidade(wb); folga=Decimal(".0000001") if casas>2 else Decimal(".00005")
    for r in range(2,201):
        ident=_id(ir[f"A{r}"].value)
        if not ident:
            continue
        if ident in vistos or ident not in itens:
            raise ValueError("Cadastro não coincide com a fotografia.")
        vistos.add(ident); item=itens[ident]
        q=_numero_exato(item.get("remanescente_atual"))
        preco=_numero_exato(ir[f"C{r}"].value)
        consumo=ir[f"BO{r}"].value
        qtd_foto=q
        c=mov=Decimal(0)
        if min(q,preco)<0:
            raise ValueError("Saldo ou preço inválido.")
        if foto==corte:
            if consumo not in (None,""):
                raise ValueError("Consumo entre datas preenchido para datas iguais.")
        else:
            c=quantidade(consumo,casas)
            if c<0 or Decimal(str(consumo))!=c:
                raise ValueError("Consumo inválido ou ausente no intervalo.")
            mov=sum((quantidade(a[f"N{k}"].value,casas) for k in range(2,201)
                     if _id(a[f"A{k}"].value)==ident and _data(a[f"B{k}"].value)
                     and foto<_data(a[f"B{k}"].value)<=corte),Decimal(0))
            q=quantidade(q+mov-c,casas)
        if q<0:
            raise ValueError("Consumo supera disponibilidade após movimentos.")
        por_item[ident]=q
        b=moeda(q*preco);base+=b;qtd+=q
        if nova:
            vu=_numero_exato(item.get("vu_atualizado"))
            if vu<0:
                raise ValueError("Preço atualizado inválido.")
            valor=moeda(q*vu);total+=valor
            if detalhar:
                detalhes.append({"item":item["item"],"quantidade_fotografia":float(qtd_foto),
                    "consumo_intervalo":float(c),"movimentos_intervalo":float(mov),
                    "quantidade_corte":float(q),"valor_base":float(b),"valor_atualizado":float(valor)})
            for addr,esperado in ((f"AQ{r}",q),(f"AR{r}",b),(f"AS{r}",valor)):
                calculado=_numero_exato(m[addr].value)
                if (abs(calculado-esperado)>folga if addr.startswith("AQ") else moeda(calculado)!=esperado):
                    raise ValueError("Memória de saldo divergente: "+addr)
    if vistos!=set(itens):
        raise ValueError("Fotografia contém itens sem cadastro.")
    if not nova:
        total=moeda(pos.get("total_valor_remanescente"))
    elif m["AL19"].value!=1:
        raise ValueError("Saldo reconstruído sem conferência do Excel.")
    return {"saldo":float(total),"saldo_base":float(base),"quantidade":float(quantidade(qtd,max(casas,4))),
            "fonte_saldo":"posição atual" if foto==corte else "posição anterior + movimentos − consumo comprovado",
            "data_fotografia":foto.isoformat(),"data_saldo":corte.isoformat(),
            **({"itens":detalhes} if detalhar else {"quantidade_por_item":por_item})}
