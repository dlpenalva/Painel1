"""Modalidade explícita: execução comprovada ainda não paga no Financeiro.

Posição itemizada na data de corte, com aditivos refletidos no saldo e
ajustes monetários comprovados separadamente. Não somar fotografias de
datas distintas. A diferença físico-financeira não alimenta este cálculo.
"""
from datetime import date, datetime
from decimal import Decimal
from copy import copy

from openpyxl.styles import Alignment, Font, PatternFill, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from _classificacao_economica import moeda, compor_financeiro_por_competencia
from _conferencia_vta_financeiro import valor_financeiro_comprovado, execucao_na_referencia, _formula_execucao
from _fator_anterior_preservado import expressao_fator_anterior

HEADERS=("PRINCIPAL_PENDENTE","EFEITO_PENDENTE","DEDUCAO_DEFINITIVA",
         "SALDO_COMPROMETIDO_ATUALIZADO","RETROATIVO_POTENCIAL","STATUS_PENDENTE")
# 12.38: cabeçalho visível sem a família "glosa"; Coletas anteriores (12.14 a
# 12.37) seguem lidas pelo cabeçalho antigo, idêntico nas demais colunas.
HEADERS_ANTERIORES=(HEADERS[:2]+("GLOSA_DEFINITIVA",)+HEADERS[3:],)
FMT='"R$" #,##0.00;[Red]-"R$" #,##0.00'


def _data(v):
    return v.date() if isinstance(v,datetime) else v if isinstance(v,date) else None


def _vazio(v):
    return v in (None,"")


def _num(v):
    return isinstance(v,(int,float)) and not isinstance(v,bool)


def _mes(v):
    return v.replace(day=1)


def _fator(wb, ciclo, marca, data=None):
    if marca in ("Nao","Não"):
        # Sem reajuste próprio, preserva os reajustes anteriores (12.14).
        from _fator_anterior_preservado import fatores_da_apuracao, fator_anterior
        anterior=fator_anterior(fatores_da_apuracao(wb),data,ciclo)
        if not _num(anterior) or anterior<=0:
            raise ValueError("Fator anterior não comprovado.")
        return Decimal(str(anterior))
    if marca!="Sim" or ciclo not in ("C0","C1","C2","C3","C4"):
        raise ValueError("Efeito da parcela pendente não informado.")
    n=int(ciclo[1])
    if n==0:
        return Decimal(1)
    p=wb["parametros"]
    if p.cell(n+2,1).value!="Sim":
        raise ValueError("Ciclo não selecionado para reajuste.")
    f=Decimal(1)
    for r in range(3,n+3):
        if p.cell(r,1).value=="Sim":
            v=p.cell(r,5).value
            if not _num(v) or abs(v-round(v,4))>=1e-10 or v<=-1:
                raise ValueError("Percentual inválido.")
            f*=Decimal(1)+Decimal(str(v))
    return f


def aplicar_financeiro_pendente(wb):
    ws=wb["financeiro"]; m=wb["MEMORIA_RESULTADOS"]; rs=wb["RESULTADOS"]
    for col in range(13,19):
        if any(ws.cell(r,col).value is not None for r in range(1,77)):
            raise ValueError("Área M:R do Financeiro ocupada.")
    for col in ("AL","AM"):
        if any(m[f"{col}{r}"].value is not None for r in range(1,201)):
            raise ValueError("Área técnica de pagamento pendente ocupada.")
        m.column_dimensions[col].hidden=True
    for i,h in enumerate(HEADERS,13):
        c=ws.cell(1,i,h)
        c.font=Font(name="Calibri",bold=True,color="FFFFFF")
        c.fill=PatternFill("solid",fgColor="25465C")
        c.alignment=Alignment(wrap_text=True,vertical="center")
        ws.column_dimensions[c.column_letter].width=25
    for r in range(2,74):
        for col in "MOP":
            c=ws[f"{col}{r}"]; c._style=copy(ws[f"C{r}"]._style)
            c.number_format=FMT; c.protection=Protection(locked=False)
            c.fill=PatternFill("solid",fgColor="FFF2CC")
        ws[f"N{r}"]._style=copy(ws[f"G{r}"]._style)
        ws[f"N{r}"].protection=Protection(locked=False)
        ws[f"N{r}"].fill=PatternFill("solid",fgColor="FFF2CC")
        # Campo de efeito separado da parcela paga. Zero explícito não
        # exige classificação de reajuste, mas marcação sem principal é erro.
        nums=",".join(f'OR({c}{r}="",IFERROR(AND(ISNUMBER({c}{r}),{c}{r}>=0,ABS({c}{r}-ROUND({c}{r},2))<0.00000001),FALSE))' for c in "MOP")
        ativo=f'COUNTA(M{r}:P{r})>0'
        efeito=f'IF(N(M{r})>0,OR(N{r}="Nao",N{r}="Não",AND(N{r}="Sim",ISNUMBER(D{r}),D{r}>0)),N{r}="")'
        gates=f'AND(ISNUMBER(A{r}),A{r}<=CONTROLE!$B$3,OR(B{r}="c0",B{r}="c1",B{r}="c2",B{r}="c3",B{r}="c4"),MEMORIA_RESULTADOS!AJ{r}=1,{nums},{efeito})'
        ws[f"R{r}"]=f'=IFERROR(IF({ativo},IF({gates},"OK","REVISAR"),""),"REVISAR")'
        anterior=expressao_fator_anterior(f"A{r}",f"B{r}")
        ws[f"Q{r}"]=(f'=IF(R{r}="OK",IF(N(M{r})>0,IF(N{r}="Sim",ROUND(ROUND(M{r},2)*D{r},2)-ROUND(M{r},2),'
                     f'IF({anterior}=1,0,ROUND(ROUND(M{r},2)*{anterior},2)-ROUND(M{r},2))),0),"")')
        ws[f"Q{r}"].number_format=FMT
        for col in "QR":
            ws[f"{col}{r}"].protection=Protection(locked=True)
    dv=DataValidation(type="decimal",operator="greaterThanOrEqual",formula1="0",
                      allow_blank=True,showErrorMessage=True,errorStyle="stop")
    ws.add_data_validation(dv)
    for col in "MOP":
        dv.add(f"{col}2:{col}73")
    dv=DataValidation(type="list",formula1='"Sim,Nao"',allow_blank=True,showErrorMessage=True,errorStyle="stop")
    ws.add_data_validation(dv); dv.add("N2:N73"); dv.add("R76")
    ws.merge_cells("M75:R75")
    ws["M75"]="Principal não pago na base de preço anterior ao efeito. Glosa é definitiva. Comprometido é parte do saldo atual, não soma ao VTA."
    ws["M75"].alignment=Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[75].height=42
    ws.merge_cells("M76:Q76")
    ws["M76"]="Confirmo: parcelas no mesmo corte, sem sobreposição. Após pagamento parcial ou total, atualizar C e reduzir M da competência original. Comprometido dentro do saldo; glosa definitiva fora do principal."
    ws["M76"].alignment=Alignment(wrap_text=True,vertical="center")
    ws["R76"].protection=Protection(locked=False)
    ws["R76"].fill=PatternFill("solid",fgColor="FFF2CC")
    ws.row_dimensions[76].height=46
    m["AL1"]="FINANCEIRO_PENDENTE_1214"
    m["AL2"]='=COUNTA(financeiro!$M$2:$P$73)'
    aplicavel='OR($CF$2="CONTRATO",$CF$2="PERIODO")'  # há igualdade ao centavo (12.43)
    m["AL3"]=_formula_execucao(65,False,"E",data="CONTROLE!$B$3",dispensa=aplicavel)
    m["AL4"]='=ROUND(SUM(financeiro!$M$2:$M$73),2)'
    m["AL5"]='=ROUND(SUM(financeiro!$Q$2:$Q$73),2)'
    m["AL6"]='=ROUND(SUM(financeiro!$P$2:$P$73),2)'
    m["AL7"]='=ROUND(SUM(financeiro!$O$2:$O$73),2)'
    m["AL10"]=_formula_execucao(65,False,"C",data="CONTROLE!$B$3",dispensa=aplicavel)
    m["AL11"]='=IF(ISNUMBER(CICLO_EM_EXECUCAO!$A$9),CICLO_EM_EXECUCAO!$A$9,"")'
    m["AM1"]="FIN_SALDO_BASE_POR_ITEM"
    for r in range(2,201):
        k=r+11
        m[f"AM{r}"]=(f'=IF(itens_Remanesc!A{r}="","",IF(AND(CICLO_EM_EXECUCAO!A{k}=itens_Remanesc!A{r},'
                       f'ISNUMBER(CICLO_EM_EXECUCAO!C{k}),CICLO_EM_EXECUCAO!C{k}>=0,'
                       f'ISNUMBER(itens_Remanesc!C{r}),itens_Remanesc!C{r}>=0),'
                       f'ROUND(CICLO_EM_EXECUCAO!C{k}*itens_Remanesc!C{r},2),"INVALIDO"))')
    m["AL12"]='=ROUND(SUM(AM2:AM200),2)'
    m["AL13"]='=ROUND(SUM(CICLO_EM_EXECUCAO!$C$13:$C$211),4)'
    from _movimentos_financeiro_pendente import instalar_movimentos
    instalar_movimentos(wb)
    from _saldo_financeiro_temporal import instalar_saldo_temporal
    instalar_saldo_temporal(wb)
    m["AL9"]=(
        '=IF($AL$2=0,"INATIVO",IFERROR(IF(AND($B$4="Financeiro",financeiro!$R$76="Sim",'
        'COUNTIF(financeiro!$R$2:$R$73,"REVISAR")=0,COUNTIF(financeiro!$Q$2:$Q$73,"<0")=0,'
        '$T$48=0,$T$58=0,$AL$17=1,$AL$18=1,'
        '$AL$3+$AL$4+$AL$5+$AL$11+$AL$14+$AL$15>=0,'
        'OR(CONTROLE!$G$17="Reconstrução histórica",CONTROLE!$G$17="Último VTA formalizado"),'
        '$W$49=1,$AL$19=1,CICLO_EM_EXECUCAO!$D$5<=CONTROLE!$B$3,CICLO_EM_EXECUCAO!$C$3=CONTROLE!$B$2,'
        'COUNTIFS(financeiro!$A$2:$A$73,">"&CONTROLE!$B$3,financeiro!$C$2:$C$73,"<>",financeiro!$C$2:$C$73,"<>0")=0,'
        'COUNTIF(CICLO_EM_EXECUCAO!$K$13:$K$211,"OK")=COUNTIF(itens_Remanesc!$A$2:$A$200,"<>"),'
        'COUNTIF(itens_Remanesc!$A$2:$A$200,"<>")>0,'
        'ISNUMBER($AL$3),ISNUMBER($AL$10),ISNUMBER($AL$11),$AL$6<=$AL$11),'
        '"OK","REVISAR"),"REVISAR"))')
    m["AL8"]='=IF($AL$9="OK",ROUND($AL$3+$AL$4+$AL$5+$AL$11+$AL$14+$AL$15,2),"")'
    # Mantém a regra histórica quando os campos opcionais não são usados.
    for addr,novo in (("B26","$AL$8"),("B35","$AL$13"),("C35","$AL$12"),("D35","$AL$11")):
        antigo=m[addr].value
        if not isinstance(antigo,str) or not antigo.startswith("="):
            raise ValueError("Fórmula anterior ausente: "+addr)
        m[addr]=f'=IF($AL$2>0,IF($AL$9="OK",{novo},""),{antigo[1:]})'
    # Potencial reconhecido e potencial apurado continuam separados.
    pend_it='OR(COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + pendência")>0,COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + outros + pendência")>0,COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + glosa + pendência")>0)'
    # Contrato homologado da aba executiva: RESULTADOS só espelha, sem
    # SUM/ROUND. As parcelas novas são calculadas na memória oculta.
    m["AL20"]='=IF($AL$9="OK",ROUND($AL$3-$AL$10,2),"")'
    m["AL21"]='=IF(ISNUMBER(VTA_FINAL),SUM(itens_Consumidos!$AO$2:$AO$6),"")'
    m["AL22"]='=IF(AND(ISNUMBER(RESULTADOS!B9),ISNUMBER(RESULTADOS!D9)),ROUND(RESULTADOS!B9-RESULTADOS!D9,2),"")'
    for r in (20,21,22):
        m[f"AL{r}"].protection=Protection(locked=True)
    antigo=rs["D9"].value
    rs["D9"]=f'=IF(MEMORIA_RESULTADOS!$AL$2>0,IF(MEMORIA_RESULTADOS!$AL$9="OK",MEMORIA_RESULTADOS!$AL$5,""),IF(AND(METODO_RETROATIVO="Itens",{pend_it}),MEMORIA_RESULTADOS!$AL$21,{antigo[1:]}))'
    def envolver(ws,addr,novo,gatilho="MEMORIA_RESULTADOS!$AL$2>0"):
        antigo=ws[addr].value
        if not isinstance(antigo,str) or not antigo.startswith("="):
            raise ValueError("Fórmula de apresentação ausente: "+addr)
        ws[addr]=f'=IF({gatilho},{novo},{antigo[1:]})'
    fin="MEMORIA_RESULTADOS!$AL$2>0"
    valido='MEMORIA_RESULTADOS!$AL$9="OK"'
    itens=f'AND(METODO_RETROATIVO="Itens",{pend_it})'
    novo_pot=f'OR({fin},{itens})'
    envolver(rs,"C9",'MEMORIA_RESULTADOS!$AL$20')
    # T66 é apenas a célula-resumo de apresentação, não uma fonte de
    # cálculo Python ou outra parcela econômica.
    envolver(m,"T66",'IF(AND(ISNUMBER(RESULTADOS!C9),ISNUMBER(RESULTADOS!D9)),ROUND(RESULTADOS!C9+RESULTADOS!D9,2),"")',f'OR($AL$2>0,AND($B$4="Itens",{pend_it}))')
    envolver(rs,"D10",'"Parcela potencial; não é valor reconhecido a pagar."',novo_pot)
    envolver(rs,"E10",'"Reconhecido + potencial; não autoriza pagamento."',novo_pot)
    envolver(rs,"C21",'MEMORIA_RESULTADOS!$AL$22',novo_pot)
    envolver(rs,"D21",'"VTA excluindo a parcela potencial, somente para referência."',novo_pot)
    envolver(rs,"C22",'IF(MEMORIA_RESULTADOS!$AL$2>0,SUMIF(financeiro!$Q$2:$Q$73,"<0"),SUMIF(itens_Consumidos!$AO$2:$AO$6,"<0"))',novo_pot)
    envolver(rs,"D22",'"Potencial negativo exige avaliação específica; VTA bloqueado quando negativo."',novo_pot)
    envolver(rs,"D17",'"Principal pago e executado não pago, sem retroativos."')
    envolver(rs,"D18",'"Reconhecido sobre o pago + potencial sobre o principal pendente."')
    det=wb["RESULTADOS_DETALHE"]
    envolver(det,"A83",'"Execução nominal paga e pendente"')
    envolver(det,"B83",f'IF({valido},ROUND(MEMORIA_RESULTADOS!$AL$10+MEMORIA_RESULTADOS!$AL$4,2),"")')
    envolver(det,"C83",'"Principal pago e pendente, sem dupla contagem."')
    envolver(det,"A84",'"(+) Retroativos reconhecido e potencial"')
    envolver(det,"B84",f'IF({valido},ROUND(MEMORIA_RESULTADOS!$AL$3-MEMORIA_RESULTADOS!$AL$10+MEMORIA_RESULTADOS!$AL$5,2),"")')
    envolver(det,"C84",'"Potencial não representa obrigação reconhecida a pagar."')
    antigo=det["B3"].value
    det["B3"]=f'=IF(AND(MEMORIA_RESULTADOS!$AL$2>0,MEMORIA_RESULTADOS!$AL$9<>"OK"),"REVISE",{antigo[1:]})'



def ler_financeiro_pendente(wb, leitura):
    if "financeiro" not in wb.sheetnames:
        return {}
    ws=wb["financeiro"]
    from _financeiro_complementar_1243 import identificador
    if tuple(identificador(ws.cell(1,k).value) for k in range(13,19)) not in (HEADERS,*HEADERS_ANTERIORES):
        return {}
    preenchidas=[r for r in range(2,74) if any(not _vazio(ws.cell(r,k).value) for k in range(13,17))]
    if not preenchidas:
        return {}
    def falha(msg,**dados):
        return {**dados,"ativo":True,"disponivel":False,"motivo":msg}
    from _confirmacao_cobertura_1243 import data_confirmada
    c=wb["CONTROLE"]; m=wb["MEMORIA_RESULTADOS"]; p=wb["parametros"]
    corte=_data(c["B3"].value); inicio=_data(p["C2"].value)
    pos=leitura.get("ciclo_em_execucao") or {}
    if (m["B4"].value!="Financeiro" or ws["R76"].value!="Sim" or not corte
            or not inicio or c["G17"].value not in ("Reconstrução histórica","Último VTA formalizado")
            or m["T48"].value!=0 or m["T58"].value!=0
            or not pos.get("valido") or not pos.get("completo")
            or not _data(pos.get("data_posicao")) or _data(pos.get("data_posicao"))>corte or pos.get("ciclo")!=c["B2"].value):
        return falha("Exige Financeiro, confirmação explícita e posição itemizada no corte, com aditivos e ajustes comprovados, quando existentes.")
    registros=[]; pagos=[]; execucoes=[]
    from _fator_anterior_preservado import fatores_da_apuracao, fator_anterior
    base_fatores=fatores_da_apuracao(wb)
    from _precisao_quantidades import casas_quantidade
    try:
        from _movimentos_financeiro_pendente import ler_movimentos
        movimentos=ler_movimentos(wb,pos,corte)
        for r in range(2,74):
            d=_data(ws.cell(r,1).value)
            pago,fator,atu,delta,efeito=(ws.cell(r,k).value for k in (3,4,5,6,7))
            if not _vazio(pago) and (not d or ((d>corte or d<_mes(inicio)) and pago!=0)):
                return falha(f"Competência paga fora da referência na linha {r}.")
            calculado=valor_financeiro_comprovado(pago,fator,efeito,atu,delta,fator_anterior(base_fatores,d,ws.cell(r,2).value)) if not _vazio(pago) else (None if atu in (None,"",0) and delta in (None,"",0) else "inconsistente")
            pagos.append((d,pago,calculado))
            if not _vazio(pago):
                execucoes.append(dict(data=d,total=moeda(pago)))
            if r not in preenchidas:
                continue
            if not d or d.day!=1 or not _mes(inicio)<=d<=corte:
                return falha(f"Competência pendente inválida na linha {r}.")
            ciclo=str(ws.cell(r,2).value or "").upper()
            esperado="C"+str(((d.year-inicio.year)*12+d.month-inicio.month)//12)
            if ciclo!=esperado or ciclo not in ("C0","C1","C2","C3","C4"):
                return falha(f"Ciclo pendente inválido na linha {r}.")
            n,marca,g,comp=(ws.cell(r,k).value for k in range(13,17))
            brutos=(n,g,comp)
            if any(not _vazio(v) and (not _num(v) or abs(v-round(v,2))>=1e-8) for v in brutos):
                return falha(f"Valores devem ter até duas casas na linha {r}.")
            n,g,comp=(moeda(0 if _vazio(v) else v) for v in brutos)
            if n<0 or g<0 or comp<0 or (n==0 and not _vazio(marca)):
                return falha(f"Parcela pendente inválida na linha {r}.")
            f=_fator(wb,ciclo,marca,d) if n else Decimal(1)
            if marca=="Sim" and (not _num(fator) or abs(Decimal(str(fator))-f)>Decimal("0.0000000001")):
                return falha(f"Fator divergente na linha {r}.")
            registros.append(dict(linha=r,ciclo=ciclo,principal=n,glosa=g,comprometido=comp,fator=f))
            execucoes.append(dict(data=d,total=n+g,deducao=g))
        # O mês parcial dispensa a data exata só onde a conferência M:R exige igualdade.
        comparavel=c["G17"].value!="Último VTA formalizado" and c["B2"].value!="C0"
        execucao=execucao_na_referencia(pagos,inicio,corte,data_confirmada(wb),abertura=False,corte_mensal=comparavel)
        if execucao is None:
            return falha("Cobertura financeira ou valores pagos inconsistentes: informe cada competência até o corte "
                         "(R$ 0,00 somente onde não houve pagamento) ou, com todo o histórico conferido, a data em financeiro!J3.")
        from _saldo_financeiro_temporal import recompor_saldo_ao_corte
        saldo_apurado=recompor_saldo_ao_corte(wb,pos,corte)
        saldo=saldo_apurado["saldo"]
        # 12.43: conferência equivalente à do caminho principal (ver _conferencia_mr_1243).
        from _conferencia_mr_1243 import MARCADOR as MR,conferir_mr
        conferencia=conferir_mr(wb,pos,corte,execucoes,saldo_apurado.pop("quantidade_por_item"),
                                tem_aditivos=bool(movimentos.get("quantidade_aditivos")))
        if conferencia["status"]!="OK":
            # O retroativo reconhecido depende só dos pagamentos comprovados: permanece.
            previa = None
            if conferencia["status"] == "DIVERGENTE" and m["CH1"].value == "VTA_PRELIMINAR_MR" and _num(m["CH3"].value):
                composicao = compor_financeiro_por_competencia(pago=execucao["pago"], pago_atualizado=execucao["atualizado"],
                                                               registros=registros, saldo=saldo)
                if composicao.get("disponivel"):
                    soma = moeda(composicao["vta"]) + moeda(movimentos["movimentos_liquidos"])
                    if soma >= 0 and soma == moeda(m["CH3"].value):
                        previa = float(soma)
            return falha(conferencia["motivo"],conferencia_mr=conferencia, vta_preliminar=previa, pago=float(execucao["pago"]),
                         principal_pendente=float(sum(r["principal"] for r in registros)),
                         glosa=float(sum(r["glosa"] for r in registros)),
                         saldo_comprometido=float(sum(r["comprometido"] for r in registros)),
                         retroativo_reconhecido=float(moeda(execucao["atualizado"]-execucao["pago"])))
        if m["CF1"].value==MR and m["CF8"].value!="OK":
            return falha("Conferência Excel × Python divergente no bloco complementar do financeiro.",conferencia_mr=conferencia)
        apurado=compor_financeiro_por_competencia(pago=execucao["pago"],pago_atualizado=execucao["atualizado"],registros=registros,saldo=saldo)
        if not apurado.get("disponivel"):
            return falha(apurado.get("motivo"),**{k:v for k,v in apurado.items() if k not in ("motivo","disponivel")})
        saldo_base=moeda(saldo_apurado["saldo_base"])
        quantidade=Decimal(str(saldo_apurado["quantidade"]))
        apurado.update(saldo_base=float(saldo_base),quantidade=float(quantidade),ativo=True,**movimentos)
        apurado.update({k:v for k,v in saldo_apurado.items() if k not in ("saldo","saldo_base","quantidade")})
        apurado["conferencia_mr"]=conferencia
        apurado["impacto_futuro_acumulado"]=float(moeda(saldo)-saldo_base)
        apurado["vta"]=float(moeda(apurado["vta"])+moeda(movimentos["movimentos_liquidos"]))
        if apurado["vta"]<0:
            return falha("VTA resultante negativo.")
        provas={"AL3":execucao["atualizado"],"AL4":apurado["principal_pendente"],"AL5":apurado["retroativo_potencial_vta"],
                "AL6":apurado["saldo_comprometido"],"AL7":apurado["glosa"],"AL8":apurado["vta"],
                "AL10":apurado["pago"],"AL11":saldo,"AL12":saldo_base,"B26":apurado["vta"]}
        for addr,v in provas.items():
            if not _num(m[addr].value) or moeda(m[addr].value)!=moeda(v):
                return falha(f"Conferência Excel × Python divergente ou ausente em {addr}.",apuracao_python=apurado)
        if m["AL9"].value!="OK" or not _num(m["AL13"].value) or abs(Decimal(str(m["AL13"].value))-quantidade)>Decimal(".00005" if casas_quantidade(wb)==2 else ".0000001"):
            return falha("Status ou quantidade do Excel não demonstrados.",apuracao_python=apurado)
        for r in apurado["linhas"]:
            if ws[f'R{r["linha"]}'].value!="OK" or not _num(ws[f'Q{r["linha"]}'].value) or moeda(ws[f'Q{r["linha"]}'].value)!=moeda(r["potencial"]):
                return falha("Parcela individual não conferida.",apuracao_python=apurado)
        return apurado
    except (ValueError,TypeError,ArithmeticError,KeyError) as e:
        return falha("Dados financeiros inválidos: "+str(e))


def composicao_financeiro_pendente(p):
    if not p.get("disponivel"):
        return {"metodo":"financeiro","disponivel":False,"bloqueia_formalizacao":True,
                "motivo":p.get("motivo"),"linhas":[],"alertas":[p.get("motivo")],
                "vta_composicao":None}
    dados=(("Execução paga","pago","execucao"),("Retroativo reconhecido","retroativo_reconhecido","ajustes_devidos"),
           ("Principal pendente","principal_pendente","execucao"),("Retroativo potencial","retroativo_potencial_vta","potencial"),
           ("Saldo comprometido (parte do saldo)","saldo_comprometido","saldo_remanescente"),
           ("Saldo disponível","saldo_disponivel","saldo_remanescente"),
           ("Ajuste monetário autorizado","ajuste_vta","movimento"),
           ("Complemento histórico autorizado","complemento_historico","movimento"))
    linhas=[{"descricao":label,"valor_atualizado":p.get(key,0.0),"tipo":tipo,"ref":chr(65+i)}
            for i,(label,key,tipo) in enumerate(dados)]
    execucao=float(moeda(p["pago"])+moeda(p["principal_pendente"])+moeda(p["retroativo_reconhecido"]))
    saldo={"descricao":"Saldo remanescente atualizado","valor_base":p["saldo_base"],"valor_atualizado":p["saldo_remanescente"]}
    return {"metodo":"financeiro","disponivel":True,"bloqueia_formalizacao":False,"motivo":"","alertas":[],
            "linhas":linhas,"execucao_por_ciclo":linhas[:3],"saldo_remanescente":saldo,
            "vta_composicao":p["vta"],"total_execucao_atualizada":execucao,
            "total_execucao_base":p["pago"],"retroativo_implicito":p["retroativo_reconhecido"],
            "retroativo_potencial_apurado":p["retroativo_potencial_apurado"],"retroativo_potencial_vta":p["retroativo_potencial_vta"],
            "vta_sem_potencial":float(moeda(p["vta"])-moeda(p["retroativo_potencial_vta"])),
            "tem_potencial_apurado":bool(p["retroativo_potencial_apurado"]),"tem_parcela_potencial":bool(p["retroativo_potencial_vta"]),
            "total_aditivos_atualizados":0.0,"aditivos_refletidos_informativos":p.get("aditivos_refletidos"),
            "movimentos_liquidos":p.get("movimentos_liquidos",0.0)}
