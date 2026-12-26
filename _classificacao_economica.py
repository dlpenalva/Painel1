"""Classificação de parcelas sem presumir pagamento a partir de consumo.

Principal pendente exclui os valores pagos e as deduções definitivas.
Comprometido é subconjunto do saldo futuro, nunca uma parcela adicional.
Potencial negativo fora de PC exige decisão; não aplicar piso por analogia.
"""
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from numbers import Real

CENT=Decimal("0.01")


def moeda(v):
    if isinstance(v,bool) or not isinstance(v,(Real,Decimal)):
        raise ValueError("Valor numérico obrigatório.")
    n=Decimal(str(v))
    if not n.is_finite():
        raise ValueError("Valor não finito.")
    return n.quantize(CENT,rounding=ROUND_HALF_UP)


def classificar_financeiro(*, pago, pago_atualizado, pendente, fator, comprometido, glosa, saldo):
    try:
        p,a,n,c,g,s=map(moeda,(pago,pago_atualizado,pendente,comprometido,glosa,saldo))
        if isinstance(fator,bool) or not isinstance(fator,(Real,Decimal)):
            raise ValueError("Fator ausente.")
        f=Decimal(str(fator))
        if not f.is_finite() or f<=0 or min(p,a,n,c,g,s)<0 or c>s:
            raise ValueError("Parcelas incompatíveis ou saldo comprometido superior ao saldo.")
        pot=moeda(n*f)-n
        if pot<0:
            return {"disponivel":False,"retroativo_potencial_apurado":float(pot),
                    "motivo":"Potencial negativo exige tratamento específico; não reduzir o VTA automaticamente."}
        return {"disponivel":True,"pago":float(p),"retroativo_reconhecido":float(a-p),
                "principal_pendente":float(n),"retroativo_potencial_apurado":float(pot),
                "retroativo_potencial_vta":float(pot),"saldo_comprometido":float(c),
                "saldo_disponivel":float(s-c),"saldo_remanescente":float(s),
                "glosa":float(g),"movimentos_liquidos":0.0,
                "vta":float(a+n+pot+s)}
    except (ValueError,InvalidOperation,OverflowError) as e:
        return {"disponivel":False,"motivo":str(e)}


def compor_financeiro_por_competencia(*, pago, pago_atualizado, registros, saldo):
    """Arredondar por competência, não aplicar o fator médio sobre o total."""
    try:
        principal=potencial=comprometido=glosa=Decimal(0)
        negativos=Decimal(0)
        linhas=[]
        for r in registros:
            n,c,g=map(moeda,(r["principal"],r["comprometido"],r["glosa"]))
            f=Decimal(str(r["fator"]))
            if min(n,c,g)<0 or not f.is_finite() or f<=0:
                raise ValueError("Competência inválida.")
            delta=moeda(n*f)-n
            if delta<0:
                negativos+=delta
            principal+=n; potencial+=delta; comprometido+=c; glosa+=g
            linhas.append(dict(r,principal=float(n),comprometido=float(c),glosa=float(g),
                               fator=float(f),potencial=float(delta)))
        if negativos:
            return {"disponivel":False,"retroativo_potencial_apurado":float(potencial),
                    "potencial_negativo":float(negativos),"linhas":linhas,
                    "motivo":"Potencial negativo fora de PC exige decisão."}
        saida=classificar_financeiro(pago=pago,pago_atualizado=pago_atualizado,
            pendente=principal,fator=1,comprometido=comprometido,glosa=glosa,saldo=saldo)
        if saida["disponivel"]:
            saida["retroativo_potencial_apurado"]=saida["retroativo_potencial_vta"]=float(potencial)
            saida["vta"]=float(moeda(saida["vta"])+potencial)
            saida["linhas"]=linhas
        return saida
    except (ValueError,InvalidOperation,OverflowError,TypeError,KeyError) as e:
        return {"disponivel":False,"motivo":str(e)}


def _soma_demonstrada(regs,campo):
    valores=[r.get(campo) for r in regs]
    if not valores or any(v is None for v in valores):
        return None
    try:
        return float(sum(map(moeda,valores),Decimal(0)))
    except (ValueError,InvalidOperation):
        return None


def classificar_metodo(memoria, composicao, financeiro=None, comprometido=None):
    """Mesma estrutura nos três métodos, sem transformar desconhecido em zero."""
    v=memoria.get("vta") or {}
    metodo=v.get("metodo")
    base=dict(metodo=metodo,disponivel=bool(v.get("disponivel")),
              pago=None,pago_comprovado=None,principal_pendente=None,
              retroativo_reconhecido=None,retroativo_potencial_apurado=None,
              retroativo_potencial_vta=None,saldo_comprometido=None,
              saldo_disponivel=None,glosa=None,parcela_nao_elegivel=None,
              impacto_futuro=None,movimentos_liquidos=None,
              saldo_remanescente=v.get("potencial_restante_atualizado"),
              vta=v.get("valor_total_atualizado"))
    if financeiro and financeiro.get("ativo"):
        return {**base,"metodo":"financeiro",**financeiro}
    if metodo=="consumidos":
        resumo=memoria.get("ajustes_execucao_resumo") or {}
        p=resumo.get("pagamento_pendente") or {}
        ajustes=memoria.get("ajustes_execucao_por_ciclo") or {}
        confirmados=[r for r in ajustes.values() if r.get("natureza_ajuste")=="PAGAMENTO_PENDENTE"
                     and r.get("status")=="AJUSTE APLICADO"]
        base.update(disponivel=bool(v.get("disponivel")) and (not p or bool(p.get("disponivel"))) and not p.get("potencial_negativo_pendente_decisao",False),
                    pago_comprovado=_soma_demonstrada(confirmados,"valor_pago_considerado"),
                    retroativo_reconhecido=_soma_demonstrada(confirmados,"retroativo"),
                    principal_pendente=p.get("principal_pendente"),
                    retroativo_potencial_apurado=p.get("retroativo_potencial_apurado"),
                    retroativo_potencial_vta=p.get("retroativo_potencial_apurado") if p.get("disponivel") and not p.get("potencial_negativo_pendente_decisao") else None,
                    glosa=resumo.get("glosa"))
        if confirmados:
            base["escopo_pago"]="Subtotal dos ciclos com pagamento explicitamente informado; não presumir os demais."
    elif metodo=="pc":
        regs=[(c.get("retroativo") or {}).get("pc") or {} for c in memoria.get("ciclos") or []]
        regs=[r for r in regs if r.get("evidencias")]
        base.update(pago_comprovado=_soma_demonstrada(regs,"base_original"),
                    retroativo_reconhecido=_soma_demonstrada(regs,"retroativo"),
                    retroativo_potencial_apurado=composicao.get("retroativo_potencial_apurado"),
                    retroativo_potencial_vta=composicao.get("retroativo_potencial_vta"),
                    escopo_pago="PCs com evidência de pagamento e elegibilidade; não confundir pedido com execução.")
    elif metodo=="financeiro":
        base.update(pago=composicao.get("total_execucao_base"),
                    retroativo_reconhecido=composicao.get("retroativo_implicito"))
    if comprometido and comprometido.get("ativo"):
        base["comprometido_informado"]=True
        try:
            valor=moeda(comprometido["valor"]); saldo=moeda(base["saldo_remanescente"])
            if (metodo not in ("pc","consumidos") or not base["disponivel"]
                    or comprometido.get("status")!="OK" or not 0<=valor<=saldo
                    or moeda(comprometido.get("cache_comprometido"))!=valor
                    or moeda(comprometido.get("cache_disponivel"))!=saldo-valor):
                raise ValueError("Saldo comprometido não comprovado na mesma referência.")
            base.update(saldo_comprometido=float(valor),saldo_disponivel=float(saldo-valor),
                        comprometido_disponivel=True)
        except (ValueError,InvalidOperation,TypeError,KeyError):
            base.update(comprometido_disponivel=False,
                        motivo_comprometido="Saldo comprometido deve estar dentro do saldo comprovado na data de corte.")
    return base


def aplicar_comprometido_comum(wb):
    """Campo opcional PC/Itens; nunca adiciona valor ao VTA."""
    from openpyxl.styles import Alignment,PatternFill,Protection
    from openpyxl.worksheet.datavalidation import DataValidation
    c=wb["CONTROLE"]; m=wb["MEMORIA_RESULTADOS"]
    for row in c.iter_rows(min_row=28,max_row=28,min_col=1,max_col=8):
        for cel in row:
            if (cel.value is not None or any(cel.coordinate in r for r in c.merged_cells.ranges)
                    or any(cel.coordinate in dv for dv in c.data_validations.dataValidation)):
                raise ValueError("Área do saldo comprometido ocupada.")
    if any(m[f"AN{r}"].value is not None for r in range(1,5)):
        raise ValueError("Memória do saldo comprometido ocupada.")
    c.merge_cells("A28:F28"); c.merge_cells("G28:H28")
    c["A28"]="Saldo comprometido ainda não executado, atualizado no corte (PCs/Itens; Financeiro: coluna P)"
    c["A28"].alignment=Alignment(wrap_text=True,vertical="center")
    c["G28"].number_format='"R$" #,##0.00;[Red]-"R$" #,##0.00'
    c["G28"].fill=PatternFill("solid",fgColor="FFF2CC")
    c["G28"].protection=Protection(locked=False)
    c.row_dimensions[28].height=42
    dv=DataValidation(type="decimal",operator="greaterThanOrEqual",formula1="0",allow_blank=True,
                      showErrorMessage=True,showInputMessage=True,errorStyle="stop")
    dv.promptTitle="Parte do saldo"
    dv.prompt="Opcional, valor atualizado de solicitações ainda não executadas no mesmo corte. Não somar ao saldo."
    c.add_data_validation(dv); dv.add("G28")
    m["AN1"]="SALDO_COMPROMETIDO_PC_ITENS"
    m["AN2"]=('=IF(CONTROLE!$G$28="","INATIVO",IFERROR(IF(AND(OR($B$4="Itens",'
              'AND($B$4="PCs",OR(AND($W$49=1,CICLO_EM_EXECUCAO!$D$5=CONTROLE!$B$3,'
              'ISNUMBER(CICLO_EM_EXECUCAO!$A$9),ABS(CICLO_EM_EXECUCAO!$A$9-$D$35)<=0.005),'
              'AND(CONTROLE!$G$29="Sim",$AY$202="OK",ISNUMBER($AL$11),ABS($AL$11-$D$35)<=0.005)))),'
              'ISNUMBER($B$26),ISNUMBER($D$35),ISNUMBER(CONTROLE!$G$28),'
              'CONTROLE!$G$28>=0,CONTROLE!$G$28<=$D$35,'
              'ABS(CONTROLE!$G$28-ROUND(CONTROLE!$G$28,2))<0.00000001),"OK","REVISAR"),"REVISAR"))')
    m["AN3"]='=IF(AN2="OK",ROUND(CONTROLE!$G$28,2),"")'
    m["AN4"]='=IF(AN2="OK",ROUND(D35-AN3,2),"")'
    m.column_dimensions["AN"].hidden=True
    d=wb["RESULTADOS_DETALHE"]; antigo=d["B3"].value
    d["B3"]='=IF(MEMORIA_RESULTADOS!$AN$2="REVISAR","REVISE",'+antigo[1:]+')'


def ler_comprometido_comum(wb):
    if "CONTROLE" not in wb.sheetnames or "MEMORIA_RESULTADOS" not in wb.sheetnames:
        return {}
    c=wb["CONTROLE"]; m=wb["MEMORIA_RESULTADOS"]
    from _layout_controle_1243 import coordenada_controle
    if m["AN1"].value!="SALDO_COMPROMETIDO_PC_ITENS" or c[coordenada_controle(c,"G28")].value in (None,""):
        return {}
    return dict(ativo=True,valor=c[coordenada_controle(c,"G28")].value,status=m["AN2"].value,
                cache_comprometido=m["AN3"].value,cache_disponivel=m["AN4"].value)
