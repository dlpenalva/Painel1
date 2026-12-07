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


def classificar_metodo(memoria, composicao, financeiro=None):
    """Projeção canônica: desconhecido permanece None; não muda a regra PC."""
    v=memoria.get("vta") or {}
    metodo=v.get("metodo")
    if financeiro and financeiro.get("ativo"):
        return {"metodo":"financeiro",**financeiro}
    if metodo=="consumidos":
        p=(memoria.get("ajustes_execucao_resumo") or {}).get("pagamento_pendente") or {}
        return {"metodo":metodo,"disponivel":bool(v.get("disponivel")) and (not p or bool(p.get("disponivel"))),
                "pago":None,"principal_pendente":p.get("principal_pendente"),
                "retroativo_potencial_apurado":p.get("retroativo_potencial_apurado"),
                "retroativo_potencial_vta":p.get("retroativo_potencial_apurado") if p.get("disponivel") and not p.get("potencial_negativo_pendente_decisao") else None,
                "saldo_comprometido":None,"saldo_remanescente":v.get("potencial_restante_atualizado"),
                "glosa":(memoria.get("ajustes_execucao_resumo") or {}).get("total_glosa"),
                "vta":v.get("valor_total_atualizado")}
    if metodo=="pc":
        return {"metodo":metodo,"disponivel":bool(v.get("disponivel")),
                "pago":None,"principal_pendente":None,"saldo_comprometido":None,
                "glosa":None,"saldo_remanescente":v.get("potencial_restante_atualizado"),
                "retroativo_potencial_apurado":composicao.get("retroativo_potencial_apurado"),
                "retroativo_potencial_vta":composicao.get("retroativo_potencial_vta"),
                "vta":v.get("valor_total_atualizado")}
    return {"metodo":metodo,"disponivel":bool(v.get("disponivel")),
            "pago":composicao.get("total_execucao_base") if metodo=="financeiro" else None,
            "retroativo_reconhecido":composicao.get("retroativo_implicito"),
            "principal_pendente":None,"retroativo_potencial_apurado":None,
            "retroativo_potencial_vta":None,"saldo_comprometido":None,"glosa":None,
            "saldo_remanescente":v.get("potencial_restante_atualizado"),
            "vta":v.get("valor_total_atualizado")}
