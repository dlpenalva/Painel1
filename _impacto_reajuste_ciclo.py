"""Impacto monetário de cada reajuste na data de efeito.
Não confundir diferença de execução com contribuição do reajuste.
Sem base elegível comprovada, deixar indisponível, não zero.
"""
from decimal import Decimal
from _classificacao_economica import moeda
COLUNAS=("AU","AV","AW","AX")

def impacto_por_item(quantidade,anterior,novo):
    if isinstance(quantidade,bool):
        raise ValueError("Quantidade inválida.")
    q=Decimal(str(quantidade))
    if not q.is_finite() or q<0:
        raise ValueError("Quantidade inválida.")
    if q==0:
        return Decimal("0.00")
    a=Decimal(str(anterior)); b=Decimal(str(novo))
    if not a.is_finite() or not b.is_finite() or min(a,b)<0:
        raise ValueError("Preço inválido.")
    return moeda(q*b)-moeda(q*a)

def impacto_ciclo(parcelas):
    if not parcelas:
        return None
    try:
        return float(sum((impacto_por_item(p["qtd"],p["anterior"],p["novo"]) for p in parcelas),Decimal(0)))
    except (ValueError,TypeError,KeyError,ArithmeticError):
        return None

def formula_item(r,n):
    k=n+2; q=f'itens_Remanesc!{("E","G","I","K")[n-1]}{r}'
    ident=f'itens_Remanesc!A{r}'
    antes=f'historico_VU!{("C","D","E","F")[n-1]}{r}'
    depois=f'historico_VU!{("D","E","F","G")[n-1]}{r}'
    efeito=f'parametros!$H${k}'
    # Base sem aditivo não prova a quantidade na data de efeito quando
    # houve movimento do próprio ciclo até a fotografia.
    adt=f'COUNTIFS(aditivos!$A$2:$A$200,{ident},aditivos!$C$2:$C$200,"C{n}",aditivos!$B$2:$B$200,"<="&{efeito})'
    return (f'=IFERROR(IF({ident}="","",IF(AND(COUNTIF(itens_Remanesc!$A$2:$A$200,{ident})=1,'
            f'historico_VU!A{r}={ident},ISNUMBER({q}),{q}>=0,{adt}=0),'
            f'IF({q}=0,0,IF(AND(ISNUMBER({antes}),ISNUMBER({depois}),{antes}>=0,{depois}>=0),'
            f'ROUND({q}*{depois},2)-ROUND({q}*{antes},2),"")),"")),"")')

def instalar_impactos(wb):
    from openpyxl.styles import Protection
    m=wb["MEMORIA_RESULTADOS"]
    if m["AT6"].value is not None:
        raise ValueError("Memória de base C0 ocupada.")
    m["AT6"]='=IF(AND(ISNUMBER(B20),B20>0),0,"")'
    for n,col in enumerate(COLUNAS,1):
        if any(m[f"{col}{r}"].value is not None for r in range(1,202)):
            raise ValueError("Memória de impacto ocupada: "+col)
        m.column_dimensions[col].hidden=True
        m[f"{col}1"]=f"IMPACTO_REAJUSTE_C{n}"
        for r in range(2,201):
            cel=m[f"{col}{r}"];cel.value=formula_item(r,n)
            cel.protection=Protection(locked=True)
        k=n+2; pct=f'parametros!$E${k}'; efeito=f'parametros!$H${k}'; foto=f'parametros!$I${k}'
        faixa=f'${col}$2:${col}$200'; ids='itens_Remanesc!$A$2:$A$200'
        provas=f'AND(ISNUMBER({efeito}),{efeito}<=CONTROLE!$B$3,ISNUMBER({foto}),{foto}={efeito},$T$48=0,COUNT({faixa})=COUNTIF({ids},"<>"),COUNT({faixa})>0)'
        m[f"{col}201"]=(f'=IFERROR(IF(AND(CONTROLE!$B$2>="C{n}",ISNUMBER({pct}),ISNUMBER(parametros!$C${k})),'
                         f'IF(AND(CONTROLE!$B$2="C{n}",$AT$4="OK"),ROUND(SUM(itens_Remanesc!$BL$2:$BL$200),2),'
                         f'IF({pct}=0,0,IF({provas},ROUND(SUM({faixa}),2),""))),""),"")')
        m[f"{col}201"].protection=Protection(locked=True)
