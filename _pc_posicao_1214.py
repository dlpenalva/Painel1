"""Seleção PC da posição atual quando abertura e consumo têm referência comum.

Aplicação restrita à Coleta candidata 12.14; arquivos anteriores conservam
a política histórica. A ausência de abertura segue no ramo legado nesta fase.
Não altera o potencial nem o retroativo por PC.
"""
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from math import isfinite
from _versao import COLETA_VERSOES_MOTOR_1214


def _data(x):
    return x.date() if isinstance(x, datetime) else x if isinstance(x, date) else None


def _numero(x):
    return isinstance(x,(int,float,Decimal)) and not isinstance(x,bool) and isfinite(x)


def formula_prova_pc():
    c='CICLO_EM_EXECUCAO!'
    ids=c+'$A$13:$A$211'
    f=c+'$F$13:$F$211'
    g=c+'$G$13:$G$211'
    p=c+'$P$13:$P$211'
    q=c+'$Q$13:$Q$211'
    foto='INDEX(parametros!$I$2:$I$6,MATCH(CONTROLE!$B$2,parametros!$B$2:$B$6,0))'
    d=c+'$D$5'
    n=f'SUMPRODUCT(--({ids}<>""))'
    validos=f'SUMPRODUCT(--({ids}<>""),--ISNUMBER({f}),--({f}>=0),--ISNUMBER({g}),--({g}>=0),--({p}=CONTROLE!$B$2),--({q}={foto}))'
    # 12.18: BD6 prova a referência por linha, inclusive a abertura zero do
    # item nascido no ciclo. Manter F/G numéricos e não negativos em todas.
    valores=f'SUMPRODUCT(--({ids}<>""),--ISNUMBER({f}),--({f}>=0),--ISNUMBER({g}),--({g}>=0))'
    comum=f'OR({validos}={n},AND($BD$6={n},$BD$5={n},{valores}={n}))'
    futuros=f'COUNTIFS(aditivos!$A$2:$A$200,"<>",aditivos!$B$2:$B$200,">"&{d})'
    return (f'IFERROR(AND($W$49=1,ISNUMBER({d}),ISNUMBER({foto}),{foto}>0,'
            f'ISNUMBER(CONTROLE!$B$3),{d}>={foto},{d}<=CONTROLE!$B$3,'
            f'{c}$C$3=CONTROLE!$B$2,{n}>0,{comum},{futuros}=0),FALSE)')


def aplicar_prioridade_pc(wb):
    mem=wb["MEMORIA_RESULTADOS"]
    if any(mem[a].data_type!="f" for a in ("T49","T50","W52","E26")):
        raise ValueError("Cadeia PC de seleção temporal não reconhecida.")
    cond='AND($B$4="PCs",ISNUMBER($T$26),$T$26=0)'
    for cel,expr in (
        ("T49",f'IF({cond},IF({formula_prova_pc()},1,0),'),
        ("T50",f'IF(AND({cond},$T$49=1),ROUND(SUM(CICLO_EM_EXECUCAO!$F$13:$F$211),2),'),
    ):
        mem[cel]='='+expr+mem[cel].value[1:]+')'
    # Não relaxar o gate de aditivos nem afirmar que falta a abertura
    # quando a posição atual foi selecionada apesar de haver abertura.
    for cel,old,new in (
        ("W52",'IF($T$49=1,"POSICAO ATUAL SEM FOTOGRAFIA','IF(AND($T$49=1,$T$26>0),"POSICAO ATUAL SEM FOTOGRAFIA'),
        ("E26",'OR($T$49=1,AND(ISNUMBER($W$51)','OR(AND($T$49=1,$T$26>0),AND(ISNUMBER($W$51)'),
    ):
        f=mem[cel].value
        if f.count(old)!=1:
            raise ValueError(f"Memória {cel} fora da forma esperada para prioridade PC.")
        mem[cel]=f.replace(old,new)
    det=wb["RESULTADOS_DETALHE"]
    if det["A39"].data_type!="f":
        raise ValueError("Observação da posição física não reconhecida.")
    det["A39"]='=IF(AND(MEMORIA_RESULTADOS!$B$4="PCs",MEMORIA_RESULTADOS!$T$49=1,MEMORIA_RESULTADOS!$T$26=0),"Posição atual validada: consumo físico e saldo na mesma referência da abertura; potencial PC separado.",'+det["A39"].value[1:]+')'


def ler_prova_posicao_pc(wb):
    """Usa os dados da fotografia, não o valor final nem a seleção T49."""
    if "CONTROLE" not in wb.sheetnames or wb["CONTROLE"]["B16"].value not in COLETA_VERSOES_MOTOR_1214:
        return None
    m=wb["MEMORIA_RESULTADOS"]
    if m["B4"].value!="PCs":
        return None
    falta=m["T26"].value
    if not _numero(falta) or falta!=0:
        return {"abertura_completa":False,"atual":False,"ramo_legado":True}
    out={"abertura_completa":True,"atual":False,"ramo_legado":False}
    c=wb["CONTROLE"]
    ciclo=c["B2"].value
    if ciclo not in ("C0","C1","C2","C3","C4") or "CICLO_EM_EXECUCAO" not in wb.sheetnames:
        return out
    ws=wb["CICLO_EM_EXECUCAO"]
    foto=_data(wb["parametros"].cell(int(ciclo[1])+2,9).value)
    d=_data(ws["D5"].value)
    corte=_data(c["B3"].value)
    if not (m["W49"].value==1 and ws["C3"].value==ciclo and foto and d and corte and foto<=d<=corte):
        return out
    for row in wb["aditivos"].iter_rows(min_row=2,max_row=200,min_col=1,max_col=2):
        efeito=_data(row[1].value)
        if row[0].value not in (None,"") and efeito and efeito>d:
            return out
    itens=[row for row in ws.iter_rows(min_row=13,max_row=211,min_col=1,max_col=17)
           if row[0].value not in (None,"")]
    if not itens or any(not (_numero(row[5].value) and row[5].value>=0 and _numero(row[6].value)
            and row[6].value>=0) for row in itens):
        return out

    def mesma_foto(row):
        return row[15].value==ciclo and _data(row[16].value)==foto

    if not all(mesma_foto(row) for row in itens):
        # Repetir a prova de BD6 pelas fontes, sem aceitar o total do Excel
        # como evidência. Preservar a regra original das Coletas anteriores.
        from _versao import COLETA_VERSOES_E6_POS_FOTOGRAFIA
        if (c["B16"].value not in COLETA_VERSOES_E6_POS_FOTOGRAFIA or "posicao_contratual" not in wb.sheetnames
                or "itens_Remanesc" not in wb.sheetnames):
            return out
        from _vta_referencia_financeiro_segura import _nascido_apos_foto
        rem = wb["itens_Remanesc"]
        if sum(cell.value not in (None, "") for (cell,) in rem.iter_rows(
                min_row=2, max_row=200, max_col=1)) != len(itens):
            return out
        for row in itens:
            j = row[0].row
            if row[10].value != "OK" or not (mesma_foto(row) or
                    _nascido_apos_foto(wb, j-11, j, int(ciclo[1]), foto, d)):
                return out
        out["linhas_nascidas_apos_foto"] = [row[0].row for row in itens if not mesma_foto(row)]
    out.update(atual=True,data=foto.isoformat(),data_posicao=d.isoformat())
    return out
