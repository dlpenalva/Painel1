"""Prévia incremental, deliberadamente NÃO oficial durante a homologação.

Cobertura inicial: ciclo único vigente C1–C4, sem aditivos, fotografia na
data do efeito ou ausência de movimentos no intervalo confirmada, escopo e elegibilidade confirmados. Excel e Python conferem
a mesma base; histórico já formalizado não é somado outra vez.
"""
from datetime import date, datetime
from decimal import Decimal
from openpyxl.styles import Alignment, Font, PatternFill, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from _vta_ciclo_isolado import apurar_vta_por_base_formalizada

MODO = "Último VTA (prévia)"
HISTORICO = "Reconstrução histórica"
ROTULO = "COMPOSIÇÃO DO VTA — EM VALIDAÇÃO"


def formula_previa():
    c = "CONTROLE!"
    ciclo = f'MATCH({c}$B$2,{{"C1","C2","C3","C4"}},0)'
    row = f'{ciclo}+2'
    alvo = f'INDEX(parametros!$A$1:$A$6,{row})'
    efeito = f'INDEX(parametros!$H$1:$H$6,{row})'
    foto = f'INDEX(parametros!$I$1:$I$6,{row})'
    ids = 'itens_Remanesc!$A$2:$A$200'
    q = f'CHOOSE({ciclo},itens_Remanesc!$E$2:$E$200,itens_Remanesc!$G$2:$G$200,itens_Remanesc!$I$2:$I$200,itens_Remanesc!$K$2:$K$200)'
    old = f'CHOOSE({ciclo},historico_VU!$C$2:$C$200,historico_VU!$D$2:$D$200,historico_VU!$E$2:$E$200,historico_VU!$F$2:$F$200)'
    new = f'CHOOSE({ciclo},historico_VU!$D$2:$D$200,historico_VU!$E$2:$E$200,historico_VU!$F$2:$F$200,historico_VU!$G$2:$G$200)'
    n = f'COUNTIF({ids},"<>")'
    validos = f'SUMPRODUCT(--({ids}<>""),--ISNUMBER({q}),--ISNUMBER({old}),--ISNUMBER({new}),--({q}>=0),--({old}>=0),--({new}>=0))'
    duplicados = f'SUMPRODUCT(--({ids}<>""),--(COUNTIF({ids},{ids})>1))'
    aditivos = 'COUNTA(aditivos!$A$2:$A$200,aditivos!$B$2:$B$200,aditivos!$D$2:$D$200)'
    gates = [
        f'{c}$G$17="{MODO}"',
        f'{c}$G$7="Sim"', f'ISNUMBER({c}$G$8)', f'{c}$G$8>0',
        f'{c}$G$9<>""', f'ISNUMBER({c}$G$14)',
        f'{c}$G$15="Sim"', f'{c}$G$16="Sim"',
        f'ISNUMBER({c}$B$3)', f'ISNUMBER({efeito})', f'ISNUMBER({foto})',
        f'OR({foto}={efeito},{c}$G$18="Sim")', f'{foto}<={c}$B$3', f'{c}$G$14<={efeito}', f'{efeito}<={c}$B$3',
        'COUNTIF(parametros!$A$2:$A$6,"Sim")=1', f'{alvo}="Sim"',
        f'{aditivos}=0', f'{n}>0', f'{validos}={n}', f'{duplicados}=0',
        'ISNUMBER(MEMORIA_RESULTADOS!$T$48)', 'MEMORIA_RESULTADOS!$T$48=0',
        f'COUNT(parametros!$E$3:INDEX(parametros!$E$1:$E$6,{row}))={ciclo}',
        f'SUMPRODUCT(--({ids}<>""),--(historico_VU!$A$2:$A$200={ids}))={n}',
        'SUMPRODUCT(--ISNUMBER(parametros!$E$3:$E$6),--(ABS(IFERROR(parametros!$E$3:$E$6-ROUND(parametros!$E$3:$E$6,4),0))>=0.0000000001))=0',
    ]
    impacto = f'SUMPRODUCT(IFERROR(ROUND({q}*{new},2)-ROUND({q}*{old},2),0),--({ids}<>""))'
    return '=IFERROR(IF(AND('+','.join(gates)+f'),ROUND({c}$G$8+{impacto},2),""),"")'


def aplicar_previa_base_formalizada(wb):
    ws = wb["CONTROLE"]
    for row in ws.iter_rows(min_row=13,max_row=19,min_col=4,max_col=8):
        for c in row:
            if (c.value is not None or any(c.coordinate in m for m in ws.merged_cells.ranges)
                    or any(c.coordinate in dv for dv in ws.data_validations.dataValidation)):
                raise ValueError(f"Área reservada à prévia de VTA ocupada: {c.coordinate}")
    ws.merge_cells("D13:H13")
    ws["D13"] = ROTULO
    ws["D13"].fill = PatternFill("solid", fgColor="DCE8F6")
    ws["D13"].font = Font(name="Calibri",bold=True,color="25465C")
    for r, label in ((14,"Data do último valor formalizado"),
                     (15,"A base cobre ciclos anteriores e preços vigentes?"),
                     (16,"Saldo integralmente elegível, sem outros movimentos?")):
        ws.merge_cells(start_row=r,start_column=4,end_row=r,end_column=6)
        ws.cell(r,4,label).alignment = Alignment(vertical="center",wrap_text=True)
        ws.merge_cells(start_row=r,start_column=7,end_row=r,end_column=8)
        ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0,32)
    ws.merge_cells("D17:F17")
    ws["D17"] = "Fonte a conferir (prévia)"
    ws.merge_cells("G17:H17")
    ws["G17"] = HISTORICO
    ws["G14"].number_format = "dd/mm/yyyy"
    for r in (14,15,16,17):
        c = ws[f"G{r}"]
        c.protection = Protection(locked=False)
        c.fill = PatternFill("solid",fgColor="FFF2CC")
        c.alignment = Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[17].height = max(ws.row_dimensions[17].height or 0,30)
    for formula, refs in ((f'"{HISTORICO},{MODO}"',("G17",)),('"Sim,Não"',("G15","G16"))):
        dv = DataValidation(type="list", formula1=formula,allow_blank=True,
                            showErrorMessage=True,errorStyle="stop")
        ws.add_data_validation(dv)
        for ref in refs:
            dv.add(ref)
    ws.conditional_formatting.add("G14:H16",FormulaRule(
        formula=[f'$G$17<>"{MODO}"'],fill=PatternFill("solid",fgColor="EEEEEE")))
    ws.merge_cells("D18:F18")
    ws["D18"] = "Sem consumo ou alteração entre início do efeito e fotografia de abertura? (se datas distintas)"
    ws["D18"].alignment = Alignment(wrap_text=True,vertical="center")
    ws.merge_cells("G18:H18")
    ws["G18"].protection = Protection(locked=False)
    ws["G18"].fill = PatternFill("solid",fgColor="FFF2CC")
    dv = DataValidation(type="list",formula1='"Sim,Não"',allow_blank=True,showErrorMessage=True,errorStyle="stop")
    ws.add_data_validation(dv)
    dv.add("G18")
    ws.row_dimensions[18].height = max(ws.row_dimensions[18].height or 0,42)
    ws.merge_cells("D19:H19")
    ws["D19"] = "Prévia sem aditivos; não altera o VTA oficial. Ver GUIA_VISUAL."
    ws["D19"].alignment = Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[19].height = max(ws.row_dimensions[19].height or 0,30)
    guia = wb["GUIA_VISUAL"]
    from _guia_visual_vta import _bloco, AZUL, CINZA, AMBAR, MOEDA
    _bloco(guia,"A54:J54","7. Composição pelo último VTA — prévia em validação",fundo=AZUL,negrito=True)
    _bloco(guia,"A55:F55","Novo VTA pela base formalizada (não oficial)")
    _bloco(guia,"G55:J55",formula_previa(),fundo=CINZA).number_format = MOEDA
    _bloco(guia,"A56:J56",f'=IF(CONTROLE!$G$17<>"{MODO}","Prévia não selecionada.",IF(ISNUMBER(G55),"Prévia calculada. Não substitui o VTA oficial.","BASE INSUFICIENTE: confira o instrumento, a data, o saldo elegível, o ciclo único e a ausência de aditivos."))',fundo=AMBAR)
    guia.row_dimensions[56].height = 40
    guia.print_area = "A1:J56"


def _data(valor):
    return valor.date() if isinstance(valor,datetime) else valor if isinstance(valor,date) else None


def _serializar(resultado):
    return {k:(float(v) if isinstance(v,Decimal) else
               [_serializar(p) for p in v] if k=="parcelas" else v)
            for k,v in resultado.items()}


def ler_previa_base_formalizada(wb):
    if "GUIA_VISUAL" not in wb.sheetnames:
        return {}
    c=wb["CONTROLE"]
    if c["G17"].value != MODO:
        return {"selecionada":False}
    def indisponivel(motivo):
        return {"selecionada":True,"disponivel":False,"valor":None,"motivo":motivo,"oficial":False}
    ciclo=str(c["B2"].value or "").upper()
    if ciclo not in ("C1","C2","C3","C4"):
        return indisponivel("Ciclo vigente ausente ou fora do escopo.")
    n=int(ciclo[1])
    p=wb["parametros"]
    if p.cell(n+2,1).value!="Sim" or sum(p.cell(r,1).value=="Sim" for r in range(2,7))!=1:
        return indisponivel("A prévia exige somente o ciclo vigente em apuração.")
    if c["G7"].value!="Sim" or not c["G9"].value or not isinstance(c["G8"].value,(int,float)) or isinstance(c["G8"].value,bool):
        return indisponivel("Último VTA ou instrumento não identificado.")
    for row in range(3,n+3):
        pct=p.cell(row,5).value
        if not isinstance(pct,(int,float)) or isinstance(pct,bool):
            return indisponivel("Percentual histórico ou atual ausente.")
        if abs(pct-round(pct,4))>=1e-10:
            return indisponivel("Percentual com precisão superior a duas casas.")
    a=wb["aditivos"]
    if any(a.cell(r,k).value not in (None,"") for r in range(2,201) for k in (1,2,4)):
        return indisponivel("Aditivos requerem conferência específica; prévia não disponível.")
    if wb["MEMORIA_RESULTADOS"]["T48"].value != 0:
        return indisponivel("Conferência de aditivos ausente ou pendente.")
    ir=wb["itens_Remanesc"]
    h=wb["historico_VU"]
    parcelas=[]
    for r in range(2,201):
        item=ir.cell(r,1).value
        if item in (None,""):
            continue
        if h.cell(r,1).value!=item:
            return indisponivel("Histórico de preços não corresponde aos itens.")
        vals=(ir.cell(r,2*n+3).value,h.cell(r,n+2).value,h.cell(r,n+3).value)
        if not all(isinstance(v,(int,float)) and not isinstance(v,bool) for v in vals):
            return indisponivel("Quantidade ou preço histórico não calculado.")
        parcelas.append(dict(item=item,quantidade=vals[0],vu_anterior=vals[1],vu_novo=vals[2]))
    resultado=apurar_vta_por_base_formalizada(
        anterior=c["G8"].value,data_base=_data(c["G14"].value),
        data_efeito=_data(p.cell(n+2,8).value),data_quantidades=_data(p.cell(n+2,9).value),
        data_corte=_data(c["B3"].value),escopo_confirmado=c["G15"].value=="Sim",
        precos_confirmados=c["G15"].value=="Sim",movimentos_confirmados=c["G16"].value=="Sim",
        parcelas=parcelas,movimentos_nao_incluidos=0,
        sem_movimentos_entre_datas=c["G18"].value=="Sim",
    )
    if not resultado["disponivel"]:
        return indisponivel(resultado["motivo"])
    cache=wb["GUIA_VISUAL"]["G55"].value
    if not isinstance(cache,(int,float)) or isinstance(cache,bool):
        return indisponivel("Recalcule a Coleta no Excel para conferir a prévia.")
    if abs(Decimal(str(cache))-resultado["valor"])>Decimal("0.005"):
        return indisponivel("A fórmula Excel e a composição Python divergem.")
    return dict(_serializar(resultado),selecionada=True,oficial=False)
