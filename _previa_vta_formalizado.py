"""Cálculo pelo último VTA formalizado. Só `_conferencia_incremental_1243` o torna oficial.

Cobertura: ciclo vigente C1–C4, sozinho ou com ciclos anteriores ainda não
formalizados (12.44); base e elegibilidade confirmadas; fotografia na data do efeito,
ausência de movimentos confirmada ou quantidade elegível comprovada por item. Alterações contratuais não
incluídas na base entram por valor líquido explicitamente comprovado. Excel e Python conferem
a mesma base; histórico já formalizado não é somado outra vez.
"""
from datetime import date, datetime
from decimal import Decimal
from openpyxl.styles import Alignment, Font, PatternFill, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from _vta_ciclo_isolado import apurar_vta_por_base_formalizada
from _vta_referencia_temporal import quantidade_na_data_efeito

MODO_LEGADO = "Último VTA (prévia)"
MODO = "Último VTA formalizado"
HISTORICO = "Reconstrução histórica"
MOV_ATUAL = "Movimentos atual"
MOV_ABERTURA = "Movimentos abertura"
# 12.38: sem "EM TESTE"; preservados "opcional" e "comece pela linha 17".
ROTULO = "VTA A PARTIR DO ÚLTIMO VALOR OFICIAL — OPCIONAL (COMECE PELA LINHA 17)"
# Coleta 12.15: perguntas reescritas em linguagem simples. Os VALORES das listas
# (G15:G18) nao mudam: Excel e Python comparam esses textos literalmente,
# inclusive nas travas E1-E7. Cada opcao e explicada na mensagem de entrada.
ROTULOS_PREVIA = {
    14: "Data do último valor oficial do contrato (último termo ou apostila)",
    # 12.44: a mesma célula passa a dizer ATÉ QUAL ciclo a base já foi reajustada.
    15: "Até qual ciclo o último VTA formalizado já incorpora os reajustes concedidos?",
    16: "Você conferiu os itens que entram no reajuste e os acréscimos/supressões, sem contar nada duas vezes?",
    17: "COMECE AQUI: como calcular o VTA? Na dúvida, mantenha \"Reconstrução histórica\" e ignore as outras perguntas deste quadro.",
    18: "A contagem dos itens é de outra data que não o início do reajuste? Qual usar?",
    19: "Acréscimos ou supressões que ainda não estão no valor oficial (R$; supressão em negativo)",
}
PROMPTS_PREVIA = {
    "G14": ("Último valor oficial", "Data do último termo aditivo ou apostila que fixou o valor do contrato."),
    "G15": ("Último ciclo incorporado", "Veja no instrumento o último ciclo já somado ao valor informado, mesmo que assinado depois. Ciclo precluso não muda a resposta. Nenhum: só o valor original e aditivos. Não informe o ciclo em apuração."),
    "G16": ("Conferência feita?", "Sim: você conferiu quais itens entram no reajuste e os acréscimos/supressões, sem contar nada duas vezes. Não: o cálculo fica bloqueado."),
    "G17": ("Como calcular o VTA", "Reconstrução histórica (padrão): o Cl8us refaz a conta desde o início do contrato. Último VTA formalizado: parte do último valor oficial e soma só o reajuste novo."),
    "G18": ("Qual contagem usar", "Abertura: contagem do início do ciclo, nada mudou até o reajuste. Atual: contagem atual, nada mudou desde o reajuste. Movimentos: use a contagem e informe consumo/alterações em itens_Remanesc BM:BN. Não: nenhuma (bloqueia)."),
}


def _escolher_numero(ciclo, referencias):
    """CHOOSE preserva ausência real; nunca transforma célula vazia em zero."""
    return f'CHOOSE({ciclo},'+','.join(f'IF(ISNUMBER({ref}),{ref},"")' for ref in referencias)+')'


def formulas_por_item(r):
    """Memória por item: quantidade elegível e impacto, sem fórmula gigante."""
    c="CONTROLE!"
    ciclo=f'MATCH({c}$B$2,{{"C1","C2","C3","C4"}},0)'
    row=f'{ciclo}+2'
    efeito=f'INDEX(parametros!$H$1:$H$6,{row})'
    foto=f'INDEX(parametros!$I$1:$I$6,{row})'
    data_atual='INDIRECT("CICLO_EM_EXECUCAO!$D$5")'
    ciclo_atual='INDIRECT("CICLO_EM_EXECUCAO!$C$3")'
    id_atual=f'INDIRECT("CICLO_EM_EXECUCAO!$A${r+11}")'
    qtd_atual=f'INDIRECT("CICLO_EM_EXECUCAO!$C${r+11}")'
    atual_base=f'AND(MEMORIA_RESULTADOS!$W$49=1,{ciclo_atual}={c}$B$2,ISNUMBER({data_atual}),{data_atual}<={c}$B$3)'
    atual_ok=f'IFERROR(AND({atual_base},OR({data_atual}={efeito},{c}$G$18="Atual")),FALSE)'
    abertura_ok=f'AND(ISNUMBER({foto}),{foto}<={c}$B$3,OR({foto}={efeito},{c}$G$18="Sim",{c}$G$18="Abertura"))'
    abertura=_escolher_numero(ciclo,[f'${col}{r}' for col in ("E","G","I","K")])
    old=_escolher_numero(ciclo,[f'historico_VU!${col}{r}' for col in ("C","D","E","F")])
    new=_escolher_numero(ciclo,[f'historico_VU!${col}{r}' for col in ("D","E","F","G")])
    item=f'$A{r}'
    direta=f'$BJ{r}'
    q=f'$BK{r}'
    # Consumo e alterações líquidas pertencem ao intervalo cronológico
    # explicitamente escolhido. Célula vazia NÃO comprova movimento zero.
    consumo=f'$BM{r}'
    alteracoes=f'$BN{r}'
    def reconstruir(saldo, data, prova):
        valor=f'ROUND({saldo}+IF({data}>{efeito},1,-1)*({consumo}-{alteracoes}),2)'
        return (f'IF(AND({prova},ISNUMBER({data}),ISNUMBER({efeito}),{data}<>{efeito},'
                f'ISNUMBER({saldo}),{saldo}>=0,ISNUMBER({consumo}),{consumo}>=0,'
                f'ISNUMBER({alteracoes}),{valor}>=0),{valor},"")')
    recon_atual=reconstruir(qtd_atual,data_atual,f'AND({atual_base},{id_atual}={item})')
    # A fotografia de itens_Remanesc é SEM aditivos do próprio ciclo.
    # Quando há movimento até a foto, não assumir abrangência: BJ ou
    # posição atual comprovada permitem informar a quantidade elegível.
    sem_adt=f'COUNTIFS(aditivos!$A$2:$A$200,{item},aditivos!$C$2:$C$200,{c}$B$2,aditivos!$B$2:$B$200,"<="&{foto})=0'
    abertura_ok=f'AND({abertura_ok},{sem_adt})'
    recon_abertura=reconstruir(abertura,foto,f'AND(ISNUMBER({foto}),{foto}<={c}$B$3,{sem_adt})')
    qtd=(f'=IFERROR(IF({item}="","",IF({direta}<>"",IF(ISNUMBER({direta}),{direta},""),'
         f'IF({c}$G$18="{MOV_ATUAL}",{recon_atual},IF({c}$G$18="{MOV_ABERTURA}",{recon_abertura},'
         f'IF({atual_ok},IF(AND({id_atual}={item},ISNUMBER({qtd_atual})),{qtd_atual},""),'
         f'IF({abertura_ok},{abertura},"")))))),"")')
    impacto=(f'=IFERROR(IF(OR({item}="",COUNTIF($A$2:$A$200,{item})<>1,historico_VU!$A{r}<>{item},NOT(ISNUMBER({q})),{q}<0),"",'
             f'IF({q}=0,0,IF(AND(ISNUMBER({old}),ISNUMBER({new}),{old}>=0,{new}>=0),'
             f'ROUND({q}*{new},2)-ROUND({q}*{old},2),""))),"")')
    return qtd,impacto


def formula_previa():
    c = "CONTROLE!"
    ciclo = f'MATCH({c}$B$2,{{"C1","C2","C3","C4"}},0)'
    row = f'{ciclo}+2'
    alvo = f'INDEX(parametros!$A$1:$A$6,{row})'
    efeito = f'INDEX(parametros!$H$1:$H$6,{row})'
    ids = 'itens_Remanesc!$A$2:$A$200'
    impactos = 'itens_Remanesc!$BL$2:$BL$200'
    n = f'COUNTIF({ids},"<>")'
    validos = f'COUNT({impactos})'
    aditivos = 'COUNTA(aditivos!$A$2:$A$200,aditivos!$B$2:$B$200,aditivos!$D$2:$D$200)'
    gates = [
        f'{c}$G$17="{MODO}"',
        f'{c}$G$7="Sim"', f'ISNUMBER({c}$G$8)', f'{c}$G$8>0',
        f'{c}$G$9<>""', f'ISNUMBER({c}$G$14)',
        'MEMORIA_RESULTADOS!$CN$4=TRUE', f'{c}$G$16="Sim"',
        f'ISNUMBER({c}$B$3)', f'ISNUMBER({efeito})',
        # Instrumento posterior ao efeito só é aceito com o ciclo incorporado declarado em G15.
        f'OR({c}$G$14<=INDEX(parametros!$H$1:$H$6,MEMORIA_RESULTADOS!$CN$2+2),'
        f'AND(ISNUMBER(MEMORIA_RESULTADOS!$CN$3),{c}$G$14<={c}$B$3))', f'{efeito}<={c}$B$3',
        'MEMORIA_RESULTADOS!$CN$6=TRUE', f'{alvo}="Sim"',
        f'OR(AND({aditivos}=0,{c}$G$19="",MEMORIA_RESULTADOS!$B$24="",N(MEMORIA_RESULTADOS!$N$263)=0),ISNUMBER({c}$G$19))',
        'MEMORIA_RESULTADOS!$B$25=""',
        f'{n}>0', f'{validos}={n}',
        'ISNUMBER(MEMORIA_RESULTADOS!$T$48)', 'MEMORIA_RESULTADOS!$T$48=0',
        'MEMORIA_RESULTADOS!$T$58<>1',
        f'COUNT(parametros!$E$3:INDEX(parametros!$E$1:$E$6,{row}))={ciclo}',
        # Validação escalar: percentuais futuros vazios não entram em ROUND.
        *[f'IF({row}>={r},IFERROR(AND(ISNUMBER(parametros!$E${r}),ABS(parametros!$E${r}-ROUND(parametros!$E${r},4))<0.0000000001),FALSE),TRUE)'
          for r in range(3,7)],
    ]
    total=(f'ROUND(ROUND({c}$G$8,2)-MEMORIA_RESULTADOS!$CN$21+N(MEMORIA_RESULTADOS!$CN$5)'
           f'+SUM({impactos})+ROUND(N({c}$G$19),2),2)')
    return '=IFERROR(IF(AND('+','.join(gates)+f'),IF({total}>=0,{total},""),""),"")'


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
    for r, label in ((14,ROTULOS_PREVIA[14]),
                     (15,ROTULOS_PREVIA[15]),
                     (16,ROTULOS_PREVIA[16])):
        ws.merge_cells(start_row=r,start_column=4,end_row=r,end_column=6)
        ws.cell(r,4,label).alignment = Alignment(vertical="center",wrap_text=True)
        ws.merge_cells(start_row=r,start_column=7,end_row=r,end_column=8)
        ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0,32)
    ws.merge_cells("D17:F17")
    ws["D17"] = ROTULOS_PREVIA[17]
    ws["D17"].alignment = Alignment(vertical="center",wrap_text=True)
    ws.merge_cells("G17:H17")
    ws["G17"] = HISTORICO
    ws["G14"].number_format = "dd/mm/yyyy"
    for r in (14,15,16,17):
        c = ws[f"G{r}"]
        c.protection = Protection(locked=False)
        c.fill = PatternFill("solid",fgColor="FFF2CC")
        c.alignment = Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[17].height = max(ws.row_dimensions[17].height or 0,30)
    for formula, refs in ((f'"{HISTORICO},{MODO}"',("G17",)),('"Nenhum,C1,C2,C3,C4"',("G15",)),('"Sim,Não"',("G16",))):
        dv = DataValidation(type="list", formula1=formula,allow_blank=True,
                            showErrorMessage=True,errorStyle="stop")
        dv.showInputMessage = True
        dv.promptTitle, dv.prompt = PROMPTS_PREVIA[refs[0]]
        ws.add_data_validation(dv)
        for ref in refs:
            dv.add(ref)
    # So mensagem de ajuda: nenhuma entrada antes aceita passa a ser recusada.
    dv_data = DataValidation(type="date",operator="greaterThan",formula1="32874",allow_blank=True,
                             showErrorMessage=False,showInputMessage=True)
    dv_data.promptTitle, dv_data.prompt = PROMPTS_PREVIA["G14"]
    dv_data.errorTitle, dv_data.error = "Data inválida", "Informe uma data (dd/mm/aaaa)."
    ws.add_data_validation(dv_data)
    dv_data.add("G14")
    ws.conditional_formatting.add("G14:H16",FormulaRule(
        formula=[f'$G$17<>"{MODO}"'],fill=PatternFill("solid",fgColor="EEEEEE")))
    ws.merge_cells("D18:F18")
    ws["D18"] = ROTULOS_PREVIA[18]
    ws["D18"].alignment = Alignment(wrap_text=True,vertical="center")
    ws.merge_cells("G18:H18")
    ws["G18"].protection = Protection(locked=False)
    ws["G18"].fill = PatternFill("solid",fgColor="FFF2CC")
    dv = DataValidation(type="list",formula1=f'"Abertura,Atual,Não,{MOV_ABERTURA},{MOV_ATUAL}"',allow_blank=True,showErrorMessage=True,errorStyle="stop")
    ws.add_data_validation(dv)
    dv.add("G18")
    dv.showInputMessage=True
    dv.promptTitle, dv.prompt = PROMPTS_PREVIA["G18"]

    ws.row_dimensions[18].height = max(ws.row_dimensions[18].height or 0,42)
    ws.merge_cells("D19:F19")
    ws["D19"] = ROTULOS_PREVIA[19]
    ws["D19"].alignment = Alignment(wrap_text=True,vertical="center")
    ws.merge_cells("G19:H19")
    ws["G19"].protection = Protection(locked=False)
    ws["G19"].fill = PatternFill("solid",fgColor="FFF2CC")
    ws["G19"].number_format = '"R$" #,##0.00;[Red]-"R$" #,##0.00'

    ws.row_dimensions[19].height = max(ws.row_dimensions[19].height or 0,36)
    # Coleta 12.15: perguntas mais longas e didaticas precisam de mais altura.
    for r in range(14, 20):
        ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0, 46)
    dv_mov=DataValidation(type="decimal",operator="between",formula1="-1E15",formula2="1E15",allow_blank=True,showErrorMessage=True,showInputMessage=True,errorStyle="stop")
    dv_mov.promptTitle="Acréscimos/supressões fora"
    dv_mov.prompt="Some só o valor comprovado que ainda não está no último valor oficial. Supressão: valor negativo. Zero: tudo já está incluído. Não some o retroativo de novo."
    ws.add_data_validation(dv_mov)
    dv_mov.add("G19")
    ws.conditional_formatting.add("G18:H19",FormulaRule(
        formula=[f'$G$17<>"{MODO}"'],fill=PatternFill("solid",fgColor="EEEEEE")))
    ir=wb["itens_Remanesc"]
    if ir["BJ1"].value is not None:
        raise ValueError("Coluna BJ de itens_Remanesc já ocupada.")
    ir["BJ1"]="QTD ELEGÍVEL NO INÍCIO DO EFEITO (somente quando necessário)"
    ir["BJ1"].font=Font(name="Calibri",bold=True,color="25465C")
    ir["BJ1"].alignment=Alignment(wrap_text=True,vertical="center")
    ir["BJ1"].fill=PatternFill("solid",fgColor="DCE8F6")
    ir.column_dimensions["BJ"].width=24
    ir.column_dimensions["BJ"].hidden=False
    dv_q=DataValidation(type="decimal",operator="greaterThanOrEqual",formula1="0",allow_blank=True,showErrorMessage=True,errorStyle="stop")
    ir.add_data_validation(dv_q)
    dv_q.add("BJ2:BJ200")
    dv_q.showInputMessage=True
    dv_q.promptTitle="Quantidade elegível"
    dv_q.prompt="Somente se necessário: quantidade comprovada na data de início dos efeitos, reconstituída com consumo e alterações. Zero explícito é válido para item não elegível."
    for r in range(2,201):
        q=ir[f"BJ{r}"]
        q.number_format="#,##0.00"
        q.protection=Protection(locked=False)
        q.fill=PatternFill("solid",fgColor="FFF2CC")
    for col,rotulo in (("BK","QUANTIDADE ELEGÍVEL COMPROVADA"),("BL","IMPACTO ECONÔMICO ELEGÍVEL")):
        if any(ir[f"{col}{r}"].value is not None for r in range(1,201)):
            raise ValueError(f"Coluna auxiliar {col} já ocupada.")
        ir[f"{col}1"]=rotulo
        ir.column_dimensions[col].hidden=True
    for r in range(2,201):
        q,impacto=formulas_por_item(r)
        for col,formula,fmt in (("BK",q,"#,##0.00"),("BL",impacto,'#,##0.00')):
            cel=ir[f"{col}{r}"]
            cel.value=formula
            cel.protection=Protection(locked=True)
            cel.number_format=fmt
    for col,rotulo in (("BM","CONSUMO COMPROVADO ENTRE DATAS"),("BN","ALTERAÇÕES LÍQUIDAS ENTRE DATAS")):
        if any(ir[f"{col}{r}"].value is not None for r in range(1,201)):
            raise ValueError(f"Coluna de movimentos {col} já ocupada.")
        ir[f"{col}1"]=rotulo
        ir[f"{col}1"].font=Font(name="Calibri",bold=True,color="25465C")
        ir[f"{col}1"].alignment=Alignment(wrap_text=True,vertical="center")
        ir[f"{col}1"].fill=PatternFill("solid",fgColor="DCE8F6")
        ir.column_dimensions[col].width=24
        ir.column_dimensions[col].hidden=False
        dv=DataValidation(type="decimal",operator="greaterThanOrEqual" if col=="BM" else "between",
                          formula1="0" if col=="BM" else "-1E15",formula2=None if col=="BM" else "1E15",
                          allow_blank=True,showErrorMessage=True,showInputMessage=True,errorStyle="stop")
        dv.promptTitle="Movimentos comprovados"
        dv.prompt=("Consumo não negativo entre as duas datas, inclusive zero comprovado."
                   if col=="BM" else "Acréscimos menos supressões no mesmo intervalo, em quantidade. Zero explícito se não houver.")
        ir.add_data_validation(dv)
        dv.add(f"{col}2:{col}200")
        for r in range(2,201):
            cel=ir[f"{col}{r}"]
            cel.number_format="#,##0.00"
            cel.protection=Protection(locked=False)
            cel.fill=PatternFill("solid",fgColor="FFF2CC")
    guia = wb["GRAFICOS"]
    from _guia_visual_vta import _bloco, AZUL, CINZA, AMBAR, MOEDA
    _bloco(guia,"A54:J54","7. Composição pelo último VTA — prévia em validação",fundo=AZUL,negrito=True)
    _bloco(guia,"A55:F55","Novo VTA pela base formalizada (não oficial)")
    _bloco(guia,"G55:J55",formula_previa(),fundo=CINZA).number_format = MOEDA
    _bloco(guia,"A56:J56",f'=IF(CONTROLE!$G$17<>"{MODO}","Prévia não selecionada.",IF(ISNUMBER(G55),"Prévia calculada. Não substitui o VTA oficial.","BASE INSUFICIENTE: confira instrumento, data, quantidade elegível, ciclo único e valor líquido de movimentos."))',fundo=AMBAR)
    guia.row_dimensions[56].height = 40
    guia.print_area = "A1:J56"


def _data(valor):
    return valor.date() if isinstance(valor,datetime) else valor if isinstance(valor,date) else None


def _serializar(resultado):
    return {k:(float(v) if isinstance(v,Decimal) else
               [_serializar(p) for p in v] if k=="parcelas" else v)
            for k,v in resultado.items()}


def ler_previa_base_formalizada(wb):
    from _guia_visual_vta import aba_graficos
    guia=aba_graficos(wb)
    if "MEMORIA_RESULTADOS" not in wb.sheetnames or "CONTROLE" not in wb.sheetnames:
        return {}
    c=wb["CONTROLE"]
    m=wb["MEMORIA_RESULTADOS"]
    integrado=m["AT1"].value=="VTA_INCREMENTAL_1214"
    if c["G17"].value==MODO and not integrado:
        return {"selecionada":True,"modo_integrado":True,"oficial":False,"disponivel":False,
                "valor":None,"motivo":"Memória técnica do VTA incremental ausente. Regere a Coleta."}
    if guia is None and (not integrado or c["G17"].value not in (MODO,MODO_LEGADO)):
        return {}
    if c["G17"].value not in (MODO,MODO_LEGADO):
        return {"selecionada":False}
    def indisponivel(motivo):
        return {"selecionada":True,"disponivel":False,"valor":None,"motivo":motivo,"oficial":False,
                **({"modo_integrado":True} if integrado else {})}
    if integrado and c["G17"].value!=MODO:
        return indisponivel("Selecione a fonte vigente do VTA.")
    if integrado and m["B25"].value not in (None,""):
        return indisponivel("VTA substitutivo manual não pode coexistir com cálculo incremental.")
    if integrado and m["T58"].value==1:
        return indisponivel("Método selecionado sem a base de execução requerida.")
    ciclo=str(c["B2"].value or "").upper()
    if ciclo not in ("C1","C2","C3","C4"):
        return indisponivel("Ciclo vigente ausente ou fora do escopo.")
    n=int(ciclo[1])
    p=wb["parametros"]
    import _continuidade_1244 as ct
    continuidade=integrado and ct.tem_continuidade(wb)
    computados=[r-2 for r in range(2,7) if p.cell(r,1).value=="Sim"]
    if n not in computados or max(computados)>n or min(computados)<1:
        return indisponivel("O ciclo vigente precisa estar em apuração, sem ciclos posteriores a ele.")
    if len(computados)>1 and not continuidade:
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
    tem_aditivos=any(a.cell(r,k).value not in (None,"") for r in range(2,201) for k in (1,2,4))
    movimentos=c["G19"].value
    if movimentos in (None,"") and not tem_aditivos and m["B24"].value in (None,"") and m["N263"].value in (None,"",0):
        movimentos=0
    if not isinstance(movimentos,(int,float)) or isinstance(movimentos,bool):
        return indisponivel("Informe o valor líquido comprovado dos movimentos ainda não incorporados (zero quando já incluídos).")
    if wb["MEMORIA_RESULTADOS"]["T48"].value != 0:
        return indisponivel("Conferência de aditivos ausente ou pendente.")
    ir=wb["itens_Remanesc"]
    h=wb["historico_VU"]
    efeito=_data(p.cell(n+2,8).value)
    foto=_data(p.cell(n+2,9).value)
    corte=_data(c["B3"].value)
    atual=wb["CICLO_EM_EXECUCAO"] if "CICLO_EM_EXECUCAO" in wb.sheetnames else None
    data_atual=_data(atual["D5"].value) if atual is not None else None
    atual_base=bool(efeito and corte and data_atual and data_atual<=corte and wb["MEMORIA_RESULTADOS"]["W49"].value==1 and atual["C3"].value==ciclo)
    escolha=c["G18"].value
    atual_ok=bool(atual_base and (data_atual==efeito or escolha=="Atual"))
    abertura_ok=bool(efeito and corte and foto and foto<=corte and (foto==efeito or c["G18"].value in ("Sim","Abertura")))
    parcelas=[]
    fontes=set()
    for r in range(2,201):
        item=ir.cell(r,1).value
        if item in (None,""):
            continue
        if h.cell(r,1).value!=item:
            return indisponivel("Histórico de preços não corresponde aos itens.")
        q=ir[f"BJ{r}"].value
        adt_ate_foto=bool(integrado and foto and any(
            str(a.cell(k,1).value or "").strip().casefold()==str(item).strip().casefold()
            and str(a.cell(k,3).value or "").upper()==ciclo
            and _data(a.cell(k,2).value) and _data(a.cell(k,2).value)<=foto
            for k in range(2,201)))
        if q not in (None,""):
            fontes.add("quantidade elegível comprovada")
        elif escolha in (MOV_ATUAL,MOV_ABERTURA):
            if escolha==MOV_ATUAL:
                if not atual_base or atual.cell(r+11,1).value!=item:
                    return indisponivel("Posição atual sem referência válida para reconstruir a quantidade.")
                saldo_foto, data_foto = atual.cell(r+11,3).value, data_atual
            else:
                if not foto or not corte or foto>corte or adt_ate_foto:
                    return indisponivel("Abertura sem referência válida para reconstruir a quantidade.")
                saldo_foto, data_foto = ir.cell(r,2*n+3).value, foto
            consumo=ir[f"BM{r}"].value
            alteracoes=ir[f"BN{r}"].value
            if (not efeito or data_foto==efeito or not all(isinstance(v,(int,float)) and not isinstance(v,bool)
                    for v in (saldo_foto,consumo,alteracoes))):
                return indisponivel("Reconstrução exige datas distintas e consumo e alterações comprovados por item (inclusive zero).")
            from _precisao_quantidades import casas_quantidade
            q=quantidade_na_data_efeito(saldo_foto=saldo_foto,data_foto=data_foto,data_efeito=efeito,
                                       consumo_intervalo=consumo,alteracoes_liquidas_intervalo=alteracoes,casas=casas_quantidade(wb))
            if q is None:
                return indisponivel("Movimentos incompatíveis com a quantidade elegível.")
            q=float(q)
            fontes.add("reconstrução por movimentos comprovados")
        elif atual_ok:
            if atual.cell(r+11,1).value!=item:
                return indisponivel("Item da posição atual não corresponde ao cadastro; informe a quantidade elegível comprovada.")
            q=atual.cell(r+11,3).value
            fontes.add("CICLO_EM_EXECUCAO")
        elif abertura_ok and not adt_ate_foto:
            q=ir.cell(r,2*n+3).value
            fontes.add("itens_Remanesc")
        else:
            return indisponivel("Quantidade elegível na data de início do efeito não comprovada.")
        old,new=h.cell(r,n+2).value,h.cell(r,n+3).value
        if not isinstance(q,(int,float)) or isinstance(q,bool):
            return indisponivel("Quantidade elegível ausente ou inválida.")
        if q==0:
            # Item comprovadamente não elegível não precisa de preço anterior.
            old=new=0
        if not all(isinstance(v,(int,float)) and not isinstance(v,bool) for v in (old,new)):
            return indisponivel("Preço histórico não calculado.")
        parcelas.append(dict(item=item,ciclo=ciclo,quantidade=q,vu_anterior=old,vu_novo=new))
    # 12.44: ciclos anteriores em apuração usam a abertura do próprio ciclo; nunca a de outro.
    anteriores=[]
    ajuste=None
    k0=n
    if continuidade:
        k0=ct.primeiro_ciclo(wb,n)
        falha=ct.abrangencia(wb,n)
        if falha:
            return indisponivel(falha)
        for j in ct.ciclos_em_apuracao(wb,n):
            if j==n:
                continue
            do_ciclo=ct.parcelas_da_abertura(wb,j)
            if not do_ciclo or not corte or not ct.quantidade_comprovada(wb,j,corte):
                return indisponivel(f"Informe a quantidade remanescente de C{j} na data do efeito em itens_Remanesc: "
                                    "a posição de outro ciclo não a substitui.")
            anteriores+=do_ciclo
        ajuste=ct.ajuste_historico(wb,n,corte,ct._impacto(anteriores+parcelas)+ct._c(ct._num(movimentos)),
                                   anteriores+parcelas)
    base_declarada=continuidade and ct.ciclo_declarado(wb) is not None
    abrange=c["G15"].value=="Sim" or base_declarada
    resultado=apurar_vta_por_base_formalizada(
        anterior=c["G8"].value,data_base=_data(c["G14"].value),
        data_efeito=_data(p.cell(k0+2,8).value),data_quantidades=_data(p.cell(k0+2,8).value),
        data_corte=corte,escopo_confirmado=abrange,
        precos_confirmados=abrange,movimentos_confirmados=c["G16"].value=="Sim",
        parcelas=anteriores+parcelas,movimentos_nao_incluidos=movimentos,
        ciclo_da_base_declarado=base_declarada,
        reducao_metodologica=ajuste["deduzido"] if ajuste else 0,
    )
    if not resultado["disponivel"]:
        return indisponivel(resultado["motivo"])
    cache=m["AT2"].value if integrado else guia["G55"].value
    if not isinstance(cache,(int,float)) or isinstance(cache,bool):
        return indisponivel("Recalcule a Coleta no Excel para conferir a prévia.")
    if abs(Decimal(str(cache))-resultado["valor"])>Decimal("0.005"):
        return indisponivel("A fórmula Excel e a composição Python divergem.")
    if integrado:
        if m["AT4"].value!="OK" or not isinstance(m["B26"].value,(int,float)) or isinstance(m["B26"].value,bool):
            return indisponivel("VTA incremental não demonstrado na memória oficial.")
        if abs(Decimal(str(m["B26"].value))-resultado["valor"])>Decimal("0.005"):
            return indisponivel("VTA oficial diverge do cálculo incremental independente.")
    conferencia={}
    if integrado:
        from _conferencia_incremental_1243 import conferir_incremental
        conferencia=conferir_incremental(wb,n=n,valor=resultado["valor"],base=resultado["base"],
            movimentos=resultado["movimentos"],parcelas=parcelas,efeito=efeito,corte=corte,ajuste=ajuste)
        if ajuste:
            publico=ct.ajuste_para_resultado(ajuste)
            conferencia.update(ultimo_formalizado=float(resultado["base"]),
                               ciclos_apurados=[f"C{j}" for j in ct.ciclos_em_apuracao(wb,n)],
                               **({"ajuste_historico":publico} if publico else {}))
    return dict(_serializar(resultado),selecionada=True,oficial=integrado,**conferencia,
                **({"modo_integrado":True} if integrado else {}),
                fontes=sorted(fontes),data_efeito=efeito.isoformat())
