"""Bloco opcional do Financeiro (M:R) — Cl8us 12.43 / Coleta 12.24.

Só apresentação: rótulos em linguagem simples (o identificador técnico continua
na última linha do cabeçalho, que é o que o leitor usa), cor própria, mensagens
de entrada e textos das confirmações, que dizem quando se aplicam. Nenhuma
fórmula de cálculo, validação ou confirmação muda.
"""
from __future__ import annotations

TITULO = "INFORMAÇÕES COMPLEMENTARES — PREENCHIMENTO OPCIONAL"
ROTULOS = {
    "PRINCIPAL_PENDENTE": "Valor executado e ainda não pago.",
    "EFEITO_PENDENTE": "Esse valor possui direito a reajuste?",
    "DEDUCAO_DEFINITIVA": "Valor definitivamente deduzido de serviço já executado.",
    "SALDO_COMPROMETIDO_ATUALIZADO": "Parcela do saldo já comprometida.",
    "RETROATIVO_POTENCIAL": "Reajuste potencial sobre o valor pendente (automático).",
    "STATUS_PENDENTE": "Conferência do preenchimento (automático).",
}
COR, COR_AUTOMATICA = "FF1F6F6B", "FF5F7F7D"
NOTA = (
    "Preencha somente se houver valor executado e ainda não pago, dedução definitiva ou saldo já "
    "comprometido. Exemplo: se foram executados R$ 100.000,00 e pagos R$ 70.000,00, informe R$ 70.000,00 "
    "na coluna de pagamentos e R$ 30.000,00 como principal pendente. Quando ocorrer o pagamento, atualize "
    "os dois campos para evitar duplicidade. O saldo comprometido faz parte do saldo disponível: "
    "não é parcela adicional do VTA."
)
MENSAGENS = {
    "M": ("Executado e ainda não pago", "Opcional. Informe só a parte executada que ainda não foi paga, na competência "
          "de origem e sem o reajuste em apuração. Quando for paga, some em VALOR_PAGO e reduza aqui, para não contar duas vezes."),
    "N": ("Tem direito a reajuste?", "Responda apenas se houver valor na coluna M. Sim: o valor pendente recebe o reajuste "
          "do ciclo. Nao: permanece no preço anterior."),
    "O": ("Dedução definitiva", "Opcional. Só dedução já decidida sobre serviço executado, cuja quantidade saiu do saldo. "
          "Serviço não executado continua no saldo: não informe aqui. Não é somada ao VTA. Havendo valor, confirme em K11."),
    "P": ("Parte do saldo", "Opcional. Parcela do saldo disponível já comprometida com solicitações não executadas, a preços "
          "atualizados. Já está dentro do saldo: não é somada ao VTA."),
}
PAGAMENTOS = ("PAGAMENTOS", "Registre os valores efetivamente pagos nas respectivas competências (mês da solicitação). "
              "Sem pagamento na competência: R$ 0,00 ou, com todo o histórico conferido, a data em J3.")


def identificador(valor) -> object:
    """Identificador técnico: última linha do cabeçalho."""
    return valor.rsplit("\n", 1)[-1].strip() if isinstance(valor, str) else valor


def _situacao() -> str:
    m = "MEMORIA_RESULTADOS!"
    condicoes = (
        (f'{m}$AL$2=0', "Bloco não utilizado: nenhuma confirmação é necessária."),
        (f'{m}$AL$9="OK"', "Bloco conferido e considerado na apuração."),
        (f'{m}$B$4<>"Financeiro"', "Este bloco se aplica somente ao método Financeiro."),
        ('COUNTIF($R$2:$R$73,"REVISAR")>0', "Pendente: revise as linhas marcadas REVISAR na coluna R."),
        ('$R$76<>"Sim"', "Pendente: responda a confirmação da linha 76."),
        (f'AND({m}$CF$12<>"",{m}$AL$7>0)', "Pendente: confira a confirmação das deduções (coluna O) em K11."),
        (f'NOT(ISNUMBER({m}$AL$3))', "Pendente: informe cada competência até o corte (R$ 0,00 só onde não houve pagamento) ou a data em J3."),
        (f'OR({m}$W$49<>1,{m}$AL$19<>1)', "Pendente: complete a data e as quantidades em CICLO_EM_EXECUCAO."),
        (f'{m}$AL$17<>1', "Pendente: confira aditivos e ajustes e responda a linha 77."),
        (f'N({m}$AL$6)>N({m}$AL$11)', "Pendente: o saldo comprometido supera o saldo disponível."),
        (f'{m}$CF$8="DIVERGENTE"', "Pendente: pagos, não pagos, deduções e saldo não fecham. Veja a diferença em RESULTADOS."),
        (f'{m}$CF$8="INDISPONIVEL"', "Pendente: faltam elementos para comparar a execução com o consumo físico. Veja o motivo em RESULTADOS."),
    )
    f = "".join(f'IF({c},"{t}",' for c, t in condicoes)
    return (f'={f}"Pendente: confira datas, pagamentos posteriores ao corte e a base escolhida em CONTROLE."'
            + ")" * len(condicoes))


def instalar_financeiro_complementar(wb) -> None:
    from copy import copy
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    from _financeiro_pendente_1214 import HEADERS

    ws = wb["financeiro"]
    for i, tecnico in enumerate(HEADERS, 13):
        cel = ws.cell(1, i)
        if identificador(cel.value) != tecnico:
            raise ValueError(f"financeiro!{cel.coordinate} fora do cabeçalho homologado.")
        partes = ([TITULO] if i == 13 else []) + [ROTULOS[tecnico], tecnico]
        cel.value = "\n".join(partes)
        cel.fill = PatternFill("solid", fgColor=COR_AUTOMATICA if tecnico in HEADERS[4:] else COR)
        cel.font = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
        cel.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        ws.column_dimensions[cel.column_letter].width = {13: 30, 16: 34}.get(i, 25)
    ws.row_dimensions[1].height = max(ws.row_dimensions[1].height or 0, 78)

    ws["M75"] = NOTA
    ws["M75"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[75].height = 62
    for addr, usa, quando in (
        ("M76", "MEMORIA_RESULTADOS!$AL$2>0", "SEM NECESSIDADE AGORA. "),
        ("M77", "COUNT(MEMORIA_RESULTADOS!$AO$2:$AO$200)+COUNTA(RESULTADOS_DETALHE!$C$44:$G$44,"
                "RESULTADOS_DETALHE!$C$46:$G$50)>0", "SEM NECESSIDADE AGORA. "),
        ("M78", "AND(ISNUMBER(CICLO_EM_EXECUCAO!$D$5),ISNUMBER(CONTROLE!$B$3),"
                "CICLO_EM_EXECUCAO!$D$5<CONTROLE!$B$3)", "SEM NECESSIDADE AGORA. "),
    ):
        texto = ws[addr].value
        if not isinstance(texto, str) or texto.startswith("=") or len(texto) > 255:
            raise ValueError(f"Confirmação financeiro!{addr} fora do formato homologado.")
        ws[addr] = f'=IF({usa},"RESPONDA AO LADO (Sim/Nao). ","{quando}")&"{texto}"'

    # Situação do bloco, só para leitura: diz o que falta para ele ser aceito.
    # As condições são as que MEMORIA_RESULTADOS!AL9 já exige (12.14).
    if any(ws.cell(74, c).value is not None for c in range(13, 19)):
        raise ValueError("Linha de situação do bloco complementar ocupada.")
    ws.merge_cells("M74:R74")
    ws["M74"] = _situacao()
    ws["M74"].fill = PatternFill("solid", fgColor="FFD9ECEA")
    ws["M74"].font = Font(name="Calibri", size=10, bold=True, color="FF174F4C")
    ws["M74"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[74].height = max(ws.row_dimensions[74].height or 0, 34)

    # Mesma regra (decimal >= 0) em cada coluna, agora com orientação própria.
    dvs = ws.data_validations.dataValidation
    comum = [d for d in dvs if "M2:M73" in str(d.sqref).split()]
    lista = [d for d in dvs if "N2:N73" in str(d.sqref).split()]
    if len(comum) != 1 or len(lista) != 1 or len(str(comum[0].sqref).split()) != 3:
        raise ValueError("Validações do bloco complementar fora do formato homologado.")
    dvs.remove(comum[0])
    dvs.remove(lista[0])
    for col, base in (("M", comum[0]), ("O", comum[0]), ("P", comum[0]), ("N", lista[0])):
        dv = copy(base)
        dv.sqref = type(base.sqref)(f"{col}2:{col}73")
        dv.showInputMessage = True
        dv.promptTitle, dv.prompt = MENSAGENS[col]
        ws.add_data_validation(dv)
    resto = copy(lista[0])
    resto.sqref = type(lista[0].sqref)("R76")
    ws.add_data_validation(resto)
    pag = DataValidation(allow_blank=True, showInputMessage=True)
    pag.promptTitle, pag.prompt = PAGAMENTOS
    ws.add_data_validation(pag)
    pag.add("C2:C73")
    _guia_financeiro(ws)
    for titulo, texto in (*MENSAGENS.values(), PAGAMENTOS):
        if len(titulo) > 32 or len(texto) > 255:
            raise ValueError("Orientação do Financeiro excede o limite do Excel.")


def _guia_financeiro(ws):
    from copy import copy
    from openpyxl.styles import Alignment, Font, PatternFill, Protection

    # O formato textual mantém VALOR_PAGO como valor literal para importadores legados.
    ws["C1"].number_format = 'General;General;General;"PAGAMENTOS · Valor efetivamente pago"'
    ws.column_dimensions["C"].width = 24
    ws["C1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.merge_cells("H2:K2")
    ws["H2"] = ("Comece pela coluna C. Use M:P apenas se houver serviço executado ainda não pago, dedução definitiva "
                "ou saldo comprometido. Nos demais casos, deixe M:P em branco. Exemplos abaixo da confirmação em K11.")
    ws["H2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws["H2"].font = Font(name="Calibri", size=11, bold=True, color="FF174F4C")
    ws.freeze_panes = "C2"
    ws.column_dimensions["L"].width = 62
    ws["L1"].number_format = '"O que conferir nesta linha (automático)"'
    # Só aparência: o valor da célula continua sendo o identificador lido pelo programa.
    for col, rotulo in dict(A="Competência (mês)", B="Ciclo (automático)", D="Fator (automático)",
                            E="Valor atualizado (automático)", F="Diferença (automático)",
                            G="Pagamento com reajuste? (Sim/Nao)").items():
        ws[f"{col}1"].number_format = f'General;General;General;"{rotulo}"'
        ws[f"{col}1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws["L1"].alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws["L1"].fill = PatternFill("solid", fgColor=COR_AUTOMATICA)
    ws["L1"].font = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    for r in range(2, 74):
        mensagens = (
            (f'AND(N(M{r})>0,N{r}="")', f'Informe em N{r} se o valor de M{r} tem direito a reajuste. Nesta competência, a coluna G dos pagamentos indica "&G{r}&".'),
            (f'AND(N{r}<>"",N(M{r})=0)', f'Confira N{r}. A resposta exige principal pendente em M{r}.'),
            (f'AND(N(O{r})>0,$K$11<>"Sim")', f'Confira O{r} e confirme em K11 se a quantidade saiu do saldo.'),
            (f'AND(N(P{r})>0,ISNUMBER(MEMORIA_RESULTADOS!$AL$11),MEMORIA_RESULTADOS!$AL$6>MEMORIA_RESULTADOS!$AL$11)', f'Confira P{r}. A soma dos compromissos supera o saldo disponível.'),
            (f'AND(ISNUMBER(A{r}),ISNUMBER(CONTROLE!$B$3),A{r}>CONTROLE!$B$3,OR(N(C{r})<>0,COUNTA(M{r}:P{r})>0))', f'Competência posterior ao corte. Confira C{r} e M:P.'),
            (f'AND(ISNUMBER(MEMORIA_RESULTADOS!$BQ$4),A{r}>=MEMORIA_RESULTADOS!$BQ$4,N(C{r})>0,N(CICLO_EM_EXECUCAO!$D$5)<A{r})', f'Pagamento posterior à fotografia da abertura. Informe em CICLO_EM_EXECUCAO a data (D5) e o saldo na data de corte.'),
            (f'AND(ISNUMBER(A{r}),ISNUMBER(CONTROLE!$B$3),A{r}<=CONTROLE!$B$3,C{r}="",N($J$3)<MIN(EOMONTH(A{r},0),CONTROLE!$B$3))', f'Confira C{r} ou a cobertura declarada em J3.'),
        )
        ws[f"L{r}"] = '=IF(MEMORIA_RESULTADOS!$B$4<>"Financeiro","",' + ''.join(
            f'IF({cond},"{msg}",' for cond,msg in mensagens) + '""' + ')' * (len(mensagens)+1)
        ws[f"L{r}"].alignment = Alignment(wrap_text=True,vertical="center")
        ws.row_dimensions[r].height = max(ws.row_dimensions[r].height or 0, 30)
        for col in "ACGMNOP":
            ws[f"{col}{r}"].protection = Protection(locked=False)
    _cores_por_uso(ws)
    exemplos = [
        ("COMO PREENCHER O FINANCEIRO", "Use a competência de origem. Os exemplos não alteram as linhas do contrato."),
        ("Integralmente pago", "Executado e pago R$ 100.000,00. Informe 100.000,00 em C. Deixe M:P em branco."),
        ("Parcialmente pago", "Executado R$ 100.000,00 e pago R$ 70.000,00. C = 70.000,00 e M = 30.000,00. Responda N conforme o direito. Quando pagar, aumente C e reduza M na mesma competência."),
        ("Dedução definitiva", "Executado R$ 100.000,00, pago R$ 95.000,00 e dedução definitiva de R$ 5.000,00. C = 95.000,00 e O = 5.000,00. Confirme em K11. Serviço não executado permanece no saldo."),
        ("Saldo comprometido", "Dos R$ 500.000,00 de saldo, R$ 80.000,00 estão comprometidos e ainda não executados. Registre 80.000,00 em P uma única vez. O programa soma as linhas. Repetir o compromisso em outro mês o duplicaria. O VTA não aumenta."),
        ("Diferença a esclarecer", "Se documentos comprovarem que a diferença corresponde a serviço executado ainda não pago, informe somente o principal em M na competência de origem, sem o reajuste em apuração. N depende do direito efetivo. A diferença, sozinha, não justifica lançamento."),
    ]
    for r,(titulo,desc) in enumerate(exemplos,18):
        ws.merge_cells(f"H{r}:K{r}")
        cel=ws[f"H{r}"]
        cel.value=titulo+" — "+desc
        cel.fill=PatternFill("solid",fgColor="E0ECEE" if r%2 else "F0F5F6")
        cel.font=Font(name="Calibri",size=11,color="163A48",bold=r==18)
        cel.alignment=Alignment(wrap_text=True,vertical="center")
        ws.row_dimensions[r].height=max(ws.row_dimensions[r].height,50)
    ws.merge_cells("H17:K17")
    ws["H17"] = '=IF(MEMORIA_RESULTADOS!BQ29="","",MEMORIA_RESULTADOS!BQ33)'
    ws["H17"].alignment=copy(ws["H2"].alignment)
    ws.row_dimensions[17].height=58
    # Sem senha: evita apagar fórmula por engano e mantém livres largura, altura e filtro.
    ws.protection.sheet=True
    ws.protection.formatColumns = ws.protection.formatRows = ws.protection.autoFilter = False


def _cores_por_uso(ws):
    """Amarelo é campo a preencher. M:P é opcional: só fica amarelo onde passou a ser necessário."""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import PatternFill

    opcional, pedir = PatternFill("solid", fgColor="FFF3F8F8"), PatternFill("solid", fgColor="FFFFF2CC", bgColor="FFFFF2CC")
    for r in range(2, 74):
        for col in "MNOP":
            ws[f"{col}{r}"].fill = opcional
    # As condições só leem a própria aba: regra que cita outra aba se perde ao gerar a Coleta.
    regras = (("M2:P73", 'M2<>""'), ("N2:N73", 'N($M2)>0'),
              ("L2:L73", '$L2<>""'), ("H17", 'AND($H$17<>"",RIGHT($H$17,13)<>"correspondem.")'))
    for faixa, condicao in regras:
        ws.conditional_formatting.add(faixa, FormulaRule(formula=[condicao], fill=pedir))
