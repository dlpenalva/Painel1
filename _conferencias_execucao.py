"""Conferencias informativas; nenhuma formula oficial do VTA e alterada."""
from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime
from math import isfinite


FORMULAS_MENSAGENS_RESULTADOS = {
    'D27': (
        '=IF(AND(ISNUMBER(VTA_FINAL),ISNUMBER(MEMORIA_RESULTADOS!B20),'
        'VTA_FINAL<MEMORIA_RESULTADOS!B20),'
        '"VTA inferior ao contrato original. A composição pode resultar em redução; '
        'confira execução passada, saldo remanescente, datas e justificativas. '
        'Diferenças de conferência não alteram o VTA. Status: "&STATUS_RESULTADOS,'
        '"VTA oficial calculado pelo método selecionado; confira as ressalvas abaixo.")'),
    'D32': (
        '=MEMORIA_RESULTADOS!W52&"; C0: "&RESULTADOS_DETALHE!E73&'
        '"; C1: "&RESULTADOS_DETALHE!E74&"; C2: "&RESULTADOS_DETALHE!E75&'
        '"; C3: "&RESULTADOS_DETALHE!E76&"; C4: "&RESULTADOS_DETALHE!E77&'
        '". Conferência informativa; não altera o VTA."'),
    # Coleta 12.8: a regra de pendencia (A7, $J$5=0) nao ve as conferencias;
    # com STATUS_RESULTADOS = CONFERIR/BASE INSUFICIENTE, C13 dizia "Nenhuma
    # pendencia registrada". So o texto muda: C12, T67 e as cores ficam iguais
    # e o texto de potencial (T67 <> B7) continua anexado.
    'C13': (
        '=IF(AND(LEFT(RESULTADOS_DETALHE!$A$7,4)="APUR",'
        'OR(STATUS_RESULTADOS="CONFERIR",STATUS_RESULTADOS="BASE INSUFICIENTE")),'
        'IF(STATUS_RESULTADOS="CONFERIR",'
        '"Nenhuma pendência de preenchimento. Status CONFERIR: há conferência '
        'informativa a revisar em VERIFICAÇÕES; por si só, ela não altera o VTA '
        'nem bloqueia a formalização.",'
        '"Nenhuma pendência de preenchimento. Status BASE INSUFICIENTE: parte das '
        'conferências informativas não teve base comparável (ver VERIFICAÇÕES); '
        'por si só, isso não altera o VTA nem bloqueia a formalização.")'
        '&IF(MEMORIA_RESULTADOS!$T$67=RESULTADOS_DETALHE!$B$7,"",'
        '" "&MEMORIA_RESULTADOS!$T$67),'
        'MEMORIA_RESULTADOS!$T$67)'),
}

# 12.43 (RP-13): textos da Coleta gerada. O modelo-base mantém os anteriores (acima).
FORMULAS_MENSAGENS_1243 = {
    **FORMULAS_MENSAGENS_RESULTADOS,
    'D32': (
        '=MEMORIA_RESULTADOS!W52&"; C0: "&RESULTADOS_DETALHE!E73&'
        '"; C1: "&RESULTADOS_DETALHE!E74&"; C2: "&RESULTADOS_DETALHE!E75&'
        '"; C3: "&RESULTADOS_DETALHE!E76&"; C4: "&RESULTADOS_DETALHE!E77&'
        '". Não altera o valor do VTA; divergência impede a validação."'),
    'C13': (
        '=IF(AND(LEFT(RESULTADOS_DETALHE!$A$7,4)="APUR",'
        'OR(STATUS_RESULTADOS="CONFERIR",STATUS_RESULTADOS="BASE INSUFICIENTE")),'
        'IF(STATUS_RESULTADOS="CONFERIR",'
        '"Nenhuma pendência de preenchimento. Status CONFERIR: há diferença a '
        'esclarecer em VERIFICAÇÕES. O VTA fica preliminar, não validado, e a '
        'formalização permanece bloqueada.",'
        '"Nenhuma pendência de preenchimento. Status BASE INSUFICIENTE: "&'
        # A fonte incremental não exige reconstruir os ciclos já consolidados.
        'IF(MEMORIA_RESULTADOS!$AT$4="OK","o VTA parte do último VTA formalizado, '
        'sem reconstruir os ciclos anteriores. "&IF(MEMORIA_RESULTADOS!$CH$5="OFICIAL",'
        '"O cálculo foi conferido.",IF(MEMORIA_RESULTADOS!$CH$6="BASE",'
        '"O saldo elegível, aos preços anteriores, supera o último VTA formalizado. Confira a base e as quantidades.",IF(MEMORIA_RESULTADOS!$CH$6="EXECUCAO",'
        '"A execução informada no ciclo supera o valor elegível na data do efeito. Confira a execução e as quantidades.",IF(MEMORIA_RESULTADOS!$CH$6="SALDO",'
        '"Em algum item, a quantidade elegível menos o consumo do ciclo não coincide com a posição física na data de corte.",IF(MEMORIA_RESULTADOS!$CH$6="HISTORICO",'
        '"O histórico completo informado chega a um VTA diferente do calculado pelo último valor formalizado.",""))))&'
        '" O valor é preliminar, não validado, e a formalização permanece bloqueada."),'
        'IF(MEMORIA_RESULTADOS!$CH$5="OFICIAL","falta base apenas para uma '
        'conferência complementar. A conferência integral até o corte sustenta o VTA.",'
        '"parte das conferências não teve base comparável (ver VERIFICAÇÕES). O VTA '
        'fica preliminar, não validado, e a formalização permanece bloqueada.")))'
        '&IF(MEMORIA_RESULTADOS!$T$67=RESULTADOS_DETALHE!$B$7,"",'
        '" "&MEMORIA_RESULTADOS!$T$67),'
        'MEMORIA_RESULTADOS!$T$67)'),
}

# Coleta 12.8: legenda do card RETROATIVO RECONHECIDO (RESULTADOS!C10 =
# MEMORIA_RESULTADOS!$AG$9). Antes: "Diferença reconhecida a pagar à
# contratada." — sugeria aprovacao administrativa; o valor e o reconhecido NO
# CALCULO (execucao paga). Somente texto: C9, formulas e valores intactos.
TEXTOS_MEMORIA_RESULTADOS = {
    'AG9': ('Reconhecido no cálculo (execução paga); o pagamento depende de '
            'reconhecimento administrativo.'),
}


def classificar_conferencia(financeiro, fisico, periodo_financeiro=None,
                            periodo_fisico=None, completo=False,
                            aplicavel=True, justificativa=None, tolerancia=.05):
    if not aplicavel:
        return 'NÃO APLICÁVEL'
    if (financeiro is None or fisico is None or not completo
            or not periodo_financeiro or not periodo_fisico):
        return 'BASE INSUFICIENTE'
    if periodo_financeiro != periodo_fisico:
        return 'COMPARAÇÃO NÃO APLICÁVEL'
    # O XLS compara D73:D77 ja arredondado em centavos. Evita que
    # residuos binarios (0.20 - 0.15 > 0.05) gerem alerta fiscal indevido.
    if round(abs(financeiro - fisico), 2) <= tolerancia:
        return 'VALIDADO'
    return 'JUSTIFICADO' if str(justificativa or '').strip() else 'CONFERIR'


def aplicar_conferencias(wb):
    """Reutiliza C73:E77; periodos/completude ficam na memoria oculta.

    Fotografias delimitam o periodo fisico. Competencia listada sem lancamento
    de valor equivale a R$ 0,00 na conferencia (Coleta 12.8); competencia
    ausente, duplicada ou valor nao numerico continuam base insuficiente.
    Sem fotografia seguinte nao se infere encerramento do ciclo vigente.
    """
    det = wb['RESULTADOS_DETALHE']
    mem = wb['MEMORIA_RESULTADOS']
    if mem["BQ27"].value == "CONFERENCIA_FISCAL_C1":
        return  # A Coleta final já contém as conferências e seus vínculos de apresentação.
    for n, col in enumerate(('AC', 'N', 'P', 'R', 'T')):
        r, p, h = 73 + n, 2 + n, 280 + n
        ids = 'itens_Remanesc!$A$2:$A$201'
        vals = f'itens_Remanesc!${col}$2:${col}$201'
        det[f'C{r}'] = (f'=IF(MEMORIA_RESULTADOS!$B$4<>"Financeiro","Nao aplicavel ao metodo selecionado",'
            f'IF(OR(COUNTIF({ids},"<>")=0,SUMPRODUCT(--({ids}<>""),'
            f'--(ISNUMBER({vals})=FALSE))>0),"Sem historico quantitativo suficiente",'
            f'ROUND(SUMIF({ids},"<>",{vals}),2)))')
        if n == 4:
            det[f'C{r}'] = ('=IF(MEMORIA_RESULTADOS!$B$4<>"Financeiro",'
                '"Nao aplicavel ao metodo selecionado","Sem historico quantitativo suficiente")')
        # S:Z e reservado nesta faixa, fora das tabelas existentes.
        mem[f'S{h}'] = f'C{n}'
        mem[f'T{h}'] = f'=parametros!C{p}'
        mem[f'U{h}'] = f'=parametros!D{p}+1'
        mem[f'V{h}'] = f'=parametros!I{p}'
        mem[f'W{h}'] = f'=parametros!I{p+1}' if n < 4 else '=""'
        # Uma competencia por mes; 12 linhas duplicadas nao comprovam cobertura
        # anual. Nao inferir fechamento por contagem apenas. Coleta 12.8:
        # competencia listada sem lancamento de valor (VALOR_PAGO vazio) equivale
        # a R$ 0,00 para a conferencia — a soma de B73:B77 (SUMIFS) ja a trata
        # como zero; so valor preenchido nao numerico continua insuficiente.
        checks = [f'COUNTIFS(financeiro!$B$2:$B$73,"c{n}",'
                  f'financeiro!$A$2:$A$73,DATE(YEAR(T{h}),MONTH(T{h})+{k},1))=1'
                  for k in range(12)]
        mem[f'X{h}'] = (f'=IF(OR(NOT(ISNUMBER(T{h})),NOT(ISNUMBER(U{h})),U{h}<=T{h}),0,'
            f'IF(AND(DAY(T{h})=1,U{h}=DATE(YEAR(T{h})+1,MONTH(T{h}),1),'
            f'COUNTIF(financeiro!$B$2:$B$73,"c{n}")=12,'
            + ','.join(checks) + ','
            f'SUMPRODUCT(--(financeiro!$B$2:$B$73="c{n}"),'
            f'--(financeiro!$C$2:$C$73<>""),'
            f'--NOT(ISNUMBER(financeiro!$C$2:$C$73)))=0),1,0))')
        m = 'MEMORIA_RESULTADOS!'
        det[f'E{r}'] = (f'=IF({m}$B$4<>"Financeiro","NÃO APLICÁVEL",'
            f'IF({n}>IFERROR(VALUE(RIGHT(CONTROLE!$B$2,1)),4),"NÃO APLICÁVEL",'
            f'IF(OR(NOT(ISNUMBER({m}V{h})),NOT(ISNUMBER({m}W{h})),{m}V{h}=0,{m}W{h}=0,'
            f'C{r}="",NOT(ISNUMBER(B{r})),NOT(ISNUMBER(C{r}))),"BASE INSUFICIENTE",'
            f'IF({m}X{h}<>1,"BASE INSUFICIENTE",'
            f'IF(OR({m}V{h}<>{m}T{h},{m}W{h}<>{m}U{h}),"COMPARAÇÃO NÃO APLICÁVEL",'
            f'IF(ABS(D{r})<={m}$D$4,"VALIDADO","CONFERIR"))))))')
    # Preserva a precedencia dos erros de calculo e do status ESTIMADO.
    old = str(det['B3'].value)
    if 'COUNTIF($E$73:$E$77' not in old:
        old = old.replace('"VALIDADO"))',
            'IF(OR(LEFT(MEMORIA_RESULTADOS!$W$52,6)="REVISE",'
            'COUNTIF($E$73:$E$77,"CONFERIR")>0),"CONFERIR",'
            'IF(OR(COUNTIF($E$73:$E$77,"BASE INSUFICIENTE")>0,'
            'COUNTIF($E$73:$E$77,"COMPARAÇÃO NÃO APLICÁVEL")>0),'
            '"BASE INSUFICIENTE","VALIDADO"))))')
        det['B3'] = old
    # 12.38: reaplicar não remove o alerta da conferência econômica nem volta
    # D20 ao formato de data dependente do idioma (idempotência).
    c13_mensal = wb["RESULTADOS"]["C13"].value if mem["BT1"].value == "POSICAO_CORTE_MENSAL" else None
    c13_1238 = str(wb['RESULTADOS']['C13'].value or '').startswith(PREFIXO_ALERTA_C13)
    d20_1238 = 'RIGHT("0"&DAY(' in str(wb['RESULTADOS']['D20'].value or '')
    mensagens = FORMULAS_MENSAGENS_1243 if mem["CH5"].value else FORMULAS_MENSAGENS_RESULTADOS
    for endereco, formula in mensagens.items():
        wb['RESULTADOS'][endereco] = formula
    # A apresentação da 12.14 é uma extensão explícita e idempotente.
    # Não aplicar a mudança ao template nem aos arquivos anteriores sem guia.
    if ("GRAFICOS" in wb.sheetnames) != ("GUIA_VISUAL" in wb.sheetnames):
        from _guia_visual_vta import formula_alerta_vta, formula_observacao_vta
        wb["RESULTADOS"]["C13"] = formula_alerta_vta(FORMULAS_MENSAGENS_1243["C13"])
        from _travas_economicas_1233 import preservar_trava_d20
        wb["RESULTADOS"]["D20"] = preservar_trava_d20(wb["RESULTADOS"]["D20"].value, formula_observacao_vta())
    if c13_1238:
        wb['RESULTADOS']['C13'] = PREFIXO_ALERTA_C13 + str(wb['RESULTADOS']['C13'].value)[1:]
    if c13_mensal:
        wb["RESULTADOS"]["C13"] = c13_mensal
    if d20_1238:
        from _apresentacao_1238 import formula_data_neutra
        wb['RESULTADOS']['D20'] = formula_data_neutra(str(wb['RESULTADOS']['D20'].value))
    for endereco, texto in TEXTOS_MEMORIA_RESULTADOS.items():
        mem[endereco] = texto


def conferir_workbook(wb, justificativas=None):
    """Le cached values do XLSX; nunca grava no arquivo do fiscal."""
    from datetime import datetime, date, timedelta
    justificativas = justificativas or {}
    def number(v):
        return isinstance(v,(int,float)) and not isinstance(v,bool)
    def data(v):
        return v.date() if isinstance(v,datetime) else v if isinstance(v,date) else None
    registros = []
    for n,col in enumerate(('AC','N','P','R','T')):
        ciclo, p = f'C{n}', n+2
        inicio = data(wb['parametros'][f'C{p}'].value)
        fim = data(wb['parametros'][f'D{p}'].value)
        pf = (inicio,fim+timedelta(days=1)) if inicio and fim else None
        a = data(wb['parametros'][f'I{p}'].value)
        b = data(wb['parametros'][f'I{p+1}'].value) if n<4 else None
        pp = (a,b) if a and b else None
        rows = [row for row in wb['financeiro'].iter_rows(min_row=2,max_row=73)
                if str(row[1].value or '').upper()==ciclo]
        # Coleta 12.8: VALOR_PAGO vazio = sem lancamento = R$ 0,00 (mesma regra
        # de X280:X284: C<>"" e nao numerico e o unico valor invalido).
        pagos = [row[2].value for row in rows if number(row[2].value)]
        invalidos = [row for row in rows
                     if row[2].value not in (None, '') and not number(row[2].value)]
        datas = [data(row[0].value) for row in rows]
        completo = bool(pf and len(rows)==12 and len(datas)==12 and not invalidos
                        and len({(d.year,d.month) for d in datas if d})==12
                        and inicio.day==1
                        and pf[1].year==inicio.year+1 and pf[1].month==inicio.month
                        and pf[1].day==1
                        and all(d and d.day==1 and inicio<=d<=fim for d in datas))
        itens = [r for r in range(2,202) if wb['itens_Remanesc'][f'A{r}'].value not in (None,'')]
        fisicos = [wb['itens_Remanesc'][f'{col}{r}'].value for r in itens]
        financeiro = round(sum(pagos),2) if pagos else None
        fisico = round(sum(fisicos),2) if n < 4 and fisicos and all(number(v) for v in fisicos) else None
        if n < 4 and wb['MEMORIA_RESULTADOS']['CH13'].value == 'MESMA_BASE_DE_PRECO':
            from _mesma_base_1243 import execucao_ao_preco_pago, execucao_c0
            fisico = execucao_ao_preco_pago(wb, n) if n else execucao_c0(wb)
        metodo = wb['MEMORIA_RESULTADOS']['B4'].value
        vigente = str(wb['CONTROLE']['B2'].value or '').upper()
        aplicavel = metodo=='Financeiro' and ciclo<=vigente
        status = classificar_conferencia(financeiro,fisico,pf,pp,completo,aplicavel,
                                         justificativas.get(ciclo))
        m = wb["MEMORIA_RESULTADOS"]
        if (m["BQ27"].value == "CONFERENCIA_FISCAL_C1" and n in (0,1)
                and (m["BQ28"].value is True or m["BQ24"].value is True) and (not b or pp != pf)):
            status = "COMPARAÇÃO NÃO APLICÁVEL"
        if (m["CH13"].value == "MESMA_BASE_DE_PRECO" and n and m["T20"].value == n
                and m["BD2"].value == "ATUAL" and m["BD8"].value is True
                and m["BT2"].value is not True and m["CG2"].value is not True):
            # Ciclo vigente: a posição física no corte encerra o período (RESULTADOS_DETALHE!E77).
            fisico = round(sum(v for (v,) in m["BE2:BE200"] for v in (v.value,) if number(v)), 2)
            status = "VALIDADO" if financeiro is not None and round(fisico-financeiro,2)==0 else "CONFERIR"
        registros.append(dict(ciclo=ciclo,financeiro=financeiro,fisico=fisico,
            diferenca=round(fisico-financeiro,2) if fisico is not None and financeiro is not None else None,
            periodo_financeiro=pf,periodo_fisico=pp,completo=completo,
            status=status,bloqueia_formalizacao=False))
    return registros


# ---------------------------------------------------------------------------
# Cl8us 12.38 / Coleta 12.19 — conferência econômica obrigatória entre o
# consumo físico valorizado e a execução financeira (PCs ou Financeiro).
#
# Referência: fotografia física do ciclo vigente (parametros!I do ciclo), que
# delimita a execução usada no VTA. Compara, na mesma base de preço (VU
# original, sem os reajustes em apuração) e no mesmo período (do início do
# contrato até a véspera da fotografia):
#   consumo físico = Σ (QTD_BASE_ORIGINAL − QTD. REMANESCENTE na fotografia) × VU_ORIGINAL
#   PCs            = Σ VALOR_PC dos PCs com data anterior à fotografia (pagos ou não)
#   Financeiro     = Σ (pago + principal pendente + dedução definitiva) das
#                    competências anteriores à fotografia (fotografia no dia 1).
# Bases incompatíveis (movimentos contratuais antes da fotografia, reajuste já
# formalizado com outro preço, competência partida) não são comparadas: o
# resultado é "não foi possível conferir", sem bloquear. Diferença acima do
# arredondamento sem justificativa comprovada deixa o VTA PENDENTE DE
# CONFIRMAÇÃO (disponível só para análise; formalização bloqueada — R11).
# Nenhuma compensação, ajuste ou correção é aplicada ao VTA.
# ---------------------------------------------------------------------------
CE_NAO_APLICAVEL = "NAO_APLICAVEL"
CE_NAO_CONFERIVEL = "NAO_CONFERIVEL"
CE_BLOQUEADO = "BLOQUEADO"
CE_VALIDADO = "VALIDADO"
CE_RESSALVA = "VALIDADO_COM_RESSALVA"
CE_PENDENTE = "PENDENTE"
ROTULOS_CONFERENCIA_ECONOMICA = {
    CE_NAO_APLICAVEL: "Não aplicável",
    CE_NAO_CONFERIVEL: "Não foi possível conferir",
    CE_BLOQUEADO: "Bloqueado",
    CE_VALIDADO: "Validado",
    CE_RESSALVA: "Validado com ressalva",
    CE_PENDENTE: "Pendente de confirmação",
}
# Estados que impedem a formalização definitiva do VTA (R11: só o VTA).
CE_IMPEDE_FORMALIZACAO = (CE_PENDENTE, CE_BLOQUEADO)
# Motivos de "não foi possível conferir" (mesmos códigos em BQ17).
CE_MOTIVOS = {
    "SEM_FOTO": "a fotografia física do ciclo vigente não foi informada ou é posterior à data de corte",
    "MOVIMENTOS": "há acréscimos ou supressões anteriores à fotografia (ou sem data); a quantidade contratada na data não é comparável sem reconstruir os movimentos",
    "BASES": "há reajuste anterior já formalizado: os valores informados estão em bases de preço distintas do consumo valorizado pelo VU original",
    "COMPETENCIA": "a fotografia é intermediária e os pagamentos são mensais. A comparação da abertura é apenas informativa",
    "ITENS": "as quantidades da fotografia ou os preços originais dos itens estão incompletos",
    "REGISTROS": "há PC ou competência com data ou valor inválido",
    "SEM_REGISTROS": "não há registro de execução financeira para comparar",
}
COL_FOTO_VIGENTE = {1: "E", 2: "G", 3: "I", 4: "K"}
LINHAS_ITENS = range(2, 201)
LINHAS_PC = range(2, 5002)
LINHAS_FIN = range(2, 74)


def _round2(valor):
    """ROUND(x;2) do Excel: meio para longe do zero, sobre o double calculado."""
    from decimal import Decimal, ROUND_HALF_UP
    return float(Decimal(repr(float(valor))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def _moeda_br(valor):
    texto = f"{abs(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return ("-" if valor < 0 else "") + "R$ " + texto


def _data_br(d):
    return d.strftime("%d/%m/%Y") if d else "—"


def _data_celula(v):
    return v.date() if isinstance(v, datetime) else v if isinstance(v, date) else None


def _diagnosticar_pcs(pc, registros_pc, foto, corte, inicio, itens, diferenca, tolerancia):
    """Busca direta sobre valores originais, com referências às linhas de origem."""
    candidatos, fora_da_foto = [], []
    por_numero = defaultdict(list)
    for linha, numero, data, valor in registros_pc:
        numero = str(numero).strip()
        valor = round(valor, 2)
        ciclo = pc[f"C{linha}"].value
        if data >= foto:
            observacao = ("Após o corte da apuração" if corte and data > corte else
                          "Na data da fotografia ou depois")
        elif (inicio and data < inicio) or ciclo == "Fora dos ciclos":
            observacao = "Data anterior ao início do contrato ou fora dos ciclos"
        else:
            observacao = ""
        registro = dict(numero=numero, data=_data_br(data), ciclo=ciclo or "—",
                        valor=valor, linha=linha, observacao=observacao)
        por_numero[numero.casefold()].append((data, registro))
        residual = round(abs(valor - abs(diferenca)), 2)
        if valor > 0 and residual <= tolerancia:
            registro["residual"] = residual
            (candidatos if data < foto else fora_da_foto).append(registro)

    repetidos = [registro for grupo in por_numero.values()
                 if len(grupo) > 1 and any(data < foto for data, _ in grupo)
                 for _, registro in grupo]
    correspondencias = {}
    for valor in dict.fromkeys(pc["valor"] for pc in candidatos):
        opcoes = []
        for item, linha, vu, consumida, remanescente in itens:
            if vu <= 0:
                continue
            proporcao = valor / vu
            if not isfinite(proporcao):
                continue
            unidades = max(1, round(proporcao))
            residual = abs(round(valor - unidades * vu, 2))
            if residual <= tolerancia:
                outras = any(n > 0 and abs(round(valor - n * vu, 2)) <= tolerancia
                             for n in (unidades - 1, unidades + 1))
                opcoes.append(dict(item=item, linha=linha, preco_unitario=vu,
                                   quantidade_equivalente=unidades, consumida=consumida,
                                   remanescente=remanescente, residual=residual,
                                   outras_quantidades=outras))
        correspondencias[valor] = opcoes

    causas = []
    if diferenca > 0:
        causas.append("Pedido emitido antes da fotografia com fornecimento ainda pendente ou registrado pelo valor incorreto.")
        if any(item["quantidade_equivalente"] > item["consumida"]
               for opcoes in correspondencias.values() for item in opcoes):
            causas.append("O fornecimento pode ter ocorrido sem a baixa das respectivas quantidades no saldo remanescente.")
        else:
            causas.append("As quantidades remanescentes da fotografia podem precisar de revisão.")
        orientacao = "Confira as datas, os valores dos pedidos e as quantidades remanescentes na fotografia."
    else:
        causas.append("Pedidos ausentes ou registrados depois da fotografia, ou quantidades consumidas informadas a maior.")
        orientacao = "Confira se todos os pedidos do consumo anterior à fotografia foram registrados e revise as quantidades informadas."
    ambiguo = (len(candidatos) > 1 or
               any(len(opcoes) > 1 or any(item["outras_quantidades"] for item in opcoes)
                   for opcoes in correspondencias.values()))
    if diferenca > 0 and len(candidatos) == 1 and not ambiguo:
        pedido = candidatos[0]
        opcoes = correspondencias[pedido["valor"]]
        if opcoes and opcoes[0]["quantidade_equivalente"] > opcoes[0]["consumida"]:
            item = opcoes[0]
            quantidade = item["quantidade_equivalente"]
            unidades = {1: "uma unidade", 4: "quatro unidades"}.get(quantidade, f"{quantidade} unidades")
            orientacao = (
                f"Verifique se o PC nº {pedido['numero']} corresponde a {unidades} do item "
                f"{item['item']}, se houve fornecimento e se as respectivas quantidades foram "
                "deduzidas do saldo remanescente."
            )
    if repetidos:
        causas.append("Números repetidos podem indicar lançamentos duplicados ou registros distintos do mesmo pedido.")
        orientacao += " Confira os números repetidos e os documentos de origem."
    if fora_da_foto or any(pc["observacao"] for pc in candidatos):
        causas.append("Há registros de valor próximo em datas que precisam ser confrontadas com a fotografia e o período contratual.")
        orientacao += " Confirme a data da solicitação nos registros sinalizados."
    return dict(candidatos=candidatos, fora_da_foto=fora_da_foto, repetidos=repetidos,
                correspondencias=correspondencias, ambiguo=ambiguo, causas=causas,
                orientacao=orientacao)


def _diagnosticar_financeiro(conferencia):
    if conferencia["diferenca"] > 0:
        causa = "Valores lançados antes da fotografia podem se referir a fornecimento posterior, ter sido repetidos ou estar em competência incorreta."
        orientacao = "Confira a competência da solicitação, os comprovantes e a baixa das quantidades na fotografia."
    else:
        causa = "Pode haver competências sem lançamento, valores pendentes ou deduções definitivas ainda não informadas, ou consumo informado a maior."
        orientacao = "Compare os documentos das competências anteriores à fotografia com os valores pagos, pendentes e deduções definitivas informadas."
    return dict(causas=[causa], orientacao=orientacao)


def _textos_conferencia(status, metodo, d, ciclo, fisico, execucao, dif, pct, pendente, deducao):
    """Título, mensagem e orientação (mesmo conteúdo do alerta de RESULTADOS)."""
    pcs = metodo == "PCs"
    fonte = "Pedidos de Compra" if pcs else "Valores financeiros (pago + dedução + pendência)"
    pct_txt = (f"{abs(pct) * 100:.2f}".replace(".", ",") + "%" if pct is not None
               else "percentual não determinável: consumo físico valorizado igual a zero")
    base = (f"Data de referência: {_data_br(d)} (fotografia física de {ciclo}). "
            f"Consumo físico valorizado pelos preços contratuais: {_moeda_br(fisico)}. "
            f"{fonte} anteriores à fotografia: {_moeda_br(execucao)}. "
            f"Diferença: {_moeda_br(abs(dif))} ({pct_txt}).")
    if status == CE_PENDENTE and dif > 0:
        titulo = ("ATENÇÃO! Pedidos de Compra em valor superior ao valor das quantidades consumidas."
                  if pcs else
                  "ATENÇÃO! Valores financeiros superiores ao valor das quantidades consumidas.")
        orientacao = (f"Esclareça a diferença antes da formalização: confira se há "
                      f"{'PCs emitidos' if pcs else 'valores registrados'} antes de {_data_br(d)} "
                      "sem o consumo correspondente nessa data, registros duplicados ou com valor "
                      "incorreto e as quantidades remanescentes da fotografia. Nenhuma compensação é "
                      "aplicada; o VTA permanece disponível apenas para análise, pendente de confirmação.")
    elif status == CE_PENDENTE:
        titulo = ("ATENÇÃO! Valor das quantidades consumidas superior ao dos Pedidos de Compra."
                  if pcs else
                  "ATENÇÃO! Valor das quantidades consumidas superior aos valores financeiros.")
        orientacao = ("A diferença pode decorrer de deduções definitivas, pagamentos pendentes ou "
                      "outros fatores contratuais comprováveis; a causa não é presumida. Comprove-a ou "
                      "corrija os registros e as quantidades. Nenhuma compensação é aplicada; o VTA "
                      "permanece disponível apenas para análise, pendente de confirmação.")
    elif status == CE_RESSALVA:
        titulo = "Conferência econômica com ressalva."
        orientacao = (f"A diferença entre o consumo e o valor pago corresponde às deduções definitivas "
                      f"({_moeda_br(deducao)}) e pendências ({_moeda_br(pendente)}) informadas.")
    elif status == CE_VALIDADO:
        titulo = "Conferência econômica: valores correspondentes."
        orientacao = ("Diferença exclusivamente de arredondamento." if dif else
                      "Consumo físico e execução financeira coincidem.")
    else:
        titulo, orientacao = "", ""
    return titulo, base, orientacao


def conferir_consumo_execucao(wb):
    """Conferência econômica 12.38 a partir das FONTES (cache do Excel).

    Não altera o workbook e não calcula o VTA. Prova dupla: quando a Coleta tem
    a memória BQ (12.19+), o estado do Excel é confrontado com o do Python e a
    divergência deixa a conferência pendente (fail-closed).
    """
    def num(v):
        return isinstance(v, (int, float)) and not isinstance(v, bool)

    def vazio(v):
        return v is None or (isinstance(v, str) and v.strip() == "")

    out = {"status": CE_NAO_APLICAVEL, "aplicavel": False, "metodo": None,
           "ciclo": None, "data_referencia": None, "fisico": None, "execucao": None,
           "pago": None, "pendente": None, "deducao": None, "diferenca": None,
           "percentual": None, "tolerancia": None, "sentido": None,
           "arredondamento": False, "motivo": "", "titulo": "", "mensagem": "",
           "orientacao": "", "excel_status": None, "convergente_excel": None}
    abas = ("MEMORIA_RESULTADOS", "CONTROLE", "parametros", "itens_Remanesc")
    if any(a not in wb.sheetnames for a in abas):
        out["rotulo"] = ROTULOS_CONFERENCIA_ECONOMICA[CE_NAO_APLICAVEL]
        return out
    mem, par = wb["MEMORIA_RESULTADOS"], wb["parametros"]
    metodo = mem["B4"].value
    ciclo = str(wb["CONTROLE"]["B2"].value or "").strip().upper()
    k = int(ciclo[1]) if len(ciclo) == 2 and ciclo[0] == "C" and ciclo[1] in "01234" else None
    out.update(metodo=metodo, ciclo=ciclo or None)
    excel = mem["BQ16"].value if mem["BQ1"].value == "CONFERENCIA_ECONOMICA_1238" else None
    out["excel_status"] = excel if isinstance(excel, str) and excel else None

    def fechar(status, motivo=""):
        out["status"] = status
        out["motivo"] = CE_MOTIVOS.get(motivo, motivo)
        out["motivo_codigo"] = motivo or None
        if out["excel_status"] is not None:
            out["convergente_excel"] = out["excel_status"] == status
            if not out["convergente_excel"] and status not in CE_IMPEDE_FORMALIZACAO:
                # Prova dupla: Excel e Python discordam -> não validar.
                out["status"] = CE_PENDENTE
                out["motivo"] = ("a conferência econômica do Excel (" + out["excel_status"]
                                 + ") diverge da reproduzida pelo Python (" + status + ")")
                out["titulo"] = "ATENÇÃO! Conferência econômica divergente entre Excel e Python."
                out["orientacao"] = "Recalcule e salve a Coleta no Excel e reenvie o arquivo."
        out["rotulo"] = ROTULOS_CONFERENCIA_ECONOMICA[out["status"]]
        out["impede_formalizacao"] = (out["status"] in CE_IMPEDE_FORMALIZACAO
                                     or (out.get("quadro_fiscal") and status == CE_NAO_CONFERIVEL)) or False
        return out

    if metodo not in ("PCs", "Financeiro") or k is None or k < 1:
        return fechar(CE_NAO_APLICAVEL)
    out["aplicavel"] = True
    foto = _data_celula(par[f"I{k + 2}"].value)
    corte = _data_celula(wb["CONTROLE"]["B3"].value)
    out["data_referencia"] = foto.isoformat() if foto else None
    if foto is None or (corte is not None and foto > corte):
        return fechar(CE_NAO_CONFERIVEL, "SEM_FOTO")
    if "aditivos" in wb.sheetnames:
        ad = wb["aditivos"]
        for r in range(2, 201):
            if vazio(ad[f"A{r}"].value):
                continue
            d_ad = _data_celula(ad[f"B{r}"].value)
            if d_ad is None or d_ad < foto:
                return fechar(CE_NAO_CONFERIVEL, "MOVIMENTOS")
    for j in range(1, k + 1):
        a, e = par[f"A{j + 2}"].value, par[f"E{j + 2}"].value
        if str(a or "").strip() != "Sim" and num(e) and e != 0:
            return fechar(CE_NAO_CONFERIVEL, "BASES")
    from _conferencia_fiscal_1243 import escopo_abertura
    acumulada = (metodo == "Financeiro" and "aditivos" in wb.sheetnames and "financeiro" in wb.sheetnames
                 and escopo_abertura(wb, foto, corte))
    if acumulada:
        out.update(quadro_fiscal=True, corte=corte.isoformat())
    if metodo == "Financeiro" and foto.day != 1 and not acumulada:
        return fechar(CE_NAO_CONFERIVEL, "COMPETENCIA")
    rem = wb["itens_Remanesc"]
    col = COL_FOTO_VIGENTE[k]
    fisico, itens, negativo = 0.0, [], False
    for r in LINHAS_ITENS:
        item = rem[f"A{r}"].value
        if vazio(item):
            continue
        b, vu, q = rem[f"B{r}"].value, rem[f"C{r}"].value, rem[f"{col}{r}"].value
        b = 0 if vazio(b) else b
        if vazio(q):
            if b != 0:
                return fechar(CE_NAO_CONFERIVEL, "ITENS")
            q = 0
        if not (num(b) and num(q) and num(vu)):
            return fechar(CE_NAO_CONFERIVEL, "ITENS")
        itens.append((str(item), r, vu, b - q, q))
        if q > b:
            negativo = True
        if acumulada:
            from decimal import Decimal, ROUND_HALF_UP
            consumo = (Decimal(str(b)) - Decimal(str(q))) * Decimal(str(vu))
            fisico += float(consumo.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
        else:
            fisico += _round2((b - q) * vu)
    n_itens = len(itens)
    if not n_itens:
        return fechar(CE_NAO_CONFERIVEL, "ITENS")
    fisico = round(fisico, 2)
    pago = pendente = deducao = 0.0
    registros = 0
    if metodo == "PCs":
        if "itens_PC" not in wb.sheetnames:
            return fechar(CE_NAO_CONFERIVEL, "SEM_REGISTROS")
        pc = wb["itens_PC"]
        registros_pc = []
        for r in LINHAS_PC:
            numero = pc[f"A{r}"].value
            if vazio(numero):
                continue
            d_pc, v = _data_celula(pc[f"B{r}"].value), pc[f"D{r}"].value
            if d_pc is None or not num(v):
                return fechar(CE_NAO_CONFERIVEL, "REGISTROS")
            registros_pc.append((r, numero, d_pc, v))
            if d_pc < foto:
                pago += v
        execucao = round(pago, 2)
        pago = execucao
        registros = len(registros_pc)
    else:
        fin = wb["financeiro"]
        for r in LINHAS_FIN:
            d_c = _data_celula(fin[f"A{r}"].value)
            if d_c is None or d_c >= foto:
                continue
            for col_f in "CMO":
                v = fin[f"{col_f}{r}"].value
                if vazio(v):
                    continue
                if not num(v):
                    return fechar(CE_NAO_CONFERIVEL, "REGISTROS")
                registros += 1
                if col_f == "C":
                    pago += v
                elif col_f == "M":
                    pendente += v
                else:
                    deducao += v
        pago, pendente, deducao = round(pago, 2), round(pendente, 2), round(deducao, 2)
        execucao = round(pago + pendente + deducao, 2)
    if registros == 0 and not acumulada:
        return fechar(CE_NAO_CONFERIVEL, "SEM_REGISTROS")
    dif = round(execucao - fisico, 2)
    tol = 0 if acumulada else max(0.01, _round2(n_itens / 200))
    pct = round(dif / fisico, 6) if fisico else None
    out.update(fisico=fisico, execucao=execucao, pago=pago, pendente=pendente,
               deducao=deducao, diferenca=dif, percentual=pct, tolerancia=tol,
               itens=n_itens, registros=registros)
    if negativo:
        out.update(titulo="ATENÇÃO! Quantidade remanescente superior à contratada.",
                   mensagem=f"Na fotografia de {_data_br(foto)}, há item com quantidade remanescente maior que a contratada.",
                   orientacao="Corrija as quantidades da fotografia física antes de qualquer conferência.")
        return fechar(CE_BLOQUEADO, "quantidade remanescente superior à contratada")
    if acumulada:
        from _conferencia_fiscal_1243 import (cobertura_abertura, descrever_diferenca, COBERTURA, DATAS, FINANCEIRO,
                                              FISICO, ANALISE)
        da_foto, do_corte = cobertura_abertura(wb, foto, corte)
        from decimal import Decimal, ROUND_HALF_UP
        moeda = lambda x: x.quantize(Decimal(".01"), rounding=ROUND_HALF_UP)
        base = sum(moeda(Decimal(str(rem.cell(r, 2).value or 0)) * Decimal(str(vu))) for _, r, vu, _, _ in itens)
        out.update(quadro_fiscal=True, corte=corte.isoformat(), saldo_original=round(float(base) - fisico, 2), base_original=float(base),
                   cobertura=corte.isoformat() if do_corte is not None else None, pendente=None, deducao=None,
                   comprometido=None, titulo="Conferência entre o consumo dos itens e o financeiro")
        if do_corte is None:
            out.update(mensagem=(descrever_diferenca(fisico, execucao) if registros else "") + COBERTURA, orientacao="Confira a cobertura antes de formalizar o VTA.")
            if not registros:
                out.update(execucao=None, pago=None, diferenca=None)
            return fechar(CE_NAO_CONFERIVEL, COBERTURA)
        if dif or da_foto is None:
            out.update(mensagem=((descrever_diferenca(fisico, execucao) + (FISICO if dif < 0 else FINANCEIRO))
                                 if dif else "Os totais coincidem."),
                       orientacao=" ".join(([DATAS] if da_foto is None else []) + ([ANALISE] if dif else [])),
                       sentido="superior" if dif > 0 else "inferior" if dif < 0 else None)
            return fechar(CE_PENDENTE)
    if abs(dif) <= tol:
        status = CE_RESSALVA if metodo == "Financeiro" and round(pendente + deducao, 2) > tol else CE_VALIDADO
        out["arredondamento"] = dif != 0 and status == CE_VALIDADO
    else:
        status = CE_PENDENTE
        out["sentido"] = "superior" if dif > 0 else "inferior"
    titulo, mensagem, orientacao = _textos_conferencia(
        status, metodo, foto, ciclo, fisico, execucao, dif, pct, pendente, deducao)
    out.update(titulo=titulo, mensagem=mensagem, orientacao=orientacao)
    fechar(status)
    if status == CE_PENDENTE and out["convergente_excel"] is not False:
        out["diagnostico"] = (
            _diagnosticar_pcs(pc, registros_pc, foto, corte, _data_celula(par["C2"].value), itens, dif, tol)
            if metodo == "PCs" else _diagnosticar_financeiro(out)
        )
    return out


# Fórmulas Excel equivalentes (MEMORIA_RESULTADOS!BQ, oculta). Códigos ASCII.
def _formulas_conferencia_economica():
    ids = "itens_Remanesc!$A$2:$A$200"
    ad_ids, ad_datas = "aditivos!$A$2:$A$200", "aditivos!$B$2:$B$200"
    pa, pb, pd = "itens_PC!$A$2:$A$5001", "itens_PC!$B$2:$B$5001", "itens_PC!$D$2:$D$5001"
    fa = "financeiro!$A$2:$A$73"
    fc, fm, fo = "financeiro!$C$2:$C$73", "financeiro!$M$2:$M$73", "financeiro!$O$2:$O$73"
    texto_data = 'RIGHT("0"&DAY($BQ$4),2)&"/"&RIGHT("0"&MONTH($BQ$4),2)&"/"&YEAR($BQ$4)'
    moeda = lambda ref: f'"R$ "&TEXT(ABS({ref}),"#.##0,00")'
    f = {
        "BQ1": "CONFERENCIA_ECONOMICA_1238",
        # aplicável: método PCs/Financeiro e ciclo vigente C1..C4
        "BQ2": '=IF(AND(OR($B$4="PCs",$B$4="Financeiro"),N($BQ$3)>=1),1,0)',
        "BQ3": '=IFERROR(MATCH(CONTROLE!$B$2,{"C0","C1","C2","C3","C4"},0)-1,"")',
        "BQ4": ('=IFERROR(IF(N($BQ$3)<1,"",IF(N(INDEX(parametros!$I$2:$I$6,$BQ$3+1))>0,'
                'INDEX(parametros!$I$2:$I$6,$BQ$3+1),"")),"")'),
        "BQ5": f'=COUNTIF({ids},"<>")',
        # consumo físico valorizado (VU original) até a véspera da fotografia
        "BQ6": '=IF(OR(N($BQ$2)=0,$BQ$5=0,N($BQ$13)>0),"",ROUND(SUM($BR$2:$BR$200),2))',
        # movimentos anteriores à fotografia (ou sem data)
        "BQ7": (f'=IF(NOT(ISNUMBER($BQ$4)),0,SUMPRODUCT(--({ad_ids}<>""),'
                f'--((NOT(ISNUMBER({ad_datas}))+({ad_datas}<$BQ$4))>0)))'),
        # reajuste já formalizado (fora da apuração) com percentual diferente de zero
        "BQ8": ('=IF(N($BQ$3)<1,0,SUMPRODUCT(--(ROW(parametros!$A$3:$A$6)-2<=$BQ$3),'
                '--(parametros!$A$3:$A$6<>"Sim"),--ISNUMBER(parametros!$E$3:$E$6),--(parametros!$E$3:$E$6<>0)))'),
        # valor da execução financeira anterior à fotografia
        "BQ9": (f'=IF(NOT(ISNUMBER($BQ$4)),"",IF($B$4="PCs",ROUND(SUMIFS({pd},{pa},"<>",{pb},"<"&$BQ$4),2),'
                f'IF($B$4="Financeiro",ROUND($BQ$10+$BQ$11+$BQ$12,2),"")))'),
        "BQ10": f'=IF(AND($B$4="Financeiro",ISNUMBER($BQ$4)),ROUND(SUMIFS({fc},{fa},"<"&$BQ$4),2),"")',
        "BQ11": f'=IF(AND($B$4="Financeiro",ISNUMBER($BQ$4)),ROUND(SUMIFS({fm},{fa},"<"&$BQ$4),2),0)',
        "BQ12": f'=IF(AND($B$4="Financeiro",ISNUMBER($BQ$4)),ROUND(SUMIFS({fo},{fa},"<"&$BQ$4),2),0)',
        # itens incompletos / registros inválidos / registros existentes
        "BQ13": '=COUNTIF($BR$2:$BR$200,"X")',
        "BQ14": (f'=IF($B$4="PCs",SUMPRODUCT(--({pa}<>""),--NOT(ISNUMBER({pb})))+SUMPRODUCT(--({pa}<>""),--NOT(ISNUMBER({pd}))),'
                 f'IF($B$4="Financeiro",IF(NOT(ISNUMBER($BQ$4)),0,'
                 f'SUMPRODUCT(--ISNUMBER({fa}),--({fa}<$BQ$4),--({fc}<>""),--NOT(ISNUMBER({fc})))'
                 f'+SUMPRODUCT(--ISNUMBER({fa}),--({fa}<$BQ$4),--({fm}<>""),--NOT(ISNUMBER({fm})))'
                 f'+SUMPRODUCT(--ISNUMBER({fa}),--({fa}<$BQ$4),--({fo}<>""),--NOT(ISNUMBER({fo})))),0))'),
        "BQ15": (f'=IF($B$4="PCs",COUNTIF({pa},"<>"),IF(AND($B$4="Financeiro",ISNUMBER($BQ$4)),'
                 f'COUNTIFS({fa},"<"&$BQ$4,{fc},"<>")+COUNTIFS({fa},"<"&$BQ$4,{fm},"<>")+COUNTIFS({fa},"<"&$BQ$4,{fo},"<>"),0))'),
        # estado (mesma ordem de conferir_consumo_execucao)
        "BQ16": ('=IF(N($BQ$2)=0,"NAO_APLICAVEL",'
                 'IF(OR(NOT(ISNUMBER($BQ$4)),AND(ISNUMBER(CONTROLE!$B$3),$BQ$4>CONTROLE!$B$3)),"NAO_CONFERIVEL",'
                 'IF(N($BQ$7)>0,"NAO_CONFERIVEL",IF(N($BQ$8)>0,"NAO_CONFERIVEL",'
                 'IF(AND($B$4="Financeiro",DAY($BQ$4)<>1),"NAO_CONFERIVEL",'
                 'IF(OR(N($BQ$13)>0,NOT(ISNUMBER($BQ$6))),"NAO_CONFERIVEL",'
                 'IF(N($BQ$14)>0,"NAO_CONFERIVEL",IF(N($BQ$15)=0,"NAO_CONFERIVEL",'
                 'IF(N($BQ$19)>0,"BLOQUEADO",'
                 'IF(ABS($BQ$20)<=$BQ$21,IF(AND($B$4="Financeiro",ROUND($BQ$11+$BQ$12,2)>$BQ$21),"VALIDADO_COM_RESSALVA","VALIDADO"),'
                 '"PENDENTE"))))))))))'),
        "BQ17": ('=IF($BQ$16<>"NAO_CONFERIVEL","",IF(OR(NOT(ISNUMBER($BQ$4)),AND(ISNUMBER(CONTROLE!$B$3),$BQ$4>CONTROLE!$B$3)),"SEM_FOTO",'
                 'IF(N($BQ$7)>0,"MOVIMENTOS",IF(N($BQ$8)>0,"BASES",IF(AND($B$4="Financeiro",DAY($BQ$4)<>1),"COMPETENCIA",'
                 'IF(OR(N($BQ$13)>0,NOT(ISNUMBER($BQ$6))),"ITENS",IF(N($BQ$14)>0,"REGISTROS","SEM_REGISTROS")))))))'),
        "BQ18": '=IF(AND(ISNUMBER($BQ$6),$BQ$6<>0,ISNUMBER($BQ$20)),ROUND($BQ$20/$BQ$6,6),"")',
        "BQ19": '=IF(N($BQ$2)=0,0,SUM($BS$2:$BS$200))',
        "BQ20": '=IF(AND(ISNUMBER($BQ$9),ISNUMBER($BQ$6)),ROUND($BQ$9-$BQ$6,2),"")',
        "BQ21": '=MAX(0.01,ROUND(0.005*$BQ$5,2))',
        # E/G/I/K dentro de E:K. A escolha do ciclo é feita uma vez.
        "BQ23": '=2*MAX(1,N($BQ$3))-1',
    }
    # Por item (linhas 2 a 200 de itens_Remanesc): valor físico consumido até
    # a fotografia (BR; "X" = dado incompleto) e excesso da remanescente (BS).
    # Linha sem item usa "" em B (fórmula do modelo): N() evita #VALUE!.
    for r in range(2, 201):
        qr = f"INDEX(itens_Remanesc!$E{r}:$K{r},1,$BQ$23)"
        br, cr = f"itens_Remanesc!$B${r}", f"itens_Remanesc!$C${r}"
        f[f"BR{r}"] = (f'=IF(OR(N($BQ$2)=0,itens_Remanesc!$A${r}=""),"",'
                       f'IF(OR(NOT(ISNUMBER({cr})),AND({br}<>"",NOT(ISNUMBER({br}))),'
                       f'AND({qr}="",N({br})<>0),AND({qr}<>"",NOT(ISNUMBER({qr})))),"X",'
                       f'ROUND((N({br})-N({qr}))*{cr},2)))')
        f[f"BS{r}"] = (f'=IF(OR(N($BQ$2)=0,itens_Remanesc!$A${r}=""),"",'
                       f'IF(AND(ISNUMBER({qr}),{qr}>N({br})),1,0))')
    pcs = '$B$4="PCs"'
    det = ('" Data de referência: "&' + texto_data + '&" (fotografia física de "&CONTROLE!$B$2&")'
           '. Consumo físico valorizado pelos preços contratuais: "&' + moeda("$BQ$6")
           + '&". "&IF(' + pcs + ',"Pedidos de Compra","Valores financeiros (pago + dedução + pendência)")'
           '&" anteriores à fotografia: "&' + moeda("$BQ$9") + '&". Diferença: "&' + moeda("$BQ$20")
           + '&" ("&IF(ISNUMBER($BQ$18),TEXT(ABS($BQ$18)*100,"0,00")&"%",'
           '"percentual não determinável: consumo físico valorizado igual a zero")&")."')
    motivos_excel = '"Não foi possível conferir: "&' + "".join(
        f'IF($BQ$17="{codigo}","{motivo}.",' for codigo, motivo in CE_MOTIVOS.items()
    ) + '"Confira as fontes da conferência econômica."' + ")" * len(CE_MOTIVOS)
    f["BQ22"] = ('=IF($BQ$16="PENDENTE",IF($BQ$20>0,IF(' + pcs + ',"ATENÇÃO! Pedidos de Compra em valor superior ao valor das quantidades consumidas.",'
                 '"ATENÇÃO! Valores financeiros superiores ao valor das quantidades consumidas."),'
                 'IF(' + pcs + ',"ATENÇÃO! Valor das quantidades consumidas superior ao dos Pedidos de Compra.",'
                 '"ATENÇÃO! Valor das quantidades consumidas superior aos valores financeiros."))'
                 '&' + det + '&IF($BQ$20>0," Esclareça a diferença antes da formalização: confira registros emitidos antes da fotografia sem o consumo correspondente, duplicados ou com valor incorreto e as quantidades remanescentes.",'
                 '" A diferença pode decorrer de deduções definitivas, pagamentos pendentes ou outros fatores contratuais comprováveis; a causa não é presumida.")'
                 '&" Nenhuma compensação é aplicada; VTA pendente de confirmação, disponível só para análise.",'
                 'IF($BQ$16="BLOQUEADO","ATENÇÃO! Quantidade remanescente superior à contratada na fotografia física de "&' + texto_data + '&". Corrija as quantidades antes da formalização.",'
                 'IF($BQ$16="VALIDADO_COM_RESSALVA","Conferência econômica com ressalva:"&' + det
                 + '&" A diferença corresponde às deduções definitivas e pendências informadas.",'
                 'IF($BQ$16="NAO_CONFERIVEL",' + motivos_excel + ',""))))')
    return f


def formula_h8_conferencia(h8):
    """RESULTADOS_DETALHE!H8 (status da composição do VTA, lido por C27):
    no lugar de VALIDADO, pendência da conferência econômica; REVISE continua
    prevalecendo. Fail-closed fora da forma conhecida."""
    h8 = str(h8)
    if not (h8.startswith("=") and h8.endswith('"REVISE","VALIDADO")')):
        raise ValueError("RESULTADOS_DETALHE!H8 fora da forma conhecida.")
    return h8[:-len('"VALIDADO")')] + (
        'IF(OR(MEMORIA_RESULTADOS!$BQ$16="PENDENTE",MEMORIA_RESULTADOS!$BQ$16="BLOQUEADO"),'
        '"PENDENTE DE CONFIRMAÇÃO","VALIDADO"))')


# Alerta (BQ22) e orientação compacta antes da situação em RESULTADOS!C13.
PREFIXO_ALERTA_C13 = (
    '=IF(MEMORIA_RESULTADOS!$BQ$22<>"",MEMORIA_RESULTADOS!$BQ$22&" ","")&'
    'IF(MEMORIA_RESULTADOS!$BQ$16="PENDENTE",'
    '"Possível origem da diferença. Consulte o diagnóstico na WEB (Valor Global). ","")&'
)


def instalar_conferencia_economica(wb):
    """Memória BQ (oculta), status da apuração e alerta de RESULTADOS (12.38)."""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font, PatternFill, Protection
    m = wb["MEMORIA_RESULTADOS"]
    if any(m[f"{c}{r}"].value is not None for c in ("BQ", "BR", "BS") for r in range(1, 201)):
        raise ValueError("Memória BQ:BS ocupada.")
    for ref, formula in _formulas_conferencia_economica().items():
        m[ref] = formula
        m[ref].protection = Protection(locked=True)
    for c in ("BQ", "BR", "BS"):
        m.column_dimensions[c].hidden = True
    det = wb["RESULTADOS_DETALHE"]
    # Status da apuração: pendência econômica antes das conferências
    # informativas (CONFERIR/BASE INSUFICIENTE); erros de cálculo continuam
    # prevalecendo (REVISE).
    antigo = str(det["B3"].value)
    alvo = 'IF(OR(LEFT(MEMORIA_RESULTADOS!$W$52,6)="REVISE"'
    if alvo not in antigo or "BQ$16" in antigo:
        raise ValueError("RESULTADOS_DETALHE!B3 fora da forma conhecida.")
    resto = antigo[antigo.index(alvo):]
    if not resto.rstrip(")").endswith('"VALIDADO"'):
        raise ValueError("RESULTADOS_DETALHE!B3 fora da forma conhecida.")
    # Depois do último IF só há parênteses de fechamento: os dois IF novos
    # fecham ao final, sem alterar a ordem das demais conclusões.
    det["B3"] = antigo.replace(
        alvo,
        'IF(MEMORIA_RESULTADOS!$BQ$16="BLOQUEADO","REVISE",'
        'IF(MEMORIA_RESULTADOS!$BQ$16="PENDENTE","PENDENTE DE CONFIRMAÇÃO",' + alvo, 1) + "))"
    # Composição do VTA (RESULTADOS!C27 = H8): REVISE continua prevalecendo.
    det["H8"] = formula_h8_conferencia(det["H8"].value)
    # Alerta em destaque, junto ao VTA e antes da composição (RESULTADOS!C13).
    res = wb["RESULTADOS"]
    c13 = str(res["C13"].value)
    if not c13.startswith("="):
        raise ValueError("RESULTADOS!C13 fora da forma conhecida.")
    res["C13"] = PREFIXO_ALERTA_C13 + c13[1:]
    res.row_dimensions[13].height = max(res.row_dimensions[13].height or 0, 99)
    # A faixa da situação (B12:G13) já fica vermelha: com a pendência, C12 passa
    # a "REVISE A APURAÇÃO" (H8 deixa de ser VALIDADO). O status G6 não tinha
    # cor para "PENDENTE DE CONFIRMAÇÃO": mesma cor do REVISE, mesma forma das
    # regras existentes (cor no fundo, sem "parar se verdadeiro"), prioridade
    # única depois das demais da aba.
    regra_g6 = FormulaRule(formula=['$G$6="PENDENTE DE CONFIRMAÇÃO"'],
                           fill=PatternFill(fill_type="solid", bgColor="FFFFC7CE"),
                           font=Font(color="FF9C0006"))
    regra_g6.priority = 1 + max((r.priority or 0) for faixa in res.conditional_formatting
                                for r in faixa.rules)
    res.conditional_formatting.add("G6", regra_g6)


def mensagem_bloqueio_conferencia(conferencia):
    """Texto do bloqueio documental (R11, escopo VTA) ou "" se não houver."""
    c = conferencia or {}
    if c.get("status") not in CE_IMPEDE_FORMALIZACAO and not c.get("impede_formalizacao"):
        return ""
    partes = [c.get("titulo") or "ATENÇÃO! Conferência econômica pendente.",
              c.get("mensagem") or "", c.get("orientacao") or ""]
    if c.get("status") == CE_PENDENTE and not c.get("mensagem") and c.get("motivo"):
        partes.insert(1, "Motivo: " + c["motivo"] + ".")
    return ("Conferência econômica — VTA pendente de confirmação: "
            + " ".join(p for p in partes if p)).strip()
