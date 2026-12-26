"""Conferências do VTA na mesma base de comparação (12.43).

Três conferências anteriores à RP-13 comparavam grandezas diferentes e acusavam como
divergência o próprio reajuste ou o próprio consumo do ciclo. Aqui só muda o que é
comparado. Nenhum valor do VTA muda, e diferença real de R$ 0,01 continua a impedir.
"""
MARCA = "MESMA_BASE_DE_PRECO"
_IDS, _VU = "itens_Remanesc!$A$2:$A$201", "itens_Remanesc!$C$2:$C$201"
_QTD_EXECUTADA = {1: "M", 2: "O", 3: "Q"}
_AJUSTADA = {1: "K", 2: "O", 3: "S"}          # abertura mais aditivos do ciclo
_ABERTURA_SEGUINTE = {1: "N", 2: "R", 3: "V"}
_ENTRADA = "posicao_contratual!$Y$2:$Y$201"   # ciclo em que o item passou a existir
_M = "MEMORIA_RESULTADOS!"


def _execucao_ao_preco_pago(ciclo) -> str:
    """RESULTADOS_DETALHE!C74:C76: quantidade executada x preço em que o ciclo foi pago.

    Pago em C não contém o reajuste em apuração. O preço pago é o original com os
    reajustes já concedidos (CH10:CH12, mesma regra de BE201). Item incluído por aditivo não
    tem execução antes de existir; no ciclo da inclusão ela é o incluído menos a abertura
    seguinte. Item incluído com reajuste já concedido no preço não tem fator único: sem base.
    """
    qtd = f"itens_Remanesc!${_QTD_EXECUTADA[ciclo]}$2:${_QTD_EXECUTADA[ciclo]}$201"
    fator, falta = f"{_M}$CH${9 + ciclo}", '"Sem historico quantitativo suficiente"'
    ajustada, seguinte = (f"posicao_contratual!${c[ciclo]}$2:${c[ciclo]}$201"
                          for c in (_AJUSTADA, _ABERTURA_SEGUINTE))
    futuro, novo = f"ISNUMBER({_ENTRADA})*({_ENTRADA}>{ciclo})", f"({_ENTRADA}={ciclo})"
    incluido = f'({_IDS}<>"")*{novo}*(1-ISNUMBER({qtd}))'
    return (f'=IF({_M}$B$4<>"Financeiro","Nao aplicavel ao metodo selecionado",IFERROR(IF(OR('
            f'COUNTIF({_IDS},"<>")=0,NOT(ISNUMBER({fator})),SUMPRODUCT(({_IDS}<>"")*(1-ISNUMBER({_VU})'
            f'*(1-(1-ISNUMBER({qtd}))*(1-{futuro})*(1-{novo}*ISNUMBER({ajustada})*ISNUMBER({seguinte})))))>0,'
            f'AND({fator}<>1,SUMPRODUCT(({_IDS}<>"")*ISNUMBER({_ENTRADA})*({_ENTRADA}>0)*({_ENTRADA}<={ciclo}))>0)),'
            f'{falta},ROUND(IF({fator}=1,SUMPRODUCT(--({_IDS}<>""),{qtd},{_VU})'
            f'+SUMPRODUCT({incluido},{ajustada},{_VU})-SUMPRODUCT({incluido},{seguinte},{_VU}),'
            f'SUMPRODUCT(--({_IDS}<>""),{qtd},ROUND({_VU}*{fator},2))),2)),{falta}))')


def _abertura_no_efeito() -> str:
    """MEMORIA_RESULTADOS!CH9: VTA pela abertura, com cada quantidade ao seu preço.

    W48 avalia toda a abertura ao preço novo. Consumo anterior ao efeito fica no preço
    anterior (BK); efeito posterior ao corte mantém toda a abertura no preço anterior.
    """
    qtd = "CHOOSE($T$20," + ",".join(f"posicao_contratual!${c}$2:${c}$200" for c in "KOSW") + ")"
    vu = "CHOOSE($T$20," + ",".join(f"historico_VU!${c}$2:${c}$200" for c in "CDEF") + ")"
    ids = "itens_Remanesc!$A$2:$A$200"
    return ('=IFERROR(IF(OR(AND($B$4<>"PCs",NOT(AND($B$4="Itens",$BI$13=TRUE))),$W$46<>$T$20,NOT(ISNUMBER($W$67))),"",IF($BI$2=TRUE,'
            'ROUND($W$67+N($BP$8)+SUM($BK$2:$BK$200),2),IF(AND($BI$13=TRUE,'
            f'SUMPRODUCT(--({ids}<>""),1-ISNUMBER({qtd})*ISNUMBER({vu}))=0),'
            f'ROUND($W$67+N($BP$8)+SUMPRODUCT(--({ids}<>""),{qtd},{vu}),2),""))),"")')


def instalar(wb):
    m, d = wb["MEMORIA_RESULTADOS"], wb["RESULTADOS_DETALHE"]
    if any(m[f"CH{r}"].value is not None for r in range(9, 14)):
        raise ValueError("MEMORIA_RESULTADOS!CH9:CH13 ocupada.")
    m["CH9"], m["CH13"] = _abertura_no_efeito(), MARCA
    # Fator dos ciclos já concedidos até cada ciclo encerrado; concessão com efeito depois
    # da abertura não tem preço único e devolve erro (base insuficiente).
    for ciclo in _QTD_EXECUTADA:
        m[f"CH{9 + ciclo}"] = f'=IFERROR({m["BE201"].value[1:].replace("$T$20", str(ciclo))},"")'
        d[f"C{73 + ciclo}"] = _execucao_ao_preco_pago(ciclo)
    sem_valor = "--(ISNUMBER(itens_Remanesc!$AC$2:$AC$201)=FALSE)"
    if str(d["C73"].value).count(sem_valor) != 1:
        raise ValueError("RESULTADOS_DETALHE!C73 fora do formato homologado.")
    d["C73"] = d["C73"].value.replace(sem_valor, f"{sem_valor},1-ISNUMBER({_ENTRADA})*({_ENTRADA}>0)")
    # Ciclo vigente: sem fotografia seguinte, a posição física no corte encerra o período.
    # BD2 já provou, ao centavo, consumo = pagamento e a recomposição do VTA.
    for ciclo in range(1, 5):
        r = 73 + ciclo
        prova = (f'IFERROR(AND({_M}$BD$2="ATUAL",{_M}$BT$2<>TRUE,{_M}$CG$2<>TRUE,{_M}$BD$8=TRUE,'
                 f'{_M}$T$20={ciclo}),FALSE)')
        d[f"C{r}"] = f'=IF({prova},ROUND(SUM({_M}$BE$2:$BE$200),2),{d[f"C{r}"].value[1:]})'
        d[f"E{r}"] = f'=IF({prova},IF(N(D{r})=0,"VALIDADO","CONFERIR"),{d[f"E{r}"].value[1:]})'
    fim = 'IF(ABS($W$51)<=$D$4,"VALORES CORRESPONDENTES",'
    if str(m["W52"].value).count(fim) != 1:
        raise ValueError("MEMORIA_RESULTADOS!W52 fora do formato homologado.")
    m["W52"] = m["W52"].value.replace(fim, fim + (
        'IF(AND(ISNUMBER($CH$9),ISNUMBER($W$50),ABS(ROUND(N($W$50)-N($CH$9),2))<=$D$4),'
        '"VALORES CORRESPONDENTES NA DATA DO EFEITO",')) + ")"
    # Itens: a abertura não é igual ao saldo no corte quando houve consumo no ciclo. BB2 prova,
    # item a item, que a posição física no corte é o contratado menos o consumo declarado.
    # Com efeito posterior ao corte (BI13), D32 fica vazia e F36 devolve erro.
    h24 = d["H24"]
    if h24.value.count('"REVISE"') != 1:
        raise ValueError("RESULTADOS_DETALHE!H24 fora do formato homologado.")
    h24.value = h24.value.replace('"REVISE"', (
        f'IF(AND({_M}$B$4="Itens",{_M}$BB$2=1,CICLO_EM_EXECUCAO!$D$5=CONTROLE!$B$3,'
        f'IFERROR(LEFT({_M}$F$36,10)="DIVERGENTE",{_M}$BI$13=TRUE)),"VALIDADO","REVISE")'))


def fator_concedido(wb, ciclo):
    """Reajustes já concedidos no preço pago em todo o ciclo; None sem preço único."""
    p, fator = wb["parametros"], 1.0
    abertura = p.cell(ciclo + 2, 9).value
    for k in range(1, ciclo + 1):
        situacao, pct, efeito = (p.cell(k + 2, c).value for c in (1, 5, 8))
        if situacao == "Sim" or (situacao in ("Nao", "Não") and pct == 0):
            continue
        if (situacao not in ("Nao", "Não") or not isinstance(pct, (int, float)) or pct <= -1
                or efeito is None or abertura is None or efeito > abertura
                or "PRECLUSO" in str(p.cell(k + 2, 7).value or "").upper()):
            return None
        fator *= 1 + pct
    return fator


def execucao_ao_preco_pago(wb, ciclo):
    """Espelho independente de C74:C76; None sem base comparável."""
    ir = wb["itens_Remanesc"]
    pc = wb["posicao_contratual"] if "posicao_contratual" in wb.sheetnames else None
    numero = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
    fator = fator_concedido(wb, ciclo)
    if fator is None:
        return None
    total = 0.0
    for r in range(2, 202):
        if ir.cell(r, 1).value in (None, ""):
            continue
        qtd, vu = ir[f"{_QTD_EXECUTADA[ciclo]}{r}"].value, ir.cell(r, 3).value
        entrada = pc[f"Y{r}"].value if pc is not None else None
        if numero(entrada) and 0 < entrada <= ciclo and fator != 1:
            return None
        if not numero(qtd) and numero(entrada) and entrada > ciclo:
            qtd = 0
        elif not numero(qtd) and numero(entrada) and entrada == ciclo:
            a, b = (pc[f"{c[ciclo]}{r}"].value for c in (_AJUSTADA, _ABERTURA_SEGUINTE))
            qtd = a - b if numero(a) and numero(b) else None
        if not (numero(qtd) and numero(vu)):
            return None
        total += qtd * (vu if fator == 1 else round(vu * fator + 1e-9, 2))
    return round(total + 1e-9, 2)


def execucao_c0(wb):
    """Espelho de C73: item incluído por aditivo depois de C0 não tem execução em C0."""
    ir = wb["itens_Remanesc"]
    pc = wb["posicao_contratual"] if "posicao_contratual" in wb.sheetnames else None
    total, itens = 0.0, 0
    for r in range(2, 202):
        if ir.cell(r, 1).value in (None, ""):
            continue
        itens += 1
        valor, entrada = ir[f"AC{r}"].value, pc[f"Y{r}"].value if pc is not None else None
        if isinstance(valor, (int, float)) and not isinstance(valor, bool):
            total += valor
        elif not (isinstance(entrada, (int, float)) and entrada > 0):
            return None
    return round(total + 1e-9, 2) if itens else None
