"""Posição física no corte como prova da execução do ciclo vigente (RP-13, 12.43).

PCs: os Pedidos do ciclo vigente são confrontados com o consumo físico do mesmo período, ao
mesmo preço. PC emitido não prova consumo nem pagamento, e a Coleta não registra a data de
execução do PC: a causa de uma diferença não é presumida. Pedido de um ciclo consumido no outro
também impede, porque entraria no VTA duas vezes (pelo PC anterior e pelo consumo do ciclo).

Financeiro sem a abertura do ciclo vigente: a abertura só separa os dois últimos ciclos. Se os
dois juntos fecham ao centavo até o corte, ela não é exigida. Nada é reconstruído.

Nenhum valor do VTA muda. Excel (MEMORIA_RESULTADOS!CH14:CH22) e Python decidem separadamente.
"""
from _mesma_base_1243 import MARCA, fator_concedido

OK, DIFERENCA, INATIVO = "OK", "DIFERENCA", "INATIVO"
SEM_ABERTURA, SEM_BASE = "SEM_ABERTURA", "SEM_BASE"
MODO = "Último VTA formalizado"
TITULO = "Conferência entre os Pedidos de Compra e a posição física"
ORIENTACAO = ("Confira a posição física, os PCs não cadastrados ou duplicados e os PCs emitidos e ainda "
              "não executados na data da posição. A causa não é presumida.")
SEM_DATA_EXECUCAO = ("A Coleta não registra a data de execução do PC, e PC não pago não comprova falta de execução: "
                     "por isso o VTA continua preliminar.")
FALTA = ("Sem a abertura do ciclo vigente, os PCs e a posição física não puderam ser conferidos na mesma "
         "base. Informe as quantidades da abertura em itens_Remanesc.")
_COL_ABERTURA = {1: "E", 2: "G", 3: "I", 4: "K"}
_M = "MEMORIA_RESULTADOS!"
_CE = "CICLO_EM_EXECUCAO!"
_IDS, _VU = "itens_Remanesc!$A$2:$A$200", "itens_Remanesc!$C$2:$C$200"
_B0 = "posicao_contratual!$C$2:$C$200"
_POS = f"{_CE}$C$13:$C$211"
_FOTO = "INDEX(parametros!$I$2:$I$6,$T$20+1)"


def _formulas() -> dict:
    pa, pb, pd = (f"itens_PC!${c}$2:${c}$5001" for c in "ABD")
    comum = (f'CONTROLE!$G$17<>"{MODO}",$B$25="",ISNUMBER($T$20),$W$49=1,{_CE}$C$3=CONTROLE!$B$2')
    ativa = f'IFERROR(AND($B$4="PCs",$T$20>=1,{comum}),FALSE)'
    precos_e_posicao = (f'SUMPRODUCT(--({_IDS}<>""),1-ISNUMBER({_VU}))=0,'
                        f'SUMPRODUCT(--({_CE}$A$13:$A$211<>""),1-ISNUMBER({_POS}))=0')
    movimentos = f'SUMIFS(aditivos!$N$2:$N$200,aditivos!$A$2:$A$200,{_IDS},aditivos!$B$2:$B$200,"<="&{_CE}$D$5)'
    # Sem reajuste já concedido (BQ8), todo o contrato está ao preço original.
    acumulado = (f'ROUND(SUMPRODUCT({_B0},{_VU})+SUMPRODUCT(--({_IDS}<>""),{movimentos},{_VU})'
                 f'-SUMPRODUCT({_POS},{_VU}),2)')
    fecha = lambda a, b: f'IF(AND(ISNUMBER({a}),ISNUMBER({b})),ABS(ROUND(N({a})-N({b}),2))<=$BQ$21,FALSE)'
    moeda = lambda x: f'"R$ "&TEXT({x},"#.##0,00")'
    from _conferencia_incremental_1243 import formula_alerta_duplicidade
    pago = lambda k: f'SUMIFS(financeiro!$C$2:$C$73,financeiro!$B$2:$B$73,"c"&({k}),financeiro!$A$2:$A$73,"<="&CONTROLE!$B$3)'
    fator = lambda k: f"INDEX(parametros!$E$11:$E$15,{k})"
    fatores = (f'{fator("$T$20")},{fator("$T$20+1")},IF(INDEX(parametros!$H$2:$H$6,$T$20)>'
                         f'INDEX(parametros!$C$2:$C$6,$T$20),{fator("$T$20-1")},{fator("$T$20")})')
    par = lambda a, b: f'IF(ISNUMBER($CH$15),{a},{b})'
    return {
        # Financeiro sem a abertura do ciclo vigente (a de C1 segue a regra própria de C1).
        "CH14": (f'=IFERROR(IF(NOT(AND($B$4="Financeiro",$T$20>=2,$T$26>0,{comum})),"{INATIVO}",'
                 f'IF(AND({_CE}$D$5=CONTROLE!$B$3,$BE$201=1,N($BQ$8)=0,$B$24="",N($N$263)=0,$T$48=0,$AL$2=0,'
                 f'COUNTA(aditivos!$A$2:$A$200)=0,ISNUMBER($BT$3),{precos_e_posicao}),'
                 f'IF(ROUND({acumulado}-$D$20,2)=0,"{OK}","{DIFERENCA}"),"{SEM_BASE}")),"{SEM_BASE}")'),
        # Período: da fotografia de abertura até a data da posição. BE = consumo x preço pago.
        "CH15": (f'=IF({ativa},IFERROR(IF(AND($T$26=0,$BD$9,ISNUMBER({_FOTO}),{_FOTO}<={_CE}$D$5,'
                 'OR($BE$201=1,COUNTIF(posicao_contratual!$Y$2:$Y$200,">0")=0)),ROUND(SUM($BE$2:$BE$200),2),""),""),"")'),
        "CH16": (f'=IF(ISNUMBER($CH$15),ROUND(SUMIFS({pd},{pa},"<>",{pb},">="&{_FOTO},{pb},"<="&{_CE}$D$5),2),"")'),
        # Acumulado do contrato até a data da posição.
        "CH17": f'=IF({ativa},IFERROR(IF(AND(N($BQ$8)=0,$T$48=0,{precos_e_posicao}),{acumulado},""),""),"")',
        "CH18": f'=IF(ISNUMBER($CH$17),ROUND(SUMIFS({pd},{pa},"<>",{pb},"<="&{_CE}$D$5),2),"")',
        # Sem a abertura, o acumulado só serve para apontar diferença: não substitui o período.
        "CH19": (f'=IF(NOT({ativa}),"{INATIVO}",IF(ISNUMBER($CH$15),IF({fecha("$CH$16", "$CH$15")},"{OK}","{DIFERENCA}"),'
                 f'IF(N($T$26)=0,"{SEM_BASE}",IF(AND(ISNUMBER($CH$17),NOT({fecha("$CH$18", "$CH$17")})),"{DIFERENCA}","{SEM_ABERTURA}"))))'),
        "CH20": (f'=IF($CH$19="{DIFERENCA}"," Pedidos de Compra até a data da posição: "&{moeda(par("$CH$16", "$CH$18"))}'
                 f'&"; consumo físico no mesmo período: "&{moeda(par("$CH$15", "$CH$17"))}&"; diferença: "'
                 f'&{moeda("ABS(" + par("$CH$16-$CH$15", "$CH$18-$CH$17") + ")")}&". {ORIENTACAO}"&" {SEM_DATA_EXECUCAO}",'
                 f'IF($CH$19="{SEM_ABERTURA}"," {FALTA}",IF($CH$14="{OK}"," Sem a abertura de C"&$T$20&", C"&($T$20-1)&" e C"&$T$20&'
                 f'" foram conferidos em conjunto até a data de corte, ao centavo.","")))'),
        # Efeito máximo de trocar pagamentos entre os dois ciclos: o maior total pago x a maior
        # diferença entre fatores aplicáveis (o do ciclo anterior vale até o início do efeito).
        "CH21": (f'=IF($CH$14<>"{OK}","",IFERROR(ROUND(MAX({pago("$T$20-1")},{pago("$T$20")})*'
                 f'(MAX({fatores})-MIN({fatores})),2),""))'),
        "CH22": (f'={formula_alerta_duplicidade()}&IF($CH$14="{OK}","ATENÇÃO AO CICLO DOS PAGAMENTOS: sem a abertura de C"&$T$20&'
                 f'", não é possível confirmar se cada pagamento está em C"&($T$20-1)&" ou C"&$T$20&". Um lançamento no ciclo errado '
                 f'não muda o total pago, "&"mas pode alterar o retroativo e o VTA"&IF(ISNUMBER($CH$21)," em até "&{moeda("$CH$21")},"")&". ","")'),
    }


def instalar(wb):
    m, d, rs = (wb[n] for n in ("MEMORIA_RESULTADOS", "RESULTADOS_DETALHE", "RESULTADOS"))
    formulas = _formulas()
    if any(m[c].value is not None for c in formulas):
        raise ValueError("MEMORIA_RESULTADOS!CH14:CH22 ocupada.")
    for celula, formula in formulas.items():
        m[celula] = formula
    # Os dois últimos ciclos não têm comparação isolada; o conjunto deles tem.
    for ciclo in range(1, 5):
        e, junto = d[f"E{73 + ciclo}"], f"{_M}$CH$14"
        ultimo = f'{_M}$T$20={ciclo}'
        par = f'OR({ultimo},{_M}$T$20={ciclo + 1})'
        e.value = (f'=IF(AND({junto}="{OK}",{par}),"COMPARAÇÃO NÃO APLICÁVEL",'
                   f'IF(AND({junto}="{DIFERENCA}",{ultimo}),"CONFERIR",{e.value[1:]}))')
    b3 = str(d["B3"].value)
    for antigo, novo in (
            ('COUNTIF($E$73:$E$77,"CONFERIR")>0)', f'COUNTIF($E$73:$E$77,"CONFERIR")>0,{_M}$CH$19="{DIFERENCA}")'),
            ('IF(COUNTIF($E$73:$E$77,"BASE INSUFICIENTE")>0,',
             f'IF(OR(COUNTIF($E$73:$E$77,"BASE INSUFICIENTE")>0,{_M}$CH$19="{SEM_ABERTURA}"),')):
        if b3.count(antigo) != 1:
            raise ValueError("RESULTADOS_DETALHE!B3 fora do formato homologado.")
        b3 = b3.replace(antigo, novo)
    d["B3"] = b3
    rs["D32"] = f'{rs["D32"].value}&{_M}$CH$20'


def destacar_alertas(wb):
    """Último passo da geração: os alertas da PD-5 e da RP-13 abrem RESULTADOS!C13 em qualquer situação."""
    rs = wb["RESULTADOS"]
    rs["C13"] = f'={_M}$CH$22&({rs["C13"].value[1:]})'
    rs.row_dimensions[13].height = max(rs.row_dimensions[13].height or 0, 96)


def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _soma(valores) -> float:
    return round(sum(valores) + 1e-9, 2)


def conferir_posicao_fisica(wb) -> dict:
    """Refaz a conferência com as entradas da Coleta; não lê CH14:CH22 para concluir."""
    from _conferencias_execucao import _data_celula as data, _moeda_br
    m, c, ce, p, ir = (wb[n] for n in ("MEMORIA_RESULTADOS", "CONTROLE", "CICLO_EM_EXECUCAO", "parametros", "itens_Remanesc"))
    metodo, ciclo = m["B4"].value, str(c["B2"].value or "")
    k = int(ciclo[1]) if len(ciclo) == 2 and ciclo[1] in "1234" else 0
    corte, posicao = data(c["B3"].value), data(ce["D5"].value)
    inativo = {"pcs": INATIVO, "conjunto": INATIVO}
    if (metodo not in ("PCs", "Financeiro") or not k or c["G17"].value == MODO or m["B25"].value not in (None, "")
            or posicao is None or (corte and posicao > corte)
            or ce["C3"].value != ciclo or ce["A9"].value in (None, "")):
        return inativo
    foto = data(p.cell(k + 2, 9).value)
    movimentos, invalido = {}, False
    for r in range(2, 201):
        ad, quando, delta = wb["aditivos"][f"A{r}"].value, data(wb["aditivos"][f"B{r}"].value), _num(wb["aditivos"][f"N{r}"].value)
        if ad in (None, ""):
            continue
        invalido |= quando is None or delta is None or str(wb["aditivos"][f"O{r}"].value or "").startswith("ALERTA:")
        movimentos.setdefault(ad, []).append((quando, delta))
    fator, periodo, acumulado, tamanho, novo = fator_concedido(wb, k), [], [], 0, False
    sem_abertura = foto is None
    for r in range(2, 201):
        item = ir[f"A{r}"].value
        if item in (None, ""):
            continue
        tamanho += 1
        base, vu, abertura = _num(ir[f"B{r}"].value) or 0, _num(ir[f"C{r}"].value), _num(ir[f"{_COL_ABERTURA[k]}{r}"].value)
        mov = [(q, x) for q, x in movimentos.get(item, []) if q and x is not None and q <= posicao]
        existe = ce[f"A{r + 11}"].value not in (None, "")
        atual = _num(ce[f"C{r + 11}"].value) if existe else 0
        novo |= not base
        completo = vu is not None and atual is not None and (not existe or ce[f"A{r + 11}"].value == item)
        invalido |= not completo
        if completo:
            acumulado.append((base + sum(x for _, x in mov) - atual) * vu)
        # Item incluído depois da fotografia não tinha saldo na abertura.
        if abertura is None and foto and not base and all(q > foto for q, _ in movimentos.get(item, []) if q):
            abertura = 0
        if abertura is None:
            sem_abertura = True
        elif completo and fator is not None:
            preco = vu if fator == 1 else round(vu * fator + 1e-9, 2)
            periodo.append((abertura + sum(x for q, x in mov if foto and q > foto) - atual) * preco)
    if not tamanho or invalido:
        periodo = acumulado = None
    concedido = any(p.cell(j + 2, 1).value != "Sim" and _num(p.cell(j + 2, 5).value) for j in range(1, k + 1))
    acumulado = None if acumulado is None or concedido else _soma(acumulado)
    if metodo == "Financeiro":
        if k < 2 or not sem_abertura:
            return inativo
        f = wb["financeiro"]
        pagos = [f[f"C{r}"].value for r in range(2, 74)]
        if (acumulado is None or posicao != corte or movimentos or fator != 1 or _num(m["BT3"].value) is None
                or m["B24"].value not in (None, "") or _num(m["AL2"].value)
                or any(v not in (None, "") and _num(v) is None for v in pagos)):
            return {**inativo, "conjunto": SEM_BASE}
        pago = _soma(v for v in pagos if _num(v) is not None)
        return {**inativo, "conjunto": OK if round(pago - acumulado, 2) == 0 else DIFERENCA,
                "consumo": acumulado, "execucao": pago, "diferenca": round(pago - acumulado, 2)}
    periodo = (None if periodo is None or sem_abertura or fator is None or foto > posicao or (novo and fator != 1)
               else _soma(periodo))
    pcs = []
    for numero, quando, valor in ((linha[0], data(linha[1]), _num(linha[3])) for linha in
                                  wb["itens_PC"].iter_rows(min_row=2, max_row=5001, max_col=4, values_only=True)):
        if numero not in (None, "") and quando and valor is not None and quando <= posicao:
            pcs.append((quando, valor))
    tolerancia = max(0.01, round(tamanho * 0.005 + 1e-9, 2))
    if periodo is not None:
        consumo, execucao = periodo, _soma(v for q, v in pcs if q >= foto)
    elif sem_abertura and acumulado is not None:
        consumo, execucao = acumulado, _soma(v for _, v in pcs)
    else:
        return {**inativo, "pcs": SEM_ABERTURA if sem_abertura else SEM_BASE, "mensagem": FALTA}
    dif = round(execucao - consumo, 2)
    fecha = abs(dif) <= tolerancia
    if fecha and periodo is None:
        return {**inativo, "pcs": SEM_ABERTURA, "mensagem": FALTA}
    return {**inativo, "pcs": OK if fecha else DIFERENCA, "consumo": consumo, "execucao": execucao, "diferenca": dif,
            "mensagem": "" if fecha else (
                f"Pedidos de Compra até a data da posição: {_moeda_br(execucao)}; consumo físico no mesmo período: "
                f"{_moeda_br(consumo)}; diferença: {_moeda_br(abs(dif))}.")}


def _saldo_pela_posicao(wb, leitura) -> dict | None:
    """Saldo no corte pelas quantidades da posição física, ao preço vigente no corte."""
    from _travas_temporais_1236 import ciclo_do_preco_no_corte
    ir, ce = wb["itens_Remanesc"], wb["CICLO_EM_EXECUCAO"]
    preco = f'VU_{ciclo_do_preco_no_corte(leitura, str(wb["CONTROLE"]["B2"].value))}'
    precos = {str(h.get("item") or "").strip().upper(): (h.get("vu_ciclos") or {}).get(preco)
              for h in (leitura.get("historico_vu") or {}).get("itens") or []}
    base = atualizado = 0.0
    for r in range(2, 201):
        item = ir[f"A{r}"].value
        if item in (None, ""):
            continue
        qtd, vu, novo = _num(ce[f"C{r + 11}"].value), _num(ir[f"C{r}"].value), _num(precos.get(str(item).strip().upper()))
        if None in (qtd, vu, novo):
            return None
        base, atualizado = base + round(qtd * vu + 1e-9, 2), atualizado + round(qtd * novo + 1e-9, 2)
    return {"disponivel": True, "saldo_remanescente_base": round(base, 2),
            "valor_atualizado_vigente": round(atualizado, 2), "origem": "CICLO_EM_EXECUCAO"}


def _alerta_do_ciclo_dos_pagamentos(wb) -> str:
    """Sem a abertura, a troca de pagamentos entre os dois últimos ciclos não é detectável (RP-13)."""
    from _conferencias_execucao import _data_celula as data, _moeda_br
    p, f, corte = wb["parametros"], wb["financeiro"], data(wb["CONTROLE"]["B3"].value)
    k = int(str(wb["CONTROLE"]["B2"].value)[1])
    pagos = {k - 1: 0.0, k: 0.0}
    for r in range(2, 74):
        ciclo, quando, valor = str(f[f"B{r}"].value or "").lower(), data(f[f"A{r}"].value), _num(f[f"C{r}"].value)
        if valor and quando and quando <= corte and ciclo in (f"c{k - 1}", f"c{k}"):
            pagos[int(ciclo[1])] += valor
    inicio, efeito = data(p.cell(k + 1, 3).value), data(p.cell(k + 1, 8).value)
    ciclos = [k - 1, k] + ([k - 2] if inicio and efeito and efeito > inicio else [])
    fatores = [_num(p.cell(11 + c, 5).value) for c in ciclos]
    limite = ("" if None in fatores else
              f" em até {_moeda_br(round(max(pagos.values()) * (max(fatores) - min(fatores)) + 1e-9, 2))}")
    return (f"ATENÇÃO AO CICLO DOS PAGAMENTOS: sem a abertura de C{k}, não é possível confirmar se cada pagamento está em "
            f"C{k - 1} ou C{k}. Um lançamento no ciclo errado não muda o total pago, mas pode alterar o retroativo e o VTA{limite}.")


def situar_posicao_fisica(wb, leitura):
    """Leva a conclusão à conferência econômica, que já impede a formalização."""
    m = wb["MEMORIA_RESULTADOS"]
    if m["CH13"].value != MARCA or m["CH19"].value is None or not leitura.get("conferencia_economica"):
        return
    feita = conferir_posicao_fisica(wb)
    leitura["conferencia_posicao_fisica"] = feita
    if feita["conjunto"] == OK:
        leitura.setdefault("alertas_economicos", []).append(_alerta_do_ciclo_dos_pagamentos(wb))
    if m["B4"].value == "PCs" and feita["pcs"] in (SEM_ABERTURA, DIFERENCA):
        # Sem a abertura, o motor de PCs compõe com a posição física ou não compõe.
        leitura["saldo_posicao_pc"] = _saldo_pela_posicao(wb, leitura)
    conf = leitura["conferencia_economica"]
    if conf.get("impede_formalizacao"):
        return
    gravado = {"pcs": m["CH19"].value, "conjunto": m["CH14"].value}
    if any(feita[x] != gravado[x] for x in gravado):
        conf.update(status="PENDENTE", rotulo="Pendente de confirmação", impede_formalizacao=True, titulo=TITULO,
                    mensagem="A conferência da posição física do Excel diverge da reproduzida pelo Cl8us.",
                    orientacao="Recalcule e salve a Coleta no Excel e reenvie o arquivo.")
    elif feita["pcs"] == DIFERENCA:
        conf.update(status="PENDENTE", rotulo="Pendente de confirmação", impede_formalizacao=True, titulo=TITULO,
                    mensagem=feita["mensagem"], orientacao=f"{ORIENTACAO} {SEM_DATA_EXECUCAO}", diferenca=feita["diferenca"],
                    fisico=feita["consumo"], execucao=feita["execucao"])
    elif feita["conjunto"] == OK and not (leitura.get("auditoria_c4_referencia") or {}).get("bloqueado"):
        saldo = _saldo_pela_posicao(wb, leitura)
        if saldo:
            leitura.setdefault("potencial_futuro", {}).update(saldo)
