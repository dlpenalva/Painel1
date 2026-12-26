"""Conferências que sustentam o VTA a partir do último valor formalizado (12.43).

O cálculo incremental já falha fechado quando falta informação. Aqui se decide se o
valor calculado pode ser OFICIAL: MEMORIA_RESULTADOS!CH6 (Excel) e
``conferir_incremental`` (Python) chegam à conclusão separadamente e precisam coincidir.

O histórico dos ciclos anteriores nunca é exigido. Quando está completo, porém, tem
de chegar ao mesmo valor. Histórico incompleto não serve de prova nem de impedimento.
"""
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

MODO = "Último VTA formalizado"
OK, INATIVO, INDISPONIVEL = "OK", "INATIVO", "INDISPONIVEL"
BASE, EXECUCAO, SALDO, HISTORICO, REVISAR = "BASE", "EXECUCAO", "SALDO", "HISTORICO", "REVISAR"
# PD-5: indício de reajuste ou aditivo contado duas vezes.
DUPLICIDADE, ADITIVO = "DUPLICIDADE", "ADITIVO"
MOTIVOS = {
    BASE: "O saldo elegível, aos preços anteriores, supera o último VTA formalizado. Confira a base e as quantidades.",
    EXECUCAO: "A execução informada no ciclo supera o valor elegível na data do efeito. Confira a execução e as quantidades.",
    SALDO: "Em algum item, a quantidade elegível menos o consumo do ciclo não coincide com a posição física na data de corte.",
    HISTORICO: "O histórico completo informado chega a um VTA diferente do calculado pelo último valor formalizado.",
    DUPLICIDADE: "Há indício de duplicidade: o último VTA informado pode já conter o reajuste em apuração.",
    ADITIVO: "Há suspeita de aditivo duplicado: todos os aditivos registrados são anteriores ao último VTA informado, "
             "e ainda há valor em CONTROLE G19.",
    REVISAR: "As conferências do cálculo pelo último VTA formalizado não coincidem entre o Excel e o Cl8us.",
}
TOLERANCIA = Decimal("0.005")
_COL_CONSUMO = {0: "E", 1: "G", 2: "I", 3: "K", 4: "M"}
_COL_ANTES_DO_EFEITO = {1: "AQ", 2: "AR", 3: "AS", 4: "AT"}


def formula_saldo_item(r) -> str:
    """MEMORIA_RESULTADOS!CL: elegível - consumo do ciclo desde o efeito - posição no corte."""
    item = f"itens_Remanesc!$A{r}"
    ids = "itens_Consumidos!$A$2:$A$200"

    def soma(colunas):
        refs = ",".join(f"itens_Consumidos!${c}$2:${c}$200" for c in colunas)
        return f"SUMIFS(CHOOSE($T$20,{refs}),{ids},{item})"

    consumo = f"({soma('GIKM')}-{soma(_COL_ANTES_DO_EFEITO.values())})"
    nome, qtd = f"CICLO_EM_EXECUCAO!$A{r + 11}", f"CICLO_EM_EXECUCAO!$C{r + 11}"
    posicao = f'IF({nome}="",0,{qtd})'
    bk = f"itens_Remanesc!$BK{r}"
    # 12.44: aditivo entre o efeito e o corte já está na posição física. BJ digitada pode já incluí-lo.
    aditivos = (f'SUMIFS(aditivos!$N$2:$N$200,aditivos!$A$2:$A$200,{item},aditivos!$B$2:$B$200,'
                '">"&INDEX(parametros!$H$2:$H$6,$T$20+1),aditivos!$B$2:$B$200,"<="&CONTROLE!$B$3)')
    direto = f"ROUND({bk}-{consumo}-{posicao},10)"
    return (f'=IF(OR($B$4<>"Itens",{item}=""),"",IFERROR(IF(AND(ISNUMBER(itens_Remanesc!$BK{r}),'
            f'COUNTIF({ids},{item})=1,OR({nome}="",AND({nome}={item},ISNUMBER({qtd})))),'
            f'IF(AND(itens_Remanesc!$BJ{r}<>"",{direto}=0),0,ROUND({direto}+{aditivos},10)),"REVISAR"),"REVISAR"))')


def formula_saldo_itens() -> str:
    """MEMORIA_RESULTADOS!CH7: posição de todos os itens provada desde a quantidade elegível."""
    return (f'=IFERROR(AND(CONTROLE!$G$17="{MODO}",$B$4="Itens",$W$49=1,$AL$19=1,'
            'CICLO_EM_EXECUCAO!$C$3=CONTROLE!$B$2,CICLO_EM_EXECUCAO!$D$5=CONTROLE!$B$3,'
            'COUNTIF($CL$2:$CL$200,0)=COUNTIF(itens_Remanesc!$A$2:$A$200,"<>")),FALSE)')


def _partes_consumo_zero() -> tuple[str, str, str]:
    """(posição igual à elegível ou não informada; ciclo sem PC; ciclo sem valor no financeiro)."""
    corte, ce = "CONTROLE!$B$3", "CICLO_EM_EXECUCAO!"
    posicao = (f'OR({ce}$D$5="",AND({ce}$D$5={corte},SUMPRODUCT((itens_Remanesc!$A$2:$A$200<>"")*'
               f'(itens_Remanesc!$BK$2:$BK$200<>{ce}$C$13:$C$211))=0))')
    sem_pc = (f'SUMPRODUCT((itens_PC!$C$2:$C$5001="C"&$T$20)*(itens_PC!$B$2:$B$5001<={corte})*'
              '(itens_PC!$D$2:$D$5001<>0))=0')
    sem_valor = (f'SUMPRODUCT((financeiro!$B$2:$B$73="c"&$T$20)*(financeiro!$A$2:$A$73<={corte})*'
                 '((financeiro!$C$2:$C$73<>0)+(financeiro!$M$2:$M$73<>0)+(financeiro!$O$2:$O$73<>0)))=0')
    return posicao, sem_pc, sem_valor


def formula_consumo_zero() -> str:
    """MEMORIA_RESULTADOS!CH8: consumo do ciclo vigente comprovadamente igual a zero.

    Vazio nunca é zero: exige zero digitado ou a declaração que a Coleta já oferece
    (CICLO_EM_EXECUCAO!D6, financeiro!J3 ou cobertura_temporal!B15). A posição física
    informada tem de ser a própria quantidade elegível.
    """
    corte = "CONTROLE!$B$3"
    item, ce = "itens_Consumidos!$A$2:$A$200", "CICLO_EM_EXECUCAO!"
    consumo = "CHOOSE($T$20," + ",".join(f"itens_Consumidos!${c}$2:${c}$200" for c in "GIKM") + ")"
    itens = (f'AND($CH$7=TRUE,COUNTIF(itens_Consumidos!$AG$2:$AG$6,"REVISAR*")=0,'
             f'SUMPRODUCT(({item}<>"")*({consumo}<>0))=0,OR({ce}$D$6="Não",{ce}$D$6="Nao",'
             f'SUMPRODUCT(({item}<>"")*ISNUMBER({consumo}))=SUMPRODUCT(--({item}<>""))))')
    posicao, sem_pc, sem_valor = _partes_consumo_zero()
    pcs = f'AND({posicao},ISNUMBER(cobertura_temporal!$B$15),cobertura_temporal!$B$15>={corte},{sem_pc})'
    mes = f'(financeiro!$B$2:$B$73="c"&$T$20)*(financeiro!$A$2:$A$73<={corte})'
    inicio = "INDEX(parametros!$C$2:$C$6,$T$20+1)"
    meses = f"(YEAR({corte})-YEAR({inicio}))*12+MONTH({corte})-MONTH({inicio})+1"
    pago = (f'AND({posicao},{sem_valor},OR(AND(ISNUMBER(financeiro!$J$3),financeiro!$J$3>={corte}),'
            f'SUMPRODUCT({mes}*ISNUMBER(financeiro!$C$2:$C$73))={meses}))')
    return (f'=IFERROR(AND(CONTROLE!$G$17="{MODO}",ISNUMBER({corte}),IF($B$4="Itens",{itens},'
            f'IF($B$4="PCs",{pcs},IF($B$4="Financeiro",{pago},FALSE)))),FALSE)')


_IDS = "itens_Remanesc!$A$2:$A$200"
_QTD = "itens_Remanesc!$B$2:$B$200"
_G8, _G19 = "N(CONTROLE!$G$8)", "N(CONTROLE!$G$19)"


def _teto() -> str:
    """(contrato inteiro ao maior preço anterior ao ciclo em apuração; folga do arredondamento).

    A base formalizada não pode superar todas as quantidades, inclusive as acrescidas, ao
    preço mais alto que já vigorou. Abaixo do teto nada fica provado: é só complementar.
    12.44: sem folga presumida por unidade. O teto usa as formas demonstráveis de reajustar o
    contrato inteiro: preços a centavos, percentual oficial e fator cheio. Só contam ciclos anteriores ao primeiro em apuração. Reajuste formalizado pelo
    percentual acumulado oficial (duas casas) sobre o contrato inteiro também é preço anterior.
    """
    acrescimos = f'SUMIFS(aditivos!$N$2:$N$200,aditivos!$A$2:$A$200,{_IDS},aditivos!$N$2:$N$200,">0")'
    ciclos = ",".join(
        f'IF($CN$2>{k},SUMPRODUCT({_QTD},historico_VU!${c}$2:${c}$200)'
        f'+SUMPRODUCT(--({_IDS}<>""),{acrescimos},historico_VU!${c}$2:${c}$200),0)'
        for k, c in enumerate("CDEF"))
    vu = "itens_Remanesc!$C$2:$C$200"
    oficial = (f'ROUND((SUMPRODUCT({_QTD},{vu})+SUMPRODUCT(--({_IDS}<>""),{acrescimos},{vu}))'
               '*ROUND(N(INDEX(parametros!$F$2:$F$6,$CN$2)),4),2)')
    cheio = oficial.replace("ROUND(N(INDEX(parametros!$F$2:$F$6,$CN$2)),4)", "N(INDEX(parametros!$F$2:$F$6,$CN$2))")
    return f"MAX({ciclos},{oficial},{cheio})"


def _aditivo_ja_na_base() -> str:
    """Valor em G19 embora todo aditivo registrado seja anterior ou da data da base."""
    datas = "aditivos!$B$2:$B$200"
    return (f'AND({_G19}<>0,COUNTA(aditivos!$A$2:$A$200)>0,'
            f'COUNTIFS(aditivos!$A$2:$A$200,"<>",{datas},"<="&CONTROLE!$G$14)=COUNTA(aditivos!$A$2:$A$200),'
            # 12.44: declarado fora da base (coluna Q) ou diferença de preço demonstrada não é repetição.
            f'COUNTIF(aditivos!$Q$2:$Q$200,"Não")=0,ABS({_G19}-N($CN$22)-N($CN$23))>0.005)')


def formula_alerta_duplicidade() -> str:
    """MEMORIA_RESULTADOS!CH22: risco e valor que seria contado duas vezes (PD-5)."""
    # 12.44: a redução autorizada sai da base; o risco é o impacto do reajuste, não a variação líquida.
    impacto = f"ABS(ROUND(N($AT$2)-{_G8}+N($CN$21)-{_G19},2))"
    moeda = lambda x: f'"R$ "&TEXT({x},"#.##0,00")'
    return (f'IF(CONTROLE!$G$17<>"{MODO}","",'
            f'IF(OR($AT$4<>"OK",{impacto}=0),"",IF($CH$6="{DUPLICIDADE}",'
            f'"ALERTA DE DUPLICIDADE: há indício de que o último VTA informado já contém o reajuste de C"&$T$20&'
            f'". Valor que seria contado duas vezes: "&{moeda(impacto)}&". O VTA fica preliminar e a formalização, bloqueada. ",'
            f'"ATENÇÃO À DUPLICIDADE: confirme no instrumento que o último VTA não contém o reajuste de C"&$T$20&'
            f'". Se já contiver, "&{moeda(impacto)}&" seriam contados duas vezes. "))'
            f'&IF(AND({_G19}<>0,COUNTA(aditivos!$A$2:$A$200)>0),'
            f'"SUSPEITA DE ADITIVO DUPLICADO: há aditivo registrado na aba aditivos e também "&{moeda(_G19)}&'
            f'" em CONTROLE G19. Confirme que esse valor ainda não está no último VTA. ",""))')


def formula_conferencia() -> str:
    """MEMORIA_RESULTADOS!CH6: conclusão das conferências da modalidade."""
    precos = ",".join(f"historico_VU!${c}$2:${c}$200" for c in "CDEF")
    elegivel = f"SUMPRODUCT(itens_Remanesc!$BK$2:$BK$200,CHOOSE($T$20,{precos}))"
    # A base formalizada está nos preços anteriores ao primeiro ciclo em apuração.
    na_base = f"SUMPRODUCT(itens_Remanesc!$BK$2:$BK$200,CHOOSE($CN$2,{precos}))"
    acrescimo = "MAX(0,N(CONTROLE!$G$19))"
    pcs_ciclo = ('SUMIFS(itens_PC!$D$2:$D$5001,itens_PC!$B$2:$B$5001,">="&INDEX(parametros!$H$2:$H$6,$T$20+1),'
                 'itens_PC!$B$2:$B$5001,"<="&CONTROLE!$B$3)')
    pago = ('SUMIFS(financeiro!$C$2:$C$73,financeiro!$B$2:$B$73,"c"&$T$20,'
            'financeiro!$A$2:$A$73,">="&INDEX(parametros!$H$2:$H$6,$T$20+1),'
            'financeiro!$A$2:$A$73,"<="&CONTROLE!$B$3)')
    pcs = ",".join(f'OR($T$20<={k},SUMIFS(itens_PC!$D$2:$D$5001,itens_PC!$C$2:$C$5001,"C{k}")>0)' for k in range(4))
    itens = ",".join(f"OR($T$20<={k},SUM(itens_Consumidos!${c}$2:${c}$200)>0)" for k, c in _COL_CONSUMO.items() if k < 4)
    abertura = ('ISNUMBER($W$48),$W$46=$T$20,'
                'INDEX(parametros!$H$2:$H$6,$T$20+1)=INDEX(parametros!$I$2:$I$6,$T$20+1)')
    completo = (f'IF($T$26<>0,FALSE,IF($B$4="Itens",AND(ISNUMBER($AT$3),{itens}),'
                f'AND({abertura},IF($B$4="PCs",AND({pcs}),ISNUMBER($BT$3)))))')
    # AT3 soma a execução do ciclo ao saldo da abertura quando a posição atual não é
    # usada (caso desta modalidade). W48 é a posição na própria data do efeito; no
    # Financeiro ela inclui a competência do mês de abertura, por isso W66 (só anteriores).
    referencia = ('IF($B$4="Itens",$AT$3,IF($B$4="Financeiro",$W$66+$W$53+$W$54,$W$48)'
                  '+ROUND(N(CONTROLE!$G$19),2))')
    # Sem consumo registrado no ciclo, a posição física informada tem de ser a elegível (RP-13).
    # A data de conferência dos PCs declara o zero, mas não explica a quantidade que falta.
    posicao, sem_pc, sem_valor = _partes_consumo_zero()
    diverge = (f'IF($B$4="Itens",$CH$7<>TRUE,IF($B$4="PCs",AND({sem_pc},NOT({posicao})),'
               f'IF($B$4="Financeiro",AND({sem_valor},NOT({posicao})),FALSE)))')
    teto = _teto()
    acima = (f'IF(SUMPRODUCT(--({_IDS}<>""),1-ISNUMBER({_QTD}))=0,ROUND({_G8}-{teto},2)>0,FALSE)')
    return (f'=IF(CONTROLE!$G$17<>"{MODO}","{INATIVO}",IF($AT$4<>"OK","{INDISPONIVEL}",IFERROR('
            f'IF(ROUND({na_base}-N(CONTROLE!$G$8)-{acrescimo},2)>0,"{BASE}",'
            f'IF({acima},"{DUPLICIDADE}",IF({_aditivo_ja_na_base()},"{ADITIVO}",'
            f'IF(AND($B$4<>"Itens",ROUND(IF($B$4="PCs",{pcs_ciclo},{pago})-{elegivel}-{acrescimo},2)>0),"{EXECUCAO}",'
            f'IF({diverge},"{SALDO}",'
            f'IF({completo},IF(ABS({referencia}-$AT$2)>0.005,'
            f'IF(ABS({referencia}-{_G8}-{_G19})<=0.005,"{DUPLICIDADE}","{HISTORICO}"),"{OK}"),"{OK}")))))),"{REVISAR}")))')


def _num(v) -> Decimal | None:
    return Decimal(str(v)) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _data(v):
    return v.date() if isinstance(v, datetime) else v if isinstance(v, date) else None


def _soma(ws, coluna, ultima) -> Decimal:
    return sum((_num(ws[f"{coluna}{r}"].value) or Decimal(0) for r in range(2, ultima + 1)), Decimal(0))


def _historico(wb, n, movimentos) -> Decimal | None:
    """VTA pelo histórico, na data do efeito; None se algum ciclo não está comprovado."""
    m = wb["MEMORIA_RESULTADOS"]
    metodo = m["B4"].value
    if m["T26"].value != 0:
        return None
    if metodo == "Itens":
        completo = all(_soma(wb["itens_Consumidos"], _COL_CONSUMO[k], 200) > 0 for k in range(n))
        return _num(m["AT3"].value) if completo else None
    p = wb["parametros"]
    abertura, efeito = _data(p.cell(n + 2, 9).value), _data(p.cell(n + 2, 8).value)
    na_abertura = _num(m["W48"].value)
    if na_abertura is None or m["W46"].value != n or abertura != efeito:
        return None
    if metodo == "Financeiro":
        partes = [_num(m[c].value) for c in ("W66", "W53", "W54")]
        completo = None not in (*partes, _num(m["BT3"].value))
        na_abertura = sum(partes) if completo else None
    elif metodo == "PCs":
        ws = wb["itens_PC"]
        com_pc = {str(ws.cell(r, 3).value or "").upper() for r in range(2, 5002)
                  if (_num(ws.cell(r, 4).value) or 0) > 0}
        completo = all(f"C{k}" in com_pc for k in range(n))
    else:
        completo = False
    return na_abertura + Decimal(movimentos) if completo else None


def _aditivos_apos_efeito(wb, n, corte) -> dict:
    """Quantidades de aditivos entre o efeito e o corte, por item (Coleta 12.25 em diante)."""
    from _continuidade_1244 import tem_continuidade
    efeito, saida = _data(wb["parametros"].cell(n + 2, 8).value), {}
    if tem_continuidade(wb) and efeito:
        for linha in wb["aditivos"].iter_rows(min_row=2, max_row=200, max_col=14, values_only=True):
            if _data(linha[1]) and efeito < _data(linha[1]) <= corte:
                saida[linha[0]] = saida.get(linha[0], Decimal(0)) + (_num(linha[13]) or Decimal(0))
    return saida


def _saldo_itens(wb, n, parcelas, corte) -> dict | None:
    """Saldo no corte, se em cada item elegível - consumo do ciclo desde o efeito = posição."""
    ce, ic, ir = wb["CICLO_EM_EXECUCAO"], wb["itens_Consumidos"], wb["itens_Remanesc"]
    if ce["C3"].value != f"C{n}" or _data(ce["D5"].value) != corte:
        return None
    consumo = {}
    for r in range(2, 201):
        nome = ic.cell(r, 1).value
        if nome not in (None, ""):
            if nome in consumo:
                return None
            consumo[nome] = ((_num(ic[f"{_COL_CONSUMO[n]}{r}"].value) or Decimal(0))
                             - (_num(ic[f"{_COL_ANTES_DO_EFEITO[n]}{r}"].value) or Decimal(0)))
    posicao, original = {}, {}
    for r in range(2, 201):
        nome = ir.cell(r, 1).value
        if nome not in (None, ""):
            na_posicao = ce.cell(r + 11, 1).value
            if na_posicao not in (None, "", nome):
                return None
            original[nome] = _num(ir.cell(r, 3).value)
            posicao[nome] = _num(ce.cell(r + 11, 3).value) if na_posicao else Decimal(0)
    aditivos = _aditivos_apos_efeito(wb, n, corte)
    informada = {ir.cell(r, 1).value for r in range(2, 201) if ir[f"BJ{r}"].value not in (None, "")}
    centavo, saldo = Decimal("0.01"), dict(quantidade=Decimal(0), base=Decimal(0), atualizado=Decimal(0))
    for p in parcelas:
        qtd, vu = posicao.get(p["item"]), original.get(p["item"])
        if p["item"] not in consumo or None in (qtd, vu):
            return None
        dif = round(_num(p["quantidade"]) - consumo[p["item"]] - qtd, 10)
        if not (dif == 0 and p["item"] in informada) and round(dif + aditivos.get(p["item"], Decimal(0)), 10) != 0:
            return None
        saldo["quantidade"] += qtd
        saldo["base"] += (qtd * vu).quantize(centavo, ROUND_HALF_UP)
        saldo["atualizado"] += (qtd * _num(p["vu_novo"])).quantize(centavo, ROUND_HALF_UP)
    return {k: float(v) for k, v in saldo.items()} if parcelas else None


def _nulo(v) -> bool:
    return v is None or _num(v) == 0


def _posicao_e_elegivel(wb, parcelas, corte) -> bool:
    """Posição física não informada, ou igual à quantidade elegível em todos os itens."""
    ce = wb["CICLO_EM_EXECUCAO"]
    if ce["D5"].value in (None, ""):
        return True
    posicao = {ce.cell(r, 1).value: _num(ce.cell(r, 3).value) for r in range(13, 212)}
    return _data(ce["D5"].value) == corte and all(
        posicao.get(p["item"]) == _num(p["quantidade"]) for p in parcelas)


def _ciclo_sem_valor(wb, n, corte) -> bool:
    """Nenhum valor registrado no ciclo vigente até o corte (Financeiro ou PCs)."""
    if wb["MEMORIA_RESULTADOS"]["B4"].value == "PCs":
        aba, data, ciclo, colunas, ultima = wb["itens_PC"], 2, 3, "D", 5001
    else:
        aba, data, ciclo, colunas, ultima = wb["financeiro"], 1, 2, "CMO", 73
    return all(_nulo(aba[f"{c}{r}"].value) for r in range(2, ultima + 1)
               if str(aba.cell(r, ciclo).value or "").lower() == f"c{n}"
               and _data(aba.cell(r, data).value) and _data(aba.cell(r, data).value) <= corte
               for c in colunas)


def _consumo_zero(wb, n, parcelas, corte, saldo) -> bool:
    """Espelho independente de MEMORIA_RESULTADOS!CH8."""
    m, ce, ic = wb["MEMORIA_RESULTADOS"], wb["CICLO_EM_EXECUCAO"], wb["itens_Consumidos"]
    metodo = m["B4"].value

    def ate_o_corte(v):
        return _data(v) is not None and _data(v) >= corte

    if metodo == "Itens":
        if saldo is None or any(str(ic[f"AG{r}"].value or "").startswith("REVISAR") for r in range(2, 7)):
            return False
        valores = [ic[f"{_COL_CONSUMO[n]}{r}"].value for r in range(2, 201) if ic.cell(r, 1).value not in (None, "")]
        declarado = ce["D6"].value in ("Não", "Nao")
        return bool(valores) and all(_nulo(v) and (declarado or v is not None) for v in valores)
    if metodo not in ("PCs", "Financeiro") or not (
            _posicao_e_elegivel(wb, parcelas, corte) and _ciclo_sem_valor(wb, n, corte)):
        return False
    if metodo == "PCs":
        return ate_o_corte(wb["cobertura_temporal"]["B15"].value)
    if metodo == "Financeiro":
        ws, inicio = wb["financeiro"], _data(wb["parametros"].cell(n + 2, 3).value)
        meses = [r for r in range(2, 74) if str(ws.cell(r, 2).value or "").lower() == f"c{n}"
                 and _data(ws.cell(r, 1).value) and _data(ws.cell(r, 1).value) <= corte]
        if inicio is None:
            return False
        esperados = (corte.year - inicio.year) * 12 + corte.month - inicio.month + 1
        return (ate_o_corte(ws["J3"].value)
                or sum(ws.cell(r, 3).value is not None for r in meses) == esperados)
    return False


def _acima_do_teto(wb, n, base, *, oficial=False) -> bool:
    """``n``: primeiro ciclo em apuração. ``oficial``: aceita o acumulado de duas casas (12.44)."""
    ir, h = wb["itens_Remanesc"], wb["historico_VU"]
    quantidades = {}
    for r in range(2, 201):
        nome = ir.cell(r, 1).value
        if nome not in (None, ""):
            if _num(ir.cell(r, 2).value) is None:
                return False
            quantidades[r] = (nome, _num(ir.cell(r, 2).value))
    acrescimos = {}
    for linha in wb["aditivos"].iter_rows(min_row=2, max_row=200, max_col=14, values_only=True):
        if (_num(linha[13]) or 0) > 0:
            acrescimos[linha[0]] = acrescimos.get(linha[0], Decimal(0)) + _num(linha[13])
    total = {r: q + acrescimos.get(nome, Decimal(0)) for r, (nome, q) in quantidades.items()}
    teto = max(sum((q * (_num(h.cell(r, 3 + k).value) or Decimal(0)) for r, q in total.items()), Decimal(0))
               for k in range(n))
    fator = _num(wb["parametros"].cell(n + 1, 6).value) if oficial else None
    if fator is not None:
        original = sum((q * (_num(ir.cell(r, 3).value) or Decimal(0)) for r, q in total.items()), Decimal(0))
        teto = max(teto, (original * fator.quantize(Decimal("0.0001"), ROUND_HALF_UP)
                          ).quantize(Decimal("0.01"), ROUND_HALF_UP),
                   (original * fator).quantize(Decimal("0.01"), ROUND_HALF_UP))
    # Coletas anteriores à 12.25 seguem com a folga com que foram geradas.
    folga = Decimal(0) if oficial else (sum(total.values(), Decimal(0)) * TOLERANCIA).quantize(Decimal("0.01"), ROUND_HALF_UP)
    return (Decimal(base) - teto - folga).quantize(Decimal("0.01"), ROUND_HALF_UP) > 0


def _aditivo_demonstrado(wb, continuidade, movimentos) -> bool:
    """G19 explicado: aditivo declarado fora da base ou só a diferença de preço apurada (12.44)."""
    if not continuidade:
        return False
    if any(wb["aditivos"][f"Q{r}"].value == "Não" for r in range(2, 201)):
        return True
    explicado = _num(continuidade["aditivos_pendentes"]) + _num(continuidade["reajuste_sobre_aditivos"])
    return abs(Decimal(movimentos) - explicado) <= TOLERANCIA


def _datas_dos_aditivos(wb) -> list:
    return [_data(b) for a, b in wb["aditivos"].iter_rows(min_row=2, max_row=200, max_col=2, values_only=True)
            if a not in (None, "")]


def alertas_incremental(wb, previa) -> list[str]:
    """Riscos de duplicidade a mostrar na Web; mesmo conteúdo de MEMORIA_RESULTADOS!CH22."""
    from _conferencias_execucao import _moeda_br
    if not (previa or {}).get("modo_integrado"):
        return []
    c, saida = wb["CONTROLE"], []
    impacto = abs(round(float(previa.get("impacto") or 0), 2)) if previa.get("disponivel") else 0
    if impacto and previa.get("divergencia") == MOTIVOS[DUPLICIDADE]:
        saida.append(f"ALERTA DE DUPLICIDADE: há indício de que o último VTA informado já contém o reajuste de {c['B2'].value}. "
                     f"Valor que seria contado duas vezes: {_moeda_br(impacto)}. O VTA fica preliminar e a formalização, bloqueada.")
    elif impacto:
        saida.append(f"ATENÇÃO À DUPLICIDADE: confirme no instrumento que o último VTA não contém o reajuste de {c['B2'].value}. "
                     f"Se já contiver, {_moeda_br(impacto)} seriam contados duas vezes.")
    g19 = _num(c["G19"].value) or 0
    if g19 and _datas_dos_aditivos(wb):
        saida.append(f"SUSPEITA DE ADITIVO DUPLICADO: há aditivo registrado na aba aditivos e também {_moeda_br(float(g19))} "
                     "em CONTROLE G19. Confirme que esse valor ainda não está no último VTA.")
    from _continuidade_1244 import alertas
    return saida + alertas(wb)


def conferir_incremental(wb, *, n, valor, base, movimentos, parcelas, efeito, corte, ajuste=None) -> dict:
    """Refaz as conferências com os dados lidos; só homologa se CH6 disser o mesmo.

    Coleta gerada antes desta conferência não tem CH6: permanece como estava,
    em homologação e com a formalização bloqueada.
    """
    m = wb["MEMORIA_RESULTADOS"]
    gravado = m["CH6"].value
    if gravado in (None, ""):
        return {"homologada": False, "divergencia": None}
    centavo = Decimal("0.01")
    elegivel = sum((_num(p["quantidade"]) * _num(p["vu_anterior"]) for p in parcelas), Decimal(0))
    limite = max(Decimal(0), Decimal(movimentos))
    # 12.44: ``ajuste`` só existe em Coletas com as conferências de continuidade.
    continuidade, primeiro, na_base = None, n, elegivel
    if ajuste is not None:
        import _continuidade_1244 as ct
        primeiro = ct.primeiro_ciclo(wb, n)
        continuidade = ct.avaliar(wb, n=n, corte=corte, ajuste=ajuste,
                                  quantidades_n={p["item"]: p["quantidade"] for p in parcelas})
        h = wb["historico_VU"]
        precos = {h.cell(r, 1).value: _num(h.cell(r, primeiro + 2).value) or Decimal(0) for r in range(2, 201)}
        na_base = sum((_num(p["quantidade"]) * precos.get(p["item"], Decimal(0)) for p in parcelas), Decimal(0))
    conclusao = OK
    saldo = _saldo_itens(wb, n, parcelas, corte) if m["B4"].value == "Itens" else None
    if (na_base - Decimal(base) - limite).quantize(centavo, ROUND_HALF_UP) > 0:
        conclusao = BASE
    elif _acima_do_teto(wb, primeiro, base, oficial=continuidade is not None):
        conclusao = DUPLICIDADE
    elif (movimentos and (datas := _datas_dos_aditivos(wb)) and not _aditivo_demonstrado(wb, continuidade, movimentos)
          and all(d and d <= _data(wb["CONTROLE"]["G14"].value) for d in datas)):
        conclusao = ADITIVO
    else:
        metodo = m["B4"].value
        # (aba, coluna da data, coluna do valor, última linha)
        fonte = {"Financeiro": ("financeiro", 1, 3, 73), "PCs": ("itens_PC", 2, 4, 5001)}.get(metodo)
        pago = Decimal(0)
        if fonte:
            ws = wb[fonte[0]]
            for r in range(2, fonte[3] + 1):
                quando = _data(ws.cell(r, fonte[1]).value)
                if quando and efeito <= quando <= corte and (
                        metodo == "PCs" or str(ws.cell(r, 2).value or "").lower() == f"c{n}"):
                    pago += _num(ws.cell(r, fonte[2]).value) or Decimal(0)
        if (pago - elegivel - limite).quantize(centavo, ROUND_HALF_UP) > 0:
            conclusao = EXECUCAO
        elif (saldo is None if metodo == "Itens" else fonte is not None
              and _ciclo_sem_valor(wb, n, corte) and not _posicao_e_elegivel(wb, parcelas, corte)):
            conclusao = SALDO
        else:
            historico = _historico(wb, n, movimentos)
            if historico is not None and abs(historico - Decimal(valor)) > TOLERANCIA:
                ja_na_base = abs(historico - Decimal(base) - Decimal(movimentos)) <= TOLERANCIA
                conclusao = DUPLICIDADE if ja_na_base else HISTORICO
    zero = _consumo_zero(wb, n, parcelas, corte, saldo)
    if gravado != conclusao or (m["CH8"].value is True) is not zero:
        conclusao = REVISAR
    divergencia = MOTIVOS.get(conclusao)
    if continuidade and conclusao == OK and continuidade["situacao"] != OK:
        conclusao, divergencia = continuidade["situacao"], continuidade["motivo"]
    return {"homologada": conclusao == OK, "divergencia": divergencia,
            **({"continuidade": continuidade} if continuidade else {}),
            **({"saldo_itens": saldo} if saldo else {}),
            **({"ciclo_consumo_zero": f"C{n}"} if zero else {})}


def incremental_comprovado(resultado, vta) -> bool:
    """O valor exibido é o do cálculo incremental aprovado em todas as conferências."""
    previa = (resultado or {}).get("previa_vta_formalizado") or {}
    a, b = _num(previa.get("valor")), _num(vta)
    return (previa.get("modo_integrado") is True and previa.get("disponivel") is True
            and previa.get("oficial") is True and previa.get("homologada") is True
            and None not in (a, b) and abs(a - b) <= TOLERANCIA)
