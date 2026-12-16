"""Cl8us 12.38 / Coleta 12.19 — apresentação econômica, temporal e terminologia.

Última camada da geração da Coleta (depois das camadas 12.37). Não altera o
cálculo do VTA (``MEMORIA_RESULTADOS!T25``/``B26``), as fontes, os nomes
definidos nem as coordenadas de leitura. Fail-closed: célula fora da forma
conhecida interrompe a geração.

* Conferência econômica (``MEMORIA_RESULTADOS!BQ``) — ``_conferencias_execucao``.
* Formas 1 e 2 (``W50``/``W48``) passam a somar ``BP8`` (PCs do ciclo vigente
  anteriores à fotografia), parcela que o VTA (``T25``) já soma: sem ela os
  quadros de conferência davam diferença zero entre si sem corresponder ao VTA.
* Fotografia física deslocada do início do ciclo não é rotulada como abertura
  contratual (RESULTADOS linhas 68-71, GRAFICOS linhas 61-64).
* Gráfico 03: impacto não determinável é dito "não apurado", com motivo e
  orientação nas datas reais do contrato; zero continua zero e "—" é ausência.
* Valores hipotéticos (PC sem efeito financeiro "com o reajuste", diferença
  sem efeito e contrato integralmente reajustado) saem da apresentação; os
  cálculos auxiliares internos permanecem.
* Terminologia: famílias "reconciliação" e "glosa" fora do conteúdo visível.
* CONTROLE: contornos comuns e versões alinhadas na base do resumo.
"""
from __future__ import annotations

import re
from copy import copy

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, Side

M = "MEMORIA_RESULTADOS!"
IMPACTO_COL = {1: "AU", 2: "AV", 3: "AW", 4: "AX"}

# ---------------------------------------------------------------- utilidades


def _data(ref: str) -> str:
    """dd/mm/aaaa independente do idioma do Excel (mesmo idioma de 12.36)."""
    return f'RIGHT("0"&DAY({ref}),2)&"/"&RIGHT("0"&MONTH({ref}),2)&"/"&YEAR({ref})'


def _trocar(ws, ref: str, antiga, nova) -> None:
    if ws[ref].value != antiga:
        raise ValueError(f"{ws.title}!{ref} fora da forma conhecida (12.38).")
    ws[ref] = nova


def _substituir_uma(ws, ref: str, trecho: str, novo: str) -> None:
    valor = ws[ref].value
    if not isinstance(valor, str) or valor.count(trecho) != 1:
        raise ValueError(f"{ws.title}!{ref} fora da forma conhecida (12.38).")
    ws[ref] = valor.replace(trecho, novo)


# ------------------------------------------------- formas 1 e 2 com o BP8

W48_ANTIGA = '=IF(OR($W$46="",$W$67=""),"",ROUND($W$67+$W$53+$W$54,2))'
W48_NOVA = ('=IF(OR($W$46="",$W$67=""),"",ROUND($W$67+$W$53+$W$54'
            '+IF(AND($B$4="PCs",$W$46=$T$20),N($BP$8),0),2))')
_W50_FIM = 'IFERROR(SUM(INDIRECT("CICLO_EM_EXECUCAO!G13:G211")),0)),2))'
_W50_BP8 = '+IF(AND($B$4="PCs",$T$49=1),N($BP$8),0)'


def _formas_com_bp8(wb) -> None:
    m = wb["MEMORIA_RESULTADOS"]
    _trocar(m, "W48", W48_ANTIGA, W48_NOVA)
    w50 = m["W50"].value
    if not isinstance(w50, str) or not w50.endswith(_W50_FIM) or "$BP$8" in w50:
        raise ValueError("MEMORIA_RESULTADOS!W50 fora da forma conhecida (12.38).")
    m["W50"] = w50[: -len(",2))")] + _W50_BP8 + ",2))"


# ------------------------------------------------------------ terminologia

# Valores de entrada de Coletas anteriores, aceitos só como critério interno
# de fórmula (R7); nunca exibidos: o dropdown oferece apenas os rótulos novos.
LITERAIS_COMPATIBILIDADE = ('"Glosa"', '"Pago + glosa + pendência"')
PADRAO_PROIBIDO = re.compile(r"(?i)reconcili|glos[ao]")
_LITERAL = re.compile(r'"(?:[^"]|"")*"')
_TROCAS = (
    (re.compile(r"\bNAO RECONCILIAVEL\b"), "NAO COMPARAVEL"),
    (re.compile(r"\bRECONCILIAVEL\b"), "COMPARAVEL"),
    (re.compile(r"\b[Rr]econcili[aá]vel\b"), "comparável"),
    (re.compile(r"\bRECONCILIADO\b"), "VALORES CORRESPONDENTES"),
    (re.compile(r"\breconciliad([oa]s?)\b"), r"conferid\1"),
    (re.compile(r"\bReconcilia[cç][aã]o\b"), "Comparação"),
    (re.compile(r"\breconcilia[cç][aã]o\b"), "comparação"),
    (re.compile(r"\bRECONCILIA[CÇ][AÃ]O\b"), "COMPARAÇÃO"),
    (re.compile(r"\bGLOSA_DEFINITIVA\b"), "DEDUCAO_DEFINITIVA"),
    (re.compile(r"\bGlosa\b"), "Dedução definitiva"),
    (re.compile(r"\bglosa\b"), "dedução definitiva"),
)
TEXTOS_TERMINOLOGIA = {
    ("MEMORIA_RESULTADOS", "V51"): "Diferenca (Posicao atual − Ultima abertura)",
    ("MEMORIA_RESULTADOS", "V52"): "Status da comparacao entre posicoes",
    ("MEMORIA_RESULTADOS", "A275"): "Status da comparacao",
    ("RESULTADOS_DETALHE", "A13"): "[AUDITORIA INTERNA] Comparacao entre posicoes (posicao atual - ultima abertura)",
    ("RESULTADOS_DETALHE", "C13"): "Diferenca entre FORMA 1 e FORMA 2 (0 = valores correspondentes)",
}


def texto_sem_termos(texto: str) -> str:
    for padrao, novo in _TROCAS:
        texto = padrao.sub(novo, texto)
    return texto


def _formula_sem_termos(formula: str) -> str:
    def literal(m):
        v = m.group(0)
        return v if v in LITERAIS_COMPATIBILIDADE else texto_sem_termos(v)
    return _LITERAL.sub(literal, formula)


def ocorrencias_terminologia(wb) -> list[str]:
    """Ocorrências das famílias proibidas fora dos literais de compatibilidade.

    Varre valores, fórmulas (literais), validações, formatação condicional,
    comentários, nomes de abas e nomes definidos de todas as abas (inclusive
    as ocultas).
    """
    achados: list[str] = []

    def ver(onde: str, texto) -> None:
        if not isinstance(texto, str):
            return
        resto = texto
        for lit in LITERAIS_COMPATIBILIDADE:
            resto = resto.replace(lit, "")
        if PADRAO_PROIBIDO.search(resto):
            achados.append(onde)

    for ws in wb.worksheets:
        ver(f"aba {ws.title}", ws.title)
        for cel in ws._cells.values():
            ver(f"{ws.title}!{cel.coordinate}", cel.value)
            if cel.comment is not None:
                ver(f"{ws.title}!{cel.coordinate} (comentário)", cel.comment.text)
        for dv in ws.data_validations.dataValidation:
            for campo in ("formula1", "prompt", "promptTitle", "error", "errorTitle"):
                ver(f"{ws.title} validação {dv.sqref} {campo}", getattr(dv, campo))
        for faixa in ws.conditional_formatting:
            for regra in faixa.rules:
                for f in regra.formula or []:
                    ver(f"{ws.title} formatação {faixa.sqref}", f)
    for nome, dn in wb.defined_names.items():
        ver(f"nome {nome}", nome)
        ver(f"nome {nome}", str(dn.attr_text))
    return achados


def _terminologia(wb) -> None:
    for (aba, ref), texto in TEXTOS_TERMINOLOGIA.items():
        wb[aba][ref] = texto
    for ws in wb.worksheets:
        for cel in list(ws._cells.values()):
            v = cel.value
            if not isinstance(v, str) or not PADRAO_PROIBIDO.search(v):
                continue
            cel.value = _formula_sem_termos(v) if v.startswith("=") else texto_sem_termos(v)
        for dv in ws.data_validations.dataValidation:
            for campo in ("prompt", "promptTitle", "error", "errorTitle"):
                v = getattr(dv, campo)
                if isinstance(v, str) and PADRAO_PROIBIDO.search(v):
                    setattr(dv, campo, texto_sem_termos(v))
        for faixa in ws.conditional_formatting:
            for regra in faixa.rules:
                regra.formula = [_formula_sem_termos(f) for f in (regra.formula or [])]
    restantes = ocorrencias_terminologia(wb)
    if restantes:
        raise ValueError("Terminologia proibida na Coleta gerada: " + ", ".join(restantes[:10]))


# ------------------------------------------- fotografia x abertura contratual


def _foto_deslocada(k: int) -> str:
    p = k + 2
    return (f"AND(ISNUMBER(parametros!$I${p}),ISNUMBER(parametros!$C${p}),"
            f"parametros!$I${p}<>parametros!$C${p})")


def formula_rotulo_referencia(k: int) -> str:
    return f'=IF({_foto_deslocada(k)},"Fotografia física C{k}","Abertura C{k}")'


def formula_situacao_referencia(k: int) -> str:
    """RESULTADOS!E68:E71: situação da referência k no quadro de saldo."""
    r = 67 + k
    return (f'=IF(ISNUMBER(D{r}),IF({_foto_deslocada(k)},"Fotografia física; ciclo iniciado em "&'
            f'{_data(f"parametros!$C${k + 2}")},MEMORIA_RESULTADOS!$AG$81),MEMORIA_RESULTADOS!$AG$82)')


def _rotulos_fotografia(wb) -> None:
    res, gra = wb["RESULTADOS"], wb["GRAFICOS"]
    for k in range(1, 5):
        r = 67 + k
        _trocar(res, f"B{r}", f"Abertura C{k}", formula_rotulo_referencia(k))
        antiga = f"=IF(ISNUMBER(D{r}),MEMORIA_RESULTADOS!$AG$81,MEMORIA_RESULTADOS!$AG$82)"
        _trocar(res, f"E{r}", antiga, formula_situacao_referencia(k))
        _trocar(gra, f"A{60 + k}", f"Abertura C{k}", formula_rotulo_referencia(k))


# ------------------------------------------------------------- gráfico 03


def _motivo_impacto(k: int) -> str:
    p = k + 2
    efeito, foto = f"parametros!$H${p}", f"parametros!$I${p}"
    datas = f"AND(ISNUMBER({efeito}),ISNUMBER({foto}),{efeito}<>{foto})"
    return (f'IF(AND(parametros!$A${p}="Sim",NOT(ISNUMBER({M}${IMPACTO_COL[k]}$201))),'
            f'"Impacto monetário não apurado em C{k}. Motivo: "&IF({datas},'
            f'"a quantidade remanescente na data do efeito ("&{_data(efeito)}&") não está comprovada; '
            f'a fotografia física é de "&{_data(foto)}&". Orientação: informe a fotografia física na data '
            f'do efeito ou os movimentos entre as duas datas.",'
            f'"a base elegível na data do efeito não está demonstrada. Orientação: confira a fotografia '
            f'física e os movimentos do ciclo.")&" ","")')


A26_ANTIGA = ("Traço: base elegível não demonstrada. Não some os impactos novamente ao VTA. "
              "Movimentos contratuais são parcelas distintas.")


def _grafico_03(wb) -> None:
    g = wb["GRAFICOS"]
    partes = "&".join(_motivo_impacto(k) for k in range(1, 5))
    _trocar(g, "A26", A26_ANTIGA,
            f'={partes}&"Traço: ciclo fora desta apuração. Não some os impactos novamente ao VTA. '
            f'Movimentos contratuais são parcelas distintas."')
    a = g["A26"].alignment
    g["A26"].alignment = Alignment(horizontal=a.horizontal, vertical="top", wrap_text=True)
    g.row_dimensions[26].height = max(g.row_dimensions[26].height or 0, 64)
    for k in range(1, 5):
        r, col, p = 21 + k, IMPACTO_COL[k], k + 2
        nao_apurado = f'AND(parametros!$A${p}="Sim",NOT(ISNUMBER({M}${col}$201)))'
        _trocar(g, f"I{r}", f'=IF(ISNUMBER({M}${col}$201),{M}${col}$201,"—")',
                f'=IF(ISNUMBER({M}${col}$201),{M}${col}$201,IF({nao_apurado},"não apurado","—"))')
        e = g[f"E{r}"].value
        if not isinstance(e, str) or not e.startswith("=IFERROR("):
            raise ValueError(f"GRAFICOS!E{r} fora da forma conhecida (12.38).")
        g[f"E{r}"] = f'=IF({nao_apurado},"Impacto monetário não apurado",{e[1:]})'


# -------------------------------------------------- valores hipotéticos


# RESULTADOS_DETALHE G17:H20 (PCs sem efeito financeiro): sem o valor "com o
# reajuste" (T88) nem a diferença (T89), que são cálculos auxiliares internos.
FORMULAS_DETALHE_SEM_HIPOTETICOS = {
    **{f"G{linha}": (f'=IF(OR(MEMORIA_RESULTADOS!{c}$91="A",MEMORIA_RESULTADOS!{c}$91="B"),'
                     f'"Valor original mantido","")')
       for c, linha in zip("TUVW", range(17, 21))},
    **{f"H{linha}": f'=IF(MEMORIA_RESULTADOS!{c}$91="C",MEMORIA_RESULTADOS!$T$119,"")'
       for c, linha in zip("TUVW", range(17, 21))},
}


# RESULTADOS_DETALHE linha 12 (rótulo, explicação, origem e situação do
# cenário "contrato original integralmente reajustado"): sai com o valor B12.
LINHA_COMPARATIVO_INTEGRAL = ("A12", "C12", "F12", "H12")


def _sem_hipoteticos(wb) -> None:
    m, det = wb["MEMORIA_RESULTADOS"], wb["RESULTADOS_DETALHE"]
    _trocar(m, "T108", "Valor que teriam com o reajuste", "Tratamento")
    _trocar(m, "T109", "Diferença sem efeito financeiro", "Observação")
    _trocar(m, "T110", "A diferença é apenas informativa. Não constitui retroativo reconhecido ou "
            "potencial e não representa valor a pagar.",
            "Valor original mantido: não constitui retroativo reconhecido ou potencial e não "
            "representa valor a pagar.")
    for c, linha in zip("TUVW", range(17, 21)):
        _trocar(det, f"G{linha}",
                f'=IF(OR(MEMORIA_RESULTADOS!{c}$91="A",MEMORIA_RESULTADOS!{c}$91="B"),MEMORIA_RESULTADOS!{c}$88,"")',
                FORMULAS_DETALHE_SEM_HIPOTETICOS[f"G{linha}"])
        _trocar(det, f"H{linha}",
                f'=IF(OR(MEMORIA_RESULTADOS!{c}$91="A",MEMORIA_RESULTADOS!{c}$91="B"),MEMORIA_RESULTADOS!{c}$89,'
                f'IF(MEMORIA_RESULTADOS!{c}$91="C",MEMORIA_RESULTADOS!$T$119,""))',
                FORMULAS_DETALHE_SEM_HIPOTETICOS[f"H{linha}"])
    # Contrato integralmente reajustado: cenário comparativo interno
    # (comparativo_VTA!B208, oculta), fora da apresentação.
    _trocar(det, "B12", '=IFERROR(comparativo_VTA!$B$208,"")', None)
    for ref in LINHA_COMPARATIVO_INTEGRAL:
        det[ref] = None
    cond = 'OR(MEMORIA_RESULTADOS!$B$4<>"PCs",MEMORIA_RESULTADOS!$T$28=0)'
    _trocar(det, "C23", f'=IF({cond},"",ROUND(MEMORIA_RESULTADOS!$T$29+MEMORIA_RESULTADOS!$T$30,2))', None)
    _trocar(det, "D23", f'=IF({cond},"",MEMORIA_RESULTADOS!$T$30)', None)
    _trocar(det, "E23", f'=IF({cond},"","A diferença sem efeito financeiro não constitui "&"retroativo. '
            f'Consulte itens_PC -> EFEITO_FINANCEIRO_PC = Nao.")',
            f'=IF({cond},"","Valor original mantido, sem retroativo reconhecido ou potencial. '
            f'Consulte itens_PC -> EFEITO_FINANCEIRO_PC = Nao.")')


def _itens_pc(wb) -> None:
    """PC sem efeito financeiro próprio fica com o fator anterior (D + J)."""
    ws = wb["itens_PC"]
    for r in range(2, 5002):
        _trocar(ws, f"I{r}", f'=IF(AD{r}="Sim",0,IF(OR(F{r}="",L{r}=""),"",F{r}))',
                f'=IF(AD{r}="Sim",0,IF(OR(F{r}="",L{r}=""),"",IF(L{r}="Nao",ROUND(D{r}+N(J{r}),2),F{r})))')
    _trocar(ws, "P2", "VALOR DOS PCs COM FATOR DO CICLO", "VALOR ATUALIZADO CONSIDERADO")

    def considerado(crit: str) -> str:
        return (f'SUMIFS($F$2:$F$5001,{crit}$L$2:$L$5001,"<>Nao")'
                f'+SUMIFS($D$2:$D$5001,{crit}$L$2:$L$5001,"Nao")'
                f'+SUMIFS($H$2:$H$5001,{crit}$L$2:$L$5001,"Nao")'
                f'+SUMIFS($J$2:$J$5001,{crit}$L$2:$L$5001,"Nao")')
    for r in range(3, 8):
        _trocar(ws, f"P{r}", f"=ROUND(SUMIF($C$2:$C$5001,M{r},$F$2:$F$5001),2)",
                f"=ROUND({considerado(f'$C$2:$C$5001,M{r},')},2)")
    _trocar(ws, "P8", "=ROUND(SUM($F$2:$F$5001)-SUM(P3:P7),2)",
            f"=ROUND({considerado('')}-SUM(P3:P7),2)")
    # Coluna F (VALOR_ATUALIZADO, identificador lido pelo Python) segue como
    # cálculo auxiliar; sem efeito financeiro, o valor aparece esmaecido.
    ws.conditional_formatting.add("F2:F5001", FormulaRule(
        formula=['$L2="Nao"'], font=Font(color="FF9A9A9A", italic=True)))


# ------------------------------------------------- textos de execução


AG24_ANTIGA = "Execução reconhecida em PCs, já atualizada: contém o retroativo reconhecido incorporado."
AG24_NOVA = ("PCs emitidos (pagos ou não) e, havendo posição física, consumo valorizado após a "
             "fotografia, já atualizados. PC emitido indica demanda: não comprova consumo nem "
             "pagamento; os não pagos permanecem em análise.")
A15_ANTIGA = '=IF($B$5="PCs","2. EXECUÇÃO RECONHECIDA EM PCs POR CICLO","2. EXECUÇÃO E RETROATIVO POR CICLO")'
A15_NOVA = '=IF($B$5="PCs","2. PCs PAGOS — EXECUÇÃO RECONHECIDA POR CICLO","2. EXECUÇÃO E RETROATIVO POR CICLO")'


def _textos_execucao(wb) -> None:
    _trocar(wb["MEMORIA_RESULTADOS"], "AG24", AG24_ANTIGA, AG24_NOVA)
    _trocar(wb["RESULTADOS_DETALHE"], "A15", A15_ANTIGA, A15_NOVA)


_TEXT_MOEDA = ',"#,##0.00")'


def formula_data_neutra(formula: str) -> str:
    """TEXT(x,"dd/mm/yyyy") -> dd/mm/aaaa neutro, com x aninhado (parênteses
    e literais respeitados)."""
    saida, i = [], 0
    while True:
        j = formula.find("TEXT(", i)
        if j < 0:
            saida.append(formula[i:])
            return "".join(saida)
        k, nivel, aspas = j + 5, 0, False
        while k < len(formula):
            ch = formula[k]
            if ch == '"':
                aspas = not aspas
            elif not aspas and ch == "(":
                nivel += 1
            elif not aspas and ch == ")":
                nivel -= 1
            elif not aspas and ch == "," and nivel == 0:
                break
            k += 1
        cauda = ',"dd/mm/yyyy")'
        if formula.startswith(cauda, k) and (j == 0 or not (formula[j - 1].isalnum() or formula[j - 1] in "._")):
            saida.append(formula[i:j] + _data(formula[j + 5:k]))
            i = k + len(cauda)
        else:
            saida.append(formula[i:j + 5])
            i = j + 5


def _formatos_idioma(wb) -> None:
    """TEXT com códigos de formato em inglês exibe "02/10/yyyy" e "605,17000"
    no Excel em português: datas passam ao idioma neutro e números ao padrão
    do repositório ("#.##0,00")."""
    for ws in wb.worksheets:
        for cel in ws._cells.values():
            v = cel.value
            if isinstance(v, str) and v.startswith("=") and ("dd/mm/yyyy" in v or _TEXT_MOEDA in v):
                v = formula_data_neutra(v)
                cel.value = v.replace(_TEXT_MOEDA, ',"#.##0,00")')
                if "dd/mm/yyyy" in cel.value:
                    raise ValueError(f"{ws.title}!{cel.coordinate}: data dependente do idioma (12.38).")


# ---------------------------------------------------------------- CONTROLE

LINHA = Side(style="medium", color="FF1F4E79")


def _contorno(ws, faixa: str) -> None:
    from openpyxl.utils.cell import range_boundaries
    c0, r0, c1, r1 = range_boundaries(faixa)
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            if r not in (r0, r1) and c not in (c0, c1):
                continue
            cel = ws.cell(r, c)
            b = cel.border
            cel.border = Border(
                left=LINHA if c == c0 else copy(b.left), right=LINHA if c == c1 else copy(b.right),
                top=LINHA if r == r0 else copy(b.top), bottom=LINHA if r == r1 else copy(b.bottom))


def _controle(wb) -> None:
    c = wb["CONTROLE"]
    _contorno(c, "D5:H19")   # histórico do valor contratual + VTA a partir do último valor oficial
    _contorno(c, "A20:H49")  # orientador + diagnóstico + o que pedir ao fiscal
    # Versões na base do resumo, com a tipografia do próprio resumo; valores
    # vindos de _versao (registrar_versoes_coleta), nunca fixos aqui.
    for alvo, modelo in (("A16", "A14"), ("A17", "A14"), ("B16", "B14"), ("B17", "B14")):
        c[alvo].font = copy(c[modelo].font)
        c[alvo].fill = copy(c[modelo].fill)
        c[alvo].border = copy(c[modelo].border)
        c[alvo].alignment = copy(c[modelo].alignment)


# ------------------------------------------------------------------ entrada


def aplicar_apresentacao_1238(wb) -> None:
    from _conferencias_execucao import instalar_conferencia_economica
    _formas_com_bp8(wb)
    _rotulos_fotografia(wb)
    _grafico_03(wb)
    _sem_hipoteticos(wb)
    _itens_pc(wb)
    _textos_execucao(wb)
    _formatos_idioma(wb)
    _controle(wb)
    _terminologia(wb)
    instalar_conferencia_economica(wb)
