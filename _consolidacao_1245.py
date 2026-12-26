"""Coleta 12.26: retroativo de Itens na planilha com a mesma regra de _retroativo_itens.

Corrige, só no método Itens, o que a planilha calculava a menos sem avisar:
- ciclo com percentual 0 fora da apuração ("Não") alcançado por reajuste anterior em apuração;
- consumo anterior ao efeito do segundo ciclo, que recebe o primeiro reajuste;
- diferença entre o preço sem arredondar e o preço a duas casas.

Faltando informação, o ciclo fica pendente com o motivo. A situação do retroativo é própria: não
altera a do VTA, a menos que a regra contratual comprovada seja outra que a usada nos preços do VTA.

Memória (MEMORIA_RESULTADOS, linhas 301 a 500; a aba está no limite de colunas do upload): A rótulos, B:E um ciclo por coluna, F:M e P:T preços por linha de
itens_Consumidos, N:O textos. Campos novos: CONTROLE!B20 (regra das casas) e G20 (documento).
"""
from __future__ import annotations

from typing import Any

from _continuidade_1244 import MODO, _faixa, _moeda, _num, tem_continuidade
from _retroativo_itens import COLUNA_ANTES, ORIENTACAO_REGRA, REGRA_DO_VTA, REGRAS_PRECO

MARCA = "CONSOLIDACAO_1245"
TOPO = 300  # linha r de itens_Consumidos -> linha TOPO + r da memória
_M, _C, _P, _IC, _H = "MEMORIA_RESULTADOS!", "CONTROLE!", "parametros!", "itens_Consumidos", "historico_VU"
CICLOS = {1: "B", 2: "C", 3: "D", 4: "E"}
CONSUMO = {0: "E", 1: "G", 2: "I", 3: "K", 4: "M"}
L_SIM, L_A, L_ANT, L_MODO, L_CONS, L_EXATO, L_DUAS, L_DIF, L_REGRA, L_PRECO, L_COD, L_TXT, L_VALOR, L_CAMPO = range(302, 316)
L_CORTE = 316
PEND, MODO_REGRA, CASAS, CAMPO, OUTRA_REGRA, MENSAGEM = (f"$B${r}" for r in range(318, 324))
PENDENTE = "PENDENTE DE CONFIRMAÇÃO"

# "#" vira a coluna do consumo anterior ao efeito.
TEXTOS = {
    "SITUACAO": "ciclo posterior a reajuste em apuração e sem percentual. Informe o percentual em parametros (0 quando precluso ou sem reajuste).",
    "POSTERIOR": "ciclo fora da apuração, com percentual e posterior a reajuste ainda em apuração. Informe se já foi formalizado e sobre qual preço; se precluso, use 0; se também está em análise, marque Sim.",
    "FATOR": "falta o percentual ou o fator do ciclo.",
    "AJUSTE": "há dedução ou valor pago a revisar em itens_Consumidos (coluna AG).",
    "CONSUMO": "o consumo do ciclo não foi informado. Informe as quantidades em itens_Consumidos; se não houve consumo, digite 0.",
    "VAZIOS": "há itens sem consumo informado. Preencha a quantidade em itens_Consumidos; se não houve consumo, digite 0.",
    "EFEITO": "falta a data de início do efeito financeiro ou do ciclo.",
    "EFEITO_ANTES": "o efeito financeiro é anterior ao início do ciclo e o consumo do ciclo anterior não é zero comprovado. Falta separar a parcela devida desse ciclo.",
    "SEM_CABIMENTO": "há consumo anterior ao efeito em itens_Consumidos, coluna #, mas o efeito já vigorava no início do ciclo. Confira as datas ou apague essas quantidades.",
    "ANTES": "o efeito financeiro começa depois do início do ciclo. Informe em itens_Consumidos, coluna #, a quantidade de cada item consumida antes do efeito (0 se não houve).",
    "ANTES_INVALIDO": "a quantidade anterior ao efeito, em itens_Consumidos, coluna #, deve ser um número entre 0 e o consumo do item no ciclo.",
    "ANTERIOR": "o efeito de reajuste anterior, também em apuração, começa depois do início deste ciclo. Falta separar o consumo sujeito a cada reajuste.",
    "DEDUCAO": "a dedução ou o valor pago informado não permite separar a parcela sujeita a cada reajuste.",
    "ITEM": "há item com consumo e sem preço original ou com quantidade inválida.",
    "PRECO": "há item cujo preço em historico_VU não corresponde ao preço original (ou comprovado) com os reajustes. O retroativo desse item precisa de apuração própria.",
    "APOS_VIGENTE": "há consumo em ciclo posterior ao vigente. Confira o ciclo em CONTROLE!B2, a data de corte e as quantidades.",
    "DIGITADO": "há preço em historico_VU diferente do calculado. Restaure a fórmula; preço comprovado por instrumento vai em itens_Remanesc, coluna BQ.",
    "PRECISAO": "as casas decimais do preço reajustado alteram o valor.",
    "DOCUMENTO": "falta em CONTROLE!G20 a cláusula ou o documento que comprova a regra escolhida em B20.",
    "REGRA_DEDUCAO": "há dedução ou valor pago informado, que os dados não separam por item. Sem isso, a regra das casas do preço não pode ser aplicada.",
}


def _pela_regra(x: str) -> str:
    return (f'IF({MODO_REGRA}="E",{x},IF({MODO_REGRA}="C",ROUNDDOWN(ROUND({x},10),{CASAS}),ROUND(ROUND({x},10),{CASAS})))')


def _instalar_precos(m) -> None:
    for c, nome in zip("PQRST", ("VU_FORMALIZADO_CORTE", *(f"VU_C{j}_CORTE" for j in CICLOS))):
        m[f"{c}{TOPO + 1}"] = nome
    for c, nome in zip(("F", "G", "H", "I", "J", "K", "L", "M"), (
            "VU_FORMALIZADO_EXATO", "VU_FORMALIZADO_REGRA", "VU_C1_REGRA", "VU_C2_REGRA", "VU_C3_REGRA", "VU_C4_REGRA",
            "VU_FORMALIZADO_HISTORICO", "VU_COMPROVADO")):
        m[f"{c}{TOPO + 1}"] = nome
    anterior = f'CHOOSE($CN$2,{",".join(_faixa(_H, c) for c in "CDEF")})'
    for linha in range(2, 201):
        item, vu, r = f"{_IC}!$A{linha}", f"{_IC}!$C{linha}", TOPO + linha
        vazio = f'OR({item}="",NOT(ISNUMBER($CN$2)))'
        m[f"M{r}"] = (f'=IF({vazio},0,IF(AND({_C}$G$17="{MODO}",$CN$2>=2),'
                       f'SUMIFS({_faixa("itens_Remanesc", "BQ")},{_faixa("itens_Remanesc", "A")},{item}),0))')
        m[f"F{r}"] = f'=IF(OR({vazio},NOT(ISNUMBER({vu}))),0,IF(M{r}>0,M{r},{vu}*N(INDEX({_P}$F$2:$F$6,$CN$2))))'
        # Preço original (fator 1) ou comprovado é o do contrato: não se arredonda de novo.
        intacto = f"OR(M{r}>0,INDEX({_P}$F$2:$F$6,$CN$2)=1)"
        m[f"G{r}"] = f'=IF({vazio},0,IF({intacto},F{r},{_pela_regra(f"F{r}")}))'
        m[f"P{r}"] = f"=IF({vazio},0,IF({intacto},F{r},ROUNDDOWN(ROUND(F{r},10),2)))"
        for j, c in enumerate(("H", "I", "J", "K"), 1):
            a = f"{CICLOS[j]}${L_A}"
            m[f"{c}{r}"] = f'=IF({a}=1,G{r},{_pela_regra(f"F{r}*{a}")})'
            m[f"{'QRST'[j - 1]}{r}"] = f"=IF({a}=1,P{r},ROUNDDOWN(ROUND(F{r}*{a},10),2))"
        m[f"L{r}"] = f'=IF({vazio},0,SUMIFS({anterior},{_faixa(_H, "A")},{item}))'


def _instalar_ciclo(m, j: int) -> None:
    c, p = CICLOS[j], j + 2
    cel = lambda linha: f"{c}${linha}"
    q, pre, itens = _faixa(_IC, CONSUMO[j]), _faixa(_IC, COLUNA_ANTES[j]), _faixa(_IC, "A")
    pct, fator, ini, ef = (f"{_P}${x}${p}" for x in "EFCH")
    corte, ajuste = f"{_C}$B$3", f'{_IC}!$AG${p}="AJUSTE APLICADO"'
    sim, a, ant, modo, cons = (cel(x) for x in (L_SIM, L_A, L_ANT, L_MODO, L_CONS))
    exato, base_regra, base_hist = (f"${x}${TOPO + 2}:${x}${TOPO + 200}" for x in "FGL")
    regra = lambda k: base_regra if k == 0 else "${0}${1}:${0}${2}".format("HIJK"[k - 1], TOPO + 2, TOPO + 200)
    hist = lambda k: f'SUMIFS({_faixa(_H, "CDEFG"[k])},{_faixa(_H, "A")},{itens})'
    antes = f"(({modo}=2)*{pre}+({modo}=3)*{q})"
    fora = f"OR({a}=1,{cons}=0)"

    m[cel(L_SIM)] = f'={_P}$A${p}="Sim"'
    m[cel(L_A)], m[cel(L_ANT)] = f"=ROUND(N({_P}$E${j + 11}),12)", f"=ROUND(N({_P}$E${j + 10}),12)"
    m[cel(L_MODO)] = (f"=IF(N({pct})=0,0,IF(AND(ISNUMBER({corte}),N({ef})>N({corte})),3,"
                      f"IF(AND(ISNUMBER({ini}),N({ef})>N({ini})),2,0)))")
    m[cel(L_CONS)] = f"=SUM({q})"
    m[cel(L_EXATO)] = (f'=IFERROR(ROUND(SUMPRODUCT(({q}-{antes})*{exato})*({a}-1),2)'
                       f'+ROUND(SUMPRODUCT({antes}*{exato})*({ant}-1),2),"")')
    parcela = lambda atual, anterior, base: f"({q}-{antes})*({atual}-{base})+{antes}*({anterior}-{base})"
    m[cel(L_DUAS)] = f'=IFERROR(ROUND(SUMPRODUCT({parcela(hist(j), hist(j - 1), base_hist)}),2),"")'
    # Por item e em valor absoluto: desvios opostos não se compensam. O corte é o critério que mais se afasta.
    coluna = lambda x: f"${x}${TOPO + 2}:${x}${TOPO + 200}"
    cortado, base_corte = (lambda k: coluna("PQRST"[k])), coluna("P")
    desvio = lambda atual, anterior, base: (
        f"SUMPRODUCT(ABS(({q}-{antes})*({atual}-{exato}*{a})+{antes}*({anterior}-{exato}*{ant})-{q}*({base}-{exato})))")
    m[cel(L_DIF)] = (f"=IF({fora},0,IFERROR(ROUND(MAX({desvio(hist(j), hist(j - 1), base_hist)},"
                     f"{desvio(cortado(j), cortado(j - 1), base_corte)}),6),1))")
    m[cel(L_CORTE)] = f'=IFERROR(ROUND(SUMPRODUCT({parcela(cortado(j), cortado(j - 1), base_corte)}),2),"")'
    # historico_VU aceita digitação: preço diferente do calculado não é prova e não entra no valor.
    alterado = lambda x, y: f"(ABS({x}-ROUND(ROUND({y},10),2))>0.000001)"
    digitado = (f"SUMPRODUCT(({q}>0)*({alterado(hist(j), f'{exato}*{a}')}"
                f"+({coluna('M')}=0)*($CN$2>1)*{alterado(base_hist, exato)}"
                f"+({ant}<>1)*({antes}>0)*{alterado(hist(j - 1), f'{exato}*{ant}')}))")
    m[cel(L_REGRA)] = f'=IFERROR(ROUND(SUMPRODUCT({parcela(regra(j), regra(j - 1), base_regra)}),2),"")'
    fora_da_cadeia = lambda x, y: f"(ROUND(ABS({x}-{y}),8)>=0.01)"
    m[cel(L_PRECO)] = (
        f'=IF({fora},0,IFERROR(SUMPRODUCT(({q}>0)*({fora_da_cadeia(hist(j), f"{exato}*{a}")}'
        f'+{fora_da_cadeia(base_hist, exato)}+({antes}>0)*{fora_da_cadeia(hist(j - 1), f"{exato}*{ant}")})),1))')

    anteriores = [k for k in range(1, j)]
    com_efeito = lambda k: f'{_P}$A${k + 2}="Sim",N({_P}$E${k + 2})<>0'
    sem_data = ",".join([f"AND({com_efeito(k)},NOT(ISNUMBER({_P}$H${k + 2})))" for k in anteriores] + [
        f"AND({ant}<>1,NOT(ISNUMBER({ini})))"])
    depois = ",".join(f"AND({com_efeito(k)},N({_P}$H${k + 2})>N({ini}))" for k in anteriores)
    vazios = f'COUNTIFS({itens},"<>",{q},"")'
    nada_vigora = f"AND({modo}=3,{ant}=1)"
    testes = [
        ('$B$4<>"Itens"', '""'),
        (f"AND({a}=1,OR(NOT({sim}),ISNUMBER({pct})))", '""'),
        (f"AND(NOT({sim}),{cons}=0,OR({j}>N($T$20),AND(COUNT({q})>0,{vazios}=0,N({pct})=0)))", '""'),
        (f"AND({cons}>0,{j}>N($T$20))", '"APOS_VIGENTE"'),
        (f"AND(NOT({sim}),NOT(ISNUMBER({pct})))", '"SITUACAO"'),
        (f"AND(NOT({sim}),{pct}<>0)", '"POSTERIOR"'),
        (f"OR(NOT(ISNUMBER({pct})),NOT(ISNUMBER({fator})))", '"FATOR"'),
        (f'LEFT({_IC}!$AG${p},7)="REVISAR"', '"AJUSTE"'),
        (f"AND({ajuste},{nada_vigora})", '""'),
        (f"AND(COUNT({q})=0,NOT({ajuste}))", f'IF(OR(AND($CH$8=TRUE,$T$20={j}),{nada_vigora}),"","CONSUMO")'),
        (f"AND({vazios}>0,NOT({nada_vigora}))", '"VAZIOS"'),
        (f"AND({pct}<>0,N({ef})>0,N({ini})>0,N({ef})<N({ini}),OR(SUM({_faixa(_IC, CONSUMO[j - 1])})<>0,"
         f'COUNTIFS({itens},"<>",{_faixa(_IC, CONSUMO[j - 1])},"")>0))', '"EFEITO_ANTES"'),
        (f"AND({pct}<>0,OR(NOT(ISNUMBER({ini})),NOT(ISNUMBER({ef}))))", '"EFEITO"'),
        (f"AND({pct}<>0,{modo}=0,SUM({pre})>0)", '"SEM_CABIMENTO"'),
        (f'AND({modo}=2,SUMPRODUCT(({q}>0)*({pre}=""))>0)', '"ANTES"'),
        (f"AND({modo}=2,SUMPRODUCT(({pre}<0)+({pre}>{q}))>0)", '"ANTES_INVALIDO"'),
        (f"AND({cons}=0,NOT({ajuste}))", '""'),
        (f"OR({sem_data})", '"EFEITO"'),
        *([(f"OR({depois})", '"ANTERIOR"')] if depois else []),
        (f"SUMPRODUCT(({q}<>0)*(NOT(ISNUMBER({_faixa(_IC, 'C')}))+({q}<0)))>0", '"ITEM"'),
        (f"NOT(ISNUMBER({cel(L_EXATO)}))", '"ITEM"'),
        (f"AND({ajuste},OR({ant}<>1,{modo}=3,AND({modo}=2,SUM({pre})>0)))", '"DEDUCAO"'),
        (f"{cel(L_PRECO)}>0", '"PRECO"'),
        (f"IFERROR({digitado},1)>0", '"DIGITADO"'),
        (f"{cel(L_DIF)}<0.01", '""'),
        (f'{MODO_REGRA}=""', '"PRECISAO"'),
        (f'TRIM({_C}$G$20)=""', '"DOCUMENTO"'),
        (f'AND({ajuste},{MODO_REGRA}<>"E")', '"REGRA_DEDUCAO"'),
    ]
    m[cel(L_COD)] = "=" + "".join(f"IF({t},{v}," for t, v in testes) + '""' + ")" * len(testes)
    cod = cel(L_COD)
    m[cel(L_TXT)] = (
        f'=IF({cod}="","","C{j}: "&SUBSTITUTE(VLOOKUP({cod},$N${TOPO + 2}:$O${TOPO + len(TEXTOS) + 1},2,FALSE),"#","{COLUNA_ANTES[j]}")'
        f'&IF({cod}="PRECISAO"," Sem arredondar: "&{_moeda(cel(L_EXATO))}&"; a duas casas: "&{_moeda(cel(L_DUAS))}&"; com o preço cortado em duas casas: "&{_moeda(cel(L_CORTE))}&".",""))')
    m[cel(L_VALOR)] = (
        f'=IF({cod}<>"","",IF(OR({a}=1,{j}>N($T$20)),IF({sim},0,""),IF({nada_vigora},0,IF({ajuste},'
        f'IFERROR(ROUND({_IC}!$AB${p}*({_IC}!$AD${p}-1),2),""),IF({cons}=0,0,'
        f'IF({cel(L_DIF)}<0.01,{cel(L_EXATO)},{cel(L_REGRA)}))))))')
    m[cel(L_CAMPO)] = (f'=OR({cod}="PRECISAO",{cod}="DOCUMENTO",{cod}="REGRA_DEDUCAO",AND({cod}="",{cel(L_DIF)}>=0.01))')


def _instalar_situacao(m) -> None:
    for linha, rotulo in {
            L_SIM: "EM_APURACAO", L_A: "REAJUSTES_EM_APURACAO_ATE_O_CICLO", L_ANT: "REAJUSTES_EM_APURACAO_ANTES_DO_CICLO",
            L_MODO: "EFEITO (0 INICIO; 2 DURANTE; 3 APOS O CORTE)", L_CONS: "CONSUMO", L_EXATO: "SEM_ARREDONDAR",
            L_DUAS: "A_DUAS_CASAS", L_DIF: "DIFERENCA_ABSOLUTA_POR_ITEM", L_REGRA: "PELA_REGRA_DO_CONTRATO",
            L_PRECO: "ITENS_COM_PRECO_FORA_DA_CADEIA", L_COD: "PENDENCIA", L_TXT: "TEXTO_DA_PENDENCIA", L_VALOR: "RETROATIVO",
            L_CAMPO: "REGRA_ALTERA_O_VALOR", L_CORTE: "CORTADO_A_DUAS_CASAS", 318: "RETROATIVO_PENDENTE", 319: "REGRA", 320: "CASAS", 321: "PEDIR_REGRA",
            322: "VTA_COM_OUTRA_REGRA", 323: "MENSAGEM"}.items():
        m[f"A{linha}"] = rotulo
    linha = lambda n: f"$B${n}:$E${n}"
    b20 = f"{_C}$B$20"
    m[PEND.replace("$", "")] = (f'=AND($B$4="Itens",OR(COUNTIF({linha(L_COD)},"?*")>0,'
                                f'COUNTIF({_IC}!$AG$2:$AG$6,"REVISAR*")>0))')
    m["B319"] = f'=IF({b20}="Sem arredondar","E",IF(LEFT({b20},6)="Cortar","C",IF(LEFT({b20},10)="Arredondar","A","")))'
    m["B320"] = f'=IFERROR(VALUE(MID({b20},FIND(" em ",{b20})+4,1)),2)'
    m["B321"] = f"=COUNTIF({linha(L_CAMPO)},TRUE)>0"
    m["B322"] = f'=AND({CAMPO},{MODO_REGRA}<>"",{b20}<>"{REGRA_DO_VTA}",TRIM({_C}$G$20)<>"")'
    textos = "&".join(f'IF({c}${L_TXT}="","",{c}${L_TXT}&" ")' for c in CICLOS.values())
    m["B323"] = (f'=IF({PEND},"Retroativo pendente de confirmação (não altera, por si, a situação do VTA). "&{textos}'
                 f'&IF(COUNTIF({linha(L_COD)},"PRECISAO")>0,"{ORIENTACAO_REGRA[:ORIENTACAO_REGRA.index(" Até")]} ",""),"")'
                 f'&IF({OUTRA_REGRA},"A regra do contrato para as casas do preço foi aplicada ao retroativo, mas o VTA ainda usa '
                 f'preços a duas casas: permanece preliminar. ","")')
    m[f"N{TOPO + 1}"], m[f"O{TOPO + 1}"] = "CODIGO", "TEXTO"
    for r, (codigo, texto) in enumerate(TEXTOS.items(), TOPO + 2):
        m[f"N{r}"], m[f"O{r}"] = codigo, texto


def _trocar(cel, *pares) -> None:
    for antes, depois in pares:
        if str(cel.value).count(antes) != 1:
            raise ValueError(f"{cel.parent.title}!{cel.coordinate} fora do formato esperado.")
        cel.value = cel.value.replace(antes, depois)


def _ligar_aos_resultados(wb) -> None:
    ic, m, d, s = (wb[a] for a in (_IC, "MEMORIA_RESULTADOS", "RESULTADOS_DETALHE", "RESULTADOS"))
    for j, c in CICLOS.items():
        ad, p = ic[f"AD{j + 2}"], j + 2
        # Percentual 0 fora da apuração: vale o reajuste anterior em apuração, que alcança o consumo do ciclo.
        _trocar(ad, (f'{_P}$E{j + 11},"")', (
            f'{_P}$E{j + 11},IF(AND({_M}$B$4="Itens",{_P}$A${p}<>"Sim",ISNUMBER({_P}$E${p}),N({_P}$E${p})=0,'
            f'N({_P}$E${j + 11})<>1),{_P}$E${j + 11},""))')))
        cel = m[f"D{10 + j}"]
        cel.value = f'=IF($B$4="Itens",{c}${L_VALOR},{cel.value[1:]})'
        det = d[f"D{16 + j}"]
        det.value = f'=IF({_M}${c}${L_COD}<>"","",{det.value[1:]})'
    m["D15"] = f'=IF({PEND},"",{m["D15"].value[1:]})'
    pend = _M + PEND
    _trocar(d["H14"], (f'NOT(ISNUMBER(SEARCH("CALCULADO",{_M}$F$16)))', f'AND(NOT({pend}),NOT(ISNUMBER(SEARCH("CALCULADO",{_M}$F$16))))'),
            ('"REVISE","VALIDADO")))', f'"REVISE",IF({pend},"{PENDENTE}","VALIDADO"))))'))
    oficial = 'OR($CN$26="INATIVO",$CN$26="OK")'
    _trocar(m["CH5"], (oficial, f"{oficial},NOT({OUTRA_REGRA})"))
    # Consumo zero declarado é informação: só falta base quando o valor do ciclo não pôde ser determinado.
    for j, c in CICLOS.items():
        falta = f'AND({_P}$A${j + 2}="Sim",NOT(ISNUMBER($B${16 + j})),'
        _trocar(d["H14"], (falta, f'{falta}NOT(AND({_M}$B$4="Itens",ISNUMBER({_M}${c}${L_VALOR}))),'))
    # Painel: VTA oficial com retroativo pendente não é apuração validada.
    s["G6"] = f'=IF(AND({pend},LEFT(STATUS_RESULTADOS,8)="VALIDADO",{_M}$CH$5="OFICIAL"),"{PENDENTE}",{s["G6"].value[1:]})'
    s["C13"] = f'={_M}{MENSAGEM}&({s["C13"].value[1:]})'


def _campos(wb) -> None:
    """CONTROLE linha 20: só aparece quando as casas do preço mudam o retroativo."""
    from copy import copy
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, PatternFill, Protection
    from openpyxl.worksheet.datavalidation import DataValidation
    c = wb["CONTROLE"]
    if any(c.cell(20, k).value is not None for k in range(1, 9)):
        raise ValueError("CONTROLE, linha 20, já ocupada.")
    pedir = _M + CAMPO
    c["A20"] = f'=IF({pedir},"Casas decimais do preço reajustado, conforme o contrato (muda o retroativo)","")'
    c["D20"] = f'=IF({pedir},"Cláusula ou documento que comprova a regra das casas decimais","")'
    c.merge_cells("D20:F20")
    c.merge_cells("G20:H20")
    for destino, origem in (("A20", "D19"), ("D20", "D19"), ("B20", "D19"), ("G20", "D19")):
        fonte = copy(c[origem].font)
        c[destino].font = fonte
        c[destino].alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
    for campo in ("B20", "G20"):
        c[campo].protection = Protection(locked=False)
    c.row_dimensions[20].height = 34
    lista = DataValidation(type="list", formula1=f'"{",".join(REGRAS_PRECO)}"', allow_blank=True, showErrorMessage=True)
    lista.errorTitle, lista.error = "Regra do preço", "Escolha uma opção da lista."
    lista.add("B20")
    c.add_data_validation(lista)
    # Regra de outra aba não é aceita em formatação condicional por todos os leitores: usa o próprio rótulo.
    c.conditional_formatting.add("B20", FormulaRule(formula=['$A$20<>""'], fill=PatternFill("solid", bgColor="FFF2CC")))
    c.conditional_formatting.add("G20:H20", FormulaRule(formula=['$A$20<>""'], fill=PatternFill("solid", bgColor="FFF2CC")))


def instalar(wb) -> None:
    from openpyxl.styles import Protection
    m = wb["MEMORIA_RESULTADOS"]
    novas, linhas = "ABCDEFGHIJKLMNOPQRST", range(TOPO + 1, TOPO + 201)
    if any(m[f"{c}{r}"].value is not None for c in novas for r in linhas):
        raise ValueError("Memória da consolidação já ocupada.")
    m[f"A{TOPO + 1}"] = MARCA
    for j, c in CICLOS.items():
        m[f"{c}{TOPO + 1}"] = f"C{j}"
        _instalar_ciclo(m, j)
    _instalar_precos(m)
    _instalar_situacao(m)
    for c in novas:
        for r in linhas:
            if m[f"{c}{r}"].value is not None:
                m[f"{c}{r}"].protection = Protection(locked=True)
    _ligar_aos_resultados(wb)
    _campos(wb)


def ler_consolidacao(wb) -> dict[str, Any] | None:
    """Preço comprovado (12.25 em diante), regra das casas e pendências da planilha (12.26)."""
    if not tem_continuidade(wb):
        return None
    m, c, ir = wb["MEMORIA_RESULTADOS"], wb["CONTROLE"], wb["itens_Remanesc"]
    aceita = m[f"A{TOPO + 1}"].value == MARCA
    comprovados = {}
    if c["G17"].value == MODO and (_num(m["CN2"].value) or 0) >= 2:
        comprovados = {str(ir[f"A{r}"].value): ir[f"BQ{r}"].value for r in range(2, 201)
                       if ir[f"A{r}"].value not in (None, "") and (_num(ir[f"BQ{r}"].value) or 0) > 0}
    itens = m["B4"].value == "Itens"
    return {"aceita_regra": aceita, "vu_formalizado": comprovados,
            "regra": c["B20"].value if aceita else None, "documento": c["G20"].value if aceita else None,
            "pendencias": {f"C{j}": m[f"{x}{L_TXT}"].value or "" for j, x in CICLOS.items()} if aceita and itens else {}}
