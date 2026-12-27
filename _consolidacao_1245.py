"""Coleta 12.26: retroativo de Itens na planilha com a mesma regra de _retroativo_itens.

Corrige, só no método Itens, o que a planilha calculava a menos sem avisar:
- ciclo com percentual 0 fora da apuração ("Não") alcançado por reajuste anterior em apuração;
- consumo anterior ao efeito do segundo ciclo, que recebe o primeiro reajuste;
- diferença entre o preço sem arredondar e o preço a duas casas.

A regra contratual das casas vale na origem do preço: historico_VU arredonda ou corta uma única vez, só
nos ciclos em apuração, e todas as abas usam esse preço. Preço original e último preço formalizado não
são alterados. Sem a regra comprovada, quando ela muda o VTA, o valor é calculado, mas fica preliminar.

Faltando informação, o ciclo fica pendente com o motivo. Fora a precisão do preço, a situação do
retroativo é própria e não altera a do VTA.

Memória (MEMORIA_RESULTADOS, linhas 301 a 500; a aba está no limite de colunas do upload): A rótulos, B:E um ciclo por coluna, F:M e P:T preços por linha de
itens_Consumidos, N:O textos, U:AC preços por linha de itens_Remanesc, AD:AG preços a duas casas. Campos novos: CONTROLE!B20 (regra das casas) e G20 (documento).
"""
from __future__ import annotations

import re
from decimal import Decimal
from typing import Any

from _continuidade_1244 import MODO, _faixa, _moeda, _num, _qualificar, tem_continuidade
from _retroativo_itens import COLUNA_ANTES, ORIENTACAO_REGRA, REGRA_DO_VTA, REGRAS_PRECO

MARCA = "CONSOLIDACAO_1245"
TOPO = 300  # linha r de itens_Consumidos -> linha TOPO + r da memória
_M, _C, _P, _IC, _H = "MEMORIA_RESULTADOS!", "CONTROLE!", "parametros!", "itens_Consumidos", "historico_VU"
CICLOS = {1: "B", 2: "C", 3: "D", 4: "E"}
CONSUMO = {0: "E", 1: "G", 2: "I", 3: "K", 4: "M"}
L_SIM, L_A, L_ANT, L_MODO, L_CONS, L_EXATO, L_DUAS, L_DIF, L_REGRA, L_PRECO, L_COD, L_TXT, L_VALOR, L_CAMPO = range(302, 316)
L_CORTE, L_CENT = 316, 317
# Casas do preço no VTA: podem mudar o saldo mesmo sem consumo e sem retroativo.
VTA_MUDA, L_VTA, VTA_SEM_REGRA = "$B$324", 325, "$B$326"
# Regra comprovada (com documento), recuo do corte e casas aplicadas em historico_VU; preço anterior sem prova.
ATIVA, RECUO, CASAS_USADAS, ANTERIOR_SEM_PROVA = (f"$B${r}" for r in range(327, 331))
EXATO, DESVIO, DUAS = dict(zip(range(1, 5), "UVWX")), dict(zip(range(1, 5), ("Y", "Z", "AA", "AB"))), dict(zip(range(1, 5), ("AD", "AE", "AF", "AG")))
FORA_DA_REGRA = "AC"
# Reajuste anterior cujo efeito começa dentro de ciclo posterior: L_TARDIO + k diz de onde sai o consumo
# do ciclo anterior a esse efeito. Nenhum campo novo: só posições que a Coleta já tem.
L_TARDIO, SEM_POSICAO = 330, "$B$334"
FOTO, SOBRA = {2: "AH", 3: "AI", 4: "AJ"}, {2: "AK", 3: "AL", 4: "AM"}
PEND, MODO_REGRA, CASAS, CAMPO, OUTRA_REGRA, MENSAGEM = (f"$B${r}" for r in range(318, 324))
SO_ARREDONDAMENTO, ADITIVO_REPETIDO = "$B$335", "$B$336"
L_CASAS_EXEC, L_CASAS_NOVO = 337, 338  # casas do preço na execução que o VTA soma; parte dos itens criados por aditivo
REPETIDO = 338  # linha r de aditivos -> C{REPETIDO + r}
L_EFEITO, EFEITO_ALTERADO = 339, "$F$339"  # B:E, início do efeito de C1 a C4 com que a Coleta foi gerada
PENDENTE = "PENDENTE DE CONFIRMAÇÃO"
_TOLERANCIA = Decimal("0.000001")

# "#" vira a coluna do consumo anterior ao efeito.
TEXTOS = {
    "NEUTRO": "ciclo marcado Não e com percentual 0, posterior a reajuste em apuração e sem indicação de PRECLUSO em parametros, coluna G. Confirme se é precluso; se não for, informe o percentual e o preço vigente.",
    "DUPLICIDADE": "há reajuste anterior marcado Sim cuja situação, em parametros, coluna G, diz que já foi formalizado. Confirme, para não contar o mesmo reajuste duas vezes.",
    "SEQUENCIA": "as datas ou os fatores dos ciclos em parametros não formam sequência contínua. Confira início, fim, percentual e fator de cada ciclo.",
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
    "ANTERIOR": "o efeito de reajuste anterior, também em apuração, começa dentro deste ciclo, e falta a posição dos itens nessa data. Informe o remanescente do ciclo em itens_Remanesc na data desse efeito e a mesma data em parametros, coluna I.",
    "POSICAO": "a posição na data do efeito do reajuste anterior não permite separar o consumo. Confira, para cada item, o remanescente do ciclo em itens_Remanesc, a posição na data de corte em CICLO_EM_EXECUCAO e, em aditivos, se há movimento já contado nessa posição.",
    "DIVERGENTE": "as quantidades na data do efeito não coincidem: compare itens_Consumidos, coluna #, com itens_Remanesc, coluna BJ, e com a posição na data de corte.",
    "DEDUCAO": "a dedução ou o valor pago informado não permite separar a parcela sujeita a cada reajuste.",
    "ITEM": "há item com consumo e sem preço original ou com quantidade inválida.",
    "PRECO": "há item cujo preço em historico_VU não corresponde ao preço original (ou comprovado) com os reajustes. O retroativo desse item precisa de apuração própria.",
    "APOS_VIGENTE": "há consumo em ciclo posterior ao vigente. Confira o ciclo em CONTROLE!B2, a data de corte e as quantidades.",
    "DIGITADO": "há preço em historico_VU diferente do calculado. Restaure a fórmula; preço comprovado por instrumento vai em itens_Remanesc, coluna BQ.",
    "PRECO_ANTERIOR": "o último preço formalizado não está comprovado e a regra atual não se aplica a ele. Em CONTROLE, escolha o Último VTA formalizado e informe o preço do instrumento em itens_Remanesc, coluna BQ.",
    "PRECISAO": "as casas decimais do preço reajustado alteram o valor.",
    "DOCUMENTO": "falta em CONTROLE!G20 a cláusula ou o documento que comprova a regra escolhida em B20.",
    "REGRA_DEDUCAO": "há dedução ou valor pago informado, que os dados não separam por item. Sem isso, a regra das casas do preço não pode ser aplicada.",
}


def _pela_regra(x: str) -> str:
    """Preço pela regra comprovada; sem ela, a duas casas. O corte é um arredondamento recuado de meia unidade."""
    return f"ROUND(ROUND({x},10)-{RECUO},{CASAS_USADAS})"


def _argumento(formula: str, inicio: int) -> int:
    """Posição do parêntese que fecha o aberto em ``inicio``."""
    nivel = 0
    for i in range(inicio, len(formula)):
        nivel += {"(": 1, ")": -1}.get(formula[i], 0)
        if not nivel:
            return i
    raise ValueError("Fórmula de preço com parênteses sem fechamento.")


def _sem_arredondar(formula: str) -> str:
    """Fórmula de historico_VU sem o arredondamento a duas casas."""
    trocas = 0
    while "ROUND(itens_Remanesc!" in formula:
        i = formula.index("ROUND(itens_Remanesc!") + 5
        fim = _argumento(formula, i)
        if not formula[:fim].endswith(",2"):
            raise ValueError("Arredondamento de historico_VU fora do formato esperado.")
        formula = f"{formula[:i - 5]}({formula[i + 1:fim - 2]}){formula[fim + 1:]}"
        trocas += 1
    if trocas != 3:
        raise ValueError("Preço de historico_VU fora do formato esperado.")
    return formula


def _instalar_precos_na_origem(wb) -> None:
    """historico_VU D:G: o cálculo sem arredondar fica na memória e a regra é aplicada uma única vez."""
    m, h = wb["MEMORIA_RESULTADOS"], wb[_H]
    for j in CICLOS:
        m[f"{EXATO[j]}{TOPO + 1}"], m[f"{DESVIO[j]}{TOPO + 1}"] = f"VU_C{j}_SEM_ARREDONDAR", f"VU_C{j}_EFEITO_DAS_CASAS"
    m[f"{FORA_DA_REGRA}{TOPO + 1}"] = "PRECO_FORA_DA_REGRA"
    for linha in range(2, 201):
        r = TOPO + linha
        bq, original = f"itens_Remanesc!$BQ{linha}", f"itens_Remanesc!$C{linha}"
        fora = []
        for j in CICLOS:
            cel, x = h[f"{'CDEFG'[j]}{linha}"], f"${EXATO[j]}${r}"
            m[f"{EXATO[j]}{r}"] = _qualificar(_sem_arredondar(cel.value), linha)
            # Reajuste nulo: o preço continua o do contrato, com as casas que tiver.
            partida = f'IF(AND({_C}$G$17="{MODO}",N({bq})>0,N({_M}$CN$2)>=2,N({_M}$CN$2)<={j + 1}),{bq},{original})'
            m[f"{DESVIO[j]}{r}"] = (
                f"=IF(ISNUMBER({x}),IF({x}={partida},0,MAX(ABS(ROUND(ROUND({x},10),2)-{x}),"
                f"ABS(ROUNDDOWN(ROUND({x},10),2)-{x}))),0)")
            em_apuracao = f"N({_M}$CN$2)<={j}"
            mx = _M + x
            cel.value = (f"=IF(ISNUMBER({mx}),IF({mx}={partida},{mx},ROUND(ROUND({mx},10)-IF({em_apuracao},{_M}{RECUO},0),"
                         f"IF({em_apuracao},{_M}{CASAS_USADAS},2))),{mx})")
            preco = f"{_H}!${'CDEFG'[j]}${linha}"
            fora.append(f"IF(AND({j}>=N($CN$2),ISNUMBER({x})),--(ABS(N({preco})-IF({x}={partida},{x},{_pela_regra(x)}))>0.000001),0)")
        m[f"{FORA_DA_REGRA}{r}"] = f"=IF({ATIVA},{'+'.join(fora)},0)"


def _instalar_precos(m) -> None:
    for j, c in DUAS.items():
        m[f"{c}{TOPO + 1}"] = f"VU_C{j}_DUAS_CASAS"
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
        # A regra atual não alcança o preço já formalizado: sem comprovação, vale o que a planilha usa.
        m[f"G{r}"] = f"=IF({vazio},0,IF({intacto},F{r},L{r}))"
        m[f"P{r}"] = f"=IF({vazio},0,IF({intacto},F{r},ROUNDDOWN(ROUND(F{r},10),2)))"
        for j, c in enumerate(("H", "I", "J", "K"), 1):
            a = f"{CICLOS[j]}${L_A}"
            m[f"{c}{r}"] = f'=IF({a}=1,G{r},{_pela_regra(f"F{r}*{a}")})'
            m[f"{DUAS[j]}{r}"] = f"=IF({a}=1,L{r},ROUND(ROUND(F{r}*{a},10),2))"
            m[f"{'QRST'[j - 1]}{r}"] = f"=IF({a}=1,P{r},ROUNDDOWN(ROUND(F{r}*{a},10),2))"
        m[f"L{r}"] = f'=IF({vazio},0,SUMIFS({anterior},{_faixa(_H, "A")},{item}))'


def _instalar_posicoes(m, j: int) -> None:
    """Consumo do ciclo j anterior à data da contagem (parametros!I), pelas posições já informadas; -1 sem prova.

    consumo depois da contagem = posição contada + aditivos posteriores a ela - posição final.
    Final: a do corte, no ciclo vigente, ou a abertura do ciclo seguinte. Aditivo do próprio ciclo até a
    contagem impede a conta, porque não se sabe se a posição já o inclui.
    """
    c, p, ir, ce = CICLOS[j], j + 2, "itens_Remanesc", "CICLO_EM_EXECUCAO"
    foto, ini, corte = f"{_P}$I${p}", f"{_P}$C${p}", f"{_C}$B$3"
    pos_id, pos_qtd = f"{ce}!$A$13:$A$211", f"{ce}!$C$13:$C$211"
    m[f"{FOTO[j]}{TOPO + 1}"], m[f"{SOBRA[j]}{TOPO + 1}"] = f"C{j}_ANTES_PELA_POSICAO", f"C{j}_VALOR_ANTES_DO_EFEITO"
    usa = f"COUNTIF(${c}${L_TARDIO + 1}:${c}${L_TARDIO + 3},2)=0"
    entre = lambda item, de, ate: (f'{_faixa("aditivos", "A")},{item},{_faixa("aditivos", "B")},{de},'
                                   f'{_faixa("aditivos", "B")},"<="&{ate}')
    for linha in range(2, 201):
        r, item, q = TOPO + linha, f"{_IC}!$A{linha}", f"{_IC}!${CONSUMO[j]}{linha}"
        unico = lambda ids, qtd: f'COUNTIFS({ids},{item})=1,COUNTIFS({ids},{item},{qtd},">=0")=1'
        contada = _faixa(ir, "EGIK"[j - 1])

        def depois(limite, ids, qtd, condicao):
            movimento = f'SUMIFS({_faixa("aditivos", "N")},{entre(item, chr(34) + ">" + chr(34) + "&" + foto, limite)})'
            return (f'IF(AND({condicao},{unico(ids, qtd)}),SUMIFS({contada},{_faixa(ir, "A")},{item})+{movimento}'
                    f'-SUMIFS({qtd},{ids},{item}),"x"+0)')
        no_corte = depois(corte, pos_id, pos_qtd, f"{ce}!$C$3={_C}$B$2,{ce}!$D$5={corte}")
        if j < 4:
            prox = _faixa(ir, "EGIK"[j])
            seguinte = depois(f"{_P}$I${p + 1}", _faixa(ir, "A"), prox,
                              f"N({_P}$I${p + 1})>0,N({_P}$I${p + 1})=N({_P}$C${p + 1})")
            depois_ = f"IF($T$20={j},{no_corte},{seguinte})"
        else:
            depois_ = no_corte
        ate_a_contagem = f"COUNTIFS({entre(item, chr(34) + '>=' + chr(34) + '&' + ini, foto)})=0"
        limite = f"IF({c}${L_MODO}=2,N({_IC}!${COLUNA_ANTES[j]}{linha}),N({q}))"
        x = f"ROUND(N({q})-{depois_},10)"
        prova = (f'AND(COUNTIF({_faixa(_IC, "A")},{item})=1,{unico(_faixa(ir, "A"), contada)},{ate_a_contagem},'
                 f"{x}>=0,{x}<={limite})")
        m[f"{FOTO[j]}{r}"] = f'=IF(OR({usa},{item}=""),0,IFERROR(IF({prova},{x},-1),-1))'
        preco = lambda k: f'SUMIFS({_faixa(_H, "CDEFG"[k])},{_faixa(_H, "A")},{item})'
        partes = "+".join(
            f"IF(OR({c}${L_TARDIO + k}=0,{c}${L_TARDIO + k}=9),0,CHOOSE({c}${L_TARDIO + k},N({_IC}!${COLUNA_ANTES[j]}{linha}),"
            f"MAX(0,{FOTO[j]}{r}),N({q}))*({preco(k)}-{preco(k - 1)}))" for k in range(1, j))
        m[f"{SOBRA[j]}{r}"] = (f'=IF(OR({item}="",SUM(${c}${L_TARDIO + 1}:${c}${L_TARDIO + 3})=0),0,'
                               f"IFERROR(ROUND({partes},2),0))")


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
    coluna = lambda x: f"${x}${TOPO + 2}:${x}${TOPO + 200}"
    duas = lambda k: base_hist if k == 0 else coluna(DUAS[k])
    antes = f"(({modo}=2)*{pre}+({modo}=3)*{q})"
    # O preço de cada reajuste anterior só vale desde o efeito dele: retira o que foi consumido antes.
    tardio = lambda k: cel(L_TARDIO + k)
    previo = lambda k: f"(({tardio(k)}=1)*{pre}+({tardio(k)}=2)*{coluna(FOTO[j])}+({tardio(k)}=3)*{q})"
    retirar = lambda f: "+".join(f"{previo(k)}*({f(k)}-{f(k - 1)})" for k in range(1, j)) or "0"
    fator_ate = lambda k: "1" if k == 0 else f"{CICLOS[k]}${L_A}"
    sem_casas = lambda k: f"{exato}*{fator_ate(k)}"
    fora = f"OR({a}=1,{cons}=0)"

    m[cel(L_SIM)] = f'={_P}$A${p}="Sim"'
    m[cel(L_A)], m[cel(L_ANT)] = f"=ROUND(N({_P}$E${j + 11}),12)", f"=ROUND(N({_P}$E${j + 10}),12)"
    m[cel(L_MODO)] = (f"=IF(N({pct})=0,0,IF(OR($CN${69 + j}=3,AND(ISNUMBER({corte}),N({ef})>N({corte}))),3,"
                      f"IF(AND(ISNUMBER({ini}),N({ef})>N({ini})),2,0)))")
    m[cel(L_CONS)] = f"=SUM({q})"
    cents = lambda x: f"ROUND(ROUND({x},10),2)"
    m[cel(L_EXATO)] = (f'=IFERROR({cents(f"SUMPRODUCT(({q}-{antes})*{exato})*({a}-1)")}'
                       f'+{cents(f"SUMPRODUCT({antes}*{exato})*({ant}-1)")}'
                       f'-{cents(f"SUMPRODUCT({retirar(sem_casas)})")},"")')
    parcela = lambda f, base: f"({q}-{antes})*({f(j)}-{base})+{antes}*({f(j - 1)}-{base})-({retirar(f)})"
    # Antes e depois do efeito são liquidados em parcelas separadas, em centavos.
    liquido = lambda f, base: (
        f'=IFERROR({cents(f"SUMPRODUCT(({q}-{antes})*({f(j)}-{base}))")}'
        f'+{cents(f"SUMPRODUCT({antes}*({f(j - 1)}-{base}))")}-{cents(f"SUMPRODUCT({retirar(f)})")},"")')
    m[cel(L_DUAS)] = liquido(duas, base_hist)
    # Por item e em valor absoluto: desvios opostos não se compensam. O corte é o critério que mais se afasta.
    cortado, base_corte = (lambda k: coluna("PQRST"[k])), coluna("P")
    desvio = lambda f, base: (
        f"SUMPRODUCT(ABS(({q}-{antes})*({f(j)}-{exato}*{a})+{antes}*({f(j - 1)}-{exato}*{ant})-{q}*({base}-{exato})"
        f"-({retirar(f)})+({retirar(sem_casas)})))")
    # Desvio menor que um centavo que ainda muda o centavo do item ou do ciclo também conta.
    por_item = cents(f"({q}-{antes})*{exato}*({a}-1)+{antes}*{exato}*({ant}-1)-({retirar(sem_casas)})")
    difere = lambda *p: f"SUMPRODUCT(--(ABS({por_item}-{cents(parcela(*p))})>0.001))"
    m[cel(L_CENT)] = (f"=IF({fora},0,IFERROR((ABS({cel(L_EXATO)}-{cel(L_DUAS)})>0.001)+(ABS({cel(L_EXATO)}-{cel(L_CORTE)})>0.001)"
                      f"+{difere(duas, base_hist)}+{difere(cortado, base_corte)},1))")
    m[cel(L_DIF)] = (f"=IF({fora},0,IFERROR(ROUND(MAX(IF({cel(L_CENT)}>0,0.01,0),{desvio(duas, base_hist)},"
                     f"{desvio(cortado, base_corte)}),6),1))")
    m[cel(L_CORTE)] = liquido(cortado, base_corte)
    # Item criado por aditivo não tem preço original: comparado à cadeia, o preço inteiro pareceria efeito das casas.
    # Nele a medida é a do próprio preço de ingresso; preço diferente do calculado (digitado) continua pendente.
    novo = f"({base_hist}=0)*({coluna('M')}=0)*({exato}>0)"
    do_item = lambda x: f'SUMIFS({coluna(x)},{_faixa("itens_Remanesc", "A")},{itens})'
    quanto = lambda k: q if k == j else (f"({antes}*{int(k == j - 1)}+({tardio(k)}>0)*{q})")
    x10 = lambda k: f"ROUND({do_item(EXATO[k])},10)"
    muda = lambda k, f: f"(ABS({cents(f'{quanto(k)}*{x10(k)}')}-{cents(f'{quanto(k)}*{f}({x10(k)},2)')})>0.001)"
    do_novo = "+".join(
        f"SUMPRODUCT({novo}*({quanto(k)}>0)*({quanto(k)}*{do_item(DESVIO[k])}+({do_item(DESVIO[k])}>0)*0.01*({muda(k, 'ROUND')}+{muda(k, 'ROUNDDOWN')})"
        f"+(({hist(k)}<=0)+(ABS({hist(k)}-{do_item(EXATO[k])})>=0.01)>0)))" for k in range(1, j + 1))
    na_cadeia = lambda x: x.replace("SUMPRODUCT(", f"SUMPRODUCT((1-{novo})*", 1)
    m[cel(L_CASAS_NOVO)] = f"=IF({fora},0,IFERROR({do_novo},1))"
    m[cel(L_CASAS_EXEC)] = (
        f"=IF({fora},0,IFERROR(IF(SUMPRODUCT(({q}>0)*{novo})=0,{cel(L_DIF)},ROUND(MAX("
        f"IF({na_cadeia(difere(duas, base_hist))}+{na_cadeia(difere(cortado, base_corte))}>0,0.01,0),"
        f"{na_cadeia(desvio(duas, base_hist))},{na_cadeia(desvio(cortado, base_corte))})+{cel(L_CASAS_NOVO)},6)),1))")
    # Vale para os três métodos, pelas quantidades que o VTA multiplica pelo preço: o saldo, na reconstrução,
    # ou as quantidades elegíveis de cada ciclo, a partir do último VTA. Valores só monetários ficam fora.
    efeito = lambda qtd: f"SUMPRODUCT({qtd},{coluna(DESVIO[j])})"
    elegivel = (f'IF({j}=N($T$20),{efeito(_faixa("itens_Remanesc", "BK"))},'
                f'{efeito(_faixa("itens_Remanesc", "EGIK"[j - 1]))})')
    # Na reconstrução, o saldo vem da posição física ou da contratual: a que faltar não vale zero.
    contratual, fisica = _faixa("posicao_contratual", "KOSW"[j - 1]), "$AQ$2:$AQ$200"
    sem_quantidade = (f'SUMPRODUCT(({_faixa("itens_Remanesc", "A")}<>"")*({coluna(DESVIO[j])}>0)'
                      f"*(1-ISNUMBER({contratual}))*(1-ISNUMBER({fisica})))>0")
    # Execução do ciclo vigente medida pela posição, e não pelo valor pago.
    executado = (f'IF(OR($BI$2=TRUE,AND($B$4="PCs",$T$49=1,OR({_C}$G$30="Sim",AND(ISNUMBER($T$26),$T$26=0)))),'
                 f'{efeito("CICLO_EM_EXECUCAO!$D$13:$D$211")},0)')
    m[f"{c}{L_VTA}"] = (f'=IF({a}=1,0,IFERROR(ROUND(IF({_C}$G$17="{MODO}",IF({j}>N($T$20),0,{elegivel}),'
                        f'IF(N($T$20)-($BI$13=TRUE)<>{j},0,IF({sem_quantidade},1,'
                        f'MAX({efeito(contratual)},{efeito(fisica)})+{executado}))),6),1))')
    # historico_VU aceita digitação: preço diferente do calculado não é prova e não entra no valor.
    alterado = lambda x, y: f"(ABS({x}-{y})>0.000001)"
    digitado = (f"SUMPRODUCT(({q}>0)*({alterado(hist(j), regra(j))}"
                f"+({coluna('M')}=0)*($CN$2>1)*(N(INDEX({_P}$F$2:$F$6,$CN$2))<>1)*{alterado(base_hist, f'ROUND(ROUND({exato},10),2)')}"
                f"+({ant}<>1)*({antes}>0)*{alterado(hist(j - 1), regra(j - 1))}"
                + "".join(f"+({tardio(k)}>0)*({q}>0)*({alterado(hist(k), regra(k))}+({CICLOS[k]}${L_ANT}<>1)*"
                          f"{alterado(hist(k - 1), regra(k - 1))})" for k in range(1, j)) + "))")
    sem_prova = (f'AND({_C}$B$20<>"{REGRA_DO_VTA}",IFERROR(ROUND(SUMPRODUCT({q}*ABS({exato}-{base_regra})),6),1)>=0.01)')
    m[cel(L_REGRA)] = liquido(regra, base_regra)
    fora_da_cadeia = lambda x, y: f"(ROUND(ABS({x}-{y}),8)>=0.01)"
    m[cel(L_PRECO)] = (
        f'=IF({fora},0,IFERROR(SUMPRODUCT(({q}>0)*({fora_da_cadeia(hist(j), f"{exato}*{a}")}'
        f'+{fora_da_cadeia(base_hist, exato)}+({antes}>0)*{fora_da_cadeia(hist(j - 1), f"{exato}*{ant}")})),1))')

    anteriores = [k for k in range(1, j)]
    com_efeito = lambda k: f'{_P}$A${k + 2}="Sim",N({_P}$E${k + 2})<>0'
    sem_data = ",".join([f"AND({com_efeito(k)},NOT(ISNUMBER({_P}$H${k + 2})))" for k in anteriores] + [
        f"AND({ant}<>1,NOT(ISNUMBER({ini})))"])
    for k in anteriores:
        h = f"{_P}$H${k + 2}"
        fora_de_ordem = ",".join([f"AND({pct}<>0,{h}>{ef})"] + [
            f"AND({com_efeito(x)},{h}>{_P}$H${x + 2})" for x in anteriores if x > k])
        m[cel(L_TARDIO + k)] = (
            f"=IF(NOT(AND({com_efeito(k)},N({h})>N({ini}))),0,IF(OR({fora_de_ordem}),9,IF(AND(ISNUMBER({corte}),{h}>{corte}),3,"
            f"IF(AND({modo}=2,{h}={ef}),1,IF({h}={_P}$I${p},2,9)))))")
    tardios = f"{c}${L_TARDIO + 1}:{c}${L_TARDIO + 3}"
    # itens_Consumidos (antes do efeito) e itens_Remanesc!BJ medem a mesma quantidade: conferem, não se somam.
    contradiz = (f'AND({j}=N($T$20),COUNTIF({tardios},1)+COUNTIF({tardios},2)>0,'
                 f'SUMPRODUCT(({_faixa("itens_Remanesc", "BJ")}<>"")*ISNUMBER($CL$2:$CL$200)*($CL$2:$CL$200<>0))>0)')
    posterior = f"({'+'.join(f'SUM({_faixa(_IC, CONSUMO[k])})' for k in range(j + 1, 5)) or 0})>0"
    sit = f"{_P}$G${p}"
    precluso = f'AND(ISNUMBER(SEARCH("PRECLUSO",{sit})),NOT(ISNUMBER(SEARCH("N?O PRECLUSO",{sit}))))'
    repetido = ",".join(f'AND({com_efeito(k)},ISNUMBER(SEARCH("FORMALIZADO",{_P}$G${k + 2})))' for k in anteriores)
    # RP-7: o ciclo seguinte também pode começar 12 meses depois do efeito tardio do anterior.
    dias = lambda k: (f"OR(IF(ISNUMBER({_P}$D${k + 1}),{_P}$C${k + 2}-{_P}$D${k + 1}=1,"
                      f"ABS({_P}$C${k + 2}-{_P}$C${k + 1}-365.5)<1),"
                      f"AND(N({_P}$H${k + 1})>N({_P}$C${k + 1}),{_P}$C${k + 2}=EDATE(N({_P}$H${k + 1}),12)))"
                      )
    continuo = ",".join(
        f"OR({CICLOS[k]}${L_ANT}=1,IFERROR(AND(N({_P}$C${k + 2})>0,N({_P}$C${k + 1})>0,{dias(k)},"
        f"ABS({_P}$F${k + 2}-{_P}$F${k + 1}*(1+{_P}$E${k + 2}))<0.000000001),FALSE))" for k in range(1, j + 1))
    vazios = f'COUNTIFS({itens},"<>",{q},"")'
    nada_vigora = f"AND({modo}=3,{ant}=1)"
    testes = [
        ('$B$4<>"Itens"', '""'),
        (f"AND({a}=1,OR(NOT({sim}),ISNUMBER({pct})))", '""'),
        (f"AND(NOT({sim}),{cons}=0,OR({j}>N($T$20),AND(COUNT({q})>0,{vazios}=0,ISNUMBER({pct}),N({pct})=0,NOT({posterior}))))", '""'),
        (f"AND({cons}>0,{j}>N($T$20))", '"APOS_VIGENTE"'),
        (f"AND(NOT({sim}),NOT(ISNUMBER({pct})))", '"SITUACAO"'),
        (f"AND(NOT({sim}),{pct}<>0)", '"POSTERIOR"'),
        (f"AND(NOT({sim}),NOT({precluso}))", '"NEUTRO"'),
        *([(f"AND(NOT({sim}),OR({repetido}))", '"DUPLICIDADE"')] if repetido else []),
        (f"AND(NOT({sim}),OR(NOT(AND({continuo})),AND({cons}>0,ISNUMBER({corte}),N({ini})>N({corte}))))", '"SEQUENCIA"'),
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
        *([(f"COUNTIF({tardios},9)>0", '"ANTERIOR"'),
           (f"AND(COUNTIF({tardios},2)>0,COUNTIF({coluna(FOTO[j])},-1)>0)", '"POSICAO"'),
           (contradiz, '"DIVERGENTE"')] if anteriores else []),
        (f"SUMPRODUCT(({q}<>0)*(NOT(ISNUMBER({_faixa(_IC, 'C')}))+({q}<0)))>0", '"ITEM"'),
        (f"NOT(ISNUMBER({cel(L_EXATO)}))", '"ITEM"'),
        (f"AND({ajuste},OR({ant}<>1,{modo}=3,AND({modo}=2,SUM({pre})>0)))", '"DEDUCAO"'),
        (f"{cel(L_PRECO)}>0", '"PRECO"'),
        (f"IFERROR({digitado},1)>0", '"DIGITADO"'),
        (f"{cel(L_DIF)}<0.01", '""'),
        (f'{MODO_REGRA}=""', '"PRECISAO"'),
        (f'TRIM({_C}$G$20)=""', '"DOCUMENTO"'),
        (sem_prova, '"PRECO_ANTERIOR"'),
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
            322: "VTA_COM_OUTRA_REGRA", 323: "MENSAGEM", L_CENT: "CENTAVOS_ALTERADOS", 324: "PRECO_ALTERA_O_VTA",
            L_VTA: "DIFERENCA_NO_VTA", 326: "VTA_SEM_REGRA_COMPROVADA", 327: "REGRA_COMPROVADA", 328: "RECUO_DO_CORTE",
            329: "CASAS_APLICADAS", 330: "PRECO_ANTERIOR_SEM_PROVA", 334: "EFEITO_SEM_POSICAO",
            335: "DECOMPOSICOES_DIFEREM_SO_NO_ARREDONDAMENTO", 336: "ADITIVO_REPETIDO",
            L_EFEITO: "INICIO_DO_EFEITO_NA_GERACAO (F: DATA ALTERADA DEPOIS)",
            L_CASAS_EXEC: "EFEITO_DAS_CASAS_NA_EXECUCAO", L_CASAS_NOVO: "EFEITO_DAS_CASAS_EM_ITEM_CRIADO_POR_ADITIVO",
            **{L_TARDIO + k: f"EFEITO_DE_C{k}_NO_CICLO (1 ANTES DO EFEITO; 2 POSICAO; 3 APOS O CORTE; 9 SEM PROVA)"
               for k in (1, 2, 3)}}.items():
        m[f"A{linha}"] = rotulo
    linha = lambda n: f"$B${n}:$E${n}"
    b20 = f"{_C}$B$20"
    m[PEND.replace("$", "")] = (f'=AND($B$4="Itens",OR(COUNTIF({linha(L_COD)},"?*")>0,'
                                f'COUNTIF({_IC}!$AG$2:$AG$6,"REVISAR*")>0))')
    m["B319"] = f'=IF({b20}="Sem arredondar","E",IF(LEFT({b20},6)="Cortar","C",IF(LEFT({b20},10)="Arredondar","A","")))'
    m["B320"] = f'=IFERROR(VALUE(MID({b20},FIND(" em ",{b20})+4,1)),2)'
    m["B321"] = f"=OR(COUNTIF({linha(L_CAMPO)},TRUE)>0,{VTA_MUDA})"
    # Comparação numérica: critério de texto com decimal depende do idioma do Excel.
    m["B324"] = f"=MAX({linha(L_VTA)})>=0.01"
    m[ATIVA.replace("$", "")] = f'=AND({MODO_REGRA}<>"",TRIM({_C}$G$20)<>"")'
    # Meia unidade da última casa; a 11ª casa protege o preço que já é exato (11,07 cortado segue 11,07).
    m[RECUO.replace("$", "")] = f'=IF(AND({ATIVA},{MODO_REGRA}="C"),0.5*10^-{CASAS}-0.00000000001,0)'
    m[CASAS_USADAS.replace("$", "")] = f'=IF({ATIVA},IF({MODO_REGRA}="E",10,{CASAS}),2)'
    # A regra atual não prova o preço anterior; a partir do último VTA, ele também forma o valor.
    m[ANTERIOR_SEM_PROVA.replace("$", "")] = (
        f'=IF(AND({ATIVA},{_C}$G$17="{MODO}",{b20}<>"{REGRA_DO_VTA}",N($CN$2)>=2),IFERROR(ROUND(SUMPRODUCT('
        f'{_faixa("itens_Remanesc", "BK")},CHOOSE($CN$2-1,{",".join(f"${DESVIO[j]}${TOPO + 2}:${DESVIO[j]}${TOPO + 200}" for j in (1, 2, 3))})),6),1)>=0.01,FALSE)')
    # No método Itens, a precisão que muda o retroativo muda também a execução atualizada dentro do VTA.
    casas_no_vta = f'OR({VTA_MUDA},AND($B$4="Itens",MAX({linha(L_CASAS_EXEC)})>=0.01))'
    m["B326"] = (f'=OR(AND({casas_no_vta},NOT({ATIVA})),{ANTERIOR_SEM_PROVA},'
                 f'COUNTIF({linha(L_COD)},"REGRA_DEDUCAO")>0)')
    m["B322"] = f"=AND({ATIVA},SUM(${FORA_DA_REGRA}${TOPO + 2}:${FORA_DA_REGRA}${TOPO + 200})>0)"
    # Sem separar o consumo, a execução atualizada (e o VTA que a soma) inclui reajuste ainda sem efeito.
    m[SEM_POSICAO.replace("$", "")] = "=OR(" + ",".join(
        f'AND(SUM({c}${L_TARDIO + 1}:{c}${L_TARDIO + 3})>0,{c}${L_COD}<>"")' for j, c in CICLOS.items() if j > 1) + ")"
    # Mesmo item, data, tipo e quantidade em duas linhas: a quantidade contratual pode estar contada em dobro.
    # Comparação direta por linha: critério de texto igualaria 1.1 e 1.10, e MATCH falha com chave calculada na aba vazia.
    # LEFT tira a hora da data (série de 5 dígitos).
    ad = {c: _faixa("aditivos", c) for c in "ABDE"}
    for r in range(2, 201):
        a, b, d, e = (f"aditivos!${c}${r}" for c in "ABDE")
        m[f"C{REPETIDO + r}"] = (
            f'=IF(OR({a}="",NOT(ISNUMBER({b})),NOT(ISNUMBER({e}))),0,SUMPRODUCT(--({ad["A"]}={a}),--(LEFT({ad["B"]},5)=LEFT({b},5)),'
            f'--({ad["D"]}={d}),--({ad["E"]}={e})))')
    m[ADITIVO_REPETIDO.replace("$", "")] = f"=MAX($C${REPETIDO + 2}:$C${REPETIDO + 200})>1"
    # Só diverge a data que veio preenchida: completar a que veio vazia é preenchimento legítimo.
    m[EFEITO_ALTERADO.replace("$", "")] = "=OR(" + ",".join(
        f'AND(ISNUMBER(${c}${L_EFEITO}),N({_P}$H${j + 2})<>${c}${L_EFEITO})' for j, c in CICLOS.items()) + ")"
    textos = "&".join(f'IF({c}${L_TXT}="","",{c}${L_TXT}&" ")' for c in CICLOS.values())
    m["B323"] = (f'=IF({EFEITO_ALTERADO},"A data de início do efeito, em parametros, coluna H, foi alterada depois de gerada a '
                 f'Coleta. Restaure a data original ou gere nova Coleta com a data correta. Até lá, o VTA não é oficial. ","")'
                 f'&IF({PEND},"Retroativo pendente de confirmação. "&{textos}'
                 f'&IF(COUNTIF({linha(L_COD)},"PRECISAO")>0,"{ORIENTACAO_REGRA[:ORIENTACAO_REGRA.index(" Até")]} ",""),"")'
                 f'&IF({ANTERIOR_SEM_PROVA},"O último preço formalizado não está comprovado. Informe-o em itens_Remanesc, coluna BQ, com '
                 f'todas as casas do instrumento. O VTA permanece preliminar. ",IF(AND({VTA_SEM_REGRA},NOT({ATIVA})),"As casas decimais do '
                 f'preço reajustado mudam o VTA. Informe a regra do contrato em CONTROLE!B20 e o documento em G20. Até lá, o VTA é '
                 f'preliminar. ",""))'
                 f'&IF({OUTRA_REGRA},"Há preço em historico_VU diferente do obtido pela regra do contrato. Restaure a fórmula. Até lá, o '
                 f'VTA é preliminar. ","")'
                 f'&IF({ADITIVO_REPETIDO},"Há alteração contratual repetida em aditivos (mesmo item, data, tipo e quantidade). Exclua a '
                 f'repetição ou, se forem duas alterações, some-as em uma linha. Até lá, o VTA não é oficial. ","")')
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
    _trocar(m["CH5"], (oficial, f"{oficial},NOT({OUTRA_REGRA}),NOT({VTA_SEM_REGRA}),NOT({SEM_POSICAO}),NOT({ADITIVO_REPETIDO}),NOT({EFEITO_ALTERADO})"))
    # A isenção vale para ciclo com consumo; consumo zero só comprova a base na modalidade do último VTA (RP-13).
    for j, c in CICLOS.items():
        falta = f'AND({_P}$A${j + 2}="Sim",NOT(ISNUMBER($B${16 + j})),'
        _trocar(d["H14"], (falta, f'{falta}NOT(AND({_M}$B$4="Itens",ISNUMBER({_M}${c}${L_VALOR}),OR({_C}$G$17="{MODO}",N({_M}${c}${L_CONS})>0))),'))
    # Painel: VTA oficial com retroativo pendente não é apuração validada.
    s["G6"] = (f'=IF(AND(LEFT(STATUS_RESULTADOS,8)="VALIDADO",OR({_M}{VTA_SEM_REGRA},AND({pend},{_M}$CH$5="OFICIAL"))),'
               f'"{PENDENTE}",{s["G6"].value[1:]})')
    s["C13"] = f'={_M}{MENSAGEM}&({s["C13"].value[1:]})'


def _um_preco_em_todas_as_abas(wb) -> None:
    """Retira o segundo arredondamento e, com a regra comprovada, usa quantidade × preço também em Itens.

    Sem a regra, os valores seguem os anteriores: nenhum critério é escolhido em silêncio.
    """
    ic, m = wb[_IC], wb["MEMORIA_RESULTADOS"]
    ativa = _M + ATIVA
    for r in range(2, 202):
        for c in ("Y", "AB", "AD"):
            cel = m[f"{c}{r}"]
            if str(cel.value).count("ROUND(ROUND(CHOOSE(") != 1:
                raise ValueError(f"MEMORIA_RESULTADOS!{cel.coordinate} fora do formato esperado.")
            i = cel.value.index("ROUND(ROUND(CHOOSE(") + 11
            fim = _argumento(cel.value, i)
            if not cel.value[:fim].endswith(",2"):
                raise ValueError(f"MEMORIA_RESULTADOS!{cel.coordinate} fora do formato esperado.")
            cel.value = cel.value[:i - 5] + cel.value[i + 1:fim - 2] + cel.value[fim + 1:]
        if r > 200:
            continue
        for c, vezes in (("BJ", 1), ("BK", 2)):  # consumo antes e depois do efeito no ciclo vigente
            cel = m[f"{c}{r}"]
            if cel.value is None and m["BI1"].value is None:
                continue  # camada 12.36 não instalada: não há fórmula a adaptar
            preco = re.compile(r"ROUND\((INDEX\(historico_VU![^()]*\)),2\)")
            cel.value, trocas = preco.subn(r"\1", str(cel.value))
            if trocas != vezes:
                raise ValueError(f"MEMORIA_RESULTADOS!{cel.coordinate} fora do formato esperado.")
        for j, valor in enumerate("HJLN", 1):
            cel = ic[f"{valor}{r}"]
            fim = _argumento(cel.value, 7)
            if not cel.value.startswith("=IF(AND("):
                raise ValueError(f"{_IC}!{cel.coordinate} fora do formato esperado.")
            cel.value = (f'=IF(OR({cel.value[4:fim + 1]},AND({ativa},{_M}$B$4="Itens",N({_M}$CN$2)>0,N({_M}$CN$2)<={j}))'
                         f'{cel.value[fim + 1:]}')
            if j > 1:  # retira o reajuste anterior do que foi consumido antes do efeito dele
                sobra = f"{_M}${SOBRA[j]}${TOPO + r}"
                cel.value = f"=IF(N({sobra})=0,{cel.value[1:]},ROUND({cel.value[1:]}-{sobra},2))"
    # Saldo de Itens: quantidade × preço, como nos outros métodos, e não valor original × fator.
    _trocar(m["D33"], (f'AND({_C}$G$17="{MODO}",N({_M}$CN$30)>0,', f'AND(OR(AND({_C}$G$17="{MODO}",N({_M}$CN$30)>0),{ATIVA}),'))
    precos = lambda colunas: ",".join(_faixa(_H, c) for c in colunas)
    vigente = f'CHOOSE($T$20,{precos("DEFG")})'
    if m["D33"].value.count(vigente) != 2:
        raise ValueError("MEMORIA_RESULTADOS!D33 fora do formato esperado.")
    # RP-4: efeito posterior ao corte mantém o preço do ciclo anterior.
    m["D33"].value = m["D33"].value.replace(vigente, f'CHOOSE($T$20+1-AND({ATIVA},$BI$13=TRUE),{precos("CDEFG")})')


def _diferenca_so_de_arredondamento(wb) -> None:
    """W52: 736 x 12,72873 = 9.368,35, mas 110 x + 626 x = 9.368,34. Mesmas quantidades, mesmo preço.

    Preço com mais de duas casas faz o produto ter fração de centavo, e somar uma ou duas parcelas arredondadas
    difere. Não é tolerância: só deixa de ser divergência com a regra das casas comprovada, a mesma quantidade
    e o mesmo preço em cada item, e quando a diferença inteira vem desses produtos.
    """
    m, ce, pos, ids = wb["MEMORIA_RESULTADOS"], "CICLO_EM_EXECUCAO!", "posicao_contratual", _faixa("itens_Remanesc", "A")
    faixa = lambda c: f"{ce}${c}$13:${c}$211"
    atual = lambda c: f'SUMIFS({faixa(c)},{faixa("A")},{ids})'
    # Faixas diretas: SUMIFS sobre CHOOSE em matriz não é igual em todos os leitores.
    abertura = lambda aba, colunas: "(" + "+".join(
        f'($W$46={k})*SUMIFS({_faixa(aba, c)},{_faixa(aba, "A")},{ids})' for k, c in enumerate(colunas)) + ")"
    difere = lambda x, y, folga: f'SUMPRODUCT(({ids}<>"")*(ABS({x}-{y})>{folga}))=0'
    dividida = f'({atual("C")}+{atual("D")})'
    m[SO_ARREDONDAMENTO.replace("$", "")] = (
        f'=IFERROR(AND({ATIVA},ISNUMBER($W$51),$W$46=$T$20,'
        f'{difere(abertura(pos, "GKOSW"), dividida, "0.0000001")},'
        f'{difere(abertura(_H, "CDEFG"), atual("E"), "0.000000001")},'
        f'ROUND($W$51-(SUM({faixa("F")})+SUM({faixa("G")})-SUM($AB$2:$AB$201)),2)=0),FALSE)')
    _trocar(m["W52"], ("IF($CN$43=TRUE,", f"IF(OR($CN$43=TRUE,{SO_ARREDONDAMENTO}=TRUE),"))


def _casas_visiveis(wb) -> None:
    """O preço aparece com as casas que tem: 11,066 não pode ser lido como 11,07."""
    formato = '"R$ "#,##0.00########'
    for aba, colunas, linhas in ((_H, "CDEFG", range(2, 201)), ("CICLO_EM_EXECUCAO", "E", range(13, 212)),
                                 ("itens_RC", "BEHKN", range(3, 202))):
        for c in colunas:
            for r in linhas:
                wb[aba][f"{c}{r}"].number_format = formato


def _campos(wb) -> None:
    """CONTROLE linha 20: só aparece quando as casas do preço mudam o retroativo ou o VTA."""
    from copy import copy
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, PatternFill, Protection
    from openpyxl.worksheet.datavalidation import DataValidation
    c = wb["CONTROLE"]
    if any(c.cell(20, k).value is not None for k in range(1, 9)):
        raise ValueError("CONTROLE, linha 20, já ocupada.")
    pedir = _M + CAMPO
    c["A20"] = f'=IF({pedir},"Casas decimais do preço reajustado, conforme o contrato (muda o valor)","")'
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
    from openpyxl.utils import get_column_letter
    novas, linhas = [get_column_letter(c) for c in range(1, 40)], range(TOPO + 1, REPETIDO + 201)
    if any(m[f"{c}{r}"].value is not None for c in novas for r in linhas):
        raise ValueError("Memória da consolidação já ocupada.")
    m[f"A{TOPO + 1}"] = MARCA
    for j, c in CICLOS.items():
        m[f"{c}{TOPO + 1}"] = f"C{j}"
        _instalar_ciclo(m, j)
        if j > 1:
            _instalar_posicoes(m, j)
    _instalar_precos_na_origem(wb)
    _instalar_precos(m)
    _instalar_situacao(m)
    _um_preco_em_todas_as_abas(wb)
    _diferenca_so_de_arredondamento(wb)
    _casas_visiveis(wb)
    for c in novas:
        for r in linhas:
            if m[f"{c}{r}"].value is not None:
                m[f"{c}{r}"].protection = Protection(locked=True)
    _ligar_aos_resultados(wb)
    _campos(wb)


def registrar_efeito_gerado(wb, inicios: dict[str, Any]) -> None:
    """Copia, na geração, a data de início do efeito de C1 a C4: a planilha compara a visível com ela."""
    m = wb["MEMORIA_RESULTADOS"] if "MEMORIA_RESULTADOS" in wb.sheetnames else None
    if m is None or m[f"A{TOPO + 1}"].value != MARCA:
        return
    for j, c in CICLOS.items():
        m[f"{c}{L_EFEITO}"] = inicios.get(f"C{j}")


def _precos_fora_da_regra(wb) -> bool:
    """Refaz em Python o preço dos itens originais nos ciclos em apuração e o compara com historico_VU."""
    from _retroativo_itens import _pela_regra as pela_regra, ler_regra
    m, c, p, h, ir = (wb[a] for a in ("MEMORIA_RESULTADOS", "CONTROLE", "parametros", _H, "itens_Remanesc"))
    regra, k0, vigente = ler_regra(c["B20"].value), _num(m["CN2"].value), _num(m["T20"].value)
    if not (regra and str(c["G20"].value or "").strip() and k0 and vigente):
        return False
    fator = {j: _num(p.cell(j + 2, 6).value) for j in range(5)}
    for r in range(2, 201):
        original, bq = _num(ir[f"C{r}"].value), _num(ir[f"BQ{r}"].value)
        if original is None or _num(wb["posicao_contratual"][f"Y{r}"].value):
            continue  # item novo: a base do preço é a do aditivo
        base, de = original, fator[0]
        if c["G17"].value == MODO and bq and bq > 0 and k0 >= 2:
            base, de = bq, fator[int(k0) - 1]
        for j in range(int(k0), int(vigente) + 1):
            preco = _num(h.cell(r, j + 3).value)
            if preco is None or not de or not fator[j]:
                continue
            esperado = base if round(fator[j] / de, 12) == 1 else pela_regra(base * fator[j] / de, regra)
            if abs(preco - esperado) > _TOLERANCIA:
                return True
    return False


def _posicoes(wb) -> dict[str, dict[str, Any]]:
    """{Cj: {data, itens}}: consumo do ciclo anterior à data da contagem (parametros!I), refeito em Python.

    Só entram os itens com prova; a fórmula equivalente é a de _instalar_posicoes.
    """
    from collections import Counter
    from _continuidade_1244 import _data
    p, ir, ic, ce, c = (wb[a] for a in ("parametros", "itens_Remanesc", _IC, "CICLO_EM_EXECUCAO", "CONTROLE"))
    vigente, corte, saida = _num(wb["MEMORIA_RESULTADOS"]["T20"].value), _data(c["B3"].value), {}

    def quantidades(aba, coluna, linhas):
        pares = [(str(aba[f"A{r}"].value), _num(aba[f"{coluna}{r}"].value)) for r in linhas if aba[f"A{r}"].value not in (None, "")]
        vezes = Counter(i for i, _ in pares)
        return {i: q for i, q in pares if vezes[i] == 1 and q is not None and q >= 0}
    movimentos = [(str(x[0]), _data(x[1]), _num(x[13]) or Decimal(0)) for x in wb["aditivos"].iter_rows(
        min_row=2, max_row=200, max_col=14, values_only=True) if x[0] not in (None, "") and _data(x[1])]
    for j in range(2, 5):
        foto, ini = _data(p.cell(j + 2, 9).value), _data(p.cell(j + 2, 3).value)
        if not foto or not ini or not vigente or j > vigente:
            continue
        if j == vigente:
            limite = corte if ce["C3"].value == c["B2"].value and _data(ce["D5"].value) == corte else None
            final = quantidades(ce, "C", range(13, 212))
        else:
            limite = _data(p.cell(j + 3, 9).value)
            limite = limite if limite == _data(p.cell(j + 3, 3).value) else None
            final = quantidades(ir, "EGIK"[j], range(2, 201))
        if not limite:
            continue
        contada, itens = quantidades(ir, "EGIK"[j - 1], range(2, 201)), {}
        consumo = {str(ic[f"A{r}"].value): _num(ic[f"{CONSUMO[j]}{r}"].value) or Decimal(0)
                   for r in range(2, 201) if ic[f"A{r}"].value not in (None, "")}
        for item, q in consumo.items():
            if item not in contada or item not in final or any(i == item and ini <= d <= foto for i, d, _ in movimentos):
                continue
            somado = sum((n for i, d, n in movimentos if i == item and foto < d <= limite), Decimal(0))
            itens[item] = round(q - (contada[item] + somado - final[item]), 10)
        saida[f"C{j}"] = {"data": foto, "itens": itens}
    return saida


def ler_consolidacao(wb) -> dict[str, Any] | None:
    """Preço comprovado (12.25 em diante), regra das casas e pendências da planilha (12.26)."""
    if not tem_continuidade(wb):
        return None
    from _diagnostico_divergencias_1245 import linhas_de_aditivo_repetidas
    m, c, ir = wb["MEMORIA_RESULTADOS"], wb["CONTROLE"], wb["itens_Remanesc"]
    aceita = m[f"A{TOPO + 1}"].value == MARCA
    comprovados = {}
    if c["G17"].value == MODO and (_num(m["CN2"].value) or 0) >= 2:
        comprovados = {str(ir[f"A{r}"].value): ir[f"BQ{r}"].value for r in range(2, 201)
                       if ir[f"A{r}"].value not in (None, "") and (_num(ir[f"BQ{r}"].value) or 0) > 0}
    itens = m["B4"].value == "Itens"
    return {"aceita_regra": aceita, "vta_com_outra_regra": aceita and (
                m["B322"].value is True or _precos_fora_da_regra(wb)),
            "vta_sem_regra": aceita and m["B326"].value is True,
            "efeito_sem_posicao": aceita and m["B334"].value is True,
            "aditivo_repetido": aceita and (m["B336"].value is True or bool(linhas_de_aditivo_repetidas(wb))),
            "data_efeito_alterada": aceita and m["F339"].value is True,
            "preco_anterior_sem_prova": aceita and m["B330"].value is True, "vu_formalizado": comprovados,
            "posicoes": _posicoes(wb) if aceita and itens else {},
            "regra": c["B20"].value if aceita else None, "documento": c["G20"].value if aceita else None,
            "pendencias": {f"C{j}": m[f"{x}{L_TXT}"].value or "" for j, x in CICLOS.items()} if aceita and itens else {}}
