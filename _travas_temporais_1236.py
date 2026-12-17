"""Resolução segura das travas E3, E4, E6 (Itens) e E7 — Cl8us 12.36 / Coleta 12.17.

As travas da 12.33 (``_travas_economicas_1233``) impedem a emissão de um VTA
comprovadamente errado. Esta camada NÃO as remove: acrescenta, para cada uma,
a evidência que torna o cálculo seguro. Sem a evidência completa e coerente,
as fórmulas e o espelho Python continuam exatamente os da 12.35 e o VTA
permanece bloqueado. Não há estimativa, média, projeção ou rateio.

E3 — PCs, consumo do ciclo vigente anterior ao início do efeito financeiro.
     Entrada nova: ``itens_Remanesc!BP`` (quantidade consumida, por item, entre
     a abertura física do ciclo vigente e o início do efeito; zero explícito
     quando não houve). Essa parcela é valorizada pelo VU do ciclo anterior
     (fator adquirido, preclusão inclusa); o restante, pelo VU do ciclo. Só
     resolve com: efeito posterior à abertura e não posterior ao corte (nem à
     data da posição), nenhum efeito de ciclo anterior depois da abertura,
     quantidade informada para todos os itens, sem exceder o consumo medido
     (ou a abertura), fonte temporal comum (CONTROLE!G29) não utilizada.
E4 — Itens Consumidos, ciclo com efeito posterior ao início da janela.
     Entradas novas: ``itens_Consumidos!AQ:AT`` (quantidade do ciclo C1..C4
     consumida antes do início do efeito). Mesma valorização (fator anterior
     adquirido). Só resolve o ciclo com todas as quantidades informadas,
     0 <= antes <= consumo do ciclo, efeito não posterior ao corte, nenhum
     efeito anterior pendente e sem a camada de ajustes/pendências monetárias.
E6 — Itens Consumidos com novo item de VU já reajustado (base Ck > C0). O
     consumo é itemizado: cada ciclo do novo item recebe só o fator posterior à
     base (U_k / U_base). Exige saldo oficial medido no corte (``BB2 = 1``, que
     já usa o VU por base de historico_VU), base única por item, nenhum consumo
     antes do nascimento e nenhuma modalidade de pagamento/ajuste. Financeiro
     e PCs continuam bloqueados: pagamentos e PCs não são itemizados por base
     econômica e a Coleta não tem campo para separá-los (pendência registrada
     em docs/FINANCEIRO_ADITIVOS_TRAVAS_TEMPORAIS.md).
E7 — Itens Consumidos, quantidade contratada. Se ``QTD_CONTRATADA`` for a
     original (sem os aditivos) e todos os aditivos forem válidos, a quantidade
     vigente é reconstruída como original + acréscimos − supressões até o corte
     (``MEMORIA_RESULTADOS!BN``) e usada por todos os consumidores; se já for a
     vigente, nada muda; qualquer outro valor é contradição e bloqueia.

Prova dupla: o Python só reconhece uma resolução quando a avalia de forma
independente a partir das entradas E o cache do Excel indica a mesma
resolução; valores divergentes bloqueiam (fail-closed).
"""
from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any

MARCADOR = "TRAVAS_TEMPORAIS_1236"
MODO_INCREMENTAL = "Último VTA formalizado"
CENT = Decimal("0.01")
TOL = Decimal("0.0100001")  # um centavo: diferença de arredondamento binário do Excel

# itens_Consumidos: quantidade e valor por ciclo; entrada "antes do efeito".
COL_QTD = {0: "E", 1: "G", 2: "I", 3: "K", 4: "M"}
COL_VAL = {1: "H", 2: "J", 3: "L", 4: "N"}
COL_ANTES = {1: "AQ", 2: "AR", 3: "AS", 4: "AT"}
COL_E3 = "BP"  # itens_Remanesc

MOTIVO_DIVERGENCIA = ("VTA não emitido: a resolução 12.36 das travas temporais (E3/E4/E6/E7) "
                      "diverge entre Excel e Python. Recalcule a Coleta e confira as quantidades "
                      "informadas antes do efeito e a quantidade contratada.")


# ================================================================== XLS
def _foto() -> str:
    return "INDEX(parametros!$I$2:$I$6,$T$20+1)"


def _efeito() -> str:
    return "INDEX(parametros!$H$2:$H$6,$T$20+1)"


def _comuns() -> str:
    return 'CONTROLE!$G$17<>"' + MODO_INCREMENTAL + '",$B$25=""'


def _n_itens() -> str:
    return 'COUNTIF(itens_Remanesc!$A$2:$A$200,"<>")'


def _n_cons() -> str:
    return 'COUNTIF(itens_Consumidos!$A$2:$A$200,"<>")'


def _sem_ajustes_itens() -> str:
    return ('N($AL$2)=0,COUNTIF(itens_Consumidos!$AG$2:$AG$6,"AJUSTE*")'
            '+COUNTIF(itens_Consumidos!$AG$2:$AG$6,"REVISAR*")=0')


def _e3_bj(r: int) -> str:
    """Execução do ciclo vigente pela posição (T49 = 1), item da linha r."""
    c = r + 11
    q = f"itens_Remanesc!${COL_E3}{r}"
    d, e = f"CICLO_EM_EXECUCAO!$D{c}", f"CICLO_EM_EXECUCAO!$E{c}"
    vup = f"INDEX(historico_VU!$C{r}:$G{r},$T$20)"
    return (f'=IF(itens_Remanesc!$A{r}="","",IFERROR(IF(AND(ISNUMBER({q}),{q}>=0,ISNUMBER({d}),'
            f'{d}>=0,{q}<={d},ISNUMBER({e}),OR({q}=0,ISNUMBER({vup}))),'
            f'ROUND(({d}-{q})*{e},2)+IF({q}=0,0,ROUND({q}*ROUND({vup},2),2)),"ERRO"),"ERRO"))')


def _e3_bk(r: int) -> str:
    """Remanescente na abertura do ciclo vigente (T49 <> 1), item da linha r."""
    q = f"itens_Remanesc!${COL_E3}{r}"
    # INDEX ≡ CHOOSE para $T$20 em 0..4 (G,K,O,S,W = passo 4); fora disso ambos dão erro,
    # absorvido pelo IFERROR → "ERRO". Forma compacta: o XML das planilhas recalculadas
    # precisa caber em MAX_BYTES_XML_WORKSHEETS (_seguranca_xlsx), sem elevar o teto.
    a = f"INDEX(posicao_contratual!$G{r}:$W{r},4*$T$20+1)"
    vuk = f"INDEX(historico_VU!$C{r}:$G{r},$T$20+1)"
    vup = f"INDEX(historico_VU!$C{r}:$G{r},$T$20)"
    return (f'=IF(itens_Remanesc!$A{r}="","",IFERROR(IF(AND(posicao_contratual!$A{r}=itens_Remanesc!$A{r},'
            f'ISNUMBER({q}),{q}>=0,ISNUMBER({a}),{q}<={a},ISNUMBER({vuk}),OR({q}=0,ISNUMBER({vup}))),'
            f'ROUND(ROUND({vuk},2)*({a}-{q}),2)+IF({q}=0,0,ROUND({q}*ROUND({vup},2),2)),"ERRO"),"ERRO"))')


def _e3_resolvido() -> str:
    foto, efeito, n = _foto(), _efeito(), _n_itens()
    anteriores = ",".join(
        f"OR($T$20<={j},NOT(ISNUMBER(parametros!$H${j + 2})),parametros!$H${j + 2}<={foto})"
        for j in range(1, 5))
    bp = f"itens_Remanesc!${COL_E3}$2:${COL_E3}$200"
    ramo = (f'IF($T$49=1,AND(ISNUMBER(CICLO_EM_EXECUCAO!$D$5),{efeito}<=CICLO_EM_EXECUCAO!$D$5,'
            f'COUNT($BJ$2:$BJ$200)={n}),'
            f'AND(COUNT($BK$2:$BK$200)={n},N($Y$201)=0,'
            # Aditivos entre a abertura e o corte já integram QTD_REM_AJUSTADA_Ck (a de BK).
            f'COUNTIFS(aditivos!$A$2:$A$200,"<>",aditivos!$B$2:$B$200,">"&CONTROLE!$B$3)=0,'
            f'IF($W$49=1,COUNT($BJ$2:$BJ$200)={n},TRUE)))')
    return (f'=IFERROR(AND($B$4="PCs",{_comuns()},ISNUMBER($T$20),$T$20>=1,CONTROLE!$G$29<>"Sim",'
            f'ISNUMBER({foto}),{foto}>0,ISNUMBER({efeito}),{efeito}>{foto},ISNUMBER(CONTROLE!$B$3),'
            f'{efeito}<=CONTROLE!$B$3,{anteriores},{n}>0,'
            f'COUNTIFS(itens_Remanesc!$A$2:$A$200,"<>",{bp},">=0")={n},COUNT({bp})={n},'
            # Zero informado x evidência contrária: PC anterior ao efeito exige consumo > 0.
            f'OR(SUM({bp})>0,COUNTIFS(itens_PC!$B$2:$B$5001,">="&{foto},itens_PC!$B$2:$B$5001,'
            f'"<"&{efeito},itens_PC!$D$2:$D$5001,">0")=0),{ramo}),FALSE)')


def _e4_ciclo(k: int) -> str:
    p = f"parametros!$H${k + 2}"
    ini = f"parametros!$C${k + 2}"
    antes = COL_ANTES[k]
    qtd = COL_QTD[k]
    n = _n_cons()
    anteriores = ",".join(
        f"OR(NOT(ISNUMBER(parametros!$H${j + 2})),parametros!$H${j + 2}<={ini})" for j in range(1, k)
    ) or "TRUE"
    rng_a = f"itens_Consumidos!${antes}$2:${antes}$200"
    rng_q = f"itens_Consumidos!${qtd}$2:${qtd}$200"
    # Efeito posterior ao corte (BI13): todo o consumo do ciclo vigente é anterior ao
    # efeito e recebe o fator anterior — resolução por construção, sem AQ:AT.
    return (f'=IFERROR(OR(AND($B$4="Itens",$BI$13=TRUE,$T$20={k}),'
            f'AND($B$4="Itens",{_comuns()},parametros!$A${k + 2}="Sim",ISNUMBER({p}),'
            f'ISNUMBER({ini}),{p}>{ini},ISNUMBER(CONTROLE!$B$3),{p}<=CONTROLE!$B$3,{anteriores},'
            f'ISNUMBER(itens_Consumidos!$U${k + 1}),ISNUMBER(itens_Consumidos!$U${k + 2}),{n}>0,'
            f'COUNTIFS(itens_Consumidos!$A$2:$A$200,"<>",{rng_a},">=0")={n},COUNT({rng_a})={n},'
            f'SUMPRODUCT((itens_Consumidos!$A$2:$A$200<>"")*({rng_a}>{rng_q}))=0,'
            f'{_sem_ajustes_itens()})),FALSE)')


def _e4_resolvido() -> str:
    termos = []
    for k, col in COL_QTD.items():
        if k == 0:
            continue
        r = k + 2
        risco = (f'AND(parametros!$A${r}="Sim",ISNUMBER(parametros!$H${r}),ISNUMBER(parametros!$C${r}),'
                 f'YEAR(parametros!$H${r})*12+MONTH(parametros!$H${r})>YEAR(parametros!$C${r})*12+MONTH(parametros!$C${r}),'
                 f'SUM(itens_Consumidos!${col}$2:${col}$200)>0)')
        termos.append(f"OR(NOT({risco}),$BI${5 + k}=TRUE)")
    return f'=IFERROR(AND($B$4="Itens",{",".join(termos)}),FALSE)'


def _e6_base(r: int) -> str:
    item = f"itens_Consumidos!$A{r}"
    novos = f'COUNTIFS(aditivos!$A$2:$A$200,{item},aditivos!$D$2:$D$200,"*novo*")'
    novos_ok = f'COUNTIFS(aditivos!$A$2:$A$200,{item},aditivos!$D$2:$D$200,"*novo*",aditivos!$P$2:$P$200,">=0")'
    base = f'SUMIFS(aditivos!$P$2:$P$200,aditivos!$A$2:$A$200,{item},aditivos!$D$2:$D$200,"*novo*")'
    return (f'=IF({item}="","",IFERROR(IF({novos}=0,0,IF(AND({novos}=1,{novos_ok}=1,{base}>=0,{base}<=4,'
            f'{base}=INT({base})),{base},"ERRO")),"ERRO"))')


def _e6_linha(r: int) -> str:
    """Nenhum consumo do novo item antes do ciclo-base (o item ainda não existia)."""
    b = f"$BL{r}"
    termos = ",".join(f"OR({b}<={k},N(itens_Consumidos!${COL_QTD[k]}{r})=0)" for k in range(4))
    return (f'=IF(itens_Consumidos!$A{r}="","",IFERROR(IF(AND(ISNUMBER({b}),{termos}),"OK","ERRO"),"ERRO"))')


def _e6_resolvido() -> str:
    return ('=IFERROR(AND($B$4="Itens",' + _comuns() + ','
            'COUNTIFS(aditivos!$D$2:$D$200,"*novo*",aditivos!$P$2:$P$200,">0",'
            'aditivos!$B$2:$B$200,"<="&CONTROLE!$B$3)>0,$BB$2=1,' + _sem_ajustes_itens() + ','
            'COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago*")=0,COUNTIF(aditivos!$O$2:$O$200,"ALERTA:*")=0,'
            'COUNTIF($AO$2:$AO$200,"INVALIDO")=0,COUNTIF($BM$2:$BM$200,"ERRO")=0,'
            f'COUNTIF($BM$2:$BM$200,"OK")={_n_cons()}),FALSE)')


def formula_e7(r: int) -> str:
    """Estado E7 da linha r de itens_Consumidos: "" | OK | RECONSTRUIDO | ERRO.

    Substitui a fórmula 12.33 (que só distinguia OK/ERRO). OK e ERRO mantêm
    exatamente o critério anterior, salvo a quantidade original com aditivos
    válidos, que passa a ser reconstruída em vez de bloqueada."""
    item = f'itens_Consumidos!$A${r}'
    aditivos = (f'SUMIFS(aditivos!$N$2:$N$200,aditivos!$A$2:$A$200,{item},'
                f'aditivos!$B$2:$B$200,"<="&CONTROLE!$B$3)')
    tem = (f'COUNTIFS(aditivos!$A$2:$A$200,{item},aditivos!$B$2:$B$200,"<="&CONTROLE!$B$3,'
           f'aditivos!$N$2:$N$200,"<>0")')
    original = f'SUMIFS(itens_Remanesc!$B$2:$B$200,itens_Remanesc!$A$2:$A$200,{item})'
    informado = f'itens_Consumidos!$B${r}'
    return (f'=IFERROR(IF(OR({item}="",{tem}=0),"",IF(ABS(N({informado})-{original}-{aditivos})<=0.005,"OK",'
            f'IF(AND(ISNUMBER({informado}),ABS({informado}-{original})<=0.005,'
            f'COUNTIF($AO$2:$AO$200,"INVALIDO")=0),"RECONSTRUIDO","ERRO"))),"ERRO")')


def _e7_vigente(r: int) -> str:
    item = f"itens_Consumidos!$A{r}"
    original = f'SUMIFS(itens_Remanesc!$B$2:$B$200,itens_Remanesc!$A$2:$A$200,{item})'
    aditivos = (f'SUMIFS(aditivos!$N$2:$N$200,aditivos!$A$2:$A$200,{item},'
                f'aditivos!$B$2:$B$200,"<="&CONTROLE!$B$3)')
    return (f'=IF(OR({item}="",itens_Consumidos!$B{r}=""),"",IF($BG{r}="RECONSTRUIDO",'
            f'ROUND({original}+{aditivos},4),itens_Consumidos!$B{r}))')


def _valor_ciclo(r: int, k: int, original: str) -> str:
    """Valor do consumo do ciclo k na linha r (H/J/L/N) com E4 e/ou E6."""
    q, ant = f"{COL_QTD[k]}{r}", f"{COL_ANTES[k]}{r}"
    modo = f"MEMORIA_RESULTADOS!$BI${16 + k}"  # 0 homologado; 1 E6; 2 E4; 3 efeito pós-corte
    e6 = "MEMORIA_RESULTADOS!$BI$4=TRUE"
    base = f"MEMORIA_RESULTADOS!$BL{r}"
    pre = f"CHOOSE({modo},0,N({ant}),N({q}))"
    ub = f"IF({e6},INDEX($U$2:$U$6,{base}+1),1)"
    up = f"IF({e6},INDEX($U$2:$U$6,MAX({k - 1},{base})+1),$U${k + 1})"
    novo = (f'IF(OR(A{r}="",{q}="",C{r}="",NOT(ISNUMBER($U${k + 2}))),"",IFERROR('
            f'ROUND(({q}-{pre})*C{r}*$U${k + 2}/{ub},2)+IF({pre}=0,0,ROUND({pre}*C{r}*{up}/{ub},2)),""))')
    return f"=IF({modo}>0,{novo},{original[1:]})"


# ------------------------------------------- efeito posterior ao corte (PE)
# Quando o início do efeito financeiro do ciclo vigente é posterior à data de
# corte, nada do ciclo vigente está sob o novo preço: a execução e o saldo são
# valorizados pelos preços vigentes no corte (VU do ciclo anterior), sem
# antecipar o reajuste. Envoltórios =IF(BI13, ramo PE, fórmula homologada) nas
# fontes únicas do VU do ciclo vigente — nenhum motor paralelo.
def _modo_pre_efeito(k: int) -> str:
    """BI16+k: modo de _valor_ciclo do ciclo k (mesma lógica da 12.36, uma vez por ciclo).

    0 = ramo homologado; 1 = E6 sem consumo pré-efeito; 2 = E4 (QTD_CONS_Ck_ANTES_DO_EFEITO);
    3 = efeito posterior ao corte (todo o consumo do ciclo é anterior ao efeito)."""
    return (f'=IF(OR($BI${5 + k}=TRUE,$BI$4=TRUE),IF(AND($BI$13=TRUE,$T$20={k}),3,'
            f'IF($BI${5 + k}=TRUE,2,1)),0)')


def _vu_anterior(h: int, prefixo: str = "") -> str:
    return f"INDEX(historico_VU!$C{h}:$G{h},{prefixo}$T$20)"


def _pe_ativo() -> str:
    """BI13: efeito do ciclo vigente posterior ao corte e único reajuste pendente."""
    from _pro_rata_financeiro import expressao_efeito_para_saldo
    efeito = expressao_efeito_para_saldo("$T$20", _efeito())
    efeitos_anteriores = [expressao_efeito_para_saldo(j, f"parametros!$H${j + 2}") for j in range(1, 5)]
    anteriores = ",".join(
        f"OR($T$20<={j},NOT(ISNUMBER({e})),{e}<=CONTROLE!$B$3)"
        for j, e in enumerate(efeitos_anteriores, 1))
    return (f'=IFERROR(AND({_comuns()},ISNUMBER($T$20),$T$20>=1,INDEX(parametros!$A$2:$A$6,$T$20+1)="Sim",'
            f'ISNUMBER({efeito}),ISNUMBER(CONTROLE!$B$3),{efeito}>CONTROLE!$B$3,{anteriores}),FALSE)')


def _pe_risco() -> str:
    """BI14: efeito posterior ao corte sem valorização demonstrável (fecha BF5)."""
    from _pro_rata_financeiro import expressao_efeito_para_saldo
    efeito = expressao_efeito_para_saldo("$T$20", _efeito())
    return (f'=IF(OR(NOT(ISNUMBER($T$20)),N($T$20)<1,NOT(AND({_comuns()}))),FALSE,'
            f'IFERROR(OR(AND(INDEX(parametros!$A$2:$A$6,$T$20+1)="Sim",ISNUMBER({efeito}),'
            f'ISNUMBER(CONTROLE!$B$3),{efeito}>CONTROLE!$B$3,$BI$13<>TRUE),'
            f'AND($BI$13=TRUE,N($BI$15)>0)),TRUE))')


def _pe_sem_vu() -> str:
    """BI15: itens sem VU do ciclo anterior em historico_VU (fail-closed)."""
    return ('=IF($BI$13<>TRUE,0,SUMPRODUCT((itens_Remanesc!$A$2:$A$200<>"")*'
            '(ISNUMBER(INDEX(historico_VU!$C$2:$G$200,0,$T$20))=FALSE)))')


def _pe_cee_cond() -> str:
    """Condição LOCAL de CICLO_EM_EXECUCAO: efeito do ciclo da aba ($C$3) posterior ao corte.

    Lê só parametros e CONTROLE, como a aba já faz — nenhuma referência à memória do
    VTA (contrato 29c1/29c2). É a mesma condição de BI13 sem os requisitos de
    processo; qualquer diferença entre as duas fecha o VTA por BI14 (primeira cláusula)."""
    i = "RIGHT($C$3)+1"
    from _pro_rata_financeiro import expressao_efeito_para_saldo
    efeito = expressao_efeito_para_saldo("RIGHT($C$3)+0", f"INDEX(parametros!$H$2:$H$6,{i})")
    return (f'IFERROR(AND(INDEX(parametros!$A$2:$A$6,{i})="Sim",ISNUMBER(CONTROLE!$B$3),'
            f'N({efeito})>CONTROLE!$B$3),FALSE)')


def _pe_vu_posicao(r: int) -> str:
    """VU vigente no corte (C_{k-1}); VU ausente é barrado por BI15/BI14."""
    return f'IF(A{r}="","",INDEX(historico_VU!$C{r - 11}:$G{r - 11},RIGHT($C$3)+0))'


def _pe_y_indice(r: int) -> tuple[str, str]:
    """Y (abertura de PCs): só o índice do VU muda sob BI13 — C_k → C_{k-1}."""
    return (f"CHOOSE($T$20+1,historico_VU!$C{r},", f"CHOOSE($T$20+1-($BI$13=TRUE),historico_VU!$C{r},")


# ----------------------------------------------- E6 em Financeiro e PCs
# Pagamentos e PCs são valores agregados: sem subdividir PCs, não há como separar a
# parcela do item novo. A ausência de consumo físico NÃO prova a ausência de PC ou
# de pagamento (solicitação já feita e ainda não executada). A E6 só cede quando
# nenhum valor de execução pode conter o item novo: para cada item novo com base >
# C0 até o corte, nenhum PC com data entre o nascimento do item e o corte (PCs) ou
# nenhuma competência, do mês do nascimento ao corte, com valor diferente de zero —
# vazio conta como possível pagamento (Financeiro). Senão, bloqueio E6 com orientação.
_E6_NOVO = ('ISNUMBER(SEARCH("novo",aditivos!$D$2:$D$200))*ISNUMBER(aditivos!$P$2:$P$200)*'
            '(aditivos!$P$2:$P$200>0)*ISNUMBER(aditivos!$B$2:$B$200)*(aditivos!$B$2:$B$200<=CONTROLE!$B$3)')
_E6_PC = ('COUNTIFS(itens_PC!$B$2:$B$5001,">="&aditivos!$B$2:$B$200,'
          'itens_PC!$B$2:$B$5001,"<="&CONTROLE!$B$3)')
_E6_FIN = ('COUNTIFS(financeiro!$A$2:$A$73,">="&(aditivos!$B$2:$B$200-DAY(aditivos!$B$2:$B$200)+1),'
           'financeiro!$A$2:$A$73,"<="&CONTROLE!$B$3,financeiro!$C$2:$C$73,"<>0")')
E6_FINPC = ('=IFERROR(AND(OR($B$4="Financeiro",$B$4="PCs"),' + _comuns() + ',ISNUMBER(CONTROLE!$B$3),'
            'SUMPRODUCT(' + _E6_NOVO + ')>0,SUMPRODUCT(' + _E6_NOVO + '*(($B$4="PCs")*' + _E6_PC +
            '+($B$4="Financeiro")*' + _E6_FIN + '))=0),FALSE)')


PE_D33 = ('IF(OR(C33="",NOT(ISNUMBER(INDEX(parametros!$F$2:$F$6,$T$20)))),"",'
          'ROUND(C33*INDEX(parametros!$F$2:$F$6,$T$20),2))')


# QTD_REM_OFICIAL de Itens (B33). A forma 12.35 aplica N() a intervalos dentro de
# SUMPRODUCT: N(intervalo) devolve só a primeira célula, então só o item 1 era
# somado e a reconciliação XLS × Python bloqueava a formalização de todo Itens
# com mais de um item. A coluna BO aplica a MESMA regra célula a célula
# (MAX(vigente − consumido, 0), vazio = 0) e B33 soma a coluna. Item único:
# resultado idêntico por construção. VTA e saldo (C33/D35) não dependem de B33.
B33_1235 = ('=IF(COUNTIF(itens_Consumidos!$A$2:$A$200,"<>")=0,"",ROUND(SUMPRODUCT('
            '(N(itens_Consumidos!$B$2:$B$200)-N(itens_Consumidos!$O$2:$O$200)>0)*'
            '(N(itens_Consumidos!$B$2:$B$200)-N(itens_Consumidos!$O$2:$O$200))),2))')
B33_1236 = '=IF(COUNTIF(itens_Consumidos!$A$2:$A$200,"<>")=0,"",ROUND(SUM($BO$2:$BO$200),2))'
COLUNAS_MEMORIA = ("BI", "BJ", "BK", "BL", "BM", "BN", "BO")

# Selo do VTA (MEMORIA_RESULTADOS!E26), defeito anterior à 12.36: o AND do Excel (e do
# LibreOffice) avalia todos os argumentos, e ROUND($W$51,2) gera #VALUE! quando W51 é o
# texto vazio (PCs sem posição atual, T49 <> 1). O selo inteiro virava #VALUE! e o VTA
# calculado era rebaixado a prévia. N() só altera o caso texto: número → ele mesmo,
# erro → o mesmo erro. ISNUMBER continua exigindo número; ausência não vira zero.
SELO_W51_1235 = "AND(ISNUMBER($W$51),ROUND($W$51,2)=0)"
SELO_W51_1236 = "AND(ISNUMBER($W$51),ROUND(N($W$51),2)=0)"


def _qtd_rem_item(r: int) -> str:
    return f'=IF(itens_Consumidos!$A{r}="","",MAX(N($BN{r})-N(itens_Consumidos!$O{r}),0))'


def _formulas_memoria() -> dict[str, str]:
    f = {"BI1": MARCADOR, "BI2": _e3_resolvido(), "BI3": _e4_resolvido(), "BI4": _e6_resolvido(),
         "BI5": '=COUNTIF($BG$2:$BG$200,"RECONSTRUIDO")',
         "BI10": '=IF($BI$2=TRUE,ROUND(SUM($BJ$2:$BJ$200),2),"")',
         "BI11": '=IF($BI$2=TRUE,ROUND(SUM($BK$2:$BK$200),2),"")',
         "BI12": ('=TRIM(IF($BI$13=TRUE,"EFEITO POSTERIOR AO CORTE: PRECOS VIGENTES NO CORTE ","")&IF($BI$16=TRUE,"E6 RESOLVIDA (FINANCEIRO/PCS) ","")&IF($BI$2=TRUE,"E3 RESOLVIDA ","")&IF(AND($B$4="Itens",OR($BI$6=TRUE,$BI$7=TRUE,'
                  '$BI$8=TRUE,$BI$9=TRUE)),"E4 RESOLVIDA ","")&IF($BI$4=TRUE,"E6 RESOLVIDA (ITENS) ","")'
                  '&IF(AND($B$4="Itens",$BI$5>0),"E7 RECONSTRUIDA",""))'),
         "BJ1": "E3_EXECUCAO_CORRIGIDA_POSICAO", "BK1": "E3_ABERTURA_CORRIGIDA",
         "BL1": "E6_BASE_ECONOMICA_ITEM", "BM1": "E6_CONSUMO_ANTES_DA_BASE", "BN1": "E7_QTD_CONTRATADA_VIGENTE",
         "BO1": "QTD_REMANESCENTE_ITEM",
         "BI13": _pe_ativo(), "BI14": _pe_risco(), "BI15": _pe_sem_vu(), "BI16": E6_FINPC}
    for k in range(1, 5):
        f[f"BI{5 + k}"] = _e4_ciclo(k)
        f[f"BI{16 + k}"] = _modo_pre_efeito(k)
    for r in range(2, 201):
        f[f"BJ{r}"] = _e3_bj(r)
        f[f"BK{r}"] = _e3_bk(r)
        f[f"BL{r}"] = _e6_base(r)
        f[f"BM{r}"] = _e6_linha(r)
        f[f"BN{r}"] = _e7_vigente(r)
        f[f"BO{r}"] = _qtd_rem_item(r)
    return f


def _envolver(ws, addr: str, cond: str, novo: str) -> None:
    antigo = ws[addr].value
    if not isinstance(antigo, str) or not antigo.startswith("="):
        raise ValueError(f"Fórmula não reconhecida: {ws.title}!{addr}")
    if antigo.startswith(f"=IF({cond},{novo},"):
        return
    ws[addr] = f"=IF({cond},{novo},{antigo[1:]})"


def _trocar(ws, addr: str, padrao: str, novo: str, minimo: int = 1) -> None:
    antigo = ws[addr].value
    if not isinstance(antigo, str) or not antigo.startswith("="):
        raise ValueError(f"Fórmula não reconhecida: {ws.title}!{addr}")
    novo_valor, n = re.subn(padrao, lambda _: novo, antigo)
    if n < minimo:
        raise ValueError(f"{ws.title}!{addr} fora do formato homologado ({padrao}).")
    ws[addr] = novo_valor


def _entrada(ws, col: str, titulo: str, prompt: str) -> None:
    from openpyxl.styles import Alignment, Font, PatternFill, Protection
    from openpyxl.worksheet.datavalidation import DataValidation
    ws[f"{col}1"] = titulo
    ws[f"{col}1"].font = Font(name="Calibri", bold=True, color="25465C")
    ws[f"{col}1"].fill = PatternFill("solid", fgColor="DCE8F6")
    ws[f"{col}1"].alignment = Alignment(wrap_text=True, vertical="center")
    ws.column_dimensions[col].width = 24
    ws.column_dimensions[col].hidden = False
    dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                        showErrorMessage=True, showInputMessage=True, errorStyle="stop")
    dv.promptTitle = "Consumo antes do efeito"
    dv.prompt = prompt
    ws.add_data_validation(dv)
    dv.add(f"{col}2:{col}200")
    for r in range(2, 201):
        c = ws[f"{col}{r}"]
        c.protection = Protection(locked=False)
        c.fill = PatternFill("solid", fgColor="FFF2CC")
        c.number_format = "#,##0.00"


ORIENTACAO_QTD_VIGENTE = (
    "Informe a quantidade contratada vigente no corte: original + acréscimos − supressões "
    "lançados em aditivos. Se informar a original, o Cl8us a reconstrói pelos aditivos válidos; "
    "qualquer outro valor bloqueia o VTA (E7).")


def _orientar_qtd_vigente(ws) -> None:
    """E7 — orientação ao fiscal (só mensagem de entrada; sem restringir o valor)."""
    from openpyxl.worksheet.datavalidation import DataValidation
    dv = DataValidation(type=None, allow_blank=True, showInputMessage=True, showErrorMessage=False)
    dv.promptTitle = "QTD CONTRATADA VIGENTE"
    dv.prompt = ORIENTACAO_QTD_VIGENTE
    ws.add_data_validation(dv)
    dv.add("B2:B200")


def instalar_travas_temporais(wb) -> None:
    """Instala a camada 12.36 na Coleta gerada (idempotente; áreas reservadas)."""
    m, ir, it = wb["MEMORIA_RESULTADOS"], wb["itens_Remanesc"], wb["itens_Consumidos"]
    det = wb["RESULTADOS_DETALHE"]
    if m["BF1"].value != "TRAVAS_ECONOMICAS_1233":
        raise ValueError("Travas 12.33 ausentes; camada 12.36 não aplicada.")
    if m["BI1"].value == MARCADOR:
        return
    for col in COLUNAS_MEMORIA:
        if any(m[f"{col}{r}"].value is not None for r in range(1, 201)):
            raise ValueError(f"Área MEMORIA_RESULTADOS!{col} ocupada.")
    if any(ir[f"{COL_E3}{r}"].value is not None for r in range(1, 201)):
        raise ValueError("Área itens_Remanesc!BP ocupada.")
    for col in COL_ANTES.values():
        if any(it[f"{col}{r}"].value is not None for r in range(1, 201)):
            raise ValueError(f"Área itens_Consumidos!{col} ocupada.")
    # Validar todo o formato homologado antes de escrever qualquer célula.
    if m["B33"].value != B33_1235:
        raise ValueError("MEMORIA_RESULTADOS!B33 fora do formato homologado 12.35.")
    selo = m["E26"].value
    if not isinstance(selo, str) or selo.count(SELO_W51_1235) != 1 or "ROUND($W$51" in selo.replace(
            SELO_W51_1235, ""):
        raise ValueError("MEMORIA_RESULTADOS!E26 fora do formato homologado 12.35.")
    from _travas_economicas_1233 import _formula_e7
    for r in range(2, 201):
        if m[f"BG{r}"].value != _formula_e7(r):
            raise ValueError("MEMORIA_RESULTADOS!BG fora do formato 12.33.")
        for k, col in COL_VAL.items():
            esperado = (f'=IF(OR(A{r}="",{COL_QTD[k]}{r}="",C{r}="",NOT(ISNUMBER($U${k + 2}))),"",'
                        f'ROUND({COL_QTD[k]}{r}*C{r}*$U${k + 2},2))')
            if it[f"{col}{r}"].value != esperado:
                raise ValueError(f"itens_Consumidos!{col}{r} fora do formato homologado.")
    cee = wb["CICLO_EM_EXECUCAO"]
    for r in range(13, 212):
        v = cee[f"E{r}"].value
        if not (isinstance(v, str) and v.startswith(f'=IF(A{r}="","",IF(ISNUMBER(IF($C$3="C0",historico_VU!$C{r - 11},')):
            raise ValueError(f"CICLO_EM_EXECUCAO!E{r} fora do formato homologado.")
    for r in range(2, 202):
        v = m[f"Y{r}"].value
        if not (isinstance(v, str) and v.startswith(f'=IF(OR(posicao_contratual!$A{r}="",$T$20=""),0,')):
            raise ValueError(f"MEMORIA_RESULTADOS!Y{r} fora do formato homologado.")
    for addr, trecho in (("D32", "SUMIFS(itens_RC!$D$3:$D$202"), ("D33", "ROUND(C33*IF($F$4=")):
        if trecho not in str(m[addr].value):
            raise ValueError(f"MEMORIA_RESULTADOS!{addr} fora do formato homologado.")
    for addr, f in _formulas_memoria().items():
        m[addr] = f
    for col in COLUNAS_MEMORIA:
        m.column_dimensions[col].hidden = True
    for r in range(2, 201):
        m[f"BG{r}"] = formula_e7(r)  # E7: OK/ERRO como 12.33 + RECONSTRUIDO
    _entrada(ir, COL_E3, "PCs: CONSUMO DO CICLO VIGENTE ANTES DO INÍCIO DO EFEITO",
             "Quantidade consumida entre a abertura física do ciclo vigente e o início do efeito "
             "financeiro do ciclo. Zero explícito se não houve. Somente quando o efeito é posterior "
             "à abertura.")
    for k, col in COL_ANTES.items():
        _entrada(it, col, f"QTD_CONS_C{k}_ANTES_DO_EFEITO",
                 f"Quantidade de C{k} consumida antes do início do efeito financeiro de C{k}. Zero "
                 "explícito se não houve. Exigida quando o efeito é posterior ao início da janela.")
    _orientar_qtd_vigente(it)
    # E3 — consumo do ciclo vigente anterior ao efeito valorizado pelo VU anterior.
    _envolver(m, "T50", "AND($BI$2=TRUE,$T$49=1)", "ROUND(SUM($BJ$2:$BJ$200),2)")
    _envolver(m, "T23", "AND($BI$2=TRUE,$T$49<>1)", "ROUND(SUM($BK$2:$BK$200),2)")
    _envolver(det, "B36", "AND(MEMORIA_RESULTADOS!$BI$2=TRUE,MEMORIA_RESULTADOS!$T$49<>1,"
              "MEMORIA_RESULTADOS!$W$49=1)", "ROUND(SUM(MEMORIA_RESULTADOS!$BJ$2:$BJ$200),2)")
    # E4/E6 — valores por ciclo de itens_Consumidos (ramo homologado preservado).
    for r in range(2, 201):
        for k, col in COL_VAL.items():
            it[f"{col}{r}"] = _valor_ciclo(r, k, it[f"{col}{r}"].value)
    # E7 — consumidores da quantidade contratada passam a ler a vigente (BN).
    for r in range(2, 201):
        for col in ("D", "Q", "V"):
            _trocar(it, f"{col}{r}", rf"(?<![A-Z$!:])B{r}(?!\d)", f"MEMORIA_RESULTADOS!$BN{r}")
        _trocar(m, f"AH{r}", rf"itens_Consumidos!B{r}(?!\d)", f"$BN{r}")
        _trocar(m, f"BA{r}", re.escape("itens_Consumidos!$B$2:$B$200"), "$BN$2:$BN$200")
    # Efeito posterior ao corte (BI13): VU vigente no corte nas fontes do ciclo vigente.
    # CICLO_EM_EXECUCAO!E: condição local (parametros/CONTROLE), sem ler a memória do VTA.
    for r in range(13, 212):
        _envolver(cee, f"E{r}", _pe_cee_cond(), _pe_vu_posicao(r))  # posição: F, G, A9, AS, AY, BJ
    for r in range(2, 202):
        antes, depois = _pe_y_indice(r)  # abertura (PCs): T23 = ΣY
        _trocar(m, f"Y{r}", re.escape(antes), depois, minimo=2)
    # Financeiro sem posição (D32, itens_RC na quantidade de um ciclo fixo): sob BI13 não há
    # saldo demonstrado nessa via — vazio, e o VTA fecha (regra da referência segura).
    _envolver(m, "D32", "$BI$13=TRUE", '""')
    _envolver(m, "D33", "$BI$13=TRUE", PE_D33)  # Itens: saldo derivado
    m["B33"] = B33_1236  # QTD_REM_OFICIAL: todos os itens, quantidade vigente (BN)
    m["E26"] = selo.replace(SELO_W51_1235, SELO_W51_1236)  # selo: W51 vazio não gera #VALUE!
    for r in range(54, 253):
        v = m[f"L{r}"].value
        if isinstance(v, str) and "itens_Consumidos!$B$2:$B$200" in v:
            _trocar(m, f"L{r}", re.escape("itens_Consumidos!$B$2:$B$200"), "$BN$2:$BN$200")


# =============================================================== Python
def _data(v: Any) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    return v if isinstance(v, date) else None


def _dec(v: Any) -> Decimal | None:
    if isinstance(v, bool) or not isinstance(v, (int, float, Decimal)):
        return None
    try:
        d = Decimal(str(v))
    except InvalidOperation:
        return None
    return d if d.is_finite() else None


def _r2(d: Decimal) -> Decimal:
    return d.quantize(CENT, rounding=ROUND_HALF_UP)


def _id(v: Any) -> str:
    return str(v).strip() if v not in (None, "") else ""


def _ciclo(v: Any) -> int | None:
    t = str(v or "").strip().upper()
    return int(t[1]) if len(t) == 2 and t[0] == "C" and t[1] in "01234" else None


def _metodo(texto: Any) -> str:
    from _travas_economicas_1233 import _metodo as m
    return m(texto)


def _aditivos(wb, corte: date | None) -> tuple[list[dict[str, Any]], bool]:
    """Registros de aditivos e validade independente (espelho de AO)."""
    if "aditivos" not in wb.sheetnames:
        return [], True
    ad, ir, p = wb["aditivos"], wb["itens_Remanesc"], wb["parametros"]
    ids = [_id(ir.cell(r, 1).value) for r in range(2, 201)]
    inicio = _data(p["C2"].value)
    regs, validos = [], True
    for r in range(2, 201):
        vals = [ad[f"{c}{r}"].value for c in "ABDEFGHM"]
        if all(v in (None, "") for v in vals):
            continue
        item, d, tipo, q = _id(vals[0]), _data(vals[1]), str(vals[2] or "").strip().upper(), _dec(vals[3])
        ok = bool(item) and ids.count(item) == 1 and d is not None and inicio is not None and d >= inicio
        delta = None
        if q is not None and q != 0 and tipo.startswith(("ACR", "SUPR", "DECR")):
            delta = _r2(abs(q)) if tipo.startswith("ACR") else -_r2(abs(q))
        n, j, l_ = _dec(ad[f"N{r}"].value), _dec(ad[f"J{r}"].value), _dec(ad[f"L{r}"].value)
        ok = (ok and delta is not None and n == delta and j is not None and j >= 0
              and l_ is not None and abs(l_ - _r2(n * j)) <= Decimal("0.005") and ad[f"O{r}"].value == "OK")
        validos = validos and ok
        regs.append(dict(linha=r, item=item, data=d, delta=delta, novo="NOVO" in tipo,
                         base=_ciclo(ad[f"G{r}"].value), ate_corte=bool(d and corte and d <= corte)))
    return regs, validos


def _avaliar_e7(wb, regs, validos) -> dict[str, Any]:
    m, ir, it = wb["MEMORIA_RESULTADOS"], wb["itens_Remanesc"], wb["itens_Consumidos"]
    original: dict[str, Decimal] = {}
    for r in range(2, 201):
        item = _id(ir.cell(r, 1).value)
        if item:
            original[item] = original.get(item, Decimal(0)) + (_dec(ir.cell(r, 2).value) or Decimal(0))
    deltas: dict[str, Decimal] = {}
    for x in regs:
        if x["ate_corte"] and x["delta"]:
            deltas[x["item"]] = deltas.get(x["item"], Decimal(0)) + x["delta"]
    reconstruidos, divergencias = {}, []
    for r in range(2, 201):
        item = _id(it.cell(r, 1).value)
        if not item or not deltas.get(item):
            continue
        b = _dec(it.cell(r, 2).value)
        orig = original.get(item, Decimal(0))
        vig = orig + deltas[item]
        py = None
        if b is not None and abs(b - vig) <= Decimal("0.005"):
            py = "OK"
        elif b is not None and abs(b - orig) <= Decimal("0.005") and validos:
            py = "RECONSTRUIDO"
        cache = m[f"BG{r}"].value
        if cache == "RECONSTRUIDO" and py == "RECONSTRUIDO":
            reconstruidos[item] = float(vig)
        elif (cache == "RECONSTRUIDO") != (py == "RECONSTRUIDO"):
            divergencias.append(f"E7 item {item}: Excel {cache!r} × Python {py!r}")
    return {"reconstruidos": reconstruidos, "divergencias": divergencias}


def _avaliar_e3(wb, metodo, k, corte, regs) -> dict[str, Any]:
    m = wb["MEMORIA_RESULTADOS"]
    out: dict[str, Any] = {"resolvido": False, "excel": m["BI2"].value is True, "motivo": "", "itens": {}}
    if metodo != "PCs" or not k:
        return out
    c, p, ir = wb["CONTROLE"], wb["parametros"], wb["itens_Remanesc"]
    if str(c["G29"].value or "").strip() == "Sim":
        out["motivo"] = "Fonte temporal comum (CONTROLE!G29) não suportada pela resolução E3."
        return out
    foto, efeito = _data(p.cell(k + 2, 9).value), _data(p.cell(k + 2, 8).value)
    if not (foto and efeito and corte and foto < efeito <= corte):
        out["motivo"] = "Efeito do ciclo vigente não posterior à abertura física ou posterior ao corte."
        return out
    for j in range(1, k):
        ej = _data(p.cell(j + 2, 8).value)
        if ej and ej > foto:
            out["motivo"] = f"Efeito de C{j} posterior à abertura física de C{k}: mais de um VU antes do efeito."
            return out
    itens = [(r, _id(ir.cell(r, 1).value)) for r in range(2, 201) if _id(ir.cell(r, 1).value)]
    if not itens:
        return out
    t49, w49 = m["T49"].value == 1, m["W49"].value == 1
    cee, hist, pos = wb["CICLO_EM_EXECUCAO"], wb["historico_VU"], wb["posicao_contratual"]
    if t49:
        d5 = _data(cee["D5"].value)
        if not (d5 and efeito <= d5):
            out["motivo"] = "Posição do ciclo vigente anterior ao início do efeito."
            return out
    elif any(x["data"] and x["data"] > corte for x in regs):
        out["motivo"] = "Aditivo posterior à data de corte: resolução E3 pela abertura não suportada."
        return out
    for r, item in itens:
        q = _dec(ir[f"{COL_E3}{r}"].value)
        if q is None or q < 0:
            out["motivo"] = f"Consumo antes do efeito não informado para o item {item} (itens_Remanesc!BP{r})."
            return out
    soma_bp = sum((_dec(ir[f"{COL_E3}{r}"].value) or Decimal(0)) for r, _ in itens)
    if soma_bp == 0 and "itens_PC" in wb.sheetnames:
        pc = wb["itens_PC"]
        for r in range(2, 5002):
            d, v = _data(pc.cell(r, 2).value), _dec(pc.cell(r, 4).value)
            if d and v and v > 0 and foto <= d < efeito:
                out["motivo"] = ("Consumo antes do efeito informado como zero, mas há PC anterior ao "
                                 "início do efeito no ciclo vigente: evidências contraditórias.")
                return out
    total_exec, total_ab = Decimal(0), Decimal(0)
    for r, item in itens:
        q = _dec(ir[f"{COL_E3}{r}"].value)
        if q is None or q < 0:
            out["motivo"] = f"Consumo antes do efeito não informado para o item {item} (itens_Remanesc!BP{r})."
            return out
        vup = _dec(hist.cell(r, 2 + k).value)
        if q and vup is None:
            out["motivo"] = f"Item {item} sem VU do ciclo anterior para o consumo antes do efeito."
            return out
        vup = _r2(vup) if vup is not None else Decimal(0)
        if t49 or w49:
            d, e = _dec(cee.cell(r + 11, 4).value), _dec(cee.cell(r + 11, 5).value)
            if d is None or e is None or d < 0 or q > d:
                out["motivo"] = f"Consumo antes do efeito do item {item} excede o consumo medido."
                return out
            total_exec += _r2((d - q) * e) + (_r2(q * vup) if q else 0)
        if not t49:
            a, vuk = _dec(pos.cell(r, 7 + 4 * k).value), _dec(hist.cell(r, 3 + k).value)
            if _id(pos.cell(r, 1).value) != item or a is None or vuk is None or q > a:
                out["motivo"] = f"Consumo antes do efeito do item {item} excede a abertura do ciclo."
                return out
            total_ab += _r2(_r2(vuk) * (a - q)) + (_r2(q * vup) if q else 0)
        out["itens"][item] = float(q)
    out.update(resolvido=True, ramo="posicao" if t49 else "abertura",
               execucao=float(_r2(total_exec)) if (t49 or w49) else None,
               abertura=None if t49 else float(_r2(total_ab)))
    return out


def _avaliar_pe(wb, k, corte) -> dict[str, Any]:
    """Efeito do ciclo vigente posterior ao corte (espelho de BI13/BI14/BI15).

    ``ativo``: único reajuste com efeito após o corte — execução e saldo do ciclo
    vigente aos preços vigentes no corte (VU do ciclo anterior). ``risco``: efeito
    posterior ao corte sem essa valorização demonstrável (outro efeito também
    posterior ao corte ou item sem VU anterior) — o VTA fecha."""
    p, m, ir, hist = wb["parametros"], wb["MEMORIA_RESULTADOS"], wb["itens_Remanesc"], wb["historico_VU"]
    out: dict[str, Any] = {"ativo": False, "risco": False, "sem_vu": 0, "efeito": None, "ciclo": k}
    if not k or not corte or str(p.cell(k + 2, 1).value or "").strip() != "Sim":
        return out
    from _pro_rata_financeiro import efeito_para_saldo
    ef = efeito_para_saldo(wb, k, _data(p.cell(k + 2, 8).value))
    if not ef or ef <= corte:
        return out
    anteriores = (efeito_para_saldo(wb, j, _data(p.cell(j + 2, 8).value)) for j in range(1, k))
    ativo = all(not anterior or anterior <= corte for anterior in anteriores)
    sem_vu = sum(1 for r in range(2, 201)
                 if _id(ir.cell(r, 1).value) and _dec(hist.cell(r, 2 + k).value) is None) if ativo else 0
    out.update(ativo=ativo, risco=(not ativo) or sem_vu > 0, sem_vu=sem_vu, efeito=ef.isoformat())
    return out


def _avaliar_e6_finpc(wb, metodo, corte, regs) -> dict[str, Any]:
    """Espelho de BI16: E6 em Financeiro/PCs cede só sem PC/pagamento que possa conter o item."""
    out: dict[str, Any] = {"resolvido": False, "linhas": {}}
    if metodo not in ("Financeiro", "PCs") or "aditivos" not in wb.sheetnames or not corte:
        return out
    novos = [x for x in regs if x["novo"] and x["ate_corte"] and (x["base"] or 0) > 0]
    if not novos:
        return out
    if metodo == "PCs":
        pc = wb["itens_PC"]
        datas = [d for d in (_data(pc.cell(r, 2).value) for r in range(2, 5002)) if d]
    else:
        fin = wb["financeiro"]
        competencias = [(_data(fin.cell(r, 1).value), fin.cell(r, 3).value) for r in range(2, 74)]
    for x in novos:
        nasc = x["data"]
        if metodo == "PCs":
            exec_ = any(nasc <= d <= corte for d in datas)
        else:
            mes = nasc.replace(day=1)
            exec_ = any(a and mes <= a <= corte and (_dec(v) is None or _dec(v) != 0) for a, v in competencias)
        out["linhas"][x["linha"]] = "BLOQUEIO" if exec_ else "SEM_EXECUCAO_POSTERIOR"
    out["resolvido"] = "BLOQUEIO" not in out["linhas"].values()
    return out


def _avaliar_itens(wb, metodo, corte, regs, validos, pe=None) -> dict[str, Any]:
    """E4 por ciclo e E6 (Itens) — condições e valores esperados de H/J/L/N."""
    p, m, it = wb["parametros"], wb["MEMORIA_RESULTADOS"], wb["itens_Consumidos"]
    out: dict[str, Any] = {"e4": {k: False for k in range(1, 5)}, "e6": False, "divergencias": [], "pe": {},
                           "base": {}}
    if metodo != "Itens":
        return out
    linhas = [r for r in range(2, 201) if _id(it.cell(r, 1).value)]
    u = {kk: _dec(it.cell(kk + 2, 21).value) for kk in range(5)}  # U2:U6
    sem_ajustes = (_dec(m["AL2"].value) or 0) == 0 and not any(
        str(it.cell(r, 33).value or "").upper().startswith(("AJUSTE", "REVISAR")) for r in range(2, 7))
    for k in range(1, 5):
        h, ini = _data(p.cell(k + 2, 8).value), _data(p.cell(k + 2, 3).value)
        ok = bool(str(p.cell(k + 2, 1).value or "").strip() == "Sim" and h and ini and corte
                  and ini < h <= corte and u[k - 1] is not None and u[k] is not None and linhas
                  and sem_ajustes
                  and all(not _data(p.cell(j + 2, 8).value) or _data(p.cell(j + 2, 8).value) <= ini
                          for j in range(1, k)))
        if ok:
            col_a, col_q = COL_ANTES[k], COL_QTD[k]
            for r in range(2, 201):
                a = it[f"{col_a}{r}"].value
                if r not in linhas:
                    ok = ok and a in (None, "")
                    continue
                av, qv = _dec(a), _dec(it[f"{col_q}{r}"].value) or Decimal(0)
                ok = ok and av is not None and Decimal(0) <= av <= qv
        pe_k = bool(pe and pe.get("ativo") and pe.get("ciclo") == k)
        out["e4"][k] = bool(ok) or pe_k
        out.setdefault("pe", {})[k] = pe_k
    novos = [x for x in regs if x["novo"] and x["ate_corte"] and (x["base"] or 0) > 0]
    e6_ok = bool(novos) and m["BB2"].value == 1 and sem_ajustes and validos and not any(
        str(it.cell(r, 26).value or "").startswith("Pago") for r in range(2, 7))
    base: dict[str, int] = {}
    if novos:
        for r in linhas:
            item = _id(it.cell(r, 1).value)
            regs_novo = [x for x in regs if x["item"] == item and x["novo"]]
            if len(regs_novo) > 1 or (regs_novo and regs_novo[0]["base"] is None):
                e6_ok = False
                continue
            b = regs_novo[0]["base"] if regs_novo else 0
            base[item] = b
            if any((_dec(it[f"{COL_QTD[kk]}{r}"].value) or 0) != 0 for kk in range(b)):
                e6_ok = False
    out["e6"], out["base"] = bool(e6_ok), base
    for k in range(1, 5):
        if (m[f"BI{5 + k}"].value is True) != out["e4"][k]:
            out["divergencias"].append(f"E4 C{k}: Excel {m[f'BI{5 + k}'].value!r} × Python {out['e4'][k]!r}")
    if (m["BI4"].value is True) != out["e6"]:
        out["divergencias"].append(f"E6 Itens: Excel {m['BI4'].value!r} × Python {out['e6']!r}")
    if out["divergencias"]:
        return out
    for r in linhas:
        item = _id(it.cell(r, 1).value)
        c = _dec(it.cell(r, 3).value)
        b = base.get(item, 0) if out["e6"] else None
        for k, col in COL_VAL.items():
            if not (out["e4"][k] or out["e6"]):
                continue
            q = _dec(it[f"{COL_QTD[k]}{r}"].value)
            cache = it[f"{col}{r}"].value
            if q is None or c is None or u[k] is None:
                if cache not in (None, ""):
                    out["divergencias"].append(f"itens_Consumidos!{col}{r}: valor sem quantidade")
                continue
            if out["pe"].get(k):
                pre = q  # efeito posterior ao corte: todo o consumo do ciclo antes do efeito
            else:
                pre = (_dec(it[f"{COL_ANTES[k]}{r}"].value) or Decimal(0)) if out["e4"][k] else Decimal(0)
            ub = u[b] if b is not None else Decimal(1)
            up = u[max(k - 1, b)] if b is not None else u[k - 1]
            esp = _r2((q - pre) * c * u[k] / ub) + (_r2(pre * c * up / ub) if pre else 0)
            v = _dec(cache)
            if v is None or abs(v - esp) > TOL:
                out["divergencias"].append(f"itens_Consumidos!{col}{r}: Excel {cache!r} × Python {esp}")
    return out


def avaliar_resolucoes(wb) -> dict[str, Any]:
    """Espelho independente da camada 12.36 (inativo quando não instalada)."""
    vazio = {"instalado": False, "e3": {"resolvido": False}, "e4": {}, "e6_itens": False,
             "e7": {"reconstruidos": {}}, "divergencias": [], "alertas": []}
    nomes = ("CONTROLE", "parametros", "MEMORIA_RESULTADOS", "itens_Remanesc", "itens_Consumidos",
             "CICLO_EM_EXECUCAO", "historico_VU", "posicao_contratual")
    if not all(n in wb.sheetnames for n in nomes) or wb["MEMORIA_RESULTADOS"]["BI1"].value != MARCADOR:
        return vazio
    c, m = wb["CONTROLE"], wb["MEMORIA_RESULTADOS"]
    if str(c["G17"].value or "").strip() == MODO_INCREMENTAL or m["B25"].value not in (None, ""):
        return dict(vazio, instalado=True)
    metodo = _metodo(c["B1"].value)
    k = _ciclo(c["B2"].value)
    k = k if k and k >= 1 else None
    corte = _data(c["B3"].value)
    regs, validos = _aditivos(wb, corte)
    e7 = _avaliar_e7(wb, regs, validos)
    e3 = _avaliar_e3(wb, metodo, k, corte, regs)
    pe = _avaliar_pe(wb, k, corte)
    e6_finpc = _avaliar_e6_finpc(wb, metodo, corte, regs)
    itens = _avaliar_itens(wb, metodo, corte, regs, validos, pe)
    divergencias = list(e7["divergencias"]) + list(itens["divergencias"])
    if metodo in ("Financeiro", "PCs") and (m["BI16"].value is True) != e6_finpc["resolvido"]:
        divergencias.append(f"E6 Financeiro/PCs (BI16): Excel {m['BI16'].value!r} × Python "
                            f"{e6_finpc['resolvido']!r} {e6_finpc['linhas']}")
    for chave, cel in (("ativo", "BI13"), ("risco", "BI14")):
        if (m[cel].value is True) != pe[chave]:
            divergencias.append(f"Efeito posterior ao corte ({cel}): Excel {m[cel].value!r} × Python {pe[chave]!r}")
    if metodo == "PCs" and e3["excel"] != e3["resolvido"]:
        divergencias.append(f"E3: Excel {m['BI2'].value!r} × Python {e3['resolvido']!r}"
                            + (f" ({e3['motivo']})" if e3.get("motivo") else ""))
    elif e3["resolvido"]:
        for chave, cel in (("execucao", "BI10"), ("abertura", "BI11")):
            esperado = e3.get(chave)
            if esperado is None:
                continue
            v = _dec(m[cel].value)
            if v is None or abs(v - Decimal(str(esperado))) > TOL:
                divergencias.append(f"E3 {chave}: Excel {m[cel].value!r} × Python {esperado}")
    alertas = []
    if not divergencias:
        if pe["ativo"] and not pe["risco"]:
            alertas.append(f"Efeito financeiro de C{k} posterior ao corte (início {pe['efeito']}): execução "
                           f"e saldo do ciclo vigente valorizados pelos preços vigentes no corte (VU de "
                           f"C{k - 1}); o reajuste de C{k} não foi antecipado.")
        if e6_finpc["resolvido"]:
            alertas.append("E6 resolvida (Financeiro/PCs): nenhum PC/pagamento entre o nascimento do "
                           "item novo e o corte pode conter o item; o saldo do item é valorado pela "
                           "base informada, sem rateio.")
        if e3["resolvido"]:
            alertas.append("E3 resolvida: o consumo do ciclo vigente anterior ao início do efeito foi "
                           "valorizado pelo VU do ciclo anterior (itens_Remanesc!BP).")
        if any(itens["e4"].values()):
            ciclos = ", ".join(f"C{k}" for k, v in itens["e4"].items() if v)
            alertas.append(f"E4 resolvida ({ciclos}): o consumo anterior ao efeito recebeu o fator "
                           "anterior adquirido (itens_Consumidos!AQ:AT).")
        if itens["e6"]:
            alertas.append("E6 resolvida (Itens): novo item com VU já reajustado recebe somente os "
                           "fatores posteriores à base econômica.")
        if e7["reconstruidos"]:
            alertas.append("E7: quantidade contratada vigente reconstruída (original + acréscimos − "
                           "supressões até o corte) para " + ", ".join(sorted(e7["reconstruidos"])) + ".")
    return {"instalado": True, "metodo": metodo, "e3": e3, "e4": itens["e4"], "e6_itens": itens["e6"],
            "e7": e7, "pe": pe, "e6_finpc": e6_finpc["resolvido"], "divergencias": divergencias,
            "alertas": alertas}


def ciclo_do_preco_no_corte(leitura: dict[str, Any] | None, vigente: str) -> str:
    """Ciclo cujo VU vigora na data de corte (Python): o vigente, salvo efeito
    financeiro posterior ao corte comprovado (Excel = Python), quando vale o VU do
    ciclo anterior — o reajuste futuro não é antecipado na execução nem no saldo."""
    res = (leitura or {}).get("travas_temporais_1236") or {}
    pe = res.get("pe") or {}
    v = str(vigente or "").strip().upper()
    if (res.get("instalado") and not res.get("divergencias") and pe.get("ativo") and not pe.get("risco")
            and len(v) == 2 and v[0] == "C" and v[1] in "1234" and pe.get("ciclo") == int(v[1])):
        return f"C{int(v[1]) - 1}"
    return v


def aplicar_qtd_vigente(itens_consumidos: dict[str, Any], resolucoes: dict[str, Any]) -> None:
    """Leitor Python: QTD_CONTRATADA reconstruída (E7) para todos os consumidores."""
    rec = ((resolucoes or {}).get("e7") or {}).get("reconstruidos") or {}
    if not rec or (resolucoes or {}).get("divergencias"):
        return
    for item in (itens_consumidos or {}).get("itens") or []:
        chave = _id(item.get("item"))
        if chave in rec:
            item["qtd_contratada_informada"] = item.get("qtd_contratada")
            item["qtd_contratada"] = rec[chave]
            item["qtd_contratada_reconstruida_e7"] = True
