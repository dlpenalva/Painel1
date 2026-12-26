"""Continuidade econômica dos reajustes formalizados — Cl8us 12.44 / Coleta 12.25.

Novo VTA = último VTA formalizado - ajuste histórico AUTORIZADO
         + impacto exclusivo dos reajustes em apuração + movimentos não incorporados.

MEMORIA_RESULTADOS!CN guarda as conclusões do Excel; ``avaliar`` refaz cada uma a partir
das entradas. As duas precisam coincidir. Coletas sem o marcador CN1 seguem as regras com
que foram geradas: nada é presumido sobre perguntas que não existiam.
"""
from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

MODO = "Último VTA formalizado"
MARCA = "CONTINUIDADE_1225"
CENTAVO, MEIO = Decimal("0.01"), Decimal("0.005")
CICLOS_G15 = ("Nenhum", "C1", "C2", "C3", "C4")
RESPOSTAS = {"Sim": "SIM", "Não": "NAO", "Não sei": "NAO_SEI"}
ABERTURA = "EGIK"              # itens_Remanesc: remanescente na abertura de C1 a C4
PRECOS = "CDEFG"               # historico_VU: VU de C0 a C4
IMPACTOS = ("AU", "AV", "AW")  # MEMORIA_RESULTADOS: impacto por item de C1 a C3
COL_VU, COL_DIF = "BQ", "BR"   # itens_Remanesc: VU anterior formalizado; diferença (oculta)
COL_INCORPORADO = "Q"          # aditivos: já incluído no último VTA formalizado?

PERGUNTA = ("O último VTA formalizado inclui reajuste sobre parcelas executadas antes das "
            "respectivas datas de efeito (por exemplo, reajustou o C0)?")
BOX = {
    "NAO": "Prossiga com o preenchimento do reajuste atual. As informações anteriores serão "
           "verificadas conforme os dados disponíveis.",
    "SIM": "Para apurar o ajuste histórico, informe os quantitativos remanescentes dos ciclos "
           "afetados e os demais dados necessários à recomposição.",
    "NAO_SEI": "Consulte a última apostila e sua memória de cálculo. Verifique se o reajuste foi "
               "aplicado sobre o valor integral do contrato, inclusive sobre parcelas executadas "
               "antes das datas de efeito.",
    "": "Selecione uma opção para verificar a metodologia utilizada no último reajuste formalizado.",
}
DISPENSADA = "Pergunta dispensada: não há reajuste anterior formalizado na base informada."
FORA_DO_MODO = "Responda somente quando usar o último VTA formalizado (linha 17)."
CONFIRMADO = "A recomposição dos ciclos anteriores confirma o último VTA formalizado."
INSUFICIENTES = (
    "INFORMAÇÕES INSUFICIENTES PARA APURAR O AJUSTE HISTÓRICO. Foi indicada a aplicação de reajuste "
    "sobre parcelas anteriormente executadas. O último VTA formalizado, isoladamente, não permite "
    "quantificar a diferença. Complemente as informações dos ciclos afetados.")

# Condições do ajuste histórico; não são novas classificações do VTA.
ESTADOS_OK = ("NAO_APLICAVEL", "CONFERIDO", "ARREDONDAMENTO", "SEM_INDICIO", "AUTORIZADO")
QUANTIFICADOS = ("PROPOSTO", "CONTRADICAO", "AUTORIZADO")
MOTIVOS = {
    "SEM_RESPOSTA": "Responda em CONTROLE G11 se o último VTA formalizado inclui reajuste sobre parcelas "
                    "executadas antes das datas de efeito.",
    "INSUFICIENTE": INSUFICIENTES,
    "INDICIO": "O último VTA formalizado coincide com o valor integral do contrato multiplicado pelo reajuste "
               "acumulado. É indício, não prova, de reajuste sobre parcelas já executadas. Informe os "
               "remanescentes dos ciclos já reajustados em itens_Remanesc para confirmar ou afastar.",
    "NAO_SEI": "A metodologia do último reajuste formalizado não foi identificada. Consulte a última apostila ou "
               "informe os remanescentes dos ciclos já reajustados em itens_Remanesc.",
    "PROPOSTO": "Há ajuste histórico proposto e ainda não autorizado. Ele não foi deduzido do VTA. Para deduzir, "
                "registre em CONTROLE B18 o valor autorizado e em B19 o documento da autorização.",
    "CONTRADICAO": "O ajuste histórico foi calculado, mas as datas dos remanescentes ou os pagamentos dos ciclos "
                   "anteriores não confirmam as quantidades. Resolva a diferença antes da autorização.",
    "SINAL_OPOSTO": "A recomposição dos ciclos anteriores supera o último VTA formalizado. A diferença não é "
                    "aumento autorizado do contrato. Confira remanescentes, preços e aditivos.",
    "ADITIVO_PENDENTE": "Há aditivo ainda não incluído no último VTA formalizado e CONTROLE G19 está zerado. Informe "
                        "o valor em G19 ou, se já estiver incluído, marque Sim na coluna Q da aba aditivos.",
    "ADITIVO_PRECO": "Há aditivo já incluído no último VTA, posterior ao início do reajuste em apuração. A quantidade "
                     "acrescida ou suprimida também muda de preço: some a diferença em CONTROLE G19 ou informe a "
                     "quantidade elegível em itens_Remanesc BJ.",
    "CICLOS": "A quantidade de um ciclo supera a do ciclo anterior sem acréscimo registrado que a explique. "
              "Confira os remanescentes dos ciclos em apuração.",
    "PRECO": "O VU anterior formalizado (itens_Remanesc, coluna BQ) tem valor inválido ou não se aplica, porque não "
             "há reajuste anterior formalizado. Corrija ou apague o preenchimento.",
    "REVISAR": "As conferências de continuidade dos reajustes não coincidem entre o Excel e o Cl8us.",
}
ROTULO_VARIACAO = "Variação líquida sobre o último VTA formalizado"
_ULTIMO = "Último valor contratual formalizado"
_M, _P, _IR, _C = "MEMORIA_RESULTADOS!", "parametros!", "itens_Remanesc!", "CONTROLE!"
_IDS = "itens_Remanesc!$A$2:$A$200"
_N = f'COUNTIF({_IDS},"<>")'


def _faixa(aba, col, fim=200):
    return f"{aba}!${col}$2:${col}${fim}"


def _t(texto):
    """Literal do Excel dividido para respeitar o limite de 255 caracteres."""
    partes = [texto[i:i + 240] for i in range(0, len(texto), 240)]
    return "&".join('"' + p.replace('"', '""') + '"' for p in partes)


def _moeda(x):
    return f'"R$ "&FIXED({x},2)'  # segue o idioma do Excel; TEXT dependeria dele


def tem_continuidade(wb) -> bool:
    return "MEMORIA_RESULTADOS" in wb.sheetnames and wb["MEMORIA_RESULTADOS"]["CN1"].value == MARCA


# ------------------------------------------------------------------ fórmulas do Excel

def _apurado(j):
    """Ciclo j em apuração com efeito econômico (precluso, com 0%, não conta)."""
    return f'$T$20>={j},{_P}$A${j + 2}="Sim",N({_P}$E${j + 2})<>0'


def _anterior(j):
    """Ciclo j já reajustado antes do primeiro ciclo em apuração."""
    return f"$CN$2>{j},N({_P}$E${j + 2})<>0"


def _aditivos_base(incluidos):
    a, b, q = (_faixa("aditivos", c) for c in ("A", "B", COL_INCORPORADO))
    declarado, sinal = ("Sim", "<=") if incluidos else ("Não", ">")
    return (f'({a}<>"")*((({q}="{declarado}")+({q}="")*({b}{sinal}{_C}$G$14))>0)*({b}<={_C}$B$3)')


def _impacto_nos_aditivos(j):
    """Variação de preço de C{j} sobre aditivos já na base e posteriores ao efeito de C{j}."""
    a, b, n, q = (_faixa("aditivos", c) for c in ("A", "B", "N", COL_INCORPORADO))
    apos = f'{b},">"&{_P}$H${j + 2}'
    qtd = (f'SUMIFS({n},{a},{_IDS},{apos},{b},"<="&{_C}$G$14,{q},"")'
           f'+SUMIFS({n},{a},{_IDS},{apos},{b},"<="&{_C}$B$3,{q},"Sim")')
    # BJ já traz a quantidade elegível inteira do ciclo vigente.
    livre = f'1-($T$20={j})*({_faixa("itens_Remanesc", "BJ")}<>"")'
    novo, antes = _faixa("historico_VU", PRECOS[j]), _faixa("historico_VU", PRECOS[j - 1])
    return (f"IF(AND({_apurado(j)}),SUMPRODUCT({qtd},{livre},{novo})"
            f"-SUMPRODUCT({qtd},{livre},{antes}),0)")


def _supera(j, m):
    """Quantidade de C{m} maior que a de C{j} mais os acréscimos registrados entre os efeitos."""
    a, b, n = (_faixa("aditivos", c) for c in "ABN")
    depois = (f'CHOOSE(IF($T$20={m},1,2),{_faixa("itens_Remanesc", "BK")},'
              f'{_faixa("itens_Remanesc", ABERTURA[m - 1])})')
    acrescimos = f'SUMIFS({n},{a},{_IDS},{n},">0",{b},">"&{_P}$H${j + 2},{b},"<="&{_P}$H${m + 2})'
    aplica = f'{_apurado(j)},$T$20>={m},OR($T$20={m},AND({_apurado(m)}))'
    return (f'IF(AND({aplica}),SUMPRODUCT(({_IDS}<>"")*ISNUMBER({depois})*({depois}>'
            f'ROUND({_faixa("itens_Remanesc", ABERTURA[j - 1])}+{acrescimos},10)))>0,FALSE)')


def formulas_memoria() -> dict[int, tuple[str, str]]:
    f = {}
    n = "$T$20"
    k0 = n
    for j in range(4, 0, -1):
        k0 = f"IF(AND({_apurado(j)}),{j},{k0})"
    f[1] = ("Marcador", MARCA)
    f[2] = ("Primeiro ciclo em apuração", f'=IF(ISNUMBER({n}),{k0},"")')
    f[3] = ("Último ciclo incorporado (CONTROLE G15)",
            f'=IF({_C}$G$15="Nenhum",0,IFERROR(MATCH({_C}$G$15,{{"C1","C2","C3","C4"}},0),""))')
    ciclo = f"(ROW({_P}$E$3:$E$6)-2)"
    com_pct = f"ISNUMBER({_P}$E$3:$E$6)*({_P}$E$3:$E$6<>0)"

    def completo_apos(k):
        return f'SUMPRODUCT(({ciclo}>{k})*({ciclo}<={n})*({_P}$A$3:$A$6<>"Sim")*{com_pct})=0'
    f[4] = ("Abrangência do último VTA compatível com a apuração",
            f'=IFERROR(IF({_C}$G$15="Sim",{completo_apos("($CN$2-1)")},IF(ISNUMBER($CN$3),'
            f'AND(SUMPRODUCT(({ciclo}<=$CN$3)*({_P}$A$3:$A$6="Sim")*{com_pct})=0,'
            f'{completo_apos("$CN$3")}),FALSE)),FALSE)')
    f[5] = ("Impacto dos ciclos em apuração anteriores ao vigente",
            "=IF($CN$6=TRUE,ROUND(" + "+".join(
                f"IF(AND({n}>{j},{_apurado(j)}),N($CN${6 + j}),0)" for j in (1, 2, 3)) + ',2),"")')
    f[6] = ("Ciclos em apuração com quantidades e datas comprovadas",
            f'=IFERROR(AND({_P}$A$2<>"Sim",SUMPRODUCT(({ciclo}>{n})*({_P}$A$3:$A$6="Sim"))=0,' + ",".join(
                f"IF(AND({n}>{j},{_apurado(j)}),AND(ISNUMBER($CN${6 + j}),$CN${9 + j}=TRUE),TRUE)"
                for j in (1, 2, 3)) + "),FALSE)")
    for j, col in enumerate(IMPACTOS, 1):
        faixa = f"${col}$2:${col}$200"
        f[6 + j] = (f"Impacto de C{j} pelas quantidades da abertura",
                    f'=IF(AND({_N}>0,COUNT({faixa})={_N}),ROUND(SUM({faixa}),2),"")')
        h, i = f"{_P}$H${j + 2}", f"{_P}$I${j + 2}"
        f[9 + j] = (f"Quantidade de C{j} comprovada na data do efeito",
                    f'=IFERROR(AND(ISNUMBER({h}),ISNUMBER({i}),{h}<={_C}$B$3,{i}<={_C}$B$3,'
                    f'OR({i}={h},{_C}$G$18="Abertura"),COUNTIFS({_faixa("aditivos", "C")},"C{j}",'
                    f'{_faixa("aditivos", "B")},"<="&MAX({h},{i}))=0),FALSE)')
    f[13] = ("Pergunta sobre a metodologia anterior aplicável",
             f'=IFERROR(AND({_C}$G$17="{MODO}",{_C}$G$7="Sim",{_C}$G$15<>"Nenhum",'
             f'SUMPRODUCT(({ciclo}<$CN$2)*{com_pct})>0),FALSE)')
    f[14] = ("Resposta (CONTROLE G11)",
             f'=IF({_C}$G$11="Sim","SIM",IF({_C}$G$11="Não","NAO",IF({_C}$G$11="Não sei","NAO_SEI","")))')
    completo = ",".join(f"IF(AND({_anterior(j)}),ISNUMBER($CN${6 + j}),TRUE)" for j in (1, 2, 3))
    soma = "+".join(f"IF(AND({_anterior(j)}),N($CN${6 + j}),0)" for j in (1, 2, 3))
    com_valor = (f'SUMPRODUCT(({_IDS}<>"")*(1-ISNUMBER({_faixa("itens_Remanesc", "D")}))*'
                 f'(COUNTIFS({_faixa("aditivos", "A")},{_IDS},{_faixa("aditivos", "D")},"*novo*")=0))=0')
    incluidos = _aditivos_base(True)
    f[15] = ("Valor histórico recomposto",
             f'=IFERROR(IF(AND($CN$13=TRUE,ISNUMBER($B$20),$T$48=0,{com_valor},{completo}),'
             f'ROUND($B$20+{soma}+SUMPRODUCT({incluidos},{_faixa("aditivos", "L")}),2),""),"")')
    f[16] = ("Diferença do último VTA para o recomposto",
             f'=IF(ISNUMBER($CN$15),ROUND({_C}$G$8-$CN$15,2),"")')
    f[17] = ("Maior efeito do arredondamento do preço (meio centavo por unidade)",
             "=ROUND(0.005*MAX(0," + ",".join(
                 f'IF(AND({_anterior(j)}),SUM({_faixa("itens_Remanesc", ABERTURA[j - 1])}),0)' for j in (1, 2, 3))
             + "),2)")
    base = f'($B$20+SUMPRODUCT({incluidos},{_faixa("aditivos", "K")}))'
    fator = f"INDEX({_P}$F$2:$F$6,$CN$2)"
    integral = ",".join(_faixa("historico_VU", c) for c in PRECOS[:4])
    iguais = ",".join(f"ABS({_C}$G$8-ROUND({x},2))<=0.005" for x in (
        f"{base}*{fator}", f"{base}*ROUND({fator},4)",
        f'SUMPRODUCT({_faixa("itens_Remanesc", "B")},CHOOSE($CN$2,{integral}))'))
    f[18] = ("Último VTA igual ao contrato inteiro reajustado",
             f"=IFERROR(AND($CN$13=TRUE,OR({iguais})),FALSE)")
    pagos = ",".join(
        f'IF(AND($CN$2>{j},ISNUMBER(RESULTADOS_DETALHE!$D${73 + j})),ABS(ROUND(RESULTADOS_DETALHE!$D${73 + j}'
        f'+SUMIFS(financeiro!$M$2:$M$73,financeiro!$B$2:$B$73,"c{j}")'
        f'+SUMIFS(financeiro!$O$2:$O$73,financeiro!$B$2:$B$73,"c{j}"),2))>$D$4,FALSE)' for j in range(4))
    f[19] = ("Datas ou pagamentos anteriores não confirmam as quantidades",
             "=IFERROR(OR(" + ",".join(f"AND({_anterior(j)},$CN${9 + j}<>TRUE)" for j in (1, 2, 3))
             + f',IF($B$4="Financeiro",OR({pagos}),FALSE)),TRUE)')
    autorizado = f'AND(ISNUMBER({_C}$B$18),ABS(N({_C}$B$18)-$CN$16)<=0.005,TRIM({_C}$B$19)<>"")'
    f[20] = ("Condição do ajuste histórico",
             '=IFERROR(IF($CN$13<>TRUE,"NAO_APLICAVEL",IF($CN$14="","SEM_RESPOSTA",IF(ISNUMBER($CN$16),'
             'IF(ABS($CN$16)<=0.005,"CONFERIDO",IF(AND(ABS($CN$16)<=$CN$17,$CN$14<>"SIM"),"ARREDONDAMENTO",'
             'IF($CN$16<0,"SINAL_OPOSTO",IF($CN$19<>FALSE,"CONTRADICAO",'
             f'IF({autorizado},"AUTORIZADO","PROPOSTO"))))),'
             'IF($CN$14="SIM","INSUFICIENTE",IF($CN$18=TRUE,"INDICIO",'
             'IF($CN$14="NAO","SEM_INDICIO","NAO_SEI")))))),"REVISAR")')
    f[21] = ("Ajuste histórico autorizado e deduzido", '=IF($CN$20="AUTORIZADO",$CN$16,0)')
    fora = _aditivos_base(False)
    f[22] = ("Aditivos ainda não incluídos no último VTA",
             f'=IFERROR(ROUND(SUMPRODUCT({fora},{_faixa("aditivos", "L")}),2),0)')
    f[23] = ("Reajuste em apuração sobre aditivos já incluídos",
             "=IFERROR(ROUND(" + "+".join(_impacto_nos_aditivos(j) for j in range(1, 5)) + ',2),"")')
    sem_valor = f'SUMPRODUCT({fora}*(1-ISNUMBER({_faixa("aditivos", "L")})))>0'
    f[24] = ("Conferência dos aditivos",
             f'=IFERROR(IF(AND(N({_C}$G$19)=0,OR(ABS($CN$22)>0.005,{sem_valor})),"ADITIVO_PENDENTE",'
             f'IF(NOT(ISNUMBER($CN$23)),"REVISAR",IF(AND(ABS($CN$23)>0.005,'
             f'ABS(N({_C}$G$19)-$CN$22-$CN$23)>0.005),"ADITIVO_PRECO",""))),"REVISAR")')
    pares = ",".join(_supera(j, m) for j in (1, 2, 3) for m in range(j + 1, 5))
    f[25] = ("Quantidade cresce entre ciclos sem acréscimo registrado", f"=IFERROR(OR({pares}),TRUE)")
    prontos = ",".join(f'$CN$20="{e}"' for e in ESTADOS_OK)
    f[26] = ("Situação da continuidade",
             f'=IF({_C}$G$17<>"{MODO}","INATIVO",IF($AT$4<>"OK","INDISPONIVEL",IFERROR(IF($CN$34>0,"PRECO",'
             f'IF($CN$25<>FALSE,"CICLOS",IF($CN$24<>"",$CN$24,IF(OR({prontos}),"OK",$CN$20)))),"REVISAR")))')
    f[27] = ("Mostrar o ajuste na composição",
             '=AND($AT$4="OK",OR(' + ",".join(f'$CN$20="{e}"' for e in QUANTIFICADOS) + "))")
    motivos = '""'
    for codigo, texto in MOTIVOS.items():
        motivos = f'IF($CN$26="{codigo}",{_t(texto + " ")},{motivos})'
    ativo = '$CN$26<>"INATIVO"'
    f[28] = ("Aviso em RESULTADOS",
             f'={motivos}&IF(AND({ativo},$CN$20="ARREDONDAMENTO"),"Diferença de arredondamento de "&'
             f'{_moeda("ABS($CN$16)")}&" em relação à recomposição; não altera o VTA. ","")'
             f'&IF(AND({ativo},N($CN$30)>0),"VU anterior formalizado diferente do calculado em "&$CN$30&'
             f'" item(ns): maior diferença unitária de R$ "&ROUND($CN$31,8)&" e efeito de "&{_moeda("$CN$32")}'
             f'&" sobre as quantidades elegíveis. Origem: "&{_C}$G$9&". ","")'
             f'&IF(AND({ativo},ISNUMBER($CN$3),N({_C}$G$14)>N(INDEX({_P}$H$1:$H$6,N($CN$2)+2))),'
             '"O último instrumento é posterior ao início do reajuste em apuração: o cálculo segue o ciclo '
             'declarado em CONTROLE G15. ","")')
    colunas = "&".join(f'IF(AND({_anterior(j)})," C{j} (coluna {ABERTURA[j - 1]})","")' for j in (1, 2, 3))
    f[29] = ("Orientação em CONTROLE",
             f'=IF({_C}$G$17<>"{MODO}","{FORA_DO_MODO}",IF($CN$13<>TRUE,"{DISPENSADA}",'
             f'IF($CN$14="",{_t(BOX[""])},'
             f'IF(OR($CN$20="PROPOSTO",$CN$20="CONTRADICAO"),"Ajuste histórico proposto: "&{_moeda("$CN$16")}&". "&'
             'IF($CN$20="PROPOSTO","Não foi deduzido. Se autorizado, registre o valor em B18 e o documento em B19.",'
             '"Confira datas e pagamentos dos ciclos anteriores antes da autorização."),'
             'IF($CN$20="AUTORIZADO","Ajuste histórico autorizado e deduzido uma única vez: "'
             f'&{_moeda("$CN$16")}&".",IF($CN$20="CONFERIDO","{CONFIRMADO}",'
             f'IF($CN$14="SIM",{_t(BOX["SIM"])},IF($CN$14="NAO",{_t(BOX["NAO"])},{_t(BOX["NAO_SEI"])}))'
             '&IF(OR($CN$20="INSUFICIENTE",$CN$20="INDICIO",$CN$20="NAO_SEI"),'
             f'" Em itens_Remanesc:"&{colunas}&".","")))))))')
    dif = _faixa("itens_Remanesc", COL_DIF)
    f[30] = ("Itens com VU formalizado diferente do calculado", f"=SUMPRODUCT(ISNUMBER({dif})*({dif}<>0))")
    f[31] = ("Maior diferença unitária", f"=MAX(0,MAX({dif}),-MIN({dif}))")
    colunas_qtd = ",".join(_faixa("itens_Remanesc", c) for c in (*ABERTURA, "BK"))
    f[32] = ("Efeito da diferença de preço sobre as quantidades elegíveis",
             f"=IFERROR(ROUND(SUMPRODUCT({dif},CHOOSE(IF($CN$2=$T$20,5,$CN$2),{colunas_qtd})),2),0)")
    f[33] = ("Maior efeito possível da diferença de preço", "=ROUND(SUM($CP$2:$CP$200),2)")
    vu = _faixa("itens_Remanesc", COL_VU)
    f[34] = ("VU formalizado inválido ou sem uso",
             f'=SUMPRODUCT(({vu}<>"")*(1-ISNUMBER({vu})))+COUNTIF({vu},"<=0")+IF(N($CN$2)<2,COUNT({vu}),0)')
    # Parcelas do quadro de RESULTADOS: a aba executiva só espelha, nunca calcula.
    f[35] = ("Último valor formalizado", f"=ROUND(N({_C}$G$8),2)")
    f[36] = ("Ajuste com sinal na composição", "=-N($CN$16)")
    f[37] = ("Valor contratual após o ajuste", "=ROUND($CN$35+$CN$36,2)")
    f[38] = ("Nota da variação líquida",
             '=IF(AND($CN$27=TRUE,ISNUMBER(VTA_FINAL)),"Variação líquida sobre o último valor formalizado: "&'
             f'IF(VTA_FINAL<$CN$35,"-","")&{_moeda("ABS(VTA_FINAL-$CN$35)")}&"."&IF($CN$20="AUTORIZADO",""," Com o ajuste autorizado, o VTA passaria a "&'
             f'{_moeda("VTA_FINAL+$CN$36")}&"."),"")')
    return f


def _qualificar(formula, r):
    """Leva a fórmula de historico_VU para outra aba, qualificando só as referências locais."""
    formula = re.sub(rf"(?<![!:$A-Z])\$A{r}(?!\d)", f"historico_VU!$A{r}", formula)
    return re.sub(r"(?<![!:$A-Z])\$L\$", "historico_VU!$L$", formula)


def _instalar_precos(wb):
    """VU formalizado substitui o preço de partida; os ciclos em apuração partem dele."""
    m, h, ir = wb["MEMORIA_RESULTADOS"], wb["historico_VU"], wb["itens_Remanesc"]
    k0 = f"{_M}$CN$2"
    for r in range(2, 201):
        bq = f"{_IR}${COL_VU}{r}"
        ativo = f'AND({_C}$G$17="{MODO}",ISNUMBER({bq}),N({bq})>0,N({k0})>=2)'
        automaticos = []
        for i in range(1, 5):
            cel = h[f"{PRECOS[i]}{r}"]
            original = cel.value
            if not isinstance(original, str) or not original.startswith("="):
                raise ValueError(f"historico_VU!{cel.coordinate} fora do formato esperado.")
            if i < 4:
                automaticos.append(_qualificar(original[1:], r))
            cel.value = (f'=IF(AND({ativo},{k0}<={i + 1}),IF({k0}={i + 1},{bq},'
                         f'IFERROR(ROUND({bq}*$L${i + 2}/INDEX($L$2:$L$6,{k0}),2),"")),{original[1:]})')
        m[f"CO{r}"] = f'=IF({ativo.replace(_M, "")},IFERROR(CHOOSE($CN$2-1,{",".join(automaticos)}),""),"")'
        ir[f"{COL_DIF}{r}"] = f'=IF(ISNUMBER({_M}$CO{r}),ROUND(${COL_VU}{r}-{_M}$CO{r},10),"")'
        acrescimos = (f'SUMIFS({_faixa("aditivos", "N")},{_faixa("aditivos", "A")},{_IR}$A{r},'
                      f'{_faixa("aditivos", "N")},">0")')
        dif = f"{_IR}${COL_DIF}{r}"
        m[f"CP{r}"] = f'=IF(ISNUMBER({dif}),ROUND(ABS({dif})*(N({_IR}$B{r})+{acrescimos}),2),"")'


def _campos_de_entrada(wb):
    from copy import copy
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
    from openpyxl.worksheet.datavalidation import DataValidation

    def fundo(cor):
        return PatternFill("solid", fgColor=cor, bgColor=cor)
    ambar, azul, borda = "FFF2B8", "25465C", Side(style="thin", color="D7E0E7")
    c, ir, a = wb["CONTROLE"], wb["itens_Remanesc"], wb["aditivos"]

    def lista(ws, ref, opcoes, titulo, texto):
        dv = DataValidation(type="list", formula1=f'"{opcoes}"', allow_blank=True, showErrorMessage=True,
                            showInputMessage=True, errorStyle="stop")
        dv.promptTitle, dv.prompt = titulo, texto
        dv.errorTitle, dv.error = "Opção inválida", "Selecione uma opção da lista ou deixe em branco."
        ws.add_data_validation(dv)
        dv.add(ref)

    # CONTROLE D10:H12: ajuda em uma linha, pergunta e orientação, sem deslocar nada.
    c.unmerge_cells("D10:H12")
    for faixa in ("D10:H10", "D11:F11", "G11:H11", "D12:H12"):
        c.merge_cells(faixa)
    c["D10"] = "Não: usa a base original. Sim: informe o último valor formalizado. Em branco: segue sem comparação."
    c["D11"], c["D12"] = PERGUNTA, f"={_M}$CN$29"
    # O contorno do quadro continua inteiro nas linhas 10 a 12.
    lateral = Side(style="medium", color="1F4E79")
    for linha in (10, 11, 12):
        for col in "DEFGH":
            cel = c[f"{col}{linha}"]
            cel.border = Border(left=lateral if col == "D" else None, right=lateral if col == "H" else None,
                                bottom=borda if linha == 11 else None)
    c["D11"].font = Font(name="Calibri", size=11, color=azul)
    c["D11"].alignment = Alignment(wrap_text=True, vertical="center", indent=1)
    c["G11"].fill = c["H11"].fill = PatternFill("solid", fgColor="FFF4D6")
    c["G11"].protection = Protection(locked=False)
    c["G11"].alignment = Alignment(wrap_text=True, vertical="center", indent=1)
    c["D12"].font = Font(name="Calibri", size=10, color="4A4A4A")
    c["D12"].alignment = Alignment(wrap_text=True, vertical="center", indent=1)
    for linha, altura in ((10, 24), (11, 48), (12, 64)):
        c.row_dimensions[linha].height = altura
    lista(c, "G11", "Sim,Não,Não sei", "Metodologia anterior",
          "Sim: o último reajuste incidiu também sobre o que já havia sido executado. Não: incidiu só a partir de "
          "cada data de efeito. Não sei: consulte a última apostila.")
    # Os destaques leem o texto do próprio box: formatação condicional não referencia outra aba.
    inicio = lambda texto: f'LEFT($D$12,20)="{texto[:20]}"'
    dispensa = f"{inicio(DISPENSADA)},{inicio(FORA_DO_MODO)}"
    c.conditional_formatting.add("G11:H11", FormulaRule(formula=[f"OR({dispensa})"], fill=fundo("EEEEEE")))
    c.conditional_formatting.add("D12:H12", FormulaRule(
        formula=[f'NOT(OR({dispensa},{inicio(CONFIRMADO)},AND({inicio(BOX["NAO"])},'
                 'ISERROR(SEARCH("Em itens_Remanesc:",$D$12)))))'],
        fill=fundo(ambar), font=Font(color="5C4400")))

    # Autorização: só aparece no fluxo excepcional.
    mostrar = f'OR({_M}$CN$20="PROPOSTO",{_M}$CN$20="AUTORIZADO",$B$18<>"",$B$19<>"")'
    c["A18"] = f'=IF({mostrar},"Ajuste histórico autorizado (R$)","")'
    c["A19"] = f'=IF({mostrar},"Documento que autorizou o ajuste","")'
    for linha in (18, 19):
        c[f"A{linha}"].font = Font(name="Calibri", size=10, bold=True, color=azul)
        c[f"B{linha}"].font = Font(name="Calibri", size=10)
        c[f"B{linha}"].protection = Protection(locked=False)
        for col in "AB":
            c[f"{col}{linha}"].alignment = Alignment(wrap_text=True, vertical="center")
    c["B18"].number_format, c["B19"].number_format = '"R$" #,##0.00', "@"
    c.conditional_formatting.add("A18:B19", FormulaRule(
        formula=['$A$18<>""'], fill=fundo(ambar), border=Border(bottom=borda, top=borda, left=borda, right=borda)))
    dv = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True,
                        showErrorMessage=True, showInputMessage=True)
    dv.promptTitle = "Somente com autorização"
    dv.prompt = ("Repita o valor do ajuste proposto somente depois de autorizado pela instância competente. "
                 "O Cl8us calcula e registra; não decide.")
    dv.errorTitle, dv.error = "Valor inválido", "Informe um valor positivo ou deixe em branco."
    c.add_data_validation(dv)
    dv.add("B18")

    # itens_Remanesc: a única coluna de entrada nova, logo após as demais opcionais.
    if any(ir[f"{col}{r}"].value is not None for r in range(1, 201) for col in (COL_VU,)):
        raise ValueError("Coluna do VU anterior formalizado já ocupada.")
    ir[f"{COL_VU}1"], ir[f"{COL_DIF}1"] = "VU ANTERIOR FORMALIZADO (opcional)", "DIFERENÇA DO VU FORMALIZADO"
    ir[f"{COL_VU}1"].font = Font(name="Calibri", bold=True, color=azul)
    ir[f"{COL_VU}1"].alignment = Alignment(wrap_text=True, vertical="center")
    ir[f"{COL_VU}1"].fill = PatternFill("solid", fgColor="DCE8F6")
    ir.column_dimensions[COL_VU].width = 24
    ir.column_dimensions[COL_DIF].hidden = True
    for r in range(2, 201):
        cel = ir[f"{COL_VU}{r}"]
        cel.number_format, cel.protection = "#,##0.00######", Protection(locked=False)
        cel.fill = PatternFill("solid", fgColor="FFF2CC")
    dv = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True,
                        showErrorMessage=True, showInputMessage=True, errorStyle="stop")
    dv.promptTitle = "VU anterior formalizado"
    dv.prompt = ("Só se o preço do instrumento (CONTROLE G9) for diferente do calculado: preço vigente antes do "
                 "primeiro ciclo em apuração. Não informe preço estimado.")
    dv.errorTitle, dv.error = "Preço inválido", "Informe um preço positivo ou deixe em branco."
    ir.add_data_validation(dv)
    dv.add(f"{COL_VU}2:{COL_VU}200")
    ir.conditional_formatting.add(f"{COL_VU}2:{COL_VU}200", FormulaRule(
        formula=[f"AND(ISNUMBER(${COL_DIF}2),${COL_DIF}2<>0)"], fill=fundo("FFD98A"),
        font=Font(bold=True, color="5C4400")))

    # aditivos: demonstração expressa da incorporação, que a data sozinha não prova.
    q = COL_INCORPORADO
    if any(a[f"{q}{r}"].value is not None for r in range(1, 201)):
        raise ValueError("Coluna de incorporação dos aditivos já ocupada.")
    a[f"{q}1"] = "Já incluído no último VTA formalizado? (opcional)"
    a[f"{q}1"]._style = copy(a["M1"]._style)
    a.column_dimensions[q].width = 22
    for r in range(2, 201):
        a[f"{q}{r}"]._style = copy(a[f"M{r}"]._style)
        a[f"{q}{r}"].protection = Protection(locked=False)
    lista(a, f"{q}2:{q}200", "Sim,Não", "Último VTA formalizado",
          "Só quando a base for o último VTA. Sim: o valor já está no último VTA. Não: ainda não está. "
          "Em branco: o Cl8us compara as datas e avisa se houver dúvida.")


def _composicao(wb):
    """RESULTADOS 17-22: com ajuste histórico, a composição ganha as parcelas próprias."""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font, PatternFill

    d, s = wb["RESULTADOS_DETALHE"], wb["RESULTADOS"]
    for cel, antigo, novo in (
            ("B83", "ROUND(CONTROLE!$G$8,2)", f"ROUND(CONTROLE!$G$8-{_M}$CN$21,2)"),
            ("A83", '"Último VTA formalizado"',
             f'IF({_M}$CN$21<>0,"Último VTA formalizado, após ajuste autorizado","Último VTA formalizado")'),
            ("B84", "ROUND(SUM(itens_Remanesc!$BL$2:$BL$200),2)",
             f"ROUND(SUM(itens_Remanesc!$BL$2:$BL$200)+N({_M}$CN$5),2)")):
        if str(d[cel].value).count(antigo) != 1:
            raise ValueError(f"RESULTADOS_DETALHE!{cel} fora do formato esperado.")
        d[cel].value = d[cel].value.replace(antigo, novo)
    x, ok = f"{_M}$CN$27=TRUE", f'{_M}$CN$20="AUTORIZADO"'
    linhas = {
        17: (f'"{_ULTIMO}"', f"{_M}$CN$35", '"Instrumento: "&CONTROLE!$G$9&"."'),
        18: (f'IF({ok},"(-) Ajuste decorrente da metodologia anterior","Ajuste histórico proposto (não deduzido)")',
             f"{_M}$CN$36", f'IF({ok},"Autorizado em: "&CONTROLE!$B$19&". Deduzido uma única vez.",'
             '"Proposta para análise. Só é deduzida depois de autorizada e registrada em CONTROLE B18 e B19.")'),
        19: (f'IF({ok},"(=) Valor contratual após ajuste","Valor contratual após ajuste, se autorizado")',
             f"{_M}$CN$37", '"Valor recomposto dos reajustes anteriores, em base comparável."'),
        20: ('"(+) Impacto dos reajustes em apuração"', "RESULTADOS_DETALHE!$B$84",
             '"Somente os reajustes desta apuração. Não incide sobre a diferença histórica."'),
        21: ('"(+/-) Alterações contratuais não incorporadas"', "RESULTADOS_DETALHE!$B$85",
             '"Valor líquido informado em CONTROLE G19."'),
        22: (f'IF({_M}$CH$5="OFICIAL","(=) VTA Oficial",IF({ok},"(=) VTA preliminar, não validado",'
             '"(=) VTA preliminar, sem o ajuste proposto"))', "VTA_FINAL", f"{_M}$CN$38"),
    }
    for r, textos in linhas.items():
        for col, novo in zip("BCD", textos):
            cel = s[f"{col}{r}"]
            antigo = cel.value
            antigo = antigo[1:] if isinstance(antigo, str) and antigo.startswith("=") else f'"{antigo or ""}"'
            cel.value = f"=IF({x},{novo},{antigo})"
    prioridade = 1 + max((g.priority or 0 for cf in s.conditional_formatting for g in cf.rules), default=0)
    for i, (faixa, cor, letra, negrito) in enumerate((
            ("B18:G19", "FFE9A8", "5C4400", True), ("B20:G20", "FFFFFF", "163A48", False),
            ("B22:G22", "DCE8F0", "163A48", True))):
        regra = FormulaRule(formula=[f'$B$17="{_ULTIMO}"'], fill=PatternFill("solid", fgColor=cor, bgColor=cor),
                            font=Font(color=letra, bold=negrito))
        regra.priority = prioridade + i
        s.conditional_formatting.add(faixa, regra)
    # A diferença total mistura reajuste, ajuste e aditivos: é variação, não impacto.
    if s["B113"].value != "Impacto sobre o último VTA formalizado":
        raise ValueError("RESULTADOS!B113 fora do formato esperado.")
    s["B113"] = ROTULO_VARIACAO


def _situacao_do_painel(wb) -> None:
    """Ressalva de continuidade não convive com "VALIDADO": o painel mostra CONFERIR."""
    cel = wb["RESULTADOS_DETALHE"]["B3"]
    if str(cel.value).count('"VALIDADO"') != 1:
        raise ValueError("RESULTADOS_DETALHE!B3 fora do formato esperado.")
    # Com reajuste anterior formalizado, a comparação por preços originais não se aplica. Ela só é
    # dispensada quando a posição física por item (CH6) e o pago x físico (W52) já conferiram.
    falta = 'COUNTIF($E$73:$E$77,"BASE INSUFICIENTE")>0'
    if cel.value.count(falta) != 1:
        raise ValueError("RESULTADOS_DETALHE!B3 fora do formato esperado.")
    cel.value = cel.value.replace(falta, (
        f'AND({falta},NOT(AND({_M}$CN$26="OK",N({_M}$CN$2)>=2,{_M}$CH$6="OK",'
        f'LEFT({_M}$W$52,23)="VALORES CORRESPONDENTES")))'))
    livre = ",".join(f'{_M}$CN$26="{e}"' for e in ("OK", "INATIVO", "INDISPONIVEL"))
    cel.value = cel.value.replace('"VALIDADO"', f'IF(OR({livre}),"VALIDADO","CONFERIR")')


def _arredondamento_de_precos(wb) -> None:
    """W52, só com o último VTA: pagar o percentual sobre o total e reajustar cada VU a duas casas
    difere em até R$ 0,005 por unidade consumida no ciclo. Acima disso continua divergência."""
    cel = wb["MEMORIA_RESULTADOS"]["W52"]
    fim = '"REVISE — DECOMPOSICOES DO VTA DIVERGENTES"'
    if str(cel.value).count(fim) != 1:
        raise ValueError("MEMORIA_RESULTADOS!W52 fora do formato esperado.")
    cel.value = cel.value.replace(fim, (
        'IF(AND($BF$8="INCREMENTAL",$AT$4="OK",ABS(N($W$51))<=ROUND(0.005*MAX(0,'
        'SUM(itens_Remanesc!$BK$2:$BK$200)-SUM(INDIRECT("CICLO_EM_EXECUCAO!C13:C211"))),2)),'
        f'"VALORES CORRESPONDENTES, SALVO ARREDONDAMENTO DOS PRECOS UNITARIOS",{fim})'))


def _retroativo_itens(wb) -> None:
    """Itens: o consumo está ao último preço formalizado, como em Financeiro e PCs.

    Com um só ciclo em apuração, o fator acumulado da apuração é o do próprio ciclo.
    """
    ic, m = wb["itens_Consumidos"], wb["MEMORIA_RESULTADOS"]
    for r in range(2, 7):
        esperado = f'=IF(ISNUMBER(parametros!$D{r + 9}),parametros!$D{r + 9},"")'
        if ic[f"AD{r}"].value != esperado:
            raise ValueError("itens_Consumidos!AD fora do formato esperado.")
        ic[f"AD{r}"] = (f'=IF(CONTROLE!$G$17="{MODO}",IF(AND(ISNUMBER(parametros!$D{r + 9}),'
                        f'ISNUMBER(parametros!$E{r + 9})),parametros!$E{r + 9},""),{esperado[1:]})')
    for j in range(1, 5):
        formula, fator = m[f"D{10 + j}"].value, f"parametros!$D{11 + j}"
        if formula.count(fator) != 6:
            raise ValueError("Retroativo de Itens fora do formato esperado.")
        m[f"D{10 + j}"] = formula.replace(fator, f"itens_Consumidos!$AD${j + 2}")


def instalar(wb) -> None:
    from openpyxl.styles import Protection
    m = wb["MEMORIA_RESULTADOS"]
    novas = ("CM", "CN", "CO", "CP")
    if any(m[f"{c}{r}"].value is not None for c in novas for r in range(1, 201)):
        raise ValueError("Memória da continuidade já ocupada.")
    for linha, (rotulo, formula) in formulas_memoria().items():
        m[f"CM{linha}"], m[f"CN{linha}"] = rotulo, formula
        m[f"CN{linha}"].protection = Protection(locked=True)
    m["CO1"], m["CP1"] = "VU_ANTERIOR_CALCULADO", "VU_EFEITO_MAXIMO"
    for c in novas:
        m.column_dimensions[c].hidden = True
    _campos_de_entrada(wb)
    _instalar_precos(wb)
    _composicao(wb)
    _retroativo_itens(wb)
    _arredondamento_de_precos(wb)
    _situacao_do_painel(wb)
    oficial = 'OR($CH$6="INATIVO",$CH$6="OK")'
    if m["CH5"].value.count(oficial) != 1:
        raise ValueError("MEMORIA_RESULTADOS!CH5 fora do formato esperado.")
    m["CH5"] = m["CH5"].value.replace(oficial, oficial + ',OR($CN$26="INATIVO",$CN$26="OK")')
    s = wb["RESULTADOS"]
    s["C13"] = f"={_M}$CN$28&({s['C13'].value[1:]})"


# ------------------------------------------------------------------ conferência independente

def _num(v):
    return Decimal(str(v)) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _data(v):
    return v.date() if isinstance(v, datetime) else v if isinstance(v, date) else None


def _c(v):
    return Decimal(v).quantize(CENTAVO, ROUND_HALF_UP)


def _soma(valores):
    return sum((v or Decimal(0) for v in valores), Decimal(0))


def _pct(p, j):
    return _num(p.cell(j + 2, 5).value) or Decimal(0)


def ciclos_em_apuracao(wb, n) -> list[int]:
    """Ciclos computados com efeito econômico; o vigente sempre integra a apuração."""
    p = wb["parametros"]
    return sorted({j for j in range(1, n + 1) if p.cell(j + 2, 1).value == "Sim" and _pct(p, j)} | {n})


def primeiro_ciclo(wb, n) -> int:
    p = wb["parametros"]
    return next((j for j in ciclos_em_apuracao(wb, n) if _pct(p, j)), n)


def ciclo_declarado(wb) -> int | None:
    v = wb["CONTROLE"]["G15"].value
    return CICLOS_G15.index(v) if v in CICLOS_G15 else None


def abrangencia(wb, n) -> str:
    """Motivo pelo qual a base declarada não combina com a apuração; vazio quando combina."""
    p, k = wb["parametros"], ciclo_declarado(wb)
    if k is None:
        if wb["CONTROLE"]["G15"].value != "Sim":
            return "Informe até qual ciclo o último VTA formalizado já incorpora os reajustes concedidos (CONTROLE G15)."
        k = primeiro_ciclo(wb, n) - 1
    apurados = [j for j in range(1, 5) if p.cell(j + 2, 1).value == "Sim" and _pct(p, j)]
    repetidos = [f"C{j}" for j in apurados if j <= k]
    if repetidos:
        return (f"O último VTA formalizado já incorpora {', '.join(repetidos)}, que também está em apuração. "
                "O reajuste não pode ser contado duas vezes.")
    faltantes = [f"C{j}" for j in range(k + 1, n + 1) if _pct(p, j) and j not in apurados]
    if faltantes:
        return (f"O reajuste de {', '.join(faltantes)} não está no último VTA formalizado nem em apuração. "
                "Inclua o ciclo na apuração ou confira CONTROLE G15.")
    return ""


def _itens(wb):
    ir = wb["itens_Remanesc"]
    return [(r, ir.cell(r, 1).value) for r in range(2, 201) if ir.cell(r, 1).value not in (None, "")]


def _aditivos(wb, corte):
    base, saida = _data(wb["CONTROLE"]["G14"].value), []
    for linha in wb["aditivos"].iter_rows(min_row=2, max_row=200, max_col=17, values_only=True):
        item, quando = linha[0], _data(linha[1])
        if item in (None, "") or quando is None or quando > corte:
            continue
        incluido = linha[16] == "Sim" if linha[16] in ("Sim", "Não") else bool(base and quando <= base)
        saida.append(dict(item=str(item), data=quando, original=_num(linha[10]), valor=_num(linha[11]),
                          delta=_num(linha[13]) or Decimal(0), incluido=incluido))
    return saida


def quantidade_comprovada(wb, j, corte) -> bool:
    """A abertura de Cj vale como quantidade na data do efeito."""
    p = wb["parametros"]
    efeito, foto = _data(p.cell(j + 2, 8).value), _data(p.cell(j + 2, 9).value)
    if not efeito or not foto or max(efeito, foto) > corte:
        return False
    if foto != efeito and wb["CONTROLE"]["G18"].value != "Abertura":
        return False
    return not any(str(c or "").upper() == f"C{j}" and _data(b) and _data(b) <= max(efeito, foto)
                   for b, c in wb["aditivos"].iter_rows(min_row=2, max_row=200, min_col=2, max_col=3, values_only=True))


def parcelas_da_abertura(wb, j) -> list[dict] | None:
    """Parcelas de Cj pela abertura; None quando falta quantidade ou preço de algum item."""
    ir, h, saida = wb["itens_Remanesc"], wb["historico_VU"], []
    for r, item in _itens(wb):
        q = _num(ir.cell(r, 2 * j + 3).value)
        antes, novo = _num(h.cell(r, j + 2).value), _num(h.cell(r, j + 3).value)
        if q == 0:
            antes = novo = Decimal(0)
        if h.cell(r, 1).value != item or None in (q, antes, novo) or min(q, antes, novo) < 0:
            return None
        saida.append(dict(item=item, ciclo=f"C{j}", quantidade=float(q), vu_anterior=float(antes), vu_novo=float(novo)))
    return saida or None


def _impacto(parcelas):
    return _soma(_c(_num(p["quantidade"]) * _num(p["vu_novo"])) - _c(_num(p["quantidade"]) * _num(p["vu_anterior"]))
                 for p in parcelas)


def ajuste_historico(wb, n, corte) -> dict:
    """Condição do ajuste histórico, refeita das entradas (sem ler MEMORIA_RESULTADOS!CN)."""
    c, p, ir, m = (wb[x] for x in ("CONTROLE", "parametros", "itens_Remanesc", "MEMORIA_RESULTADOS"))
    k0 = primeiro_ciclo(wb, n)
    afetados = [j for j in range(1, k0) if _pct(p, j)]
    resposta = RESPOSTAS.get(c["G11"].value, "")
    r = dict(estado="NAO_APLICAVEL", ciclos=[f"C{j}" for j in afetados], recomposto=None, diferenca=None,
             autorizado=Decimal(0), documento=str(c["B19"].value or "").strip(), integral=False)
    if not afetados or c["G15"].value == "Nenhum":
        return r
    if not resposta:
        return {**r, "estado": "SEM_RESPOSTA"}
    base, itens = _c(_num(c["G8"].value)), _itens(wb)
    incluidos = [a for a in _aditivos(wb, corte) if a["incluido"]]
    novos = {str(x[0]) for x in wb["aditivos"].iter_rows(min_row=2, max_row=200, max_col=4, values_only=True)
             if "novo" in str(x[3] or "").lower()}
    original, quantidades_ok = Decimal(0), True
    for linha, item in itens:
        q, vu = _num(ir.cell(linha, 2).value), _num(ir.cell(linha, 3).value)
        if None in (q, vu):
            quantidades_ok = quantidades_ok and str(item) in novos
        else:
            original += _c(q * vu)
    por_ciclo = [parcelas_da_abertura(wb, j) for j in afetados]
    inteiro = _contrato_inteiro_reajustado(wb, k0, base, original, incluidos, itens)
    # A causa só é afirmada quando declarada ou quando a conta do contrato inteiro reproduz a base.
    r["integral"] = resposta == "SIM" or inteiro
    if quantidades_ok and all(por_ciclo) and m["T48"].value == 0:
        r["recomposto"] = _c(original + _soma(_impacto(x) for x in por_ciclo) + _soma(a["valor"] for a in incluidos))
        r["diferenca"] = dif = _c(base - r["recomposto"])
        maior = max(_soma(_num(ir.cell(l, 2 * j + 3).value) for l, _ in itens) for j in afetados)
        if abs(dif) <= MEIO:
            estado = "CONFERIDO"
        elif abs(dif) <= _c(maior * MEIO) and resposta != "SIM":
            estado = "ARREDONDAMENTO"
        elif dif < 0:
            estado = "SINAL_OPOSTO"
        elif _contradicao(wb, k0, afetados, corte):
            estado = "CONTRADICAO"
        else:
            valor = _num(c["B18"].value)
            autorizado = valor is not None and abs(valor - dif) <= MEIO and bool(r["documento"])
            estado = "AUTORIZADO" if autorizado else "PROPOSTO"
            r["autorizado"] = dif if autorizado else Decimal(0)
    elif resposta == "SIM":
        estado = "INSUFICIENTE"
    elif inteiro:
        estado = "INDICIO"
    else:
        estado = "SEM_INDICIO" if resposta == "NAO" else "NAO_SEI"
    return {**r, "estado": estado}


def _contrato_inteiro_reajustado(wb, k0, base, original, incluidos, itens) -> bool:
    fator, h, ir = _num(wb["parametros"].cell(k0 + 1, 6).value), wb["historico_VU"], wb["itens_Remanesc"]
    total = original + _soma(a["original"] for a in incluidos)
    valores = [_soma((_num(ir.cell(r, 2).value) or 0) * (_num(h.cell(r, k0 + 2).value) or 0) for r, _ in itens)]
    if fator is not None:
        valores += [total * fator, total * fator.quantize(Decimal("0.0001"), ROUND_HALF_UP)]
    return any(abs(base - _c(v)) <= MEIO for v in valores)


def _contradicao(wb, k0, afetados, corte) -> bool:
    if not all(quantidade_comprovada(wb, j, corte) for j in afetados):
        return True
    m = wb["MEMORIA_RESULTADOS"]
    if m["B4"].value != "Financeiro" or "RESULTADOS_DETALHE" not in wb.sheetnames:
        return False
    d, f = wb["RESULTADOS_DETALHE"], wb["financeiro"]
    for j in range(k0):
        dif = _num(d[f"D{73 + j}"].value)
        if dif is not None:
            outros = _soma(_num(f[f"{c}{r}"].value) for r in range(2, 74) for c in "MO"
                           if str(f.cell(r, 2).value or "").lower() == f"c{j}")
            if abs(_c(dif + outros)) > (_num(m["D4"].value) or Decimal(0)):
                return True
    return False


def _conferir_aditivos(wb, n, corte) -> tuple[str, Decimal, Decimal]:
    h, ir, p = wb["historico_VU"], wb["itens_Remanesc"], wb["parametros"]
    aditivos = _aditivos(wb, corte)
    fora = [a for a in aditivos if not a["incluido"]]
    pendente = _c(_soma(a["valor"] for a in fora))
    linhas, reajuste = {str(i): r for r, i in _itens(wb)}, Decimal(0)
    for j in ciclos_em_apuracao(wb, n):
        efeito = _data(p.cell(j + 2, 8).value)
        for a in aditivos:
            r = linhas.get(a["item"])
            if (r and a["incluido"] and efeito and a["data"] > efeito and _pct(p, j)
                    and not (j == n and ir[f"BJ{r}"].value not in (None, ""))):
                reajuste += a["delta"] * ((_num(h.cell(r, j + 3).value) or 0) - (_num(h.cell(r, j + 2).value) or 0))
    reajuste = _c(reajuste)
    g19 = _num(wb["CONTROLE"]["G19"].value) or Decimal(0)
    codigo = ""
    if g19 == 0 and (abs(pendente) > MEIO or any(a["valor"] is None for a in fora)):
        codigo = "ADITIVO_PENDENTE"
    elif abs(reajuste) > MEIO and abs(g19 - pendente - reajuste) > MEIO:
        codigo = "ADITIVO_PRECO"
    return codigo, pendente, reajuste


def _cresce_sem_acrescimo(wb, n, quantidades_n, corte) -> bool:
    p, ir, aditivos = wb["parametros"], wb["itens_Remanesc"], _aditivos(wb, corte)
    ciclos = ciclos_em_apuracao(wb, n)
    for j in ciclos:
        for m in (x for x in ciclos if x > j and _pct(p, j)):
            de, ate = _data(p.cell(j + 2, 8).value), _data(p.cell(m + 2, 8).value)
            for r, item in _itens(wb):
                antes = _num(ir.cell(r, 2 * j + 3).value) or Decimal(0)
                depois = _num(quantidades_n.get(item)) if m == n else _num(ir.cell(r, 2 * m + 3).value)
                acrescimo = _soma(a["delta"] for a in aditivos
                                  if a["item"] == str(item) and a["delta"] > 0 and de < a["data"] <= ate)
                if depois is not None and round(depois - antes - acrescimo, 10) > 0:
                    return True
    return False


def _precos_formalizados(wb, k0) -> tuple[bool, bool]:
    """(preenchimento inválido, preço usado igual ao formalizado)."""
    ir, h, invalido, aplicado = wb["itens_Remanesc"], wb["historico_VU"], False, True
    for r in range(2, 201):
        bruto = ir[f"{COL_VU}{r}"].value
        if bruto in (None, ""):
            continue
        vu = _num(bruto)
        if vu is None or vu <= 0 or k0 < 2:
            invalido = True
        elif ir.cell(r, 1).value not in (None, "") and _num(h.cell(r, k0 + 2).value) != vu:
            aplicado = False
    return invalido, aplicado


def avaliar(wb, *, n, corte, quantidades_n, ajuste) -> dict:
    """Situação da continuidade calculada em Python e comparada com a do Excel."""
    m, k0 = wb["MEMORIA_RESULTADOS"], primeiro_ciclo(wb, n)
    invalido, aplicado = _precos_formalizados(wb, k0)
    aditivo, pendente, reajuste = _conferir_aditivos(wb, n, corte)
    if invalido:
        situacao = "PRECO"
    elif _cresce_sem_acrescimo(wb, n, quantidades_n, corte):
        situacao = "CICLOS"
    else:
        situacao = aditivo or ("OK" if ajuste["estado"] in ESTADOS_OK else ajuste["estado"])
    iguais = (m["CN26"].value == situacao and m["CN20"].value == ajuste["estado"] and aplicado
              and abs((_num(m["CN21"].value) or Decimal(0)) - ajuste["autorizado"]) <= MEIO)
    if not iguais:
        situacao = "REVISAR"
    return dict(situacao=situacao, motivo=MOTIVOS.get(situacao, ""), aditivos_pendentes=float(pendente),
                reajuste_sobre_aditivos=float(reajuste))


def ajuste_para_resultado(ajuste) -> dict | None:
    """Forma pública do ajuste (Web e documentos); None quando não há o que mostrar."""
    if ajuste["estado"] in ("NAO_APLICAVEL", "SEM_INDICIO", "CONFERIDO"):
        return None
    f = lambda v: None if v is None else float(v)
    return dict(estado=ajuste["estado"], quantificado=ajuste["estado"] in QUANTIFICADOS,
                autorizado=ajuste["estado"] == "AUTORIZADO", ciclos=ajuste["ciclos"],
                recomposto=f(ajuste["recomposto"]), diferenca=f(ajuste["diferenca"]),
                valor_deduzido=f(ajuste["autorizado"]), documento=ajuste["documento"],
                sobre_valor_integral=ajuste["integral"], motivo=MOTIVOS.get(ajuste["estado"], ""))


def alertas(wb) -> list[str]:
    """Mesmas mensagens de RESULTADOS C13, para a Web."""
    if not tem_continuidade(wb) or wb["CONTROLE"]["G17"].value != MODO:
        return []
    texto = str(wb["MEMORIA_RESULTADOS"]["CN28"].value or "").strip()
    return [texto] if texto else []
