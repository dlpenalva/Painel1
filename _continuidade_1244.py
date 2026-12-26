"""Continuidade econômica dos reajustes formalizados — Cl8us 12.44 / Coleta 12.25.

Novo VTA = último VTA formalizado - redução da adequação metodológica ADOTADA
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
ANTES_DO_EFEITO = {1: "AQ", 2: "AR", 3: "AS", 4: "AT"}  # itens_Consumidos: consumo anterior ao efeito
IMPACTOS = ("AU", "AV", "AW")  # MEMORIA_RESULTADOS: impacto por item de C1 a C3
COL_VU, COL_DIF = "BQ", "BR"   # itens_Remanesc: VU anterior formalizado; diferença (oculta)
COL_INCORPORADO = "Q"          # aditivos: já incluído no último VTA formalizado?

PERGUNTA = ("O último VTA formalizado inclui reajuste sobre parcelas executadas antes das "
            "respectivas datas de efeito (por exemplo, reajustou o C0)?")
BOX = {
    "NAO": "Prossiga com o preenchimento do reajuste atual. As informações anteriores serão "
           "verificadas conforme os dados disponíveis.",
    "SIM": "Para apurar a diferença metodológica, informe os quantitativos remanescentes dos ciclos "
           "afetados e os demais dados necessários à recomposição.",
    "NAO_SEI": "Consulte a última apostila e sua memória de cálculo. Verifique se o reajuste foi "
               "aplicado sobre o valor integral do contrato, inclusive sobre parcelas executadas "
               "antes das datas de efeito.",
    "": "Selecione uma opção para verificar a metodologia utilizada no último reajuste formalizado.",
}
DISPENSADA = "Pergunta dispensada: não há reajuste anterior formalizado na base informada."
FORA_DO_MODO = "Responda somente quando usar o último VTA formalizado (linha 17)."
SEM_INSTRUMENTO = "Informe em G9 o instrumento que fixou o último VTA formalizado."
APURADA = "Diferença metodológica apurada"
CONFIRMADO = "A recomposição dos ciclos anteriores confirma o último VTA formalizado."
INSUFICIENTES = (
    "INFORMAÇÕES INSUFICIENTES PARA APURAR A DIFERENÇA METODOLÓGICA. Foi indicada a aplicação de reajuste "
    "sobre parcelas anteriormente executadas. O último VTA formalizado, isoladamente, não permite "
    "quantificar a diferença. Complemente as informações dos ciclos afetados.")

# Condições da adequação metodológica; não são novas classificações do VTA.
ESTADOS_OK = ("NAO_APLICAVEL", "CONFERIDO", "ARREDONDAMENTO", "SEM_INDICIO", "APLICADO", "MANTIDO")
QUANTIFICADOS = ("PROPOSTO", "CONTRADICAO", "APLICADO", "MANTIDO")
# Diferença calculada e sem contradição nos dados: só ela sai da comparação da conferência cruzada.
DEMONSTRADOS = ("PROPOSTO", "APLICADO", "MANTIDO", "ARREDONDAMENTO")
# Escolha do analista para a proposta de formalização; a aprovação ocorre na tramitação do Termo.
PERGUNTA_METODOLOGIA = "Metodologia adotada para a proposta de formalização"
MANTER = "Manter o valor anteriormente formalizado."
APLICAR = "Aplicar a adequação metodológica."
ESCOLHA_VENCIDA = ("A escolha em CONTROLE B18 foi feita para outros valores e perdeu a validade. Selecione novamente "
                   "a metodologia.")
MOTIVOS = {
    "SEM_RESPOSTA": "Responda em CONTROLE G11 se o último VTA formalizado inclui reajuste sobre parcelas "
                    "executadas antes das datas de efeito.",
    "INSUFICIENTE": INSUFICIENTES,
    "INDICIO": "O último VTA formalizado coincide com o valor integral do contrato multiplicado pelo reajuste "
               "acumulado. É indício, não prova, de reajuste sobre parcelas já executadas. Informe em itens_Remanesc "
               "as quantidades na data de cada efeito. Se nada havia sido executado, repita as quantidades "
               "integrais, com datas e execução coerentes: célula vazia não vale zero.",
    "NAO_SEI": "A metodologia do último reajuste formalizado não foi identificada. Consulte a última apostila ou "
               "informe os remanescentes dos ciclos já reajustados em itens_Remanesc.",
    "PROPOSTO": "Há diferença metodológica demonstrada. Compare os Resultados A e B e selecione em CONTROLE B18 a "
                "metodologia adotada para a proposta de formalização. Até a escolha, o VTA é preliminar.",
    "CONTRADICAO": "A diferença metodológica foi calculada, mas as datas dos remanescentes ou os pagamentos dos ciclos "
                   "anteriores não confirmam as quantidades. Resolva a diferença: a escolha da metodologia não a afasta.",
    "DUPLICIDADE": "Há indício de duplicidade: a diferença entre o último VTA informado e a recomposição dos ciclos "
                   "anteriores é igual ao impacto do reajuste em apuração, que pode já estar nele. Confira no "
                   "instrumento o valor (CONTROLE G8) e o último ciclo incorporado (G15). Não é diferença metodológica.",
    "SINAL_OPOSTO": "A recomposição dos ciclos anteriores supera o último VTA formalizado. A diferença não é "
                    "aumento do contrato. Confira remanescentes, preços e aditivos.",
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
TITULO_A, TITULO_B = "sem adequação metodológica", "com adequação metodológica"
ADOTADA = "(metodologia adotada)"
_ANTERIOR = "VTA formalizado pela metodologia anterior"
_RECOMPOSTO = "VTA recomposto pela metodologia atual"
_REDUCAO = "Redução decorrente da adequação metodológica"
_IMPACTO = "Impacto exclusivo do reajuste em apuração"
# Linguagem visual única em CONTROLE, RESULTADOS, Web e Saneador; só aparece quando há diferença.
CORES = {"anterior": "FFF2CC", "atual": "DDEBF7", "diferenca": "FCE4D6", "oficial": "E2F0D9", "pendencia": "FCE8E6"}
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


def _so_digitos(x):
    """Compara os valores da opção sem depender do separador decimal do idioma do Excel."""
    return f'SUBSTITUTE(SUBSTITUTE({x},".",""),",","")'


def _opcoes(moeda, juntar, vta_a, base, diferenca, vta_b) -> tuple:
    """Opções de CONTROLE B18: o texto traz os valores que fundamentam a escolha.

    A seleção guarda o texto; se o VTA, a base ou a diferença mudarem, ele deixa de ser igual à
    opção atual e a escolha perde a validade. Não há macro, memória oculta nem valor a digitar.
    """
    return (juntar(f"{MANTER} VTA de ", moeda(vta_a), " (último VTA de ", moeda(base), "; diferença de ",
                   moeda(diferenca), " não deduzida)."),
            juntar(f"{APLICAR} VTA de ", moeda(vta_b), " (último VTA de ", moeda(base), "; redução de ",
                   moeda(diferenca), ")."))


def opcoes_da_escolha(base, diferenca, vta_a) -> tuple[str, str]:
    """Textos oferecidos em CONTROLE B18 para estes valores: (manter, aplicar)."""
    brl = lambda v: "R$ " + f"{_c(_num(v) if not isinstance(v, Decimal) else v):,.2f}".translate(str.maketrans(",.", ".,"))
    a, d = Decimal(str(vta_a)), Decimal(str(diferenca))
    return _opcoes(brl, lambda *x: "".join(x), a, Decimal(str(base)), d, a - d)


def escolha_vigente(texto, base, diferenca, vta_a) -> str:
    """APLICADO, MANTIDO ou "": só vale a escolha feita para os valores atuais."""
    limpo = lambda x: str(x or "").replace(".", "").replace(",", "").strip()
    manter, aplicar = (limpo(x) for x in opcoes_da_escolha(base, diferenca, vta_a))
    return {manter: "MANTIDO", aplicar: "APLICADO"}.get(limpo(texto), "")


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
                    # Efeito que alcança o ciclo seguinte: a abertura do próprio ciclo não é a quantidade nessa data.
                    # A geração nunca produz isso (o seguinte começa 12 meses depois do efeito, RP-7); só datas alteradas.
                    f'OR(N({_P}$C${j + 3})=0,{h}<{_P}$C${j + 3}),'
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
    # Só limite aritmético, para explicar; nunca libera o VTA (decisão de 26/12/2026).
    f[17] = ("Limite aritmético do arredondamento do preço (meio centavo por unidade)",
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
    escolhida = _so_digitos(f"TRIM({_C}$B$18)")
    escolha = (f'IF({_C}$B$18="","PROPOSTO",IF({escolhida}={_so_digitos("$CN$68")},"APLICADO",'
               f'IF({escolhida}={_so_digitos("$CN$67")},"MANTIDO","PROPOSTO")))')
    # O VTA das opções vem direto das parcelas: não pode depender da própria escolha.
    vta_a = f'ROUND($CN$35+N($CN$5)+SUM(itens_Remanesc!$BL$2:$BL$200)+ROUND(N({_C}$G$19),2),2)'
    textos = _opcoes(_moeda, lambda *x: "&".join(p if i % 2 else _t(p) for i, p in enumerate(x)),
                     vta_a, "$CN$35", "$CN$16", f"({vta_a}-$CN$16)")
    for linha, rotulo, texto in ((67, "Opção atual: manter", textos[0]), (68, "Opção atual: aplicar", textos[1])):
        f[linha] = (rotulo, f'=IF(AND($CN$13=TRUE,N($CN$16)>0.005),{texto},"")')
    f[69] = ("Escolha feita para outros valores", f'=AND(TRIM({_C}$B$18)<>"",$CN$20="PROPOSTO")')
    # Diferença igual ao impacto em apuração (de todos os ciclos ou dos primeiros deles): o último VTA pode
    # já conter o reajuste. Oferecer a escolha em B18 permitiria somá-lo duas vezes (PD-5).
    acumulados = [f"N($CN$5)+SUM(itens_Remanesc!$BL$2:$BL$200)"] + [
        "+".join(f"IF(AND({n}>{i},{_apurado(i)}),N($CN${6 + i}),0)" for i in range(1, j + 1)) for j in (1, 2, 3)]
    ja_incluido = "OR(" + ",".join(f"ABS(ROUND($CN$16-({x}),2))<=0.005" for x in acumulados) + ")"
    # Contrato inteiro elegível é legítimo, desde que datas e execução registrada confirmem.
    sem_prova = 'AND($CN$18=TRUE,OR($CN$19<>FALSE,$CN$41<>FALSE))'
    f[20] = ("Condição da adequação metodológica",
             '=IFERROR(IF($CN$13<>TRUE,"NAO_APLICAVEL",IF($CN$14="","SEM_RESPOSTA",IF(ISNUMBER($CN$16),'
             f'IF(ABS($CN$16)<=0.005,IF({sem_prova},"INDICIO","CONFERIDO"),'
             f'IF(ABS(ROUND({_C}$G$8-$CN$39,2))<=0.005,IF({sem_prova},"INDICIO","ARREDONDAMENTO"),'
             f'IF($CN$16<0,"SINAL_OPOSTO",IF({ja_incluido},"DUPLICIDADE",IF($CN$19<>FALSE,"CONTRADICAO",'
             f'{escolha}))))),'
             'IF($CN$14="SIM","INSUFICIENTE",IF($CN$18=TRUE,"INDICIO",'
             'IF($CN$14="NAO","SEM_INDICIO","NAO_SEI")))))),"REVISAR")')
    f[21] = ("Redução metodológica deduzida", '=IF($CN$20="APLICADO",$CN$16,0)')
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
    f[27] = ("Mostrar a adequação metodológica na composição",
             '=AND($AT$4="OK",OR(' + ",".join(f'$CN$20="{e}"' for e in QUANTIFICADOS) + "))")
    motivos = '""'
    for codigo, texto in MOTIVOS.items():
        motivos = f'IF($CN$26="{codigo}",{_t(texto + " ")},{motivos})'
    ativo = '$CN$26<>"INATIVO"'
    f[28] = ("Aviso em RESULTADOS",
             f'=$CN$61&{motivos}&IF(AND({ativo},$CN$69=TRUE),"{ESCOLHA_VENCIDA} ","")&IF(AND({ativo},$CN$20="MANTIDO"),"Metodologia adotada: manter o valor anteriormente '
             f'formalizado. A diferença demonstrada de "&{_moeda("$CN$16")}&" permanece na base. ","")'
             f'&IF(AND({ativo},$CN$20="APLICADO"),"Metodologia adotada: adequação metodológica, com redução de "&'
             f'{_moeda("$CN$16")}&" deduzida uma única vez. ","")'
             f'&IF(AND({ativo},$CN$20="ARREDONDAMENTO"),"Diferença de "&{_moeda("ABS($CN$16)")}&'
             '" demonstrada: os preços anteriores, sem arredondamento a centavos, reproduzem o último VTA. ","")'
             f'&IF(AND({ativo},$CN$43=TRUE,N($W$51)<>0),"Pagamentos e consumo coincidem ao preço formalizado; a '
             f'diferença de "&{_moeda("ABS($W$51)")}&" vem só do arredondamento dos novos preços a centavos. ","")'
             f'&IF(AND({ativo},OR($CN$27=TRUE,$CN$20="SINAL_OPOSTO"),ABS(N($CN$16))<=$CN$17),"A diferença é '
             f'compatível com o limite de arredondamento ("&{_moeda("$CN$17")}&"), mas não está demonstrada. '
             'Confira a precisão dos preços do instrumento (itens_Remanesc BQ). ","")'
             f'&IF(AND({ativo},$CN$27=TRUE,ABS(N($CN$40))>0.005),"Sem arredondar os preços a centavos, o VTA '
             f'recomposto seria "&{_moeda("$CN$39")}&", com efeito de "&{_moeda("ABS($CN$40)")}&" na diferença '
             f'metodológica. "&{_t("Confirme no instrumento a precisão dos preços antes de escolher a metodologia. ")},"")'
             f'&IF(AND({ativo},N($CN$30)>0),"VU anterior formalizado diferente do calculado em "&$CN$30&'
             f'" item(ns): maior diferença unitária de R$ "&ROUND($CN$31,8)&" e efeito de "&{_moeda("$CN$32")}'
             f'&" sobre as quantidades elegíveis. Origem: "&{_C}$G$9&". ","")'
             f'&IF(AND({ativo},ISNUMBER($CN$3),N({_C}$G$14)>N(INDEX({_P}$H$1:$H$6,N($CN$2)+2))),'
             '"O último instrumento é posterior ao início do reajuste em apuração: o cálculo segue o ciclo '
             'declarado em CONTROLE G15. ","")')
    colunas = "&".join(f'IF(AND({_anterior(j)})," C{j} (coluna {ABERTURA[j - 1]})","")' for j in (1, 2, 3))
    f[29] = ("Orientação em CONTROLE",
             f'=IF({_C}$G$17<>"{MODO}","{FORA_DO_MODO}",IF(TRIM({_C}$G$9)="","{SEM_INSTRUMENTO}",'
             f'IF($CN$13<>TRUE,"{DISPENSADA}",'
             f'IF($CN$14="",{_t(BOX[""])},IF($CN$20="DUPLICIDADE",{_t(MOTIVOS["DUPLICIDADE"])},'
             f'IF(OR($CN$20="PROPOSTO",$CN$20="CONTRADICAO"),"{APURADA}: "&{_moeda("$CN$16")}&". {_RECOMPOSTO}: "&'
             f'{_moeda("$CN$15")}&". "&'
             'IF($CN$69=TRUE,"Os valores mudaram e a escolha em B18 perdeu a validade: selecione novamente.",'
             'IF($CN$20="PROPOSTO","Compare os Resultados A e B em RESULTADOS e escolha a metodologia em B18.",'
             '"Confira datas e pagamentos dos ciclos anteriores antes de escolher a metodologia.")),'
             f'IF($CN$20="MANTIDO","{APURADA}: "&{_moeda("$CN$16")}&". Mantido o valor anteriormente formalizado: '
             'nada foi deduzido.",'
             f'IF($CN$20="APLICADO","{_REDUCAO}, deduzida uma única vez: "'
             f'&{_moeda("$CN$16")}&".",IF($CN$20="CONFERIDO","{CONFIRMADO}",'
             f'IF($CN$14="SIM",{_t(BOX["SIM"])},IF($CN$14="NAO",{_t(BOX["NAO"])},{_t(BOX["NAO_SEI"])}))'
             '&IF(OR($CN$20="INSUFICIENTE",$CN$20="INDICIO",$CN$20="NAO_SEI"),'
             f'" Em itens_Remanesc:"&{colunas}&".",""))))))))))')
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
    f[36] = ("Redução metodológica, em módulo", "=N($CN$16)")
    f[37] = (_RECOMPOSTO, "=ROUND($CN$35-$CN$36,2)")
    f[38] = ("Título do Resultado A", f'="RESULTADO A: {TITULO_A}"&IF($CN$20="MANTIDO"," {ADOTADA}","")')
    f[39] = ("Valor recomposto sem arredondar os preços", '=IF(ISNUMBER($CN$15),ROUND($B$20+SUM($CQ$2:$CQ$200)'
             f'+SUMPRODUCT({incluidos},{_faixa("aditivos", "L")}),2),"")')
    f[40] = ("Efeito do critério de arredondamento na recomposição", '=IF(ISNUMBER($CN$39),ROUND($CN$15-$CN$39,2),"")')

    def executado(j):
        return (f'IF($B$4="Itens",SUM({_faixa("itens_Consumidos", "EGI"[j])}),IF($B$4="PCs",'
                f'SUMIFS(itens_PC!$D$2:$D$5001,itens_PC!$C$2:$C$5001,"C{j}"),'
                f'SUMIFS(financeiro!$C$2:$C$73,financeiro!$B$2:$B$73,"c{j}")))')
    f[41] = ("Execução registrada antes de reajuste já formalizado", "=IFERROR(OR(" + ",".join(
        f'AND(OR({",".join(f"AND({_anterior(m)})" for m in range(j + 1, 4))}),{executado(j)}>0)' for j in (0, 1, 2)) + "),TRUE)")
    f[42] = ("Resultado B: VTA com a adequação metodológica",
             '=IF(AND($CN$27=TRUE,ISNUMBER(VTA_FINAL)),ROUND(VTA_FINAL-($CN$16-$CN$21),2),"")')
    # Prova, não tolerância: ao preço formalizado, pagamento e consumo físico têm de coincidir ao centavo,
    # nenhum item pode ter posição maior que a elegível, e a diferença restante tem de ser exatamente a dos preços novos.
    bk, pos = _faixa("itens_Remanesc", "BK"), 'INDIRECT("CICLO_EM_EXECUCAO!C13:C211")'
    antes = f'CHOOSE($CN$2,{",".join(_faixa("historico_VU", c) for c in PRECOS[:4])})'
    novos = f'CHOOSE($T$20,{",".join(_faixa("historico_VU", c) for c in PRECOS[1:])})'
    consumo = lambda vu: f"(SUMPRODUCT({bk},{vu})-SUMPRODUCT({pos},{vu}))"
    pago = lambda col: (f'SUMIFS(financeiro!${col}$2:${col}$73,financeiro!$B$2:$B$73,"c"&$T$20,financeiro!$A$2:$A$73,'
                        f'">="&INDEX({_P}$H$2:$H$6,$T$20+1),financeiro!$A$2:$A$73,"<="&INDIRECT("CICLO_EM_EXECUCAO!$D$5"))')
    f[43] = ("Diferença entre pago e consumo demonstrada como arredondamento dos preços novos",
             f'=IFERROR(AND($BF$8="INCREMENTAL",$AT$4="OK",$B$4="Financeiro",ISNUMBER($W$51),'
             f'SUMPRODUCT(ISNUMBER({pos})*ISNUMBER({bk})*({pos}>{bk}))=0,ROUND({pago("C")}-{consumo(antes)},2)=0,'
             f'ROUND($W$51-({pago("E")}-{consumo(novos)}),2)=0),FALSE)')
    f[44] = ("Título do Resultado B", f'="RESULTADO B: {TITULO_B}"&IF($CN$20="APLICADO"," {ADOTADA}","")')
    return f


def _qualificar(formula, r):
    """Leva a fórmula de historico_VU para outra aba, qualificando só as referências locais."""
    formula = re.sub(rf"(?<![!:$A-Z])\$A{r}(?!\d)", f"historico_VU!$A{r}", formula)
    return re.sub(r"(?<![!:$A-Z])\$L\$", "historico_VU!$L$", formula)


def _recomposto_sem_arredondar(r):
    """Impacto dos reajustes anteriores do item com o preço cheio (VU original x fator acumulado)."""
    ir, h = f"{_IR}$", "historico_VU!$"
    original = f"N(posicao_contratual!$Y{r})=0"  # item novo nasce em outra base: usa o preço da Coleta
    termos = []
    for j in (1, 2, 3):
        novo = (f"IF(AND({original},NOT(AND(ISNUMBER({ir}{COL_VU}{r}),$CN$2={j + 1}))),"
                f"N({ir}C{r})*{h}L${j + 2},N({h}{PRECOS[j]}{r}))")
        antes = f"IF({original},N({ir}C{r})*{h}L${j + 1},N({h}{PRECOS[j - 1]}{r}))"
        termos.append(f"IF(AND({_anterior(j)}),N({ir}{ABERTURA[j - 1]}{r})*({novo}-{antes}),0)")
    return f'=IF(OR(N($CN$2)<2,{ir}A{r}=""),"",IFERROR({"+".join(termos)},""))'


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
        m[f"CQ{r}"] = _recomposto_sem_arredondar(r)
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
        # "$..." é intervalo da própria aba; o resto, lista literal.
        dv = DataValidation(type="list", formula1=opcoes if opcoes[0] == "$" else f'"{opcoes}"', allow_blank=True, showErrorMessage=True,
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
    c["D9"] = "Instrumento de referência (obrigatório ao usar o último VTA)"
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
    quantificada = f"OR({inicio(APURADA)},{inicio(_REDUCAO)})"
    c.conditional_formatting.add("D12:H12", FormulaRule(
        formula=[quantificada], fill=fundo(CORES["diferenca"]), font=Font(color="5C4400", bold=True), stopIfTrue=True))
    c.conditional_formatting.add("D12:H12", FormulaRule(
        formula=[f'OR({inicio(SEM_INSTRUMENTO)},{inicio(INSUFICIENTES)},ISNUMBER(SEARCH("Em itens_Remanesc:",$D$12)))'],
        fill=fundo(CORES["pendencia"]), font=Font(color="7A1F1F"), stopIfTrue=True))
    forte = Side(style="thin", color="C9971C")
    c.conditional_formatting.add("D8:H8", FormulaRule(
        formula=[quantificada], fill=fundo(CORES["anterior"]), font=Font(bold=True, color="5C4400"),
        border=Border(top=forte, bottom=forte)))
    c.conditional_formatting.add("D9:H9", FormulaRule(
        formula=[f'AND($G$17="{MODO}",$G$7="Sim",TRIM($G$9)="")'], fill=fundo(CORES["pendencia"])))
    c.conditional_formatting.add("D12:H12", FormulaRule(
        formula=[f'NOT(OR({dispensa},{inicio(CONFIRMADO)},AND({inicio(BOX["NAO"])},'
                 'ISERROR(SEARCH("Em itens_Remanesc:",$D$12)))))'],
        fill=fundo(ambar), font=Font(color="5C4400")))

    # Escolha da metodologia: só aparece com diferença demonstrada; contratos comuns não veem nada.
    mostrar = "OR(" + ",".join(f'{_M}$CN$20="{e}"' for e in ("PROPOSTO", "APLICADO", "MANTIDO")) + ")"
    c["A18"] = (f'=IF({mostrar},"{PERGUNTA_METODOLOGIA}"&IF({_M}$CN$69=TRUE,": a escolha anterior perdeu a validade '
                f'porque os valores mudaram. Selecione novamente.",""),"")')
    # A19:B19 mostram as duas opções com os valores atuais e são a própria lista de B18.
    c["A19"], c["B19"] = (f'=IF({mostrar},{_M}$CN${linha},"")' for linha in (67, 68))
    for linha in (18, 19):
        c[f"A{linha}"].font = Font(name="Calibri", size=10, bold=True, color=azul)
        c[f"B{linha}"].font = Font(name="Calibri", size=10)
        c[f"B{linha}"].protection = Protection(locked=linha == 19)
        for col in "AB":
            c[f"{col}{linha}"].alignment = Alignment(wrap_text=True, vertical="center")
    for linha in (18, 19):
        c.row_dimensions[linha].height = 66
    c.conditional_formatting.add("A18:B18", FormulaRule(
        formula=['ISNUMBER(SEARCH("perdeu a validade",$A$18))'], fill=fundo(CORES["pendencia"]),
        font=Font(color="7A1F1F", bold=True), stopIfTrue=True))
    c.conditional_formatting.add("A18:B19", FormulaRule(
        formula=['$A$18<>""'], fill=fundo(CORES["diferenca"]), border=Border(bottom=borda, top=borda, left=borda, right=borda)))
    lista(c, "B18", "$A$19:$B$19", "Metodologia adotada",
          "Só quando houver diferença metodológica demonstrada. A escolha vale para os valores mostrados: se eles "
          "mudarem, selecione novamente. A aprovação ocorre na tramitação do Termo.")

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
                 "primeiro ciclo em apuração. Digite todas as casas decimais do instrumento. Não informe preço estimado.")
    dv.errorTitle, dv.error = "Preço inválido", "Informe um preço positivo ou deixe em branco."
    ir.add_data_validation(dv)
    dv.add(f"{COL_VU}2:{COL_VU}200")
    ir.conditional_formatting.add(f"{COL_VU}2:{COL_VU}200", FormulaRule(
        formula=[f"AND(ISNUMBER(${COL_DIF}2),${COL_DIF}2<>0)"], fill=fundo("FFD98A"),
        font=Font(bold=True, color="5C4400")))
    # O destaque dos novos itens (A2:AC200) segue como a última regra da aba, sem prioridade repetida.
    regras = {str(cf.sqref): cf.rules for cf in ir.conditional_formatting}
    regras["A2:AC200"][0].priority = 1 + max(g.priority or 0 for grupo in regras.values() for g in grupo)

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
    """RESULTADOS 17-22: com diferença metodológica, a composição ganha as parcelas próprias."""
    from copy import copy
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill

    d, s = wb["RESULTADOS_DETALHE"], wb["RESULTADOS"]
    for cel, antigo, novo in (
            ("B83", "ROUND(CONTROLE!$G$8,2)", f"ROUND(CONTROLE!$G$8-{_M}$CN$21,2)"),
            ("A83", '"Último VTA formalizado"',
             f'IF({_M}$CN$21<>0,"Último VTA formalizado, após adequação metodológica","Último VTA formalizado")'),
            ("B84", "ROUND(SUM(itens_Remanesc!$BL$2:$BL$200),2)",
             f"ROUND(SUM(itens_Remanesc!$BL$2:$BL$200)+N({_M}$CN$5),2)")):
        if str(d[cel].value).count(antigo) != 1:
            raise ValueError(f"RESULTADOS_DETALHE!{cel} fora do formato esperado.")
        d[cel].value = d[cel].value.replace(antigo, novo)
    x = f"{_M}$CN$27=TRUE"
    det = "RESULTADOS_DETALHE!$B$"
    # Os dois resultados lado a lado, com as mesmas parcelas; o adotado é o que está em VTA_FINAL.
    linhas = {
        16: ('"Parcela"', f"{_M}$CN$38", f"{_M}$CN$44"),
        17: ('"Último VTA formalizado"', f"{_M}$CN$35", f"{_M}$CN$35"),
        18: ('"(-) Diferença metodológica demonstrada"', '"Não deduzida"', f"{_M}$CN$36"),
        19: ('"(=) VTA anterior (em B, recomposto)"', f"{_M}$CN$35", f"{_M}$CN$37"),
        20: (f'"(+) {_IMPACTO}"', f"{det}84", f"{det}84"),
        21: ('"(+/-) Alterações contratuais não incorporadas"', f"{det}85", f"{det}85"),
        22: (f'IF({_M}$CH$5="OFICIAL","(=) VTA projetado: oficial o da metodologia adotada","(=) VTA projetado (preliminar)")',
             f"{_M}$CN$45", f"{_M}$CN$42"),
    }
    for r, textos in linhas.items():
        for col, novo in zip("BCD", textos):
            cel = s[f"{col}{r}"]
            antigo = cel.value
            antigo = antigo[1:] if isinstance(antigo, str) and antigo.startswith("=") else f'"{antigo or ""}"'
            cel.value = f"=IF({x},{novo},{antigo})"
        s[f"D{r}"].number_format = s["C17"].number_format
    s.row_dimensions[16].height = 46
    for cel in ("C16", "D16"):
        s[cel].alignment = Alignment(horizontal=s[cel].alignment.horizontal, vertical="center", wrap_text=True)
    prioridade = 1 + max((g.priority or 0 for cf in s.conditional_formatting for g in cf.rules), default=0)
    s["D20"].alignment = copy(s["D19"].alignment)
    quadro, oficial = 'LEFT($C$16,11)="RESULTADO A"', 'ISNUMBER(SEARCH("oficial",$B$22))'
    a, b = (f'RIGHT(${c}$16,{len(ADOTADA)})="{ADOTADA}"' for c in "CD")
    # Âmbar: anterior; laranja: diferença; azul: recomposto e projetado; verde: só o VTA oficial.
    for i, (faixa, condicao, cor, letra, negrito) in enumerate((
            ("C16", a, "1F6B4A", "FFFFFF", True),
            ("D16:G16", b, "1F6B4A", "FFFFFF", True),
            ("B17:G17", quadro, CORES["anterior"], "5C4400", True),
            ("B18:G18", quadro, CORES["diferenca"], "5C4400", True),
            ("C19", quadro, CORES["anterior"], "5C4400", True),
            ("B19:G19", quadro, CORES["atual"], "163A48", True),
            ("C22", f"AND({a},{oficial})", CORES["oficial"], "163A48", True),
            ("D22:G22", f"AND({b},{oficial})", CORES["oficial"], "163A48", True),
            ("B20:G21", quadro, "FFFFFF", "163A48", False),
            ("B22:G22", quadro, "F3F7FA", "163A48", True))):
        regra = FormulaRule(formula=[condicao], fill=PatternFill("solid", fgColor=cor, bgColor=cor),
                            font=Font(color=letra, bold=negrito))
        regra.priority = prioridade + i
        s.conditional_formatting.add(faixa, regra)
    # A diferença total mistura reajuste, ajuste e aditivos: é variação, não impacto.
    if s["B113"].value != "Impacto sobre o último VTA formalizado":
        raise ValueError("RESULTADOS!B113 fora do formato esperado.")
    s["B113"] = ROTULO_VARIACAO


PAINEL_ANTERIOR = f'=IF(STATUS_RESULTADOS="",{_M}$AG$2,STATUS_RESULTADOS)'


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
    # B3 alimenta a classificação (CH5) e não pode consultá-la. O painel visível consulta: VTA
    # preliminar ou indisponível nunca aparece como VALIDADO, qualquer que seja o motivo.
    rs = wb["RESULTADOS"]
    if rs["G6"].value != PAINEL_ANTERIOR or rs["B27"].value != "Composição do VTA":
        raise ValueError("RESULTADOS!G6 ou B27 fora do formato esperado.")
    rs["G6"] = (f'=IF(AND(LEFT(STATUS_RESULTADOS,8)="VALIDADO",{_M}$CH$5<>"OFICIAL"),'
                f'IF({_M}$CH$5="PRELIMINAR","CONFERIR","BASE INSUFICIENTE"),{PAINEL_ANTERIOR[1:]})')
    rs["B27"] = "Soma das parcelas do VTA"  # confere a conta, não a situação do VTA


def _quebra_de_impressao(wb) -> None:
    """Composição (linha 15) e evolução por ciclo (linha 36) começam em página própria, sem dividir quadros."""
    from openpyxl.worksheet.pagebreak import Break
    quebras = wb["RESULTADOS"].row_breaks
    for linha in sorted({14, 35} - {b.id for b in quebras.brk}):  # o Excel ignora quebra fora de ordem
        quebras.append(Break(id=linha))


def _arredondamento_de_precos(wb) -> None:
    """W52: só a diferença DEMONSTRADA como arredondamento (CN43) deixa de ser divergência."""
    cel = wb["MEMORIA_RESULTADOS"]["W52"]
    fim = '"REVISE — DECOMPOSICOES DO VTA DIVERGENTES"'
    if str(cel.value).count(fim) != 1:
        raise ValueError("MEMORIA_RESULTADOS!W52 fora do formato esperado.")
    cel.value = cel.value.replace(
        fim, f'IF($CN$43=TRUE,"VALORES CORRESPONDENTES, SALVO ARREDONDAMENTO DOS PRECOS UNITARIOS",{fim})')


def _retroativo_itens(wb) -> None:
    """Itens: o consumo está ao último preço formalizado, como em Financeiro e PCs, nos dois modos.

    O retroativo reúne todos os reajustes devidos e ainda não pagos: num consumo de C4 com C3 e C4
    em apuração, C3 x C4. Usar só o fator de C4 suporia pago o preço de C3. O impacto no VTA
    continua por ciclo, só com a diferença de preço daquele ciclo.
    """
    from openpyxl.styles import Protection
    ic, m = wb["itens_Consumidos"], wb["MEMORIA_RESULTADOS"]
    for r in range(2, 7):
        esperado = f'=IF(ISNUMBER(parametros!$D{r + 9}),parametros!$D{r + 9},"")'
        if ic[f"AD{r}"].value != esperado:
            raise ValueError("itens_Consumidos!AD fora do formato esperado.")
        ic[f"AD{r}"] = (f'=IF(AND(ISNUMBER(parametros!$D{r + 9}),ISNUMBER(parametros!$E{r + 9})),'
                        f'parametros!$E{r + 9},"")')
    for j in range(1, 5):
        formula, fator = m[f"D{10 + j}"].value, f"parametros!$D{11 + j}"
        if formula.count(fator) != 6:
            raise ValueError("Retroativo de Itens fora do formato esperado.")
        formula = formula.replace(fator, f"itens_Consumidos!$AD${j + 2}")
        # Preço comprovado do instrumento (BQ) prevalece sobre o calculado também no retroativo.
        consumo = _faixa("itens_Consumidos", "GIKM"[j - 1])
        qtd = f'SUMIFS({consumo},{_faixa("itens_Consumidos", "A")},{_IDS})'
        antes = f'CHOOSE($CN$2,{",".join(_faixa("historico_VU", c) for c in PRECOS[:4])})'
        com_bq = (f'AND({_C}$G$17="{MODO}",N($CN$30)>0,{j}>=N($CN$2),COUNTIF({consumo},">0")>0,'
                  f'COUNTIF(itens_Consumidos!$AG$2:$AG$6,"REVISAR*")=0,'
                  f'itens_Consumidos!$AG${j + 2}<>"AJUSTE APLICADO",ISNUMBER(itens_Consumidos!$AD${j + 2}))')
        # Fator 1 = nenhum reajuste devido no ciclo (precluso, sem outro em apuração antes dele): o retroativo
        # é zero comprovado e não depende de informar o consumo.
        nada_devido = (f'AND({_C}$G$17="{MODO}",$B$4="Itens",{_P}$A${j + 2}="Sim",N(itens_Consumidos!$AD${j + 2})=1,'
                       f'COUNTIF(itens_Consumidos!$AG$2:$AG$6,"REVISAR*")=0,itens_Consumidos!$AG${j + 2}<>"AJUSTE APLICADO")')
        # O consumo anterior ao início do efeito está no VTA ao preço antigo e não gera retroativo.
        pre, original = _faixa("itens_Consumidos", ANTES_DO_EFEITO[j]), _faixa("itens_Consumidos", "C")
        todo = f"SUMPRODUCT({consumo},{original})"
        if formula.count(todo) != 1:
            raise ValueError("Consumo do retroativo de Itens fora do formato esperado.")
        # CN70:CN73: 0 = nada informado; 2 = parte do consumo é anterior ao efeito (AQ:AT); 3 = efeito
        # posterior à data de corte ou já dentro do ciclo seguinte, e nada do ciclo está sob o preço novo.
        # Depois do fim da própria janela, mas antes do ciclo seguinte, o reajuste vigora (acordo sobre ciclo precluso).
        seguinte = f'AND(N({_P}$C${j + 3})>0,N({_P}$H${j + 2})>=N({_P}$C${j + 3}))' if j < 4 else "FALSE"
        m[f"CM{69 + j}"] = f"CONSUMO_ANTES_DO_EFEITO_C{j}"
        m[f"CN{69 + j}"] = (
            f'=IF(OR($BI${16 + j}=3,AND({_C}$G$17="{MODO}",$B$4="Itens",{_P}$A${j + 2}="Sim",ISNUMBER({_C}$B$3),'
            f'OR(N({_P}$H${j + 2})>N({_C}$B$3),{seguinte}))),3,IF(AND(OR({_C}$G$17="{MODO}",$BI${16 + j}=2),SUM({pre})>0),2,0))')
        m[f"CN{69 + j}"].protection = Protection(locked=True)
        modo = f"$CN${69 + j}"
        formula = formula.replace(todo, f"({todo}-IF({modo}=2,SUMPRODUCT({pre},{original}),0))")
        qtd_pre = f'SUMIFS({pre},{_faixa("itens_Consumidos", "A")},{_IDS})'
        futuro = f'AND($B$4="Itens",{modo}=3,COUNTIF({consumo},">0")>0,COUNTIF(itens_Consumidos!$AG$2:$AG$6,"REVISAR*")=0)'
        # Dedução sobre consumo de duas naturezas não é atribuível, e quantidade anterior maior que a do
        # ciclo é contradição: nos dois casos o retroativo exige cálculo manual.
        indefinido = (f'AND($B$4="Itens",{modo}=2,OR(itens_Consumidos!$AG${j + 2}="AJUSTE APLICADO",'
                      f'SUMPRODUCT(--({pre}>{consumo}))>0))')
        m[f"D{10 + j}"] = (f'=IF(OR({nada_devido},{futuro}),0,IF({indefinido},"",IF({com_bq},ROUND(SUMPRODUCT({qtd}-{qtd_pre},{antes})'
                           f'*(itens_Consumidos!$AD${j + 2}-1),2),{formula[1:]})))')


def _consumo_atualizado_no_detalhe(wb) -> None:
    """RESULTADOS_DETALHE!C16:C20 e C22, em Itens: consumo aos preços aplicáveis a cada ciclo.

    B é o consumo ao preço original e D, só o reajuste em apuração. B + D ignorava os reajustes já
    concedidos. O valor vem de itens_Consumidos, que observa preclusão, BQ e início do efeito.
    Financeiro e PCs partem do valor pago, já ao preço da época: neles B + D está correto.
    """
    d = wb["RESULTADOS_DETALHE"]
    for i, (q, v) in enumerate(zip("EGIKM", "FHJLN")):
        r = 16 + i
        if d[f"C{r}"].value != f'=IF(OR(B{r}="",D{r}=""),"",ROUND(B{r}+D{r},2))':
            raise ValueError(f"RESULTADOS_DETALHE!C{r} fora do formato esperado.")
        qtd, valor = _faixa("itens_Consumidos", q), _faixa("itens_Consumidos", v)
        # Consumo sem preço não vale zero: o total do ciclo fica vazio.
        itens = (f'IF(B{r}="","",IF(COUNT({valor})<COUNTIFS({_faixa("itens_Consumidos", "A")},"<>",{qtd},">0"),"",'
                 f'ROUND(SUM({valor}),2)))')
        d[f"C{r}"] = f'=IF($B$5="Itens",{itens},{d[f"C{r}"].value[1:]})'
    if d["C22"].value != '=IF(OR(B22="",D22=""),"",ROUND(B22+D22,2))' or "Reajuste incorporado" not in d["D15"].value:
        raise ValueError("RESULTADOS_DETALHE!C22 ou D15 fora do formato esperado.")
    d["C22"] = ('=IF($B$5="Itens",IF(OR(B22="",COUNT(C16:C20)<COUNT(B16:B20)),"",ROUND(SUM(C16:C20),2)),'
                f'{d["C22"].value[1:]})')
    # Em Itens a coluna deixa de ser C menos B: é o retroativo dos reajustes em apuração.
    d["D15"] = f'=IF($B$5="Itens","Retroativo do ciclo",{d["D15"].value[1:]})'


def _precluso_sem_consumo(wb) -> None:
    """RESULTADOS_DETALHE!H14: ciclo em apuração sem nenhum reajuste devido não exige consumo informado."""
    cel = wb["RESULTADOS_DETALHE"]["H14"]
    for j in range(1, 5):
        falta = f'AND(parametros!$A${j + 2}="Sim",NOT(ISNUMBER($B${16 + j})))'
        if str(cel.value).count(falta) != 1:
            raise ValueError("RESULTADOS_DETALHE!H14 fora do formato esperado.")
        cel.value = cel.value.replace(falta, falta[:-1] + (
            f',NOT(AND({_C}$G$17="{MODO}",{_M}$B$4="Itens",N(itens_Consumidos!$AD${j + 2})=1,'
            f'ISNUMBER({_M}$D${10 + j}),N({_M}$D${10 + j})=0)))'))


def _consumo_ao_preco_formalizado(wb) -> None:
    """Totais auxiliares de Itens com o preço comprovado (BQ), só quando ele difere do calculado.

    itens_Consumidos H/J/L/N: consumo ao preço do próprio ciclo, com a parte anterior ao efeito ao preço
    anterior. Y: consumo ao último preço formalizado, base do valor pago. MEMORIA_RESULTADOS D33: saldo ao
    preço vigente. BQ não alcança ciclos anteriores ao último formalizado. Sem BQ divergente, nada muda.
    """
    ic, m = wb["itens_Consumidos"], wb["MEMORIA_RESULTADOS"]
    comprovado = f'{_C}$G$17="{MODO}",N({_M}$CN$30)>0'
    itens, nomes = _faixa("historico_VU", "A"), "$A$2:$A$200"

    def parcela(qtd, r, col):
        # Consumo sem preço não vale zero: o erro vira vazio no IFERROR externo.
        preco = _faixa("historico_VU", col)
        return (f'IF({qtd}=0,0,IF(COUNTIFS({itens},$A{r},{preco},">=0")=1,'
                f'ROUND({qtd}*SUMIFS({preco},{itens},$A{r}),2),"x"+0))')

    def soma_ao_preco(qtd, total, precos):
        return (f'IFERROR(IF(ABS({total}-SUMPRODUCT({qtd},--ISNUMBER({precos})))>0.0000001,"",'
                f'ROUND(SUMPRODUCT({qtd},{precos}),2)),"")')

    formalizado = f'CHOOSE({_M}$CN$2,{",".join(_faixa("historico_VU", c) for c in PRECOS[:4])})'
    for j, (q, valor, antes) in enumerate((("G", "H", "AQ"), ("I", "J", "AR"), ("K", "L", "AS"), ("M", "N", "AT")), 1):
        ativo = f"AND({comprovado},N({_M}$CN$2)<={j + 1}"
        for r in range(2, 201):
            tudo = f"{_M}$CN${69 + j}=3"
            cel, a = ic[f"{valor}{r}"], f"IF({tudo},N({q}{r}),N({antes}{r}))"
            # Consumo anterior ao efeito também pede o preço anterior, mesmo sem BQ.
            ativo_valor = (f'AND({_C}$G$17="{MODO}",OR(N({_M}$CN$30)>0,N({antes}{r})>0,{tudo}),N({_M}$CN$2)<={j + 1}')
            if not str(cel.value).startswith("=IF("):
                raise ValueError(f"itens_Consumidos!{cel.coordinate} fora do formato esperado.")
            cel.value = (f'=IF({ativo_valor}),IF(OR(A{r}="",{q}{r}="",C{r}=""),"",IFERROR(IF(OR({a}<0,{a}>{q}{r}),"",ROUND('
                         f'{parcela(f"({q}{r}-{a})", r, PRECOS[j])}+{parcela(a, r, PRECOS[j - 1])},2)),"")),{cel.value[1:]})')
        col, cel = f"${q}$2:${q}$200", ic[f"Y{j + 2}"]
        if f"COUNT({col})=0" not in str(cel.value):
            raise ValueError(f"itens_Consumidos!{cel.coordinate} fora do formato esperado.")
        cel.value = (f'=IF({ativo},COUNT({col})>0),IF(NOT(ISNUMBER($AD{j + 2})),"",'
                     f'{soma_ao_preco(f"SUMIFS({col},{nomes},{_IDS})", f"SUM({col})", formalizado)}),{cel.value[1:]})')
    vigente = f'CHOOSE($T$20,{",".join(_faixa("historico_VU", c) for c in PRECOS[1:])})'
    saldo = f'SUMIFS($BO$2:$BO$200,{_faixa("itens_Consumidos", "A")},{_IDS})'
    if not str(m["D33"].value).startswith("="):
        raise ValueError("MEMORIA_RESULTADOS!D33 fora do formato esperado.")
    m["D33"] = (f'=IF(AND({comprovado},$B$4="Itens",ISNUMBER(C33)),{soma_ao_preco(saldo, "B33", vigente)},'
                f'{m["D33"].value[1:]})')


def instalar(wb) -> None:
    from openpyxl.styles import Protection
    m = wb["MEMORIA_RESULTADOS"]
    novas = ("CM", "CN", "CO", "CP", "CQ")
    if any(m[f"{c}{r}"].value is not None for c in novas for r in range(1, 201)):
        raise ValueError("Memória da continuidade já ocupada.")
    for linha, (rotulo, formula) in formulas_memoria().items():
        m[f"CM{linha}"], m[f"CN{linha}"] = rotulo, formula
        m[f"CN{linha}"].protection = Protection(locked=True)
    m["CO1"], m["CP1"], m["CQ1"] = "VU_ANTERIOR_CALCULADO", "VU_EFEITO_MAXIMO", "RECOMPOSTO_SEM_ARREDONDAR"
    for c in novas:
        m.column_dimensions[c].hidden = True
    _campos_de_entrada(wb)
    _instalar_precos(wb)
    _composicao(wb)
    _retroativo_itens(wb)
    _consumo_ao_preco_formalizado(wb)
    _precluso_sem_consumo(wb)
    _consumo_atualizado_no_detalhe(wb)
    _arredondamento_de_precos(wb)
    _situacao_do_painel(wb)
    _quebra_de_impressao(wb)
    oficial = 'OR($CH$6="INATIVO",$CH$6="OK")'
    if m["CH5"].value.count(oficial) != 1:
        raise ValueError("MEMORIA_RESULTADOS!CH5 fora do formato esperado.")
    m["CH5"] = m["CH5"].value.replace(oficial, oficial + ',OR($CN$26="INATIVO",$CN$26="OK")')
    s = wb["RESULTADOS"]
    s["C13"] = f"={_M}$CN$28&({s['C13'].value[1:]})"
    from _conferencia_cruzada_1244 import instalar as instalar_conferencia_cruzada
    instalar_conferencia_cruzada(wb)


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
    seguinte = _data(p.cell(j + 3, 3).value) if j < 4 else None
    if seguinte and efeito >= seguinte and wb["MEMORIA_RESULTADOS"]["A301"].value == "CONSOLIDACAO_1245":
        return False  # efeito já no ciclo seguinte: a abertura do próprio ciclo não é a quantidade nessa data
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


def ajuste_historico(wb, n, corte, acrescimo, em_apuracao=()) -> dict:
    """Condição da adequação metodológica, refeita das entradas (sem ler MEMORIA_RESULTADOS!CN).

    ``acrescimo``: impacto dos ciclos em apuração + movimentos, que completam o VTA das opções.
    ``em_apuracao``: parcelas desses ciclos; diferença igual ao impacto delas é indício de duplicidade.
    """
    c, p, ir, m = (wb[x] for x in ("CONTROLE", "parametros", "itens_Remanesc", "MEMORIA_RESULTADOS"))
    k0 = primeiro_ciclo(wb, n)
    afetados = [j for j in range(1, k0) if _pct(p, j)]
    resposta = RESPOSTAS.get(c["G11"].value, "")
    r = dict(estado="NAO_APLICAVEL", ciclos=[f"C{j}" for j in afetados], recomposto=None, diferenca=None,
             deduzido=Decimal(0), integral=False, escolha_vencida=False)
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
        cheio = _c(original + _soma(_sem_arredondar(wb, j, k0) for j in afetados) + _soma(a["valor"] for a in incluidos))
        r["sem_arredondar"] = cheio
        # Contrato inteiro elegível é legítimo só com datas e execução registrada coerentes.
        sem_prova = inteiro and (_contradicao(wb, k0, afetados, corte) or _executado_antes(wb, afetados))
        if abs(dif) <= MEIO:
            estado = "INDICIO" if sem_prova else "CONFERIDO"
        elif abs(base - cheio) <= MEIO:
            estado = "INDICIO" if sem_prova else "ARREDONDAMENTO"
        elif dif < 0:
            estado = "SINAL_OPOSTO"
        elif any(abs(dif - _c(_impacto(x for x in em_apuracao if x["ciclo"] <= ate))) <= MEIO
                 for ate in {x["ciclo"] for x in em_apuracao}):
            estado = "DUPLICIDADE"
        elif _contradicao(wb, k0, afetados, corte):
            estado = "CONTRADICAO"
        else:
            estado = escolha_vigente(c["B18"].value, base, dif, _c(base + acrescimo)) or "PROPOSTO"
            r["escolha_vencida"] = estado == "PROPOSTO" and bool(str(c["B18"].value or "").strip())
            r["deduzido"] = dif if estado == "APLICADO" else Decimal(0)
    elif resposta == "SIM":
        estado = "INSUFICIENTE"
    elif inteiro:
        estado = "INDICIO"
    else:
        estado = "SEM_INDICIO" if resposta == "NAO" else "NAO_SEI"
    return {**r, "estado": estado}


def _sem_arredondar(wb, j, k0) -> Decimal:
    """Impacto de Cj com o preço cheio; item novo ou VU formalizado usam o preço da Coleta."""
    ir, h, p, pc = (wb[x] for x in ("itens_Remanesc", "historico_VU", "parametros", "posicao_contratual"))
    total = Decimal(0)
    for r, _ in _itens(wb):
        q, vu = _num(ir.cell(r, 2 * j + 3).value) or Decimal(0), _num(ir.cell(r, 3).value) or Decimal(0)
        original = not _num(pc[f"Y{r}"].value)
        formalizado = _num(ir[f"{COL_VU}{r}"].value) is not None and k0 == j + 1
        cheio = lambda k: vu * (_num(p.cell(k + 2, 6).value) or Decimal(0))
        da_coleta = lambda k: _num(h.cell(r, k + 3).value) or Decimal(0)
        total += q * ((cheio(j) if original and not formalizado else da_coleta(j))
                      - (cheio(j - 1) if original else da_coleta(j - 1)))
    return total


def _executado_antes(wb, afetados) -> bool:
    """Há execução registrada em ciclo anterior a algum reajuste já formalizado?"""
    metodo = wb["MEMORIA_RESULTADOS"]["B4"].value
    for j in range(max(afetados)):
        if metodo == "Itens":
            valores = (wb["itens_Consumidos"].cell(r, 5 + 2 * j).value for r in range(2, 201))
        else:
            aba, col, fim = ("itens_PC", 3, 5001) if metodo == "PCs" else ("financeiro", 2, 73)
            valores = (v for c, v in ((x[col - 1], x[3 if metodo == "PCs" else 2]) for x in wb[aba].iter_rows(
                min_row=2, max_row=fim, max_col=4, values_only=True)) if str(c or "").upper() == f"C{j}")
        if _soma(_num(v) for v in valores) > 0:
            return True
    return False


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
    iguais = (m["CN26"].value == situacao and (m["CN69"].value is True) is ajuste["escolha_vencida"] and m["CN20"].value == ajuste["estado"] and aplicado
              and abs((_num(m["CN21"].value) or Decimal(0)) - ajuste["deduzido"]) <= MEIO)
    if not iguais:
        situacao = "REVISAR"
    return dict(situacao=situacao, motivo=MOTIVOS.get(situacao, ""), aditivos_pendentes=float(pendente),
                reajuste_sobre_aditivos=float(reajuste))


def ajuste_para_resultado(ajuste) -> dict | None:
    """Forma pública da adequação metodológica (Web e documentos); None quando não há o que mostrar."""
    estado = ajuste["estado"]
    if estado in ("NAO_APLICAVEL", "SEM_INDICIO", "CONFERIDO"):
        return None
    f = lambda v: None if v is None else float(v)
    return dict(estado=estado, quantificado=estado in QUANTIFICADOS, aplicado=estado == "APLICADO",
                mantido=estado == "MANTIDO", metodologia={"APLICADO": APLICAR, "MANTIDO": MANTER}.get(estado, ""),
                ciclos=ajuste["ciclos"], recomposto=f(ajuste["recomposto"]), diferenca=f(ajuste["diferenca"]),
                sem_arredondar=f(ajuste.get("sem_arredondar")), valor_deduzido=f(ajuste["deduzido"]),
                sobre_valor_integral=ajuste["integral"], escolha_vencida=ajuste["escolha_vencida"],
                motivo=" ".join(x for x in (ESCOLHA_VENCIDA if ajuste["escolha_vencida"] else "", MOTIVOS.get(estado, "")) if x))


def titulos_da_demonstracao(ajuste) -> list[str]:
    adotada = lambda sim: f" {ADOTADA}" if sim else ""
    return ["Parcela", f"Resultado A: {TITULO_A}{adotada(ajuste['mantido'])}",
            f"Resultado B: {TITULO_B}{adotada(ajuste['aplicado'])}"]


def demonstracao(ajuste, *, base, impacto, movimentos, valor, oficial) -> list[tuple]:
    """Linhas (parcela, Resultado A, Resultado B, papel) iguais na Web e no Saneador; None = não deduzida."""
    sem = _c(_num(valor) + _num(ajuste["valor_deduzido"] or 0.0))
    linhas = [("Último VTA formalizado", base, base, "anterior"),
              ("(−) Diferença metodológica demonstrada", None, ajuste["diferenca"], "diferenca"),
              ("(=) VTA anterior (em B, recomposto)", base, ajuste["recomposto"], "atual"),
              (f"(+) {_IMPACTO}", impacto, impacto, "")]
    if round(movimentos or 0, 2):
        linhas.append(("(+/−) Alterações contratuais não incorporadas", movimentos, movimentos, ""))
    return linhas + [("(=) VTA projetado: oficial o da metodologia adotada" if oficial else "(=) VTA projetado (preliminar)",
                      float(sem), float(sem - _num(ajuste["diferenca"])), "oficial" if oficial else "")]


def ler_continuidade(wb) -> dict | None:
    """Marcador da Coleta 12.25 e, com VU formalizado diferente, o preço pago antes da apuração."""
    if not tem_continuidade(wb):
        return None
    m, precos, vigentes = wb["MEMORIA_RESULTADOS"], {}, {}
    coluna = lambda k: {str(h.cell(r, 1).value): h.cell(r, k + 3).value for r in range(2, 201)
                        if _num(h.cell(r, k + 3).value) is not None}
    h, n = wb["historico_VU"], int(_num(m["T20"].value) or 0)
    if m["A301"].value == "CONSOLIDACAO_1245" and m["B327"].value is True and n:
        # Regra das casas comprovada: o saldo é quantidade × preço (MEMORIA_RESULTADOS!D33).
        vigentes = coluna(n - (m["BI13"].value is True))
    k0, difere = _num(m["CN2"].value), _num(m["CN30"].value)
    if wb["CONTROLE"]["G17"].value == MODO and k0 and difere:
        precos, vigentes = coluna(int(k0) - 1), vigentes or coluna(n)
    return {"primeiro_ciclo": int(k0 or 0), "vu_formalizado": precos, "vu_vigente": vigentes,
            "antes_do_efeito": _antes_do_efeito(wb)}


def _antes_do_efeito(wb) -> dict[str, dict[str, Any]]:
    """Consumo anterior ao início do efeito, por ciclo, como em MEMORIA_RESULTADOS!CN70:CN73.

    ``base`` ao VU original e ``qtd`` por item somam as linhas, porque o item pode se repetir.
    """
    ic, m, saida = wb["itens_Consumidos"], wb["MEMORIA_RESULTADOS"], {}
    for j, coluna in ANTES_DO_EFEITO.items():
        modo = _num(m[f"CN{69 + j}"].value)
        if modo not in (2, 3):
            continue
        consumo = "GIKM"[j - 1]
        coluna = consumo if modo == 3 else coluna
        qtds, base, contradiz = {}, Decimal(0), False
        for r in range(2, 201):
            item, q = ic[f"A{r}"].value, _num(ic[f"{coluna}{r}"].value)
            if item in (None, "") or not q:
                continue
            qtds[str(item)] = qtds.get(str(item), Decimal(0)) + q
            base += q * (_num(ic[f"C{r}"].value) or 0)
            contradiz = contradiz or q > (_num(ic[f"{consumo}{r}"].value) or 0)
        if qtds:
            saida[f"C{j}"] = {"qtd": qtds, "base": float(base), "contradiz": contradiz, "tudo": modo == 3}
    return saida


def antes_do_efeito(leitura, ciclo) -> dict[str, Any]:
    """Vazio quando não há consumo anterior ao efeito, e nas Coletas anteriores à 12.25."""
    return ((leitura.get("continuidade_1244") or {}).get("antes_do_efeito") or {}).get(ciclo) or {}


def saldo_ao_vu_vigente(leitura, saldos) -> float | None:
    """Saldo por item ao preço do ciclo vigente (MEMORIA_RESULTADOS!D33); None sem VU diferente."""
    precos = (leitura.get("continuidade_1244") or {}).get("vu_vigente") or {}
    parcelas = [(_num(q), _num(precos.get(str(item)))) for item, q in saldos if q]
    if not precos or any(None in x for x in parcelas):
        return None
    return float(_c(_soma(q * vu for q, vu in parcelas)))


def consumo_ao_vu_formalizado(leitura, ciclo, so_com_efeito=False) -> Decimal | None:
    """Consumo do ciclo ao último VU formalizado (itens_Consumidos!Y); None sem VU diferente.

    ``so_com_efeito`` retira o consumo anterior ao início do efeito, que não gera retroativo.
    """
    antes = antes_do_efeito(leitura, ciclo).get("qtd") or {} if so_com_efeito else {}
    dados = leitura.get("continuidade_1244") or {}
    precos = dados.get("vu_formalizado") or {}
    if not precos or int(ciclo[1]) < dados["primeiro_ciclo"] - 1:
        return None
    base = Decimal(0)
    for item in (leitura.get("itens_consumidos_v10") or {}).get("itens") or []:
        qtd = _num(((item.get("consumos") or {}).get(ciclo) or {}).get("qtd"))
        if qtd:
            preco = _num(precos.get(str(item.get("item"))))
            if preco is None:
                return None
            base += qtd * preco
    return base - _soma(q * (_num(precos.get(item)) or 0) for item, q in antes.items())


def retroativo_ao_vu_formalizado(leitura, ciclo, fator_da_apuracao) -> float | None:
    """Consumo do ciclo ao VU do instrumento x reajustes em apuração; None sem VU diferente."""
    dados = leitura.get("continuidade_1244") or {}
    if not fator_da_apuracao or int(ciclo[1]) < (dados.get("primeiro_ciclo") or 0):
        return None
    base = consumo_ao_vu_formalizado(leitura, ciclo, so_com_efeito=True)
    return None if base is None else float(_c(base * (Decimal(str(fator_da_apuracao)) - 1)))


def alertas(wb) -> list[str]:
    """Mesmas mensagens de RESULTADOS C13, para a Web; a conferência cruzada tem quadro próprio."""
    if not tem_continuidade(wb) or wb["CONTROLE"]["G17"].value != MODO:
        return []
    m = wb["MEMORIA_RESULTADOS"]
    texto = str(m["CN28"].value or "").replace(str(m["CN61"].value or ""), "", 1).strip()
    return [texto] if texto else []
