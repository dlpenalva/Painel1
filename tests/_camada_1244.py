"""Prova diferencial da Coleta 12.25: descreve, por literal, SOMENTE o que a 12.44
acrescentou às fórmulas homologadas de RESULTADOS. A fórmula anterior segue intacta por dentro."""
from __future__ import annotations

import re

_M = "MEMORIA_RESULTADOS!"
_DET = "RESULTADOS_DETALHE!$B$"
# Resultados A e B lado a lado, com as mesmas parcelas.
QUADRO_1244 = {
    "B16": '"Parcela"', "C16": _M + "$CN$38", "D16": _M + "$CN$44",
    "B17": '"Último VTA formalizado"', "C17": _M + "$CN$35", "D17": _M + "$CN$35",
    "B18": '"(-) Diferença metodológica demonstrada"', "C18": '"Não deduzida"', "D18": _M + "$CN$36",
    "B19": '"(=) VTA anterior (em B, recomposto)"', "C19": _M + "$CN$35", "D19": _M + "$CN$37",
    "B20": '"(+) Impacto exclusivo do reajuste em apuração"', "C20": _DET + "84", "D20": _DET + "84",
    "B21": '"(+/-) Alterações contratuais não incorporadas"', "C21": _DET + "85", "D21": _DET + "85",
    "B22": f'IF({_M}$CH$5="OFICIAL","(=) VTA projetado: oficial o da metodologia adotada","(=) VTA projetado (preliminar)")',
    "C22": _M + "$CN$45", "D22": _M + "$CN$42",
}
# Célula que não existia: quadro da conferência cruzada, só espelho da memória.
NOVAS_1244 = {"B13": "=" + _M + "$CN$62"}


def titulo_do_quadro(celula, texto):
    """B16:D16 eram títulos fixos; o texto homologado segue por dentro do envoltório exato."""
    return f'=IF({_M}$CN$27=TRUE,{QUADRO_1244[celula]},"{texto or ""}")'


# Painel: sem VTA oficial, "VALIDADO" nunca é exibido (G6 consulta a classificação CH5).
_G6 = (f'=IF(AND(LEFT(STATUS_RESULTADOS,8)="VALIDADO",{_M}$CH$5<>"OFICIAL"),'
       f'IF({_M}$CH$5="PRELIMINAR","CONFERIR","BASE INSUFICIENTE"),')


# 12.26: VTA oficial com retroativo de Itens pendente não é apuração validada.
_G6_1226 = (f'=IF(AND(LEFT(STATUS_RESULTADOS,8)="VALIDADO",OR({_M}$B$326,AND({_M}$B$318,{_M}$CH$5="OFICIAL"))),'
            '"PENDENTE DE CONFIRMAÇÃO",')


def com_continuidade(celula, formula):
    """Forma 12.43 -> forma 12.44, exata."""
    if celula == "C13":
        inicio = f"={_M}$CH$22&("
        assert formula.startswith(inicio)
        # PD-5: os alertas de CH22 abrem C13; 12.26: em seguida, a pendência do retroativo e das casas do preço.
        return f"{inicio}{_M}$B$323&({_M}$CN$28&({formula[len(inicio):]}))"
    if celula == "G6":
        return f"{_G6_1226}{_G6[1:]}{formula[1:]}))"
    if celula in QUADRO_1244:
        return f"=IF({_M}$CN$27=TRUE,{QUADRO_1244[celula]},{formula[1:]})"
    return formula


def sem_continuidade(celula, formula):
    """Forma 12.44 -> forma 12.43, exigindo o texto acrescentado."""
    if celula not in QUADRO_1244:
        return formula
    prefixo = f"=IF({_M}$CN$27=TRUE,{QUADRO_1244[celula]},"
    assert formula.startswith(prefixo) and formula.endswith(")"), formula[:200]
    return "=" + formula[len(prefixo):-1]


def historico_vu(coluna, linha, formula):
    """historico_VU D:G com o ramo do VU formalizado (itens_Remanesc BQ) em volta da fórmula exata."""
    i, bq, k0 = "CDEFG".index(coluna), f"itens_Remanesc!$BQ{linha}", _M + "$CN$2"
    ativo = f'AND(CONTROLE!$G$17="Último VTA formalizado",ISNUMBER({bq}),N({bq})>0,N({k0})>=2)'
    anterior = (f"=IF(AND({ativo},{k0}<={i + 1}),IF({k0}={i + 1},{bq},"
            f'IFERROR(ROUND({bq}*$L${i + 2}/INDEX($L$2:$L$6,{k0}),2),"")),{formula[1:]})')
    return anterior


def preco_na_origem(coluna, linha, anterior):
    """12.26: (historico_VU, memória). A fórmula anterior vai para a memória sem arredondar e a regra
    das casas é aplicada uma única vez, só nos ciclos em apuração."""
    i, r = "CDEFG".index(coluna), 300 + linha
    x, bq, k0 = f"{_M}${'TUVWX'[i]}${r}", f"itens_Remanesc!$BQ{linha}", f"N({_M}$CN$2)"
    partida = (f'IF(AND(CONTROLE!$G$17="Último VTA formalizado",N({bq})>0,{k0}>=2,{k0}<={i + 1}),{bq},'
               f"itens_Remanesc!$C{linha})")
    historico = (f"=IF(ISNUMBER({x}),IF({x}={partida},{x},ROUND(ROUND({x},10)-IF({k0}<={i},{_M}$B$328,0),"
                 f"IF({k0}<={i},{_M}$B$329,2))),{x})")
    memoria = re.sub(rf"(?<![!:$A-Z])\$A{linha}(?!\d)", f"historico_VU!$A{linha}", anterior)
    memoria = re.sub(r"(?<![!:$A-Z])\$L\$", "historico_VU!$L$", memoria)
    inicio = "ROUND(itens_Remanesc!"
    assert memoria.count(inicio) == 3
    while inicio in memoria:
        i = memoria.index(inicio)
        fim = memoria.index(",2)", i)
        while memoria[i:fim].count("(") - memoria[i:fim].count(")") != 1:
            fim = memoria.index(",2)", fim + 1)
        memoria = f"{memoria[:i]}({memoria[i + 6:fim]}){memoria[fim + 3:]}"
    return historico, memoria


def sem_preco_comprovado(celula, formula):
    """itens_Consumidos H/J/L/N e Y: retira o ramo do preço comprovado (BQ), exigindo a condição exata.

    O ramo só liga com o último VTA, BQ divergente (em H/J/L/N, também com consumo anterior ao efeito
    informado ou efeito posterior ao corte) e o ciclo da célula a partir do último formalizado."""
    j = int(celula[1:]) - 2 if celula[0] == "Y" else "HJLN".index(celula[0]) + 1
    if j < 1:
        return formula
    q = "GIKM"[j - 1]
    difere = f"N({_M}$CN$30)>0"
    if celula[0] != "Y":
        difere = f"OR({difere},N({('AQ', 'AR', 'AS', 'AT')[j - 1]}{celula[1:]})>0,{_M}$CN${69 + j}=3)"
    if j > 1 and celula[0] != "Y":  # 12.26: retira o reajuste anterior do consumido antes do efeito dele
        sobra = f"{_M}${('AK', 'AL', 'AM')[j - 2]}${300 + int(celula[1:])}"
        inicio, meio, fim = f"=IF(N({sobra})=0,", ",ROUND(", f"-{sobra},2))"
        assert formula.startswith(inicio) and formula.endswith(fim), formula[:200]
        corpo = formula[len(inicio):-len(fim)]
        n = (len(corpo) - len(meio)) // 2
        assert corpo == corpo[:n] + meio + corpo[:n], celula  # os dois ramos são a mesma fórmula
        formula = "=" + corpo[:n]
    if celula[0] != "Y":  # 12.26: com a regra das casas comprovada, Itens também usa quantidade × preço
        regra = f',AND({_M}$B$327,{_M}$B$4="Itens",N({_M}$CN$2)>0,N({_M}$CN$2)<={j}))'
        assert formula.startswith("=IF(OR(AND(") and formula.count(regra) == 1, formula[:200]
        formula = formula.replace("=IF(OR(AND(", "=IF(AND(", 1).replace(regra, "")
    cond = (f'=IF(AND(CONTROLE!$G$17="Último VTA formalizado",{difere},N({_M}$CN$2)<={j + 1}'
            + (f",COUNT(${q}$2:${q}$200)>0)," if celula[0] == "Y" else "),"))
    assert formula.startswith(cond) and formula.endswith(")"), formula[:200]
    marca = f'"")),IF({_M}$BI${16 + j}>0,' if celula[0] != "Y" else f'"")),IF(COUNT(${q}$2:${q}$200)=0,'
    assert formula.count(marca) == 1, celula
    return "=" + formula[formula.index(marca) + 5:-1]


_FIM_W52 = '"REVISE — DECOMPOSICOES DO VTA DIVERGENTES"'
_RAMO_W52 = ('IF($CN$43=TRUE,"VALORES CORRESPONDENTES, SALVO ARREDONDAMENTO DOS PRECOS UNITARIOS",'
             f'{_FIM_W52})')


# Ramo da 12.43 (_mesma_base_1243) que esta prova diferencial ainda não descrevia.
_RAMO_DATA_1243 = ('IF(AND(ISNUMBER($CH$9),ISNUMBER($W$50),ABS(ROUND(N($W$50)-N($CH$9),2))<=$D$4),'
                   '"VALORES CORRESPONDENTES NA DATA DO EFEITO",')


def sem_arredondamento_w52(formula):
    """Retira só os ramos exatos: arredondamento de preços (12.44) e data do efeito (12.43)."""
    # 12.26: a mesma exceção também vale quando MEMORIA_RESULTADOS!B335 prova que só o arredondamento difere.
    formula = formula.replace("IF(OR($CN$43=TRUE,$B$335=TRUE),", "IF($CN$43=TRUE,")
    formula = formula.replace(_RAMO_W52, _FIM_W52)
    if formula.count(_RAMO_DATA_1243) == 1 and formula.endswith(")"):
        formula = formula.replace(_RAMO_DATA_1243, "")[:-1]
    return formula
