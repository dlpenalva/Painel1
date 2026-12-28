"""Precisão exata, por célula, das fórmulas alteradas pela 12.43.

Substitui a normalização genérica ``sem_precisao`` (que igualava 2, 4 e 10 casas e
as duas folgas). Aqui cada campo tem valor literal: casas e folgas, na ordem em
que aparecem na fórmula. Célula fora da tabela não pode mudar em nada.

Os literais são escritos à mão a partir da regra (RP-10): quantidade a 10 casas,
dinheiro a 2, folga física 0,0000001, folga monetária 0,005. Não são obtidos do
módulo de produção. ``4`` em aditivos!N e AO é o tamanho de LEFT(...;4).
"""
from __future__ import annotations

import re

_CASAS = re.compile(r",(2|4|10)\)")
_FOLGA = re.compile(r"(?<![\d.])(0\.005|0\.0000001)(?!\d)")
_Q, _F = "10", "0.0000001"


def _t(aba, colunas, ini, fim, casas, folgas=""):
    return {(aba, c): (ini, fim, casas, folgas) for c in colunas.split()}


TABELA: dict[tuple[str, str], tuple[int, int, str, str]] = {
    **_t("itens_Remanesc", "M O Q AB AO AP AS AT AW AX BA BB BE BF", 2, 200, _Q),
    **_t("itens_Remanesc", "BK", 2, 200, "10 10 10 10"),
    **_t("itens_Remanesc", "BL", 2, 200, "2 2"),  # preço novo e anterior, em reais
    **_t("aditivos", "N", 2, 200, "10 4 4 10"),
    **_t("posicao_referencia", "C M N", 2, 200, _Q),
    **_t("CICLO_EM_EXECUCAO", "B", 13, 211, "10 10 10 10 10 10"),
    **_t("CICLO_EM_EXECUCAO", "C D I J M", 13, 211, _Q),
    **_t("CICLO_EM_EXECUCAO", "K", 13, 211, _Q, f"{_F} {_F}"),
    **_t("CICLO_EM_EXECUCAO", "P", 13, 211, "10 10 10 10"),
    **_t("posicao_contratual", "D E G H I L M P Q T U AB AC AD AE AF AG AH AI AJ AK", 2, 200, _Q),
    **_t("posicao_contratual", "K O S W", 2, 200, "10 10"),
    **_t("MEMORIA_RESULTADOS", "AH", 2, 200, "", f"{_F} 0.005"),  # quantidade, depois valor
    **_t("MEMORIA_RESULTADOS", "AI", 2, 200, "", _F),
    **_t("MEMORIA_RESULTADOS", "AO", 2, 200, "4 4 10 10 2", "0.005"),  # ...,2) e 0.005: valor
    **_t("MEMORIA_RESULTADOS", "AP", 2, 200, _Q, _F),
    **_t("MEMORIA_RESULTADOS", "AQ", 2, 200, "10 10 10"),
    **_t("MEMORIA_RESULTADOS", "BA BN", 2, 200, _Q),
    **_t("MEMORIA_RESULTADOS", "BG", 2, 200, "", f"{_F} {_F}"),
    **_t("MEMORIA_RESULTADOS", "E F G", 258, 262, _Q),
    **_t("GRAFICOS", "E", 60, 64, "10 10 10 10 10"),
}
CELULAS: dict[tuple[str, str], tuple[str, str]] = {
    ("MEMORIA_RESULTADOS", "BB2"): ("", f"{_F} {_F}"),
    ("MEMORIA_RESULTADOS", "BF11"): ("", f"{_F} {_F}"),
    ("MEMORIA_RESULTADOS", "AL13"): (_Q, ""),
    ("MEMORIA_RESULTADOS", "B32"): (_Q, ""),
    ("MEMORIA_RESULTADOS", "B33"): (_Q, ""),
    ("MEMORIA_RESULTADOS", "B273"): (_Q, ""),
    ("MEMORIA_RESULTADOS", "T52"): (_Q, ""),
    ("GRAFICOS", "E65"): ("10 10 10", ""),
}


def precisao(formula: str) -> tuple[str, str]:
    return " ".join(_CASAS.findall(formula)), " ".join(_FOLGA.findall(formula))


def esperada(aba: str, celula: str):
    if (aba, celula) in CELULAS:
        return CELULAS[aba, celula]
    col, linha = re.fullmatch(r"([A-Z]+)(\d+)", celula).groups()
    faixa = TABELA.get((aba, col))
    return faixa[2:] if faixa and faixa[0] <= int(linha) <= faixa[1] else None


# Ramos da RP-13 (último VTA formalizado), literais: (texto inserido, fecho no fim da fórmula).
_BLOQUEIO = '=IF($BF$11="BLOQUEADO","",'
RAMOS: dict[tuple[str, str], tuple[str, str]] = {
    ("MEMORIA_RESULTADOS", "B35"): ("IF($CH$7=TRUE,ROUND(SUM($AQ$2:$AQ$200),10),", _BLOQUEIO),
    ("MEMORIA_RESULTADOS", "C35"): ("IF($CH$7=TRUE,$AL$12,", _BLOQUEIO),
    ("MEMORIA_RESULTADOS", "D35"): ("IF($CH$7=TRUE,$AL$11,", _BLOQUEIO),
    **{("MEMORIA_RESULTADOS", f"{c}{10 + n}"): (f'IF(AND($CH$8=TRUE,$B$4="{m}",$T$20={n}),0,', "=")
       for n in range(1, 5) for c, m in (("B", "Financeiro"), ("C", "PCs"), ("D", "Itens"))},
    **{("RESULTADOS_DETALHE", f"B{16 + n}"): (
        f"IF(AND(MEMORIA_RESULTADOS!$CH$8=TRUE,MEMORIA_RESULTADOS!$T$20={n}),0,", "=")
       for n in range(1, 5)},
}


def sem_ramo(aba: str, celula: str, formula):
    """Retira só o ramo exato da célula; qualquer outra mudança continua aparecendo."""
    if (aba, celula) == ("MEMORIA_RESULTADOS", "W52") and isinstance(formula, str):
        from tests._camada_1244 import sem_arredondamento_w52
        formula = sem_arredondamento_w52(formula)
    ramo, antes = RAMOS.get((aba, celula), ("", ""))
    if ramo and isinstance(formula, str) and formula.startswith(antes + ramo) and formula.endswith(")"):
        return antes + formula[len(antes + ramo):-1]
    return formula


def conferir(aba: str, celula: str, atual, anterior) -> None:
    """``atual`` é ``anterior`` com exatamente a precisão declarada para a célula."""
    atual, anterior = sem_ramo(aba, celula, atual), sem_ramo(aba, celula, anterior)
    declarada = esperada(aba, celula)
    if declarada is None or not isinstance(atual, str):
        assert atual == anterior, (aba, celula)
        return
    assert precisao(atual) == declarada, (aba, celula, precisao(atual))
    corpo = lambda f: _FOLGA.sub("#", _CASAS.sub(",#)", f))
    assert corpo(atual) == corpo(anterior), (aba, celula)
