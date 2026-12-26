"""Prova diferencial da Coleta 12.25: descreve, por literal, SOMENTE o que a 12.44
acrescentou às fórmulas homologadas de RESULTADOS. A fórmula anterior segue intacta por dentro."""
from __future__ import annotations

_M = "MEMORIA_RESULTADOS!"
_OK = _M + '$CN$20="AUTORIZADO"'
QUADRO_1244 = {
    "B17": '"Último valor contratual formalizado"',
    "C17": _M + "$CN$35",
    "D17": '"Instrumento: "&CONTROLE!$G$9&"."',
    "B18": f'IF({_OK},"(-) Ajuste decorrente da metodologia anterior","Ajuste histórico proposto (não deduzido)")',
    "C18": _M + "$CN$36",
    "D18": f'IF({_OK},"Autorizado em: "&CONTROLE!$B$19&". Deduzido uma única vez.","Proposta para análise. Só é '
           'deduzida depois de autorizada e registrada em CONTROLE B18 e B19.")',
    "B19": f'IF({_OK},"(=) Valor contratual após ajuste","Valor contratual após ajuste, se autorizado")',
    "C19": _M + "$CN$37",
    "D19": '"Valor recomposto dos reajustes anteriores, em base comparável."',
    "B20": '"(+) Impacto dos reajustes em apuração"',
    "C20": "RESULTADOS_DETALHE!$B$84",
    "D20": '"Somente os reajustes desta apuração. Não incide sobre a diferença histórica."',
    "B21": '"(+/-) Alterações contratuais não incorporadas"',
    "C21": "RESULTADOS_DETALHE!$B$85",
    "D21": '"Valor líquido informado em CONTROLE G19."',
    "B22": f'IF({_M}$CH$5="OFICIAL","(=) VTA Oficial",IF({_OK},"(=) VTA preliminar, não validado",'
           '"(=) VTA preliminar, sem o ajuste proposto"))',
    "C22": "VTA_FINAL",
    "D22": _M + "$CN$38",
}


def com_continuidade(celula, formula):
    """Forma 12.43 -> forma 12.44, exata."""
    if celula == "C13":
        inicio = f"={_M}$CH$22&("
        assert formula.startswith(inicio)
        return f"{inicio}{_M}$CN$28&({formula[len(inicio):]})"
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
    return (f"=IF(AND({ativo},{k0}<={i + 1}),IF({k0}={i + 1},{bq},"
            f'IFERROR(ROUND({bq}*$L${i + 2}/INDEX($L$2:$L$6,{k0}),2),"")),{formula[1:]})')


_FIM_W52 = '"REVISE — DECOMPOSICOES DO VTA DIVERGENTES"'
_RAMO_W52 = ('IF(AND($BF$8="INCREMENTAL",$AT$4="OK",ABS(N($W$51))<=ROUND(0.005*MAX(0,'
             'SUM(itens_Remanesc!$BK$2:$BK$200)-SUM(INDIRECT("CICLO_EM_EXECUCAO!C13:C211"))),2)),'
             f'"VALORES CORRESPONDENTES, SALVO ARREDONDAMENTO DOS PRECOS UNITARIOS",{_FIM_W52})')


# Ramo da 12.43 (_mesma_base_1243) que esta prova diferencial ainda não descrevia.
_RAMO_DATA_1243 = ('IF(AND(ISNUMBER($CH$9),ISNUMBER($W$50),ABS(ROUND(N($W$50)-N($CH$9),2))<=$D$4),'
                   '"VALORES CORRESPONDENTES NA DATA DO EFEITO",')


def sem_arredondamento_w52(formula):
    """Retira só os ramos exatos: arredondamento de preços (12.44) e data do efeito (12.43)."""
    formula = formula.replace(_RAMO_W52, _FIM_W52)
    if formula.count(_RAMO_DATA_1243) == 1 and formula.endswith(")"):
        formula = formula.replace(_RAMO_DATA_1243, "")[:-1]
    return formula
