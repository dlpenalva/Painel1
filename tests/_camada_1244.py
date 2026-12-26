"""Prova diferencial da Coleta 12.25: descreve, por literal, SOMENTE o que a 12.44
acrescentou às fórmulas homologadas de RESULTADOS. A fórmula anterior segue intacta por dentro."""
from __future__ import annotations

_M = "MEMORIA_RESULTADOS!"
_OK = _M + '$CN$20="AUTORIZADO"'
_DET = "RESULTADOS_DETALHE!$B$"
_IMPACTO = '"(+) Impacto exclusivo do reajuste em apuração"'
_SO_IMPACTO = '"Somente os reajustes desta apuração. Não incide sobre a diferença metodológica."'
_MOVIMENTOS, _G19 = '"(+/-) Alterações contratuais não incorporadas"', '"Valor líquido informado em CONTROLE G19."'
QUADRO_1244 = {
    "B17": '"VTA formalizado pela metodologia anterior"',
    "C17": _M + "$CN$35",
    "D17": '"Instrumento: "&CONTROLE!$G$9&"."',
    "B18": f'IF({_OK},"(-) Redução decorrente da adequação metodológica",{_IMPACTO})',
    "C18": f"IF({_OK},{_M}$CN$36,{_DET}84)",
    "D18": f'IF({_OK},"Autorizada em: "&CONTROLE!$B$19&". Deduzida uma única vez.",{_SO_IMPACTO})',
    "B19": f'IF({_OK},"(=) VTA recomposto pela metodologia atual",{_MOVIMENTOS})',
    "C19": f"IF({_OK},{_M}$CN$37,{_DET}85)",
    "D19": f'IF({_OK},"Reajustes anteriores recompostos, em base comparável.",{_G19})',
    "B20": f'IF({_OK},{_IMPACTO},"(=) VTA preliminar, antes da adequação metodológica")',
    "C20": f"IF({_OK},{_DET}84,VTA_FINAL)",
    "D20": f'IF({_OK},{_SO_IMPACTO},"Resultado atual, sem a redução proposta.")',
    "B21": f'IF({_OK},{_MOVIMENTOS},"(-) Redução proposta por diferença metodológica")',
    "C21": f"IF({_OK},{_DET}85,{_M}$CN$36)",
    "D21": f"IF({_OK},{_G19},{_M}$CN$44)",
    "B22": f'IF({_OK},IF({_M}$CH$5="OFICIAL","(=) VTA Oficial","(=) VTA preliminar, não validado"),'
           '"(=) VTA projetado após adequação metodológica (preliminar)")',
    "C22": _M + "$CN$42",
    "D22": _M + "$CN$38",
}
# Painel: sem VTA oficial, "VALIDADO" nunca é exibido (G6 consulta a classificação CH5).
_G6 = (f'=IF(AND(LEFT(STATUS_RESULTADOS,8)="VALIDADO",{_M}$CH$5<>"OFICIAL"),'
       f'IF({_M}$CH$5="PRELIMINAR","CONFERIR","BASE INSUFICIENTE"),')


def com_continuidade(celula, formula):
    """Forma 12.43 -> forma 12.44, exata."""
    if celula == "C13":
        inicio = f"={_M}$CH$22&("
        assert formula.startswith(inicio)
        return f"{inicio}{_M}$CN$28&({formula[len(inicio):]})"
    if celula == "G6":
        return f"{_G6}{formula[1:]})"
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
_RAMO_W52 = ('IF($CN$43=TRUE,"VALORES CORRESPONDENTES, SALVO ARREDONDAMENTO DOS PRECOS UNITARIOS",'
             f'{_FIM_W52})')


# Ramo da 12.43 (_mesma_base_1243) que esta prova diferencial ainda não descrevia.
_RAMO_DATA_1243 = ('IF(AND(ISNUMBER($CH$9),ISNUMBER($W$50),ABS(ROUND(N($W$50)-N($CH$9),2))<=$D$4),'
                   '"VALORES CORRESPONDENTES NA DATA DO EFEITO",')


def sem_arredondamento_w52(formula):
    """Retira só os ramos exatos: arredondamento de preços (12.44) e data do efeito (12.43)."""
    formula = formula.replace(_RAMO_W52, _FIM_W52)
    if formula.count(_RAMO_DATA_1243) == 1 and formula.endswith(")"):
        formula = formula.replace(_RAMO_DATA_1243, "")[:-1]
    return formula
