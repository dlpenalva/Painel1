"""Extensões deliberadas da Coleta 12.14 sobre fórmulas homologadas.

Testes anteriores à 12.14 comparam células da Coleta gerada com o template
homologado. A candidata envolve algumas dessas fórmulas em ramos que só
ativam com entradas novas (Financeiro pendente AL2>0, fonte "Último VTA
formalizado" em CONTROLE!G17, PC temporal com CONTROLE!G29="Sim", prova da
posição PC na Coleta 12.14). O ramo padrão mantém a fórmula homologada
integral.

Este módulo descreve, por literal, a única diferença aceita em cada célula.
Qualquer outra alteração (no núcleo homologado ou no ramo novo) faz o teste
falhar. As formas foram conferidas no diferencial célula a célula entre a
Coleta gerada pela produção (bf9e637) e pela candidata.
"""
from __future__ import annotations

MODO_ULTIMO_VTA = "Último VTA formalizado"
PC_TEMPORAL_ATIVO = 'AND($B$4="PCs",CONTROLE!$G$30="Sim")'
PC_TEMPORAL_INVALIDO = f'AND({PC_TEMPORAL_ATIVO},$AY$202<>"OK")'
PC_TEMPORAL_SELECIONADO = f'AND({PC_TEMPORAL_ATIVO},$T$49=1)'
PC_ABERTURA_COMPLETA = 'AND($B$4="PCs",ISNUMBER($T$26),$T$26=0)'
PEND_ITENS = (
    'OR(COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + pendência")>0,'
    'COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + outros + pendência")>0,'
    'COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + glosa + pendência")>0)'
)
CELULAS_RESULTADOS_1214 = (
    "C9", "D9", "D10", "E10", "C13", "D17", "D18", "D20", "C21", "D21", "C22", "D22",
)


def _corpo(formula: str) -> str:
    assert isinstance(formula, str) and formula.startswith("="), formula
    return formula[1:]


def _financeiro_pendente(destino: str, legado: str) -> str:
    return f'=IF($AL$2>0,IF($AL$9="OK",{destino},""),{_corpo(legado)})'


def formula_esperada(aba: str, celula: str, legado: str) -> str:
    """Fórmula exata esperada na Coleta 12.14 gerada a partir do template."""
    if aba == "MEMORIA_RESULTADOS":
        if celula == "B26":
            historico = _financeiro_pendente("$AL$8", legado)
            incremental = (
                f'=IF(CONTROLE!$G$17="{MODO_ULTIMO_VTA}",IF(AT4="OK",AT2,""),'
                f"{_corpo(historico)})"
            )
            return f'=IF(OR($BD$2="BLOQUEADO",$BD$3="BLOQUEADO"),"",{_corpo(incremental)})'
        destinos = {"B35": "$AL$13", "C35": "$AL$12", "D35": "$AL$11"}
        if celula == "D35":
            # Itens Consumidos 12.14: saldo medido no corte quando a prova BB2 passa.
            itens = 'IF($B$4="Itens",D33,"")'
            assert legado.count(itens) == 1
            legado = legado.replace(itens, 'IF($B$4="Itens",IF($BB$2=1,$AL$11,D33),"")')
        if celula in destinos:
            return _financeiro_pendente(destinos[celula], legado)
        if celula == "T25":
            return f'=IF({PC_TEMPORAL_INVALIDO},"CALCULO MANUAL REQUERIDO",{_corpo(legado)})'
        if celula == "T40":
            return f'=IF({PC_TEMPORAL_INVALIDO},"",{_corpo(legado)})'
        if celula == "T49":
            from _pc_posicao_1214 import formula_prova_pc

            posicao = f"=IF({PC_ABERTURA_COMPLETA},IF({formula_prova_pc()},1,0),{_corpo(legado)})"
            pc = f'=IF({PC_TEMPORAL_ATIVO},IF($AY$202="OK",1,0),{_corpo(posicao)})'
            return f'=IF($BD$2="ATUAL",1,{_corpo(pc)})'
        if celula == "T50":
            posicao = (
                f"=IF(AND({PC_ABERTURA_COMPLETA},$T$49=1),"
                f"ROUND(SUM(CICLO_EM_EXECUCAO!$F$13:$F$211),2),{_corpo(legado)})"
            )
            return f"=IF({PC_TEMPORAL_SELECIONADO},$AY$201,{_corpo(posicao)})"
        destinos = {"T51": "$AL$11", "T52": "$AL$13", "T53": "$AL$12"}
        if celula in destinos:
            return f"=IF({PC_TEMPORAL_SELECIONADO},{destinos[celula]},{_corpo(legado)})"
        if celula == "W50":
            trecho = 'IFERROR(SUM(INDIRECT("CICLO_EM_EXECUCAO!G13:G211")),0)'
            assert legado.count(trecho) == 1
            return legado.replace(trecho, f"IF({PC_TEMPORAL_SELECIONADO},$T$51,{trecho})")
        if celula == "W52":
            antigo = 'IF($T$49=1,"POSICAO ATUAL SEM FOTOGRAFIA'
            assert legado.count(antigo) == 1
            anterior = legado.replace(
                antigo, 'IF(AND($T$49=1,$T$26>0),"POSICAO ATUAL SEM FOTOGRAFIA'
            ).replace(
                "REVISE — DECOMPOSICOES DO VTA NAO RECONCILIADAS",
                "REVISE — DECOMPOSICOES DO VTA DIVERGENTES",
            )
            return f'=IF($BD$2="ATUAL","POSICAO ATUAL - REFERENCIA FINANCEIRA COMPROVADA",{_corpo(anterior)})'
        if celula == "E26":
            antigo = "OR($T$49=1,AND(ISNUMBER($W$51)"
            assert legado.count(antigo) == 1
            anterior = legado.replace(antigo, "OR(AND($T$49=1,$T$26>0),AND(ISNUMBER($W$51)")
            return f'=IF(OR($BD$2="BLOQUEADO",$BD$3="BLOQUEADO"),"REVISE - REFERENCIA/CADEIA HISTORICA",{_corpo(anterior)})'
    if aba == "RESULTADOS":
        fin = "MEMORIA_RESULTADOS!$AL$2>0"
        novo_pot = f'OR({fin},AND(METODO_RETROATIVO="Itens",{PEND_ITENS}))'
        if celula == "D9":
            return (
                f'=IF({fin},IF(MEMORIA_RESULTADOS!$AL$9="OK",MEMORIA_RESULTADOS!$AL$5,""),'
                f'IF(AND(METODO_RETROATIVO="Itens",{PEND_ITENS}),MEMORIA_RESULTADOS!$AL$21,'
                f"{_corpo(legado)}))"
            )
        if celula == "C13":
            from _guia_visual_vta import formula_alerta_vta

            return formula_alerta_vta(legado)
        if celula == "D20":
            from _guia_visual_vta import formula_observacao_vta

            return formula_observacao_vta()
        ramos = {
            "C9": (fin, "MEMORIA_RESULTADOS!$AL$20"),
            "D10": (novo_pot, '"Parcela potencial; não é valor reconhecido a pagar."'),
            "E10": (novo_pot, '"Reconhecido + potencial; não autoriza pagamento."'),
            "C21": (novo_pot, "MEMORIA_RESULTADOS!$AL$22"),
            "D21": (novo_pot, '"VTA excluindo a parcela potencial, somente para referência."'),
            "C22": (novo_pot, 'IF(MEMORIA_RESULTADOS!$AL$2>0,SUMIF(financeiro!$Q$2:$Q$73,"<0"),'
                              'SUMIF(itens_Consumidos!$AO$2:$AO$6,"<0"))'),
            "D22": (novo_pot, '"Potencial negativo exige avaliação específica; VTA bloqueado quando negativo."'),
            "D17": (fin, '"Principal pago e executado não pago, sem retroativos."'),
            "D18": (fin, '"Reconhecido sobre o pago + potencial sobre o principal pendente."'),
        }
        if celula in ramos:
            gatilho, novo = ramos[celula]
            return f"=IF({gatilho},{novo},{_corpo(legado)})"
    if aba == "RESULTADOS_DETALHE" and celula == "A39":
        posicao = (
            '=IF(AND(MEMORIA_RESULTADOS!$B$4="PCs",MEMORIA_RESULTADOS!$T$49=1,'
            'MEMORIA_RESULTADOS!$T$26=0),"Posição atual validada: consumo físico e '
            'saldo na mesma referência da abertura; potencial PC separado.",'
            f"{_corpo(legado)})"
        )
        pc = (
            '=IF(AND(MEMORIA_RESULTADOS!$B$4="PCs",CONTROLE!$G$30="Sim",'
            'MEMORIA_RESULTADOS!$AY$202="OK"),"Posição física reconstruída no corte; '
            'execução anterior por PC e potencial separados.",'
            f"{_corpo(posicao)})"
        )
        return (
            '=IF(AND(MEMORIA_RESULTADOS!$B$4="Itens",MEMORIA_RESULTADOS!$BB$2=1),'
            '"Itens Consumidos: saldo remanescente oficial medido no corte (CICLO_EM_EXECUCAO), '
            'coincidente item a item com o consumo declarado.",'
            f"{_corpo(pc)})"
        )
    return legado


# 12.33 — travas econômicas (auditoria independente E1/E3/E4, A2, A4).
# Envoltório mais externo, instalado depois das camadas 12.14. Literais
# escritos aqui de forma independente do módulo de produção.
_T = 'MEMORIA_RESULTADOS!$BF$5="BLOQUEADO"'
_A2 = 'MEMORIA_RESULTADOS!$BF$7="DECOMPOSICAO"'
_A4 = 'MEMORIA_RESULTADOS!$BF$8="INCREMENTAL"'
TRAVAS_1233 = {
    **{("MEMORIA_RESULTADOS", cel): ('$BF$11="BLOQUEADO"', '""')
       for cel in ("B35", "C35", "D35")},
    ("MEMORIA_RESULTADOS", "B26"): ('$BF$5="BLOQUEADO"', '""'),
    # 12.37: saldo executivo (SALDO_REMANESCENTE_ATUAL) com o mesmo bloqueio A3N.
    ("RESULTADOS_DETALHE", "B38"): ('MEMORIA_RESULTADOS!$BF$11="BLOQUEADO"', '""'),
    ("RESULTADOS_DETALHE", "C38"): ('MEMORIA_RESULTADOS!$BF$11="BLOQUEADO"',
                                    '"Saldo nao emitido: fontes de posicao contraditorias (A3N)"'),
    ("MEMORIA_RESULTADOS", "E26"): ('$BF$5="BLOQUEADO"', '"REVISE - VTA BLOQUEADO (VER MEMORIA_RESULTADOS!BF6)"'),
    ("RESULTADOS_DETALHE", "B3"): (_T, '"REVISE"'),
    ("RESULTADOS", "D20"): (_T, "MEMORIA_RESULTADOS!$BF$6"),
    ("RESULTADOS", "C9"): (_A2, "MEMORIA_RESULTADOS!$AG$2"),
    ("RESULTADOS", "E9"): (_A2, "MEMORIA_RESULTADOS!$AG$2"),
    ("RESULTADOS", "C10"): (_A2, '"Itens consumidos: a decomposição do reajuste por ciclo não é retroativo '
                                 'reconhecido (não há evidência de pagamento); ver RESULTADOS_DETALHE."'),
    ("RESULTADOS", "E10"): (_A2, '"Sem retroativo reconhecido neste método sem evidência de pagamento."'),
    ("RESULTADOS_DETALHE", "A83"): (_A4, '"Último VTA formalizado"'),
    ("RESULTADOS_DETALHE", "B83"): (_A4, "ROUND(CONTROLE!$G$8,2)"),
    ("RESULTADOS_DETALHE", "C83"): (_A4, '"Base formalizada informada em CONTROLE (G8)."'),
    ("RESULTADOS_DETALHE", "A84"): (_A4, '"(+) Impacto elegível do reajuste"'),
    ("RESULTADOS_DETALHE", "B84"): (_A4, "ROUND(SUM(itens_Remanesc!$BL$2:$BL$200),2)"),
    ("RESULTADOS_DETALHE", "C84"): (_A4, '"Quantidade elegível na data do efeito x (VU novo - VU anterior); '
                                         'já contém o retroativo."'),
    ("RESULTADOS_DETALHE", "A85"): (_A4, '"(+) Movimentos líquidos não incorporados"'),
    ("RESULTADOS_DETALHE", "B85"): (_A4, "ROUND(N(CONTROLE!$G$19),2)"),
    ("RESULTADOS_DETALHE", "C85"): (_A4, '"Alterações contratuais ainda não refletidas no último VTA (CONTROLE G19)."'),
    ("RESULTADOS", "D17"): (_A4, '"Base formalizada informada em CONTROLE (G8)."'),
    ("RESULTADOS", "D18"): (_A4, '"Impacto elegível do reajuste; já contém o retroativo."'),
    ("RESULTADOS", "D19"): (_A4, '"Movimentos líquidos ainda não incorporados ao último VTA."'),
}


# Envoltório interno (instalado antes do externo): E6 suprime o retroativo
# reconhecido quando há novo item com VU já reajustado.
_E6 = 'MEMORIA_RESULTADOS!$BF$9="BLOQUEADO"'
TRAVAS_1233_INTERNAS = {
    ("RESULTADOS", "C9"): (_E6, '"—"'),
    ("RESULTADOS", "E9"): (_E6, '"—"'),
}


# Coleta 12.17 (Cl8us 12.36, Issue #218): E3 resolvida só com a prova BI2
# (consumo do ciclo vigente antes do efeito informado e conferido). Sem a prova,
# o último argumento é a fórmula 12.33 integral. Ver _travas_temporais_1236.
TRAVAS_1236 = {
    ("MEMORIA_RESULTADOS", "T50"): ("AND($BI$2=TRUE,$T$49=1)", "ROUND(SUM($BJ$2:$BJ$200),2)"),
    ("MEMORIA_RESULTADOS", "T23"): ("AND($BI$2=TRUE,$T$49<>1)", "ROUND(SUM($BK$2:$BK$200),2)"),
    ("RESULTADOS_DETALHE", "B36"): (
        "AND(MEMORIA_RESULTADOS!$BI$2=TRUE,MEMORIA_RESULTADOS!$T$49<>1,MEMORIA_RESULTADOS!$W$49=1)",
        "ROUND(SUM(MEMORIA_RESULTADOS!$BJ$2:$BJ$200),2)"),
}


def envolver_1233(aba: str, celula: str, base: str) -> str:
    """Aplica, na ordem de instalação, os envoltórios 12.33 da célula."""
    for tabela in (TRAVAS_1233_INTERNAS, TRAVAS_1233):
        if (aba, celula) in tabela:
            cond, novo = tabela[(aba, celula)]
            base = f"=IF({cond},{novo},{_corpo(base)})"
    return base


def envolver_1236(aba: str, celula: str, base: str) -> str:
    """Aplica o envoltório 12.36 (E3) sobre a forma 12.33 da célula."""
    if (aba, celula) in TRAVAS_1236:
        cond, novo = TRAVAS_1236[(aba, celula)]
        base = f"=IF({cond},{novo},{_corpo(base)})"
    return base


# Coleta 12.17: substituições exatas (uma ocorrência) da camada 12.36. Selo do VTA:
# N() evita ROUND("") = #VALUE! quando W51 é texto vazio (defeito anterior; ISNUMBER mantém
# a exigência de número). Registrada por literal, independente do módulo de produção.
SUBSTITUICOES_1236 = {
    ("MEMORIA_RESULTADOS", "E26"): ("AND(ISNUMBER($W$51),ROUND($W$51,2)=0)",
                                    "AND(ISNUMBER($W$51),ROUND(N($W$51),2)=0)"),
}


# Coleta 12.17 (Cl8us 12.36, RP-1 — docs/REGRAS_PRIMARIAS_CL8US.md): o retroativo
# potencial de PCs integra o VTA uma única vez (_potencial_pc_cobertura_1236) e, com o
# VTA fechado, RESULTADOS não expõe parcela intermediária (_apresentacao_bloqueio_1236).
# Envoltórios externos exatos: a forma anterior da célula segue íntegra como último
# argumento. Condições e valores ECONÔMICOS por literal; os textos de apresentação vêm
# da camada, mas só podem atuar com potencial JÁ CONTEMPLADO (BP4 > 0).
_BP4 = "N(MEMORIA_RESULTADOS!$BP$4)"
RP1_1236_ECONOMICOS = {
    ("RESULTADOS", "D9"): (
        'AND(METODO_RETROATIVO="PCs",NOT(N(MEMORIA_RESULTADOS!$AL$2)>0),'
        f'ISNUMBER(RETROATIVO_POTENCIAL_VTA),{_BP4}>0)',
        "MEMORIA_RESULTADOS!$BP$2"),   # espelho do positivo apurado; RESULTADOS não calcula
}
# Células da aba RESULTADOS com envoltório 12.36 (RP-1 ou apresentação de bloqueados).
CELULAS_RESULTADOS_RP1_1236 = ("D9", "B10", "D10", "D18", "C17", "C18", "C19", "C21")
BLOQUEIO_1236 = {
    ("RESULTADOS", c): ("NOT(ISNUMBER(RESULTADOS_DETALHE!$B$86))", "MEMORIA_RESULTADOS!$AG$2")
    for c in ("C17", "C18", "C19", "C21")
}
# Trocas exatas (uma ocorrência cada, na ordem de instalação).
SUBSTITUICOES_RP1_1236 = (
    ("MEMORIA_RESULTADOS", "T39", "SUM($T$42:$T$46)", "$BP$5"),
    ("MEMORIA_RESULTADOS", "T47", "$T$41-$T$39", "$T$41-$BP$2"),
    ("itens_PC", "S19", "N(MEMORIA_RESULTADOS!$T$39),2)",
     f"N(MEMORIA_RESULTADOS!$T$39)+{_BP4},2)"),
    ("RESULTADOS_DETALHE", "E8", "ROUND(N($D$22)+N(RETROATIVO_POTENCIAL_VTA),2)",
     f"ROUND(N($D$22)+N(RETROATIVO_POTENCIAL_VTA)+{_BP4},2)"),
    ("RESULTADOS_DETALHE", "B62", "ROUND(N($D$22)+N(RETROATIVO_POTENCIAL_VTA),2)",
     f"ROUND(N($D$22)+N(RETROATIVO_POTENCIAL_VTA)+{_BP4},2)"),
    ("MEMORIA_RESULTADOS", "T66", "ROUND(RESULTADOS_DETALHE!$D$22+RETROATIVO_POTENCIAL_VTA,2)",
     "ROUND(RESULTADOS_DETALHE!$D$22+RETROATIVO_POTENCIAL_VTA+N($BP$4),2)"),
    ("MEMORIA_RESULTADOS", "T67", '"&FIXED(RETROATIVO_POTENCIAL_VTA,2)&', '"&FIXED(N($BP$2),2)&'),
    ("MEMORIA_RESULTADOS", "T67", "IF(RETROATIVO_POTENCIAL_VTA>0,",
     "IF(OR(RETROATIVO_POTENCIAL_VTA>0,N($BP$2)>0),"),
    # PCs do ciclo vigente anteriores à fotografia de referência (BP8 = base +
    # reconhecido): consumo fora da abertura/posição valorizada, somado uma vez.
    ("MEMORIA_RESULTADOS", "T25", "ROUND($T$21+$T$22+$T$50+$T$23+$T$39,2)",
     "ROUND($T$21+$T$22+$BP$8+$T$50+$T$23+$T$39,2)"),
    ("MEMORIA_RESULTADOS", "T40", "ROUND($T$21+$T$22+$T$50+$T$23,2)",
     "ROUND($T$21+$T$22+$BP$8+$T$50+$T$23,2)"),
    ("RESULTADOS_DETALHE", "B83", "MEMORIA_RESULTADOS!$T$21+MEMORIA_RESULTADOS!$T$22+IF(",
     "MEMORIA_RESULTADOS!$T$21+MEMORIA_RESULTADOS!$T$22+MEMORIA_RESULTADOS!$BP$8+IF("),
)
ROTULOS_RP1_1236 = {
    ("MEMORIA_RESULTADOS", "S39"): (
        "Retroativo potencial INCORPORADO ao VTA como parcela ADICIONAL (parcelas POSITIVAS, "
        "PC a PC, ainda nao contempladas na execucao/saldo valorizados; ver BP1:BP8)"),
    ("MEMORIA_RESULTADOS", "S40"): "VTA-PC antes da parcela potencial adicional",
    ("MEMORIA_RESULTADOS", "AG33"): "VTA antes da parcela potencial adicional (referência)",
}


def _rp1_envoltorio(aba: str, celula: str):
    if (aba, celula) in RP1_1236_ECONOMICOS:
        return RP1_1236_ECONOMICOS[(aba, celula)]
    import _potencial_pc_cobertura_1236 as rp1
    if (aba, celula) not in rp1.ENVOLTORIOS:
        return None
    cond, novo = rp1.ENVOLTORIOS[(aba, celula)]
    assert f"{_BP4}>0" in cond and novo.startswith('"'), (aba, celula)  # só texto, só contemplado
    return cond, novo


def _corpo_qualquer(legado) -> str:
    if isinstance(legado, str) and legado.startswith("="):
        return legado[1:]
    return '"' + str(legado).replace('"', '""') + '"'


def envolver_rp1_1236(aba: str, celula: str, base):
    """Trocas RP-1, envoltório RP-1 e apresentação de bloqueados, na ordem de instalação."""
    if (aba, celula) == ("itens_PC", "M19"):
        import _potencial_pc_cobertura_1236 as rp1
        assert "MEMORIA_RESULTADOS!$T$39" in str(base)
        assert "MEMORIA_RESULTADOS!$BP$2" in rp1._M19 and "MEMORIA_RESULTADOS!$BP$4" in rp1._M19
        return rp1._M19
    for aba_t, celula_t, antigo, novo in SUBSTITUICOES_RP1_1236:
        if (aba_t, celula_t) == (aba, celula):
            assert isinstance(base, str) and base.count(antigo) == 1, (aba, celula, antigo)
            base = base.replace(antigo, novo)
    envoltorio = _rp1_envoltorio(aba, celula)
    if envoltorio:
        base = f"=IF({envoltorio[0]},{envoltorio[1]},{_corpo_qualquer(base)})"
    if (aba, celula) in BLOQUEIO_1236:
        cond, novo = BLOQUEIO_1236[(aba, celula)]
        base = f"=IF({cond},{novo},{_corpo(base)})"
    return base


def formula_esperada_1233(aba: str, celula: str, legado: str) -> str:
    """Forma exata na Coleta gerada: extensão 12.14 + travas 12.33 + resolução E3 12.36
    + RP-1 e apresentação de bloqueados (12.36) + terminologia da dedução (R7, 12.37)."""
    from _terminologia_deducao import reescrever_formula

    if (aba, celula) == ("MEMORIA_RESULTADOS", "W50"):
        base = _formula_esperada_1242(aba, celula, legado)
        assert base.endswith(",2))")
        return base[:-4] + '+IF(AND($B$4="Financeiro",$AL$9="OK",CICLO_EM_EXECUCAO!$D$5=CONTROLE!$B$3),$AL$4+$AL$5,0),2))'
    if (aba, celula) in ENVOLTORIOS_1243:
        cond, novo = ENVOLTORIOS_1243[(aba, celula)]
        return f"=IF({cond},{novo},{_corpo(_formula_esperada_1242(aba, celula, legado))})"
    return _formula_esperada_1242(aba, celula, legado)


# 12.43 / Coleta 12.24: saldo indisponível com motivo, em volta da forma 12.42.
ENVOLTORIOS_1243 = {
    ("RESULTADOS_DETALHE", "B38"): ('MEMORIA_RESULTADOS!$CB$5<>""', '""'),
    ("RESULTADOS", "F10"): ('AND(MEMORIA_RESULTADOS!$CB$6<>"",NOT(ISNUMBER(F9)))', "MEMORIA_RESULTADOS!$CB$6"),
}


def _formula_esperada_1242(aba: str, celula: str, legado: str) -> str:
    from _terminologia_deducao import reescrever_formula

    base = envolver_1236(aba, celula, envolver_1233(aba, celula, formula_esperada(aba, celula, legado)))
    if (aba, celula) in SUBSTITUICOES_1236:
        antigo, novo = SUBSTITUICOES_1236[(aba, celula)]
        assert base.count(antigo) == 1, (aba, celula)
        base = base.replace(antigo, novo)
    # R7 (12.37) é a última etapa da geração (_coleta_oficial): só altera fórmulas que
    # leem o tipo de ajuste ou exibem as mensagens antigas da dedução.
    base = reescrever_formula(envolver_rp1_1236(aba, celula, base))
    if aba == "RESULTADOS":
        return _referencia_1237(celula, base)
    if aba == "MEMORIA_RESULTADOS":
        if celula == "W48":
            assert base.endswith("$W$54,2))")
            return base[:-4] + '+IF(AND($B$4="PCs",$W$46=$T$20),N($BP$8),0),2))'
        if celula == "W50":
            assert base.endswith(",2))")
            return base[:-4] + '+IF(AND($B$4="PCs",$T$49=1),N($BP$8),0),2))'
        if celula == "W52":
            return base.replace('"RECONCILIADO"', '"VALORES CORRESPONDENTES"')
    return base


def assert_identica_ou_extensao_1214(aba: str, celula: str, legado, obtido) -> None:
    """Igualdade com o template, ou a extensão 12.14/12.33/12.36 exata desta célula."""
    if isinstance(legado, str) and legado.startswith("="):
        esperado = formula_esperada_1233(aba, celula, legado)
    elif (aba, celula) == ("RESULTADOS", "F8"):
        esperado = _referencia_1237(celula, legado)
    elif (aba, celula) in ROTULOS_RP1_1236:
        esperado = ROTULOS_RP1_1236[(aba, celula)]
    elif _rp1_envoltorio(aba, celula):
        esperado = envolver_rp1_1236(aba, celula, legado)
    else:
        esperado = legado
    assert obtido == esperado, (
        f"{aba}!{celula} difere do template fora da extensão 12.14 aceita"
    )


def _referencia_1237(celula, anterior):
    """Contrato literal. Só os quatro endereços de apresentação podem mudar."""
    m = "MEMORIA_RESULTADOS!"
    por_pc = f'AND({m}$B$4="PCs",{m}$T$49<>1)'
    fisica = f'{m}$T$49=1'
    historico = f'{m}$BF$8<>"INCREMENTAL"'
    def rotulo(titulo, ref):
        return (f'"{titulo}"&IF(AND(ISNUMBER({ref}),{ref}>0),'
                f'" "&RIGHT("0"&DAY({ref}),2)&"/"&RIGHT("0"&MONTH({ref}),2)&"/"&YEAR({ref}),"")')
    abertura = rotulo("Saldo na abertura", m+"$BP$7")
    pos = rotulo("Saldo físico", m+"$W$70")
    if celula == "B19":
        return f'=IF(AND({historico},OR({por_pc},{fisica})),IF({por_pc},{abertura},{pos}),{_corpo(anterior)})'
    if celula == "D19":
        return (f'=IF(AND({historico},{por_pc}),"Abertura ajustada usada no VTA. O consumo posterior '
                f'reduz o saldo elegível para a projeção.",{_corpo(anterior)})')
    if celula == "F9":
        return (f'=IF(OR({m}$BF$2="BLOQUEADO",{m}$BI$14=TRUE,{m}$BF$11="BLOQUEADO"),{m}$AG$2,'
                f'IF({m}$BI$13=TRUE,IF(ISNUMBER({m}$D$35),{m}$D$35,{m}$AG$2),{_corpo(anterior)}))')
    if celula == "F8":
        # Fechamento 12.37: o saldo estimado é datado pelo horizonte da execução deduzida
        # (posição W70 com W49 = 1; corte em Itens sem ela; senão RESULTADOS_DETALHE!B35).
        estimado = rotulo("Saldo estimado",
                          f'IF(AND({m}$W$49=1,ISNUMBER({m}$W$70)),{m}$W$70,'
                          f'IF(AND({m}$B$4="Itens",ISNUMBER(CONTROLE!$B$3)),CONTROLE!$B$3,'
                          f'RESULTADOS_DETALHE!$B$35))')
        atual = rotulo("Saldo no corte", "CONTROLE!$B$3")
        isolado = rotulo("Físico fora do VTA", m+"$W$70")
        return (f'=IF({m}$BF$11="BLOQUEADO","Saldos divergentes",IF({m}$BF$2="BLOQUEADO",'
                f'"Sem abertura ou posição",IF({m}$BI$14=TRUE,"Preço indeterminado",IF(NOT(ISNUMBER(F9)),'
                f'"Saldo indisponível",IF(AND({m}$BI$13=TRUE,{por_pc}),{abertura},IF({m}$BI$13=TRUE,{atual},'
                f'IF(AND({m}$W$49=1,{m}$B$4="Financeiro",NOT(ISNUMBER({m}$B$26)),ISNUMBER({m}$W$69),'
                f'F9={m}$W$69),{isolado},IF({fisica},{pos},{estimado}))))))))')
    return anterior


def c13_corte_mensal(formula):
    """Envelope exato da 12.42 (+ possível inversão fora do Financeiro, 12.43)."""
    m = "MEMORIA_RESULTADOS!"
    prefixo = "".join(f'IF({m}$BT${i}<>"",{m}$BT${i},' for i in (8, 14, 6, 11, 12))
    # 12.43 (RP-11): a pendência do bloco M:R, quando houver, substitui a mensagem.
    # RP-12: em seguida, a pendência da abertura no meio do mês.
    return (f'=IF({m}$CF$9<>"",{m}$CF$9,IF({m}$CG$9<>"",{m}$CG$9,' + prefixo + formula[1:]
            + f')))))&IF({m}$BT$10<>"",CHAR(10)&{m}$BT$10,"")'
            f'&IF(AND({m}$B$4<>"Financeiro",{m}$CB$7<>""),CHAR(10)&{m}$CB$7,"")))')


# 12.43 (RP-13): situação do VTA e quadro da conferência. Prefixos externos exatos;
# a fórmula homologada segue intacta por dentro.
_CH5 = "MEMORIA_RESULTADOS!$CH$5"
B8_1243 = (f'=IF({_CH5}="OFICIAL","VTA OFICIAL VALIDADO",IF({_CH5}="PRELIMINAR",'
           '"VTA PRELIMINAR — NÃO VALIDADO","VTA INDISPONÍVEL — BASE INSUFICIENTE"))')
_PRECO = '=IF(MEMORIA_RESULTADOS!$CH$4=TRUE,"{}",'
# Prefixo e sufixo exatos em torno da fórmula homologada.
ENVELOPES_1243 = {
    "B9": ('=IF(AND(NOT(ISNUMBER(VTA_FINAL)),ISNUMBER(MEMORIA_RESULTADOS!CH3)),MEMORIA_RESULTADOS!CH3,', ")"),
    "B20": (f'=IF({_CH5}="OFICIAL",', f',IF({_CH5}="PRELIMINAR","(=) VTA preliminar, não validado","(=) VTA indisponível"))'),
    "C12": ('=IF(OR(G6="BASE INSUFICIENTE",G6="CONFERIR",G6="PENDENTE DE CONFIRMAÇÃO"),G6,', ")"),
    # PD-5: os alertas de MEMORIA_RESULTADOS!CH22 abrem C13 em qualquer situação.
    "C13": ("=MEMORIA_RESULTADOS!$CH$22&(" + _PRECO[1:] + 'IF(AND(AND(MEMORIA_RESULTADOS!$BQ$24,MEMORIA_RESULTADOS!$BQ$29="BQ"),G6<>"REVISE"),'
            'MEMORIA_RESULTADOS!$BQ$33&" Veja as parcelas no quadro de conferência (linha 85).",', ")))"),
    # RP-13: a nota de D32 termina com o aviso da posição física (CH20).
    "D32": ("=", "&MEMORIA_RESULTADOS!$CH$20"),
    "D27": (f'=IF({_CH5}="OFICIAL",', f',IF({_CH5}="PRELIMINAR","Valor preliminar, não validado. Confira a situação '
            'da apuração.","VTA indisponível. Faltam informações para o cálculo."))'),
}
QUADRO_1243 = {f"{col}{r}" for r in range(86, 92) for col in "DG"} | {"B92"}
# Quadros 1 e 2: valores só espelhados de MEMORIA_RESULTADOS!CI:CK, mais a nota em G.
COMPARATIVO_1243 = {f"{col}{r}" for r in range(96, 114) for col in "CDEG"}
C14_1243 = (f'=IF({_CH5}="OFICIAL","VTA validado. A formalização ainda depende das verificações documentais do '
            f'Cl8us.",IF({_CH5}="PRELIMINAR","Valor para análise. Não use em Termo de Apostila, minuta ou DOU.",'
            '"Sem VTA nesta apuração. Complete as informações indicadas acima."))')
AMBAR_1243 = 'OR($C$12="CONFERIR",$C$12="PENDENTE DE CONFIRMAÇÃO",$C$12="BASE INSUFICIENTE")'


def situacao_1243(celula, esperado):
    from _travas_economicas_1233 import MOTIVO_PRECO
    from tests._camada_1244 import com_continuidade  # 12.44: envoltório externo exato
    if celula not in ENVELOPES_1243:
        return com_continuidade(celula, esperado)
    prefixo, sufixo = ENVELOPES_1243[celula]
    return com_continuidade(celula, prefixo.replace("{}", MOTIVO_PRECO) + esperado[1:] + sufixo)
