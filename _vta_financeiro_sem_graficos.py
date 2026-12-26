"""Cl8us 12.42 — referência financeira oficial sem a prévia de GRAFICOS.

Até a 12.42 (5ffe929), a prova da referência financeira segura lia o quadro
de apresentação ``GRAFICOS!D/F/H/J 60:65``: ``BD7`` (12.35), ``BH4`` e ``BH5``
(12.36, aditivos). O ramo direto do C1 (``BT2``) já não dependia dele, mas os
ciclos C2–C4 e os contratos com aditivos sim. Alterar, apagar ou deixar de
recalcular a prévia gráfica mudava o VTA oficial.

Esta camada não cria um segundo motor nem muda a prova econômica. As mesmas
grandezas, geradas pelas mesmas funções, passam a ser calculadas em
``MEMORIA_RESULTADOS!BV:BZ`` (oculta), e as três fórmulas oficiais são
redirecionadas para elas:

* ``BW`` data da referência (abertura C0..C4 e posição atual);
* ``BX`` execução financeira atualizada até a data (mesma cobertura de
  competências, mesma trava da competência parcial);
* ``BY`` saldo atualizado na data;
* ``BZ`` VTA da referência, só quando não há movimentos e a fotografia é
  válida (exigência original de ``J60:J65``);
* ``BZ8`` referência preferencial do ciclo vigente (equivalente a ``G66``),
  conferida pelo leitor Python.

Somente o ramo do Financeiro é reproduzido: nenhuma célula do espelho lê
``T49``, ``BD`` ou ``BH`` (sem dependência circular). Permanecem as provas
de cobertura, identidade A1, execução igual a ``D20 + B21``, fotografias
válidas e, havendo aditivos, a prova específica ``BH3``. A aba GRAFICOS
continua exibindo a prévia, sem participar do VTA oficial.
"""
from __future__ import annotations

MARCADOR = "FIN_REFERENCIA_SEM_GRAFICOS_1242"
COLUNAS = ("BV", "BW", "BX", "BY", "BZ")
LINHA_POSICAO = 7  # GRAFICOS!65
CELULA_PREFERENCIAL = "BZ8"  # GRAFICOS!G66
CELULAS_REDIRECIONADAS = ("BD7", "BH4", "BH5")

# GRAFICOS (linha 60 + k) -> MEMORIA_RESULTADOS (linha 2 + k).
SUBSTITUICOES = (
    ("GRAFICOS!$J$60:$J$64", "$BZ$2:$BZ$6"),
    ("GRAFICOS!$F$60:$F$64", "$BX$2:$BX$6"),
    ("GRAFICOS!$H$60:$H$64", "$BY$2:$BY$6"),
    ("GRAFICOS!$D$60:$D$64", "$BW$2:$BW$6"),
    ("GRAFICOS!$J$65", "$BZ$7"),
    ("GRAFICOS!$F$65", "$BX$7"),
    ("GRAFICOS!$H$65", "$BY$7"),
    ("GRAFICOS!$D$65", "$BW$7"),
)

_M = "MEMORIA_RESULTADOS!"
_SEM_MOVIMENTOS = (f'AND(COUNTA(aditivos!$A$2:$A$200,aditivos!$B$2:$B$200,aditivos!$D$2:$D$200)=0,'
                   f'{_M}$T$48=0,{_M}$B$24="",{_M}$B$25="",N({_M}$N$263)=0)')


def _formulas_espelho() -> dict[str, str]:
    from _conferencia_vta_financeiro import _formula_execucao
    from _fotografias_economicas import _saldo_na_abertura, _sem_movimento_posterior

    f: dict[str, str] = {"BV1": MARCADOR}
    for linha in range(2, LINHA_POSICAO + 1):
        atual = linha == LINHA_POSICAO
        k = linha - 2
        fonte = 72 if atual else 67 + k
        f[f"BV{linha}"] = "ATUAL" if atual else f"C{k}"
        f[f"BW{linha}"] = f'=IF(ISNUMBER(RESULTADOS!C{fonte}),RESULTADOS!C{fonte},"")'
        f[f"BX{linha}"] = _formula_execucao(60 + k, not atual, "E", data=f"$BW{linha}", corte_mensal=atual)
        saldo = f'IF(ISNUMBER(RESULTADOS!D{fonte}),RESULTADOS!D{fonte},"")'
        if not atual:
            # Sem movimento posterior à abertura, saldo da RESULTADOS; com movimento,
            # o saldo da quantidade na data (mesma regra da 12.37 em GRAFICOS!H).
            saldo = f'IF({_sem_movimento_posterior(k)},{saldo},{_saldo_na_abertura(k)})'
        f[f"BY{linha}"] = "=" + saldo
        valida = (f'AND({_M}$W$49=1,CICLO_EM_EXECUCAO!$C$3=CONTROLE!$B$2)' if atual
                  else f'{_M}$W${41 + k}=1')
        f[f"BZ{linha}"] = (f'=IF(AND({_M}$B$4="Financeiro",{_SEM_MOVIMENTOS},{valida},'
                           f'ISNUMBER(BX{linha}),ISNUMBER(BY{linha})),ROUND(BX{linha}+BY{linha},2),"")')
    abertura = 'INDEX($BZ$2:$BZ$6,MATCH(CONTROLE!$B$2,parametros!$B$2:$B$6,0))'
    f["BV8"] = "PREFERENCIAL"
    f[CELULA_PREFERENCIAL] = (f'=IFERROR(IF(AND(ISNUMBER($BZ$7),{_M}$W$49=1,'
                              f'CICLO_EM_EXECUCAO!$C$3=CONTROLE!$B$2),$BZ$7,'
                              f'IF(ISNUMBER({abertura}),{abertura},"")),"")')
    return f


def redirecionar(formula: str) -> str:
    """Troca as referências à prévia gráfica pelo espelho; recusa sobras."""
    if not isinstance(formula, str) or not formula.startswith("="):
        raise ValueError("Fórmula oficial não reconhecida para redirecionamento.")
    for antigo, novo in SUBSTITUICOES:
        formula = formula.replace(antigo, novo)
    if "GRAFICOS!" in formula:
        raise ValueError("Referência à prévia de GRAFICOS fora da forma conhecida.")
    return formula


def instalar_referencia_sem_graficos(wb) -> None:
    """Instala o espelho e redireciona BD7/BH4/BH5 (idempotente)."""
    m = wb["MEMORIA_RESULTADOS"]
    if m["BV1"].value == MARCADOR:
        return
    if m["BD1"].value != "VTA_REFERENCIA_SEGURA_1214":
        raise ValueError("Referência financeira segura ausente; instale-a antes.")
    for col in COLUNAS:
        for linha in range(1, 9):
            if m[f"{col}{linha}"].value is not None:
                raise ValueError("Área MEMORIA_RESULTADOS!BV:BZ ocupada.")
    for endereco, formula in _formulas_espelho().items():
        m[endereco] = formula
    for linha in range(2, LINHA_POSICAO + 1):
        m[f"BW{linha}"].number_format = "dd/mm/yyyy"  # como GRAFICOS!D60:D65
    for col in COLUNAS:
        m.column_dimensions[col].hidden = True
    for endereco in CELULAS_REDIRECIONADAS:
        # BH4/BH5 só existem com a camada de aditivos 12.36; BD7 é obrigatória.
        if endereco != "BD7" and m[endereco].value is None:
            continue
        m[endereco] = redirecionar(m[endereco].value)
