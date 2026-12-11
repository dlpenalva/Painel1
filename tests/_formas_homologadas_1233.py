# -*- coding: utf-8 -*-
"""Camadas deliberadas aplicadas sobre fórmulas homologadas antigas.

Saneamento das falhas preexistentes (estabilização 12.34, base 42eaf29).

Vários testes antigos congelaram a fórmula de uma célula canônica (VTA,
retroativo, remanescente, status) na forma em que ela foi homologada. Depois
disso, releases documentadas envolveram essas fórmulas em travas ou
precisão adicionais, sem mudar o núcleo. Este módulo descreve cada camada
por literal e de forma independente do código de produção:

* o núcleo legado continua escrito no teste (a finalidade original);
* a camada é uma troca literal com origem identificada;
* qualquer outra diferença, no núcleo ou na camada, reprova o teste.

Origem das camadas (conferida no código e no histórico):

* COERENCIA_120 — Coleta 12.0, coerência método × fonte
  (``_coleta_oficial._TRECHOS_COERENCIA_120``). Quando a fonte do método
  está vazia (MEMORIA_RESULTADOS!T58 = 1), o retroativo some, o status vai a
  REVISE e a completude vai a REVISE. É *fail-closed*.
* POSICAO_118 — Coleta 11.8, posição atual informada pelo fiscal
  (``MEMORIA_RESULTADOS!T49``/``T51``). Com posição válida, o saldo oficial é
  o medido no corte (T51) e não a soma da posição contratual.
* PRECISAO_124 — Coleta 12.4, ``tools/aplicar_coleta_124_precisao_saldo.py``:
  agregações monetárias fecham em duas casas (``ROUND(...,2)``) e o resumo
  por ciclo de ``itens_PC`` passou a começar na linha 3 (linha 2 =
  cabeçalho), daí ``$O$3:$O$7`` com deslocamento ``-3``.
"""
from __future__ import annotations

M = "MEMORIA_RESULTADOS!"
BLOQUEIO_COERENCIA = f"{M}$T$58=1"


def corpo(formula: str) -> str:
    assert isinstance(formula, str) and formula.startswith("="), formula
    return formula[1:]


def coerencia_120(legado: str, valor_bloqueado: str = '""') -> str:
    """Envoltório externo da Coleta 12.0 (fonte do método vazia)."""
    return f"=IF({BLOQUEIO_COERENCIA},{valor_bloqueado},{corpo(legado)})"


def coerencia_120_no_or(legado: str) -> str:
    """Status global: a trava entra como primeira condição do OR."""
    antigo = '=IF(OR($H$8="REVISE",'
    assert legado.startswith(antigo), legado
    return legado.replace(antigo, f'=IF(OR({BLOQUEIO_COERENCIA},$H$8="REVISE",', 1)


def posicao_118(legado: str, celula_posicao: str = "$T$51", local: bool = True) -> str:
    """Saldo oficial medido no corte quando a posição atual é válida (T49=1)."""
    prefixo = "" if local else M
    return (
        f"=IF({prefixo}$T$49=1,{prefixo}{celula_posicao},{corpo(legado)})"
    )


def precisao_124(expr: str) -> str:
    """Agregação monetária fechada em duas casas."""
    return f"ROUND({expr},2)"


def resumo_pc_124(trecho: str) -> str:
    """Resumo por ciclo de itens_PC: linhas 2..6 -> 3..7 e índice -2 -> -3."""
    novo = trecho
    for col in "OPQRS":
        novo = novo.replace(f"${col}$2:${col}$6", f"${col}$3:${col}$7")
        novo = novo.replace(f"{col}$2:${col}$6", f"{col}$3:${col}$7")
    novo = novo.replace(")-2>=1", ")-3>=1").replace(")-2<", ")-3<")
    for col in "OQ":
        novo = novo.replace(f"itens_PC!${col}$2>", f"itens_PC!${col}$3>")
        novo = novo.replace(f"itens_PC!${col}$2+", f"itens_PC!${col}$3+")
        novo = novo.replace(f"itens_PC!${col}$2,", f"itens_PC!${col}$3,")
    return novo
