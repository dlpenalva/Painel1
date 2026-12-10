# -*- coding: utf-8 -*-
"""Formatação condicional vigente de itens_PC (estabilização 12.34).

Cada faixa tem origem documentada; o inventário é exato (endereço e
fórmula), para que nenhuma regra nova entre sem aparecer no diff.
"""
from __future__ import annotations

CAP = 5001

REGRAS_ITENS_PC = {
    # Coleta 12.1 — orientação do método no cabeçalho (MEMORIA AI1 = 1..4).
    "A1:L1 AE1:AH1": ["$AI$1=1", "$AI$1=2", "$AI$1=3", "$AI$1=4"],
    # Etapas 26C/26G — linha incompleta sem efeito definido (para no 1º) e
    # efeito "Nao" em vermelho, cobrindo a capacidade canônica.
    f"A2:L{CAP}": ['AND(OR($A2<>"",$B2<>"",$D2<>"",$G2<>""),$L2="")', '$L2="Nao"'],
    # Coleta 12.0 — PC_PAGO com grafia diferente (âmbar) e inválido (vermelho).
    f"G2:G{CAP}": [
        'AND($AD2<>"",$AD2<>"INVALIDO",EXACT($G2,$AD2)=FALSE)',
        '$AD2="INVALIDO"',
    ],
    # VTA-POT-1 (tools/aplicar_vta_potencial_pc.py) — destaque do retroativo
    # potencial nos dois quadros por ciclo.
    "S3:S9": ["N($S3)<>0"],
    "S12:S18": ["N($S12)<>0"],
}


def regras_itens_pc(ws) -> dict[str, list[str]]:
    return {
        str(faixa.sqref): [f for regra in regras for f in (regra.formula or [])]
        for faixa, regras in ws.conditional_formatting._cf_rules.items()
    }
