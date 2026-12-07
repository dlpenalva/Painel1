"""Oráculo independente de composição do VTA; uso em testes, não em produção.

Entradas econômicas já apuradas pelo método competente. Não infere
pagamento como execução física, nem converte informação ausente em zero.
"""
from decimal import Decimal, ROUND_HALF_UP

CENTAVO = Decimal("0.01")


def dinheiro(valor):
    if valor is None or isinstance(valor, bool):
        raise ValueError("Valor econômico não informado")
    d = Decimal(str(valor))
    if not d.is_finite():
        raise ValueError("Valor econômico inválido")
    return d.quantize(CENTAVO, rounding=ROUND_HALF_UP)


def valor_posicao(quantidade, vu):
    if quantidade is None or vu is None:
        raise ValueError("Quantidade ou preço ausente")
    q, p = Decimal(str(quantidade)), Decimal(str(vu))
    if not q.is_finite() or not p.is_finite() or q < 0 or p < 0:
        raise ValueError("Quantidade ou preço inválido")
    return dinheiro(q * p)


def impacto_parcela(quantidade, vu_anterior, vu_novo):
    """Diferença dos valores econômicos antes e depois, na mesma quantidade."""
    return dinheiro(valor_posicao(quantidade, vu_novo)
                    - valor_posicao(quantidade, vu_anterior))


def reconstruir(*, execucao, saldo, movimentos, referencias_compativeis):
    """Execução e saldo disjuntos na mesma referência; movimentos não inclusos."""
    if referencias_compativeis is not True:
        return None
    if any(v is None for v in (execucao, saldo, movimentos)):
        return None
    e, s, m = map(dinheiro, (execucao, saldo, movimentos))
    if e < 0 or s < 0:
        raise ValueError("Execução e saldo devem ser não negativos")
    return dinheiro(e + s + m)


def por_ultimo_vta(*, anterior, impactos, movimentos, base_confirmada):
    """Impactos elegíveis e movimentos não inclusos, sem somar retroativo de novo."""
    if base_confirmada is not True:
        return None
    if anterior is None or impactos is None or movimentos is None:
        return None
    base = dinheiro(anterior)
    if base <= 0:
        raise ValueError("Último VTA deve ser positivo")
    parcelas = tuple(impactos)
    if any(p is None for p in parcelas):
        return None
    return dinheiro(base + sum(map(dinheiro, parcelas), Decimal(0))
                    + dinheiro(movimentos))


def comparar(abertura, atual):
    """Não escolhe nem corrige bases divergentes automaticamente."""
    if abertura is None or atual is None:
        return {"status": "BASE_INSUFICIENTE", "diferenca": None}
    delta = dinheiro(dinheiro(atual) - dinheiro(abertura))
    return {"status": "EQUIVALENTE" if delta == 0 else "CONFERIR",
            "diferenca": delta}
