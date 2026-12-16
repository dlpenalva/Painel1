"""Nucleo experimental de conciliacao do consumo; ainda sem uso no VTA oficial."""
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from numbers import Real

OPCOES_PENDENCIA = ("Pago + pendência", "Pago + glosa + pendência")
# R7 (12.37): rotulo visivel "Pago + dedução + pendência"; os anteriores
# ("Pago + outros + pendência" e o canonico interno) continuam aceitos.
OPCOES_PENDENCIA_VISIVEIS = ("Pago + pendência", "Pago + dedução + pendência")
OPCOES_PENDENCIA_LEGADAS = ((), ("Pago + outros + pendência",))


def normalizar_tipo_pendencia(tipo):
    texto = str(tipo or "").strip().casefold()
    for canonico, visivel, legadas in zip(OPCOES_PENDENCIA, OPCOES_PENDENCIA_VISIVEIS, OPCOES_PENDENCIA_LEGADAS):
        if texto in (canonico.casefold(), visivel.casefold(), *(l.casefold() for l in legadas)):
            return canonico
    return None
CENTAVO = Decimal("0.01")


def _decimal(valor):
    if isinstance(valor, bool) or not isinstance(valor, Real):
        raise ValueError("Informe um numero real, nao texto ou booleano.")
    numero = Decimal(str(valor))
    if not numero.is_finite():
        raise ValueError("Valor nao finito.")
    return numero


def _moeda(valor):
    return valor.quantize(CENTAVO, rounding=ROUND_HALF_UP)


def conciliar_consumo_pendente(*, base, pago, fator_novo, tipo, glosa=None):
    """Calcula apenas as novas modalidades, na base anterior ao reajuste.

    A base deve representar consumo comprovado, no mesmo ciclo e corte do pago.
    O fator deve ser fornecido pela regra temporal existente (nao inferido aqui).
    Retorna potencial apurado com sinal, sem escolher sua incorporacao ao VTA.
    Entradas invalidas devolvem REVISAR e nenhum resultado financeiro parcial.
    """
    try:
        if tipo not in OPCOES_PENDENCIA:
            raise ValueError("Tipo de pendencia invalido.")
        b, p, f = map(_decimal, (base, pago, fator_novo))
        if tipo == OPCOES_PENDENCIA[1]:
            g = _decimal(glosa)
        else:
            if glosa is not None and glosa != "":
                raise ValueError("Dedução definitiva informada fora do tipo misto.")
            g = Decimal(0)
        if min(b, p, g) < 0 or f <= 0:
            raise ValueError("Base, pago e dedução definitiva nao negativos; fator positivo.")
        b, p, g = map(_moeda, (b, p, g))
        if p + g > b:
            raise ValueError("Pago mais dedução definitiva supera a base de consumo.")
        n = b - p - g
        pa, na = _moeda(p * f), _moeda(n * f)
        rr, rp = pa - p, na - n
        valores = dict(base=b, pago=p, glosa=g, principal_pendente=n,
                       pago_atualizado=pa, pendente_atualizado=na,
                       retroativo_reconhecido=rr, retroativo_potencial_apurado=rp,
                       retroativo_total_apurado=rr + rp,
                       execucao_atualizada_apurada=pa + na)
        return {"status": "OK", **{k: float(v) for k, v in valores.items()}}
    except (ValueError, InvalidOperation, OverflowError) as exc:
        return {"status": "REVISAR", "motivo": str(exc)}
