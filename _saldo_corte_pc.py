"""Teto da Adequação por pedidos. A composição oficial do VTA permanece intacta."""
from decimal import Decimal, ROUND_HALF_UP

from _saldo_financeiro_temporal import _data, _numero_exato


def saldo_pc_no_corte(wb, ciclo, original):
    """Fotografia de abertura já ajustada pelos aditivos. Cada pedido consome uma vez."""
    memoria = wb["MEMORIA_RESULTADOS"]
    if memoria["T49"].value == 1:
        return None  # posição oficial: nunca subtrair os pedidos novamente
    corte = _data(wb["CONTROLE"]["B3"].value)
    if ciclo not in ("C0", "C1", "C2", "C3", "C4") or not corte:
        return _ausente("Ciclo ou corte ausente.")
    foto = _data(wb["parametros"][f"I{int(ciclo[1]) + 2}"].value)
    if not foto or foto > corte:
        return _ausente("Data da abertura física ausente ou posterior ao corte.")
    if memoria["T26"].value != 0 or memoria["T49"].value != 0:
        return _ausente("Referência de abertura incompleta.")
    pedidos = wb["itens_PC"].iter_rows(min_row=2, max_row=5001, max_col=4, values_only=True)
    return descontar_pedidos(original, pedidos, foto, corte)


def _ausente(motivo):
    return {"valor": None, "origem": motivo, "atualizado": None}


def descontar_pedidos(original, pedidos, foto, corte):
    """Usa DATA_PC e VALOR_PC, inclusive pedidos ainda não pagos (RP-5)."""
    vistos = set()
    consumo = Decimal(0)
    try:
        base = _numero_exato(original)
        for numero, data, _, valor in pedidos:
            if all(v in (None, "") for v in (numero, data, valor)):
                continue
            dia = _data(data)
            if not dia:
                return _ausente("Pedido sem data válida.")
            if not foto <= dia <= corte:
                continue
            chave = str(numero if numero is not None else "").strip().casefold()
            if not chave or chave in vistos:
                return _ausente("Pedido sem identificação ou repetido no período.")
            vistos.add(chave)
            parcela = _numero_exato(valor)
            if parcela < 0:
                return _ausente("Valor negativo de pedido no período.")
            consumo += parcela
    except ValueError:
        return _ausente("Saldo de abertura ou valor de pedido ausente ou inválido.")
    if consumo > base:
        return _ausente("Pedidos superiores ao saldo de abertura ajustado.")
    if not vistos and base:
        return _ausente("Sem pedidos ou declaração de consumo zero no período.")
    return {"valor": float((base - consumo).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)),
            "atualizado": None, "abertura": float(base), "consumo": float(consumo),
            "origem": f"Saldo elegível a preços originais em {corte:%d/%m/%Y}. "
                      f"Abertura ajustada de {foto:%d/%m/%Y} menos os pedidos até o corte."}
