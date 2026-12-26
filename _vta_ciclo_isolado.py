"""Regras econômicas candidatas para a revisão integrada do VTA.

Não promovidas a VTA oficial enquanto não houver integração e equivalência
com Excel, os três métodos, a política documental e os dados de origem.
Nenhum mês financeiro é tratado como evento com data exata.
"""
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

CENTAVO = Decimal("0.01")


def _decimal(v):
    if v is None or isinstance(v, bool):
        raise ValueError("valor ausente")
    try:
        n = Decimal(str(v))
    except (InvalidOperation, ValueError, TypeError) as exc:
        raise ValueError("valor inválido") from exc
    if not n.is_finite():
        raise ValueError("valor inválido")
    return n


def _moeda(v):
    return _decimal(v).quantize(CENTAVO, rounding=ROUND_HALF_UP)


def _indisponivel(motivo):
    return {"disponivel": False, "valor": None, "motivo": motivo}


def apurar_vta_por_base_formalizada(*, anterior, data_base, data_efeito,
                                   data_quantidades, data_corte,
                                   escopo_confirmado, precos_confirmados,
                                   movimentos_confirmados, parcelas,
                                   movimentos_nao_incluidos, sem_movimentos_entre_datas=False,
                                   ciclo_da_base_declarado=False, reducao_metodologica=0):
    """Composição incremental por parcelas elegíveis, sem duplicar retroativo.

    Cada parcela contém item, quantidade, vu_anterior e vu_novo na data
    do início dos efeitos. A quantidade deve excluir parcelas já abrangidas
    pela base ou inelegíveis. Movimentos monetários assinados entram somente
    se não compuserem as parcelas ou a base anterior.
    Não inferir quantidades em uma data diferente da evidência disponível.
    O mesmo item pode ter uma parcela por ciclo em apuração (``ciclo``), nunca duas.
    ``data_efeito`` é a do primeiro ciclo em apuração. Base assinada depois dela só é aceita
    com o último ciclo incorporado declarado. ``reducao_metodologica`` sai da base uma única
    vez e não recebe reajuste.
    """
    datas = (data_base, data_efeito, data_quantidades, data_corte)
    if any(not isinstance(d, date) for d in datas):
        return _indisponivel("Datas da base, efeito, quantidade ou corte ausentes.")
    ordem = data_base <= data_corte if ciclo_da_base_declarado else data_base <= data_efeito
    if not ordem or data_efeito > data_corte or data_quantidades > data_corte:
        return _indisponivel("Referências contratuais fora da ordem temporal.")
    if data_quantidades != data_efeito and sem_movimentos_entre_datas is not True:
        return _indisponivel("Quantidade elegível na data de início do efeito não comprovada.")
    if escopo_confirmado is not True or precos_confirmados is not True:
        return _indisponivel("Abrangência da base anterior ou preços unitários não confirmados.")
    if movimentos_confirmados is not True or movimentos_nao_incluidos is None:
        return _indisponivel("Movimentos posteriores ainda não conferidos.")
    if not parcelas:
        return _indisponivel("Parcelas elegíveis não identificadas.")
    try:
        base = _moeda(anterior)
        if base <= 0:
            return _indisponivel("Último valor total formalizado deve ser positivo.")
        movimentos = _moeda(movimentos_nao_incluidos)
        vistos = set()
        memoria = []
        for p in parcelas:
            item = str(p.get("item") or "").strip().upper()
            chave = (item, p.get("ciclo"))
            if not item or chave in vistos:
                return _indisponivel("Item ausente ou duplicado na base elegível.")
            vistos.add(chave)
            q, old, new = (_decimal(p.get(k)) for k in
                           ("quantidade", "vu_anterior", "vu_novo"))
            if min(q, old, new) < 0:
                return _indisponivel("Quantidade ou preço negativo.")
            antes, depois = _moeda(q * old), _moeda(q * new)
            memoria.append({"item": item, **({"ciclo": p["ciclo"]} if p.get("ciclo") else {}), "valor_anterior": antes,
                            "valor_novo": depois, "impacto": depois-antes})
        impacto = sum((p["impacto"] for p in memoria), Decimal(0))
        ajuste = _moeda(reducao_metodologica)
        if ajuste < 0:
            return _indisponivel("A redução metodológica não pode aumentar o valor contratual.")
        total = _moeda(base - ajuste + impacto + movimentos)
        if total < 0:
            return _indisponivel("Composição resulta em valor contratual negativo.")
        return {"disponivel": True, "valor": total, "motivo": "",
                "base": base, "impacto": impacto, "movimentos": movimentos,
                **({"ajuste": ajuste} if ajuste else {}),
                "parcelas": memoria}
    except (InvalidOperation, ValueError, TypeError, AttributeError):
        return _indisponivel("Valor, quantidade ou parcela inválida ou ausente.")


def apurar_execucao_financeira_antes(*, competencias, data_posicao,
                                     cobertura_confirmada_desde,
                                     cobertura_confirmada_ate,
                                     inicio_contrato):
    """Execução de competências inteiras estritamente anteriores à posição.

    Contrato de entrada: uma linha por competência, valor econômico atualizado
    (não mero pago se ainda há ajuste devido). A posição é do início do dia.
    Não divide o valor mensal por dias. Competências sem lançamento dentro
    da cobertura integral confirmada podem ser zero; fora dela não são inferidas.
    Posição dentro do mês é indisponível com uma fonte exclusivamente mensal.
    """
    datas = (data_posicao, cobertura_confirmada_desde,
             cobertura_confirmada_ate, inicio_contrato)
    if any(not isinstance(d, date) for d in datas):
        return _indisponivel("Datas ou cobertura financeira não comprovadas.")
    if data_posicao < inicio_contrato:
        return _indisponivel("Posição anterior ao contrato.")
    if data_posicao == inicio_contrato:
        return {"disponivel": True, "valor": Decimal("0.00"), "motivo": ""}
    if inicio_contrato.day != 1 or data_posicao.day != 1:
        return _indisponivel("Posição ou início no meio do mês: fonte mensal não separa a execução por dia.")
    if (cobertura_confirmada_desde > inicio_contrato
            or cobertura_confirmada_ate < data_posicao-timedelta(days=1)):
        return _indisponivel("Cobertura financeira insuficiente para a referência.")
    if competencias is None:
        return _indisponivel("Competências financeiras ausentes.")
    mapa = {}
    try:
        for linha in competencias:
            comp = linha.get("competencia")
            if not isinstance(comp, date) or comp.day != 1:
                return _indisponivel("Competência inválida.")
            if comp in mapa:
                return _indisponivel("Competência duplicada.")
            mapa[comp] = linha.get("valor_atualizado")
        comp = inicio_contrato
        total = Decimal(0)
        while comp < data_posicao:
            valor = mapa.get(comp)
            total += _moeda(0 if valor is None else valor)
            comp = comp.replace(year=comp.year+(comp.month==12),
                                month=1 if comp.month==12 else comp.month+1)
        return {"disponivel": True, "valor": _moeda(total), "motivo": ""}
    except (ValueError, InvalidOperation, TypeError, AttributeError):
        return _indisponivel("Valor financeiro inválido.")
