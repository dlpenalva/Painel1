"""Seleção explícita de fotografia e composição temporal, em homologação.

Os valores de execução são econômicos, apurados pelo método selecionado.
Não se presume que pagamentos sejam consumo físico, nem se estima consumo
pela passagem do tempo. Nenhum resultado deste módulo é oficial por si só.
"""
from datetime import date
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

CENTAVO = Decimal("0.01")


def _valor(v):
    if v is None or isinstance(v, bool):
        raise ValueError("Valor ausente")
    d = Decimal(str(v))
    if not d.is_finite():
        raise ValueError("Valor inválido")
    return d.quantize(CENTAVO, rounding=ROUND_HALF_UP)


def selecionar_fotografia(*, metodo, corte, atual, aberturas):
    """Prioridade atual > abertura mais recente, somente com base compatível.

    Cada posição declara data, saldo, executado, ajustes, movimentos,
    completa, execucao_compativel e fonte. Ajustes/movimentos são valores
    adicionais ainda não contidos nas demais parcelas (zero explícito válido).
    """
    if metodo not in ("Financeiro", "PCs", "Itens"):
        raise ValueError("Método não reconhecido")
    if not isinstance(corte, date):
        return {"disponivel": False, "valor": None, "motivo": "Data de corte ausente."}
    rejeitadas = []
    def conferir(p, fonte):
        if not p:
            return None
        d = p.get("data")
        if not isinstance(d,date) or d > corte:
            rejeitadas.append(f"{fonte}: data inválida ou posterior ao corte.")
            return None
        if p.get("completa") is not True or p.get("execucao_compativel") is not True:
            rejeitadas.append(f"{fonte}: saldo ou execução sem abrangência temporal comprovada.")
            return None
        try:
            e,s,a,m = (_valor(p.get(k)) for k in ("executado","saldo","ajustes","movimentos"))
            if min(e,s)<0 or e+s+a+m<0:
                raise ValueError("Valor negativo")
        except (InvalidOperation, ValueError, TypeError):
            rejeitadas.append(f"{fonte}: parcela econômica ausente ou inválida.")
            return None
        return {"disponivel":True,"fonte":fonte,"data":d.isoformat(),
                "ciclo":p.get("ciclo"),"metodo":metodo,"executado":e,
                "saldo":s,"ajustes":a,"movimentos":m,"valor":e+s+a+m}
    escolhido = conferir(atual, "CICLO_EM_EXECUCAO")
    if escolhido is None:
        ordenadas = sorted((p for p in (aberturas or []) if isinstance(p.get("data"),date)),
                           key=lambda p:p["data"],reverse=True)
        for p in ordenadas:
            escolhido = conferir(p,"itens_Remanesc")
            if escolhido is not None:
                break
    if escolhido is None:
        return {"disponivel":False,"valor":None,
                "motivo":"Base insuficiente para compor o VTA na mesma referência.",
                "referencias_rejeitadas":rejeitadas}
    escolhido["referencias_rejeitadas"] = rejeitadas
    return escolhido


def observar_composicao(resultado):
    """A observação acompanha a fonte que realmente produziu o número."""
    if not resultado.get("disponivel"):
        return "VTA não determinado: "+(resultado.get("motivo") or "base insuficiente.")
    fonte=resultado["fonte"]
    d=date.fromisoformat(resultado["data"]).strftime("%d/%m/%Y")
    if fonte=="CICLO_EM_EXECUCAO":
        inicio=f"Posição atual de {d} (CICLO_EM_EXECUCAO)"
    else:
        inicio=f"Fotografia de abertura {resultado.get('ciclo') or ''} de {d} (itens_Remanesc)"
    return (f"{inicio}: execução econômica até a mesma referência, "
            "saldo remanescente atualizado e ajustes/movimentos não incluídos "
            "nas parcelas anteriores.")


def quantidade_na_data_efeito(*, saldo_foto, data_foto, data_efeito,
                              sem_movimentos=False, consumo_intervalo=None,
                              alteracoes_liquidas_intervalo=None, casas=2):
    """Reconstrói a quantidade elegível sem assumir movimentos ausentes.

    Consumo e alterações líquidas referem-se ao intervalo cronológico
    entre as duas datas. Para fotografia posterior: Qefeito=Qfoto+consumo-alterações.
    Para fotografia anterior: Qefeito=Qfoto-consumo+alterações.
    """
    if not isinstance(data_foto,date) or not isinstance(data_efeito,date):
        return None
    try:
        from _precisao_quantidades import quantidade
        from _vta_ciclo_isolado import _decimal
        ler = _valor if casas == 2 else _decimal
        q=ler(saldo_foto)
        if q<0:
            return None
        if data_foto==data_efeito:
            return q
        if sem_movimentos is True:
            if consumo_intervalo not in (None,0) or alteracoes_liquidas_intervalo not in (None,0):
                return None
            return q
        consumo=ler(consumo_intervalo)
        alteracoes=ler(alteracoes_liquidas_intervalo)
        if consumo<0:
            return None
        qtd=q+consumo-alteracoes if data_foto>data_efeito else q-consumo+alteracoes
        qtd=quantidade(qtd, casas)
        return qtd if qtd>=0 else None
    except (InvalidOperation,ValueError,TypeError):
        return None
