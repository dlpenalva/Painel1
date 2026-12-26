"""Retroativo do método Itens Consumidos: valor devido e validação própria.

Um VTA correto não comprova o retroativo. O devido é só o reajuste em apuração sobre o
consumo sujeito a ele, medido contra o último preço formalizado:

    devido no ciclo = consumo a partir do efeito × (preço do ciclo − preço formalizado)

O preço formalizado é o do ciclo sem os reajustes em apuração (F ÷ A), e não o preço
original. Ciclo fora da apuração não gera retroativo. O consumo anterior ao efeito só
recebe os reajustes em apuração dos ciclos anteriores, se houver.

Preço do ciclo é o preço unitário de faturamento. O valor por ele é comparado com o valor pelo
fator sem arredondar: se divergem, só o preço documentado decide (ver ``_resolver_preco``).

Nada é presumido: sem prova suficiente o valor fica pendente e a formalização, bloqueada.
A planilha antiga não é usada como prova, porque sua fórmula ignora o consumo anterior ao
efeito e, com ciclos conjuntos, mede só o percentual do próprio ciclo.
"""
from __future__ import annotations

from collections.abc import Mapping
from datetime import date, datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from typing import Any

VALIDADO = "VALIDADO"
ZERO = "ZERO_COMPROVADO"
PENDENTE = "PENDENTE"
INDISPONIVEL = "INDISPONIVEL"
PUBLICAVEIS = (VALIDADO, ZERO)

COLUNA_ANTES = {1: "AQ", 2: "AR", 3: "AS", 4: "AT"}
_CENTAVO = Decimal("0.01")
_RESIDUO = Decimal("0.0000000001")  # só resíduo binário do preço lido do Excel
INDIFERENTE, DOCUMENTADO = "INDIFERENTE", "PRECO_DOCUMENTADO"
_SIM = {"sim", "s", "true", "1", "yes"}

ORIENTACAO = "Complete ou corrija a Coleta, recalcule no Excel, salve e reenvie."
MOTIVO_CONSUMO = ("{c}: o consumo do ciclo não foi informado. Informe as quantidades consumidas; se não "
                  "houve consumo, digite 0.")
MOTIVO_EFEITO = "{c}: falta a data de início do efeito financeiro ou do ciclo."
MOTIVO_ANTES = ("{c}: o efeito financeiro começa em {ef}, depois do início do ciclo ({ini}). Informe em "
                "itens_Consumidos!{col} a quantidade de cada item consumida antes do efeito (0 se não houve).")
MOTIVO_ANTES_INVALIDO = ("{c}: a quantidade anterior ao efeito, em itens_Consumidos!{col}, deve ser um número "
                         "entre 0 e o consumo do item no ciclo.")
MOTIVO_ANTES_SEM_CABIMENTO = ("{c}: há consumo anterior ao efeito em itens_Consumidos!{col}, mas o efeito já "
                              "vigorava no início do ciclo. Confira as datas ou apague essas quantidades.")
MOTIVO_ANTERIOR = ("{c}: o efeito de {a}, também em apuração, começa depois do início de {c}. Os dados não "
                   "separam o consumo sujeito a cada reajuste.")
MOTIVO_POSTERIOR = ("{c}: há consumo em ciclo fora da apuração e posterior ao reajuste em análise. Inclua o "
                    "ciclo na apuração ou confira o consumo.")
MOTIVO_FATOR = "{c}: falta o percentual ou o fator do ciclo."
MOTIVO_DEDUCAO = ("{c}: a dedução ou o valor pago informado não permite separar a parcela sujeita ao reajuste, "
                  "porque há outro reajuste em apuração antes dele ou consumo anterior ao efeito.")
MOTIVO_AJUSTE = "Há dedução, valor pago ou consumo a revisar em itens_Consumidos."
MOTIVO_ITEM = "{c}: o item {item} está sem preço original ou com quantidade inválida."
MOTIVO_PRECO = ("{c}: o preço de {item} em historico_VU não corresponde ao preço original com os reajustes "
                "acumulados. O retroativo desse item precisa de apuração própria.")
MOTIVO_PRECISAO = (
    "{c}: falta comprovar a precisão do preço unitário reajustado. Pelo fator, sem arredondar o preço, o retroativo "
    "do ciclo é {fator}; pelos preços de historico_VU, os do Anexo 1, é {preco}: diferença de {dif}. Maior efeito no "
    "item {item}: preço de {vu_fator} ou {vu}. Confira no contrato ou no documento de cobrança o preço de faturamento e digite-o "
    "em historico_VU, no lugar da fórmula, com as casas decimais aplicadas, nos ciclos em apuração e no último ciclo "
    "formalizado.")
MOTIVO_PRECISAO_DEDUCAO = (
    "{c}: há dedução ou valor pago informado e o resultado muda conforme a precisão do preço unitário (diferença de "
    "{dif} no consumo do ciclo). Os dados não separam essa diferença por item; o valor exige apuração própria.")
NOTA_PRECISAO = (
    "O retroativo usa os preços unitários documentados em historico_VU: {preco}. Pelo fator, sem arredondar o preço, "
    "seria {fator} (efeito da precisão: {dif}). O VTA tem cálculo e validação próprios.")
MOTIVO_SEM_CICLO = "A Coleta não indica nenhum ciclo em apuração."
MOTIVO_SEM_CONSUMO = "Não há itens com consumo legível em itens_Consumidos."
MOTIVO_DIVERGENTE = "O retroativo gravado na planilha não corresponde aos dados informados na Coleta."
MENSAGEM_AUSENTE = ("O retroativo do método Itens não foi validado nesta apuração. Processe novamente a Coleta "
                    "em Upload e Apuração.")


def _num(valor: Any) -> Decimal | None:
    if isinstance(valor, bool) or valor in (None, ""):
        return None
    if not isinstance(valor, (int, float, Decimal)):
        return None
    try:
        numero = Decimal(str(valor))
    except InvalidOperation:
        return None
    return numero if numero.is_finite() else None


def _data(valor: Any) -> date | None:
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    try:
        return date.fromisoformat(str(valor)[:10]) if valor else None
    except ValueError:
        return None


def _centavos(valor: Decimal) -> Decimal:
    return valor.quantize(_CENTAVO, ROUND_HALF_UP)


def _reais(valor, casas=2) -> str:
    """R$ com pelo menos duas casas, sem zeros à direita além delas."""
    numero = Decimal(str(valor)).quantize(Decimal(1).scaleb(-casas), ROUND_HALF_UP)
    texto = f"{abs(numero):,.{min(casas, _casas(numero)) if numero else 2}f}"
    return ("-" if numero < 0 else "") + "R$ " + texto.replace(",", "X").replace(".", ",").replace("X", ".")


def _br(d: date) -> str:
    return d.strftime("%d/%m/%Y")


MOTIVO_VAZIOS = ("{c}: há itens sem consumo informado ({itens}). Preencha a quantidade em itens_Consumidos; "
                 "se não houve consumo, digite 0.")
MOTIVO_EFEITO_ANTES = ("{c}: o efeito financeiro ({ef}) é anterior ao início do ciclo ({ini}) e há consumo no ciclo "
                       "anterior; os dados não separam a parcela devida.")


class _Pendencia(Exception):
    """Falta de prova; ``diferenca`` só quando o motivo é a precisão do preço."""

    def __init__(self, motivo: str, diferenca: Decimal | None = None):
        super().__init__(motivo)
        self.diferenca = diferenca


def _ciclos(leitura: Mapping[str, Any], ciclos: Mapping[str, Any]) -> dict[int, dict[str, Any]]:
    por_ciclo = (leitura.get("parametros_v10") or {}).get("por_ciclo") or {}
    saida = {0: dict(sim=False, pct=Decimal(0), fator=Decimal(1), ini=None, ef=None)}
    for n in range(1, 5):
        reg = por_ciclo.get(f"C{n}") or {}
        saida[n] = dict(
            sim=str(reg.get("computar_nesta_apuracao") or "").strip().lower() in _SIM,
            pct=_num(reg.get("percentual_reajuste")),
            fator=_num((ciclos.get(f"C{n}") or {}).get("fator_acumulado")),
            ini=_data(reg.get("data_inicio")),
            # Sem recorrer a outra fonte: quando as datas da Coleta divergem, o leitor omite esta.
            ef=_data(reg.get("inicio_efeito_financeiro")))
    return saida


def _em_apuracao(cic: Mapping[int, dict[str, Any]], ate: int) -> Decimal:
    """A: produto dos reajustes em apuração até o ciclo."""
    fator = Decimal(1)
    for n in range(1, ate + 1):
        if cic[n]["sim"] and cic[n]["pct"] is not None:
            fator *= 1 + cic[n]["pct"]
    return fator


def _antes_do_efeito(n, dados, linhas, corte) -> list[Decimal]:
    """Quantidade de cada linha consumida antes do efeito do próprio ciclo."""
    ini, ef, nome = dados["ini"], dados["ef"], f"C{n}"
    if not dados["pct"]:
        return [Decimal(0)] * len(linhas)  # sem reajuste próprio, o efeito não muda o preço
    if ef is None or ini is None:
        raise _Pendencia(MOTIVO_EFEITO.format(c=nome))
    if corte and ef > corte:
        return [q for _, _, q, _ in linhas]
    brutos = [a for *_, a in linhas]
    if ef <= ini:
        if any(_num(a) for a in brutos):
            raise _Pendencia(MOTIVO_ANTES_SEM_CABIMENTO.format(c=nome, col=COLUNA_ANTES[n]))
        return [Decimal(0)] * len(linhas)
    saida = []
    for _, _, q, bruto in linhas:
        a = _num(bruto)
        if not q and bruto in (None, ""):
            a = Decimal(0)
        elif bruto in (None, ""):
            raise _Pendencia(MOTIVO_ANTES.format(c=nome, ef=_br(ef), ini=_br(ini), col=COLUNA_ANTES[n]))
        if a is None or not 0 <= a <= q:
            raise _Pendencia(MOTIVO_ANTES_INVALIDO.format(c=nome, col=COLUNA_ANTES[n]))
        saida.append(a)
    return saida


def _casas(valor: Decimal) -> int:
    return max(2, -valor.normalize().as_tuple().exponent)


def _preco_coerente(reg, cic, vu0, k) -> bool:
    """O preço do ciclo k é o reajustado, a menos do arredondamento ou corte da última casa.

    Aceita o cálculo direto (preço original × fator) ou o encadeado (preço anterior × percentual),
    sem acumular folga por ciclo: preço digitado errado não pode passar por arredondamento.
    """
    vus = reg.get("vu_ciclos") or {}
    vu = _num(vus.get(f"VU_C{k}"))
    if vu is None or not cic[k]["fator"]:
        return vu is not None
    casas = _casas(vu) if f"VU_C{k}" in (reg.get("vu_documentados") or ()) else 2
    unidade = Decimal(1).scaleb(-casas)
    if abs(vu - vu0 * cic[k]["fator"]) < unidade:
        return True
    anterior = _num(vus.get(f"VU_C{k - 1}")) if k else None
    return (anterior is not None and cic[k]["pct"] is not None and _preco_coerente(reg, cic, vu0, k - 1)
            and abs(vu - anterior * (1 + cic[k]["pct"])) < unidade)


def _preco(reg, cic, vu0, k, fator, item, n) -> tuple[Decimal, bool, bool]:
    """(preço no ciclo k, comprovado, lido do histórico). k None: preço que o histórico não traz."""
    exato = vu0 * fator
    vu = _num((reg.get("vu_ciclos") or {}).get(f"VU_C{k}")) if k is not None else None
    if vu is None:
        vu = exato if k == 0 else _centavos(exato)
        return vu, abs(vu - exato) < _RESIDUO, k == 0
    digitado = f"VU_C{k}" in (reg.get("vu_documentados") or ())
    if not _preco_coerente(reg, cic, vu0, k):
        raise _Pendencia(MOTIVO_PRECO.format(c=f"C{n}", item=item))
    return vu, digitado or abs(vu - exato) < _RESIDUO, True


def _resolver_preco(n, cic, linhas, antes, precos, pelo_fator) -> tuple[Decimal, dict[str, Any]]:
    """Valor pelo preço unitário de faturamento, comparado com o valor pelo fator sem arredondar.

    Coincidindo ao centavo, a precisão do preço é indiferente. Divergindo, só decide o preço
    documentado (digitado em historico_VU, com as casas informadas): a fórmula da aba arredonda
    sempre a duas casas e não prova a regra do contrato.
    """
    primeiro = next(k for k in range(1, n + 1) if cic[k]["sim"] and cic[k]["pct"])
    intercalado = any(not cic[k]["sim"] and cic[k]["pct"] for k in range(primeiro, n + 1))
    f_atual = cic[n]["fator"]
    f_base = f_atual / _em_apuracao(cic, n)
    f_anterior = f_base * _em_apuracao(cic, n - 1)
    total, comprovado, conferido, maior = Decimal(0), True, True, None
    for (item, vu0, q, _), pre in zip(linhas, antes):
        if not q:
            continue
        reg = precos.get(str(item)) or {}
        atual = _preco(reg, cic, vu0, n, f_atual, item, n)
        base = _preco(reg, cic, vu0, None if intercalado else primeiro - 1, f_base, item, n)
        anterior = _preco(reg, cic, vu0, n - 1, f_anterior, item, n) if pre else base
        usados = [base] + ([atual] if q > pre else []) + ([anterior] if pre else [])
        comprovado = comprovado and all(p[1] for p in usados)
        conferido = conferido and all(p[2] for p in usados)
        valor = (q - pre) * (atual[0] - base[0]) + pre * (anterior[0] - base[0])
        total += valor
        efeito = abs(valor - vu0 * ((q - pre) * (f_atual - f_base) + pre * (f_anterior - f_base)))
        if maior is None or efeito > maior[0]:
            maior = (efeito, item, vu0 * f_atual, atual[0])
    pelo_preco = _centavos(total)
    diferenca = pelo_preco - pelo_fator
    precisao = dict(pelo_fator=float(pelo_fator), pelo_preco=float(pelo_preco),
                    diferenca=float(diferenca), conferido=conferido)
    # O valor pelo fator soma parcelas fechadas ao centavo: um centavo é só esse fechamento.
    if abs(diferenca) <= _CENTAVO:
        return pelo_fator, dict(precisao, criterio=INDIFERENTE)
    if comprovado:
        return pelo_preco, dict(precisao, criterio=DOCUMENTADO)
    raise _Pendencia(MOTIVO_PRECISAO.format(
        c=f"C{n}", fator=_reais(pelo_fator), preco=_reais(pelo_preco), dif=_reais(abs(diferenca)),
        item=maior[1], vu_fator=_reais(maior[2], 6), vu=_reais(maior[3], 6)), diferenca)


def _deducao_depende_da_precisao(n, cic, linhas, antes, precos) -> Decimal:
    """Diferença entre os dois critérios no consumo do ciclo; zero quando é indiferente."""
    if not linhas:
        return Decimal(0)
    fator = cic[n]["fator"]
    cheio = _centavos(sum((q * vu for _, vu, q, _ in linhas), Decimal(0)) * (
        fator - fator / _em_apuracao(cic, n)))
    try:
        precisao = _resolver_preco(n, cic, linhas, antes, precos, cheio)[1]
    except _Pendencia as pendencia:
        if pendencia.diferenca is None:
            raise
        return pendencia.diferenca
    return Decimal(0) if precisao["criterio"] == INDIFERENTE else Decimal(str(precisao["diferenca"]))


def _devido_no_ciclo(n, cic, linhas, corte, bloco, ajuste, precos, zero_informado, vazios=(),
                     consumo_anterior=False) -> tuple[Decimal, dict[str, Any]]:
    nome, dados = f"C{n}", cic[n]
    acumulado = _em_apuracao(cic, n)
    com_consumo = any(q for _, _, q, _ in linhas)
    if not dados["sim"]:
        if acumulado != 1 and com_consumo:
            raise _Pendencia(MOTIVO_POSTERIOR.format(c=nome))
        return Decimal(0), {}
    if dados["pct"] is None or not dados["fator"]:
        raise _Pendencia(MOTIVO_FATOR.format(c=nome))
    if acumulado == 1:
        return Decimal(0), {}  # nenhum reajuste devido (precluso): não depende do consumo
    anteriores = _em_apuracao(cic, n - 1)
    ajustado = (ajuste or {}).get("status") == "AJUSTE APLICADO"
    if not linhas and not ajustado:
        if zero_informado == nome or (corte and dados["ef"] and dados["ef"] > corte and anteriores == 1):
            return Decimal(0), {}
        raise _Pendencia(MOTIVO_CONSUMO.format(c=nome))
    if vazios and not (corte and dados["ef"] and dados["ef"] > corte and anteriores == 1):
        lista = ", ".join(map(str, vazios[:5])) + (f" e mais {len(vazios) - 5}" if len(vazios) > 5 else "")
        raise _Pendencia(MOTIVO_VAZIOS.format(c=nome, itens=lista))
    if dados["pct"] and dados["ef"] and dados["ini"] and dados["ef"] < dados["ini"] and consumo_anterior:
        raise _Pendencia(MOTIVO_EFEITO_ANTES.format(c=nome, ef=_br(dados["ef"]), ini=_br(dados["ini"])))
    antes = _antes_do_efeito(n, dados, linhas, corte)
    if not com_consumo and not ajustado:
        return Decimal(0), {}
    for k in range(1, n):
        if cic[k]["sim"] and cic[k]["pct"]:
            if cic[k]["ef"] is None or dados["ini"] is None:
                raise _Pendencia(MOTIVO_EFEITO.format(c=f"C{k}" if cic[k]["ef"] is None else nome))
            if cic[k]["ef"] > dados["ini"]:
                raise _Pendencia(MOTIVO_ANTERIOR.format(c=nome, a=f"C{k}"))
    if ajustado:
        if anteriores == 1 and not any(antes):
            diferenca = _deducao_depende_da_precisao(n, cic, linhas, antes, precos)
            if diferenca:
                raise _Pendencia(MOTIVO_PRECISAO_DEDUCAO.format(c=nome, dif=_reais(abs(diferenca))))
            return _num(bloco.get("retroativo")) or Decimal(0), {}
        if anteriores == 1 and antes == [q for _, _, q, _ in linhas]:
            return Decimal(0), {}
        raise _Pendencia(MOTIVO_DEDUCAO.format(c=nome))
    formalizado = dados["fator"] / acumulado
    depois = sum(((q - a) * vu for (_, vu, q, _), a in zip(linhas, antes)), Decimal(0))
    previo = sum((a * vu for (_, vu, _, _), a in zip(linhas, antes)), Decimal(0))
    devido = _centavos(depois * (dados["fator"] - formalizado)) + _centavos(
        previo * formalizado * (anteriores - 1))
    return _resolver_preco(n, cic, linhas, antes, precos, devido)


def _qtd(item, n):
    return ((item.get("consumos") or {}).get(f"C{n}") or {}).get("qtd")


def _linhas_do_ciclo(leitura, n) -> list[tuple[Any, Decimal, Decimal, Any]]:
    """(item, preço original, quantidade, anterior ao efeito) das linhas com quantidade informada."""
    nome, linhas = f"C{n}", []
    for item in (leitura.get("itens_consumidos_v10") or {}).get("itens") or []:
        bruto = _qtd(item, n)
        antes = (item.get("antes_do_efeito") or {}).get(nome)
        if bruto in (None, ""):
            if _num(antes):
                raise _Pendencia(MOTIVO_ANTES_INVALIDO.format(c=nome, col=COLUNA_ANTES[n]))
            continue
        q, vu = _num(bruto), _num(item.get("vu_original"))
        if q is None or q < 0 or vu is None:
            raise _Pendencia(MOTIVO_ITEM.format(c=nome, item=item.get("item")))
        linhas.append((item.get("item"), vu, q, antes))
    return linhas


def avaliar(leitura: Mapping[str, Any], ciclos: Mapping[str, Any], ajustes: Mapping[str, Any],
            falha: bool = False) -> dict[str, Any]:
    """Situação, valor e parcelas do retroativo. ``valor`` é None quando não publicável."""
    cic, por_ciclo, motivos, precisao = _ciclos(leitura, ciclos), {}, [], {}
    itens = (leitura.get("itens_consumidos_v10") or {}).get("itens") or []
    corte = _data((leitura.get("controle") or {}).get("data_corte"))
    precos = {str(i.get("item")): i
              for i in (leitura.get("historico_vu") or {}).get("itens") or []}
    zero = (leitura.get("previa_vta_formalizado") or {}).get("ciclo_consumo_zero")
    if not any(cic[n]["sim"] for n in range(1, 5)):
        return _saida(INDISPONIVEL, [MOTIVO_SEM_CICLO])
    if not itens and not zero:
        return _saida(INDISPONIVEL, [MOTIVO_SEM_CONSUMO])
    for n in range(1, 5):
        nome = f"C{n}"
        try:
            devido, detalhe = _devido_no_ciclo(
                n, cic, _linhas_do_ciclo(leitura, n), corte,
                ((ciclos.get(nome) or {}).get("retroativo") or {}).get("consumidos") or {},
                ajustes.get(nome), precos, zero,
                vazios=[i.get("item") for i in itens if _qtd(i, n) in (None, "")],
                consumo_anterior=any(_num(_qtd(i, n - 1)) for i in itens))
        except _Pendencia as pendencia:
            por_ciclo[nome] = None
            motivos.append(str(pendencia))
            continue
        por_ciclo[nome] = float(devido)
        if detalhe:
            precisao[nome] = detalhe
    if falha:
        motivos.append(MOTIVO_AJUSTE)
    if motivos:
        return _saida(PENDENTE, motivos, por_ciclo)
    total = round(sum(por_ciclo.values()), 2)
    return {**_saida(VALIDADO if any(por_ciclo.values()) else ZERO, [], por_ciclo, total),
            "conferido_por_precos": all(p["conferido"] for p in precisao.values()),
            "precisao": precisao, "efeito_precisao": float(_efeito(precisao)),
            "nota_precisao": _nota(precisao, total)}


def _efeito(precisao) -> Decimal:
    return sum((Decimal(str(p["diferenca"])) for p in precisao.values() if p["criterio"] == DOCUMENTADO), Decimal(0))


def _nota(precisao, total) -> str:
    """Explica o efeito monetário quando o preço documentado difere do fator sem arredondar."""
    dif, total = _efeito(precisao), Decimal(str(total))
    return NOTA_PRECISAO.format(preco=_reais(total), fator=_reais(total - dif), dif=_reais(dif)) if dif else ""


def _saida(situacao, motivos, por_ciclo=None, valor=None) -> dict[str, Any]:
    return {"situacao": situacao, "valor": valor, "por_ciclo": por_ciclo or {}, "motivos": motivos,
            "mensagem": mensagem(situacao, motivos)}


def mensagem(situacao: str, motivos: list[str]) -> str:
    if situacao in PUBLICAVEIS:
        return ""
    cabeca = ("O retroativo do método Itens está pendente de confirmação." if situacao == PENDENTE else
              "O retroativo do método Itens está indisponível por falta de base.")
    return " ".join([cabeca, *motivos, ORIENTACAO])


def com_divergencia(avaliacao: Mapping[str, Any] | None, campos_nao_confiaveis) -> dict[str, Any] | None:
    """Divergência entre a planilha e os dados informados retira a validação."""
    if not avaliacao:
        return None
    campos = set(campos_nao_confiaveis or ())
    if avaliacao.get("situacao") in PUBLICAVEIS and campos & {"RETRO_ITENS", "RETRO_OFICIAL"}:
        return _saida(PENDENTE, [MOTIVO_DIVERGENTE], avaliacao.get("por_ciclo"))
    return dict(avaliacao)


def pendencia_para_formalizar(resultado: Mapping[str, Any] | None) -> str | None:
    """Motivo que impede Termo, minuta e DOU; None quando o retroativo pode ser publicado.

    Só alcança o método Itens. Avaliação ausente não autoriza.
    """
    resultado = resultado if isinstance(resultado, Mapping) else {}
    metodo = (((resultado.get("resultado_consolidado") or {}).get("metodo") or {}).get("codigo"))
    avaliacao = resultado.get("retroativo_itens")
    if metodo in ("financeiro", "pc") or (metodo != "consumidos" and not avaliacao):
        return None
    if (avaliacao or {}).get("situacao") in PUBLICAVEIS:
        return None
    return (avaliacao or {}).get("mensagem") or MENSAGEM_AUSENTE
