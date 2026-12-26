"""Retroativo do método Itens Consumidos: valor devido e validação própria.

Um VTA correto não comprova o retroativo. O devido é só o reajuste em apuração sobre o
consumo sujeito a ele, medido contra o último preço formalizado:

    devido no ciclo = consumo a partir do efeito × (preço do ciclo − preço formalizado)

O preço formalizado é o do ciclo sem os reajustes em apuração (F ÷ A), e não o preço
original. Ciclo fora da apuração não gera retroativo. O consumo anterior ao efeito só
recebe os reajustes em apuração dos ciclos anteriores, se houver.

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
MOTIVO_CONFERENCIA = "{c}: o cálculo por fatores e o cálculo pelos preços unitários não coincidem."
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


def _br(d: date) -> str:
    return d.strftime("%d/%m/%Y")


MOTIVO_VAZIOS = ("{c}: há itens sem consumo informado ({itens}). Preencha a quantidade em itens_Consumidos; "
                 "se não houve consumo, digite 0.")
MOTIVO_EFEITO_ANTES = ("{c}: o efeito financeiro ({ef}) é anterior ao início do ciclo ({ini}) e há consumo no ciclo "
                       "anterior; os dados não separam a parcela devida.")


class _Pendencia(Exception):
    pass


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


def _conferir_precos(n, cic, linhas, antes, precos, devido) -> bool:
    """Segunda conta, pelos preços unitários de historico_VU. True quando pôde ser feita."""
    primeiro = next(k for k in range(1, n + 1) if cic[k]["sim"])
    if any(not cic[k]["sim"] and cic[k]["pct"] for k in range(primeiro, n + 1)):
        return False  # preço formalizado intercalado: não existe pronto no histórico
    total, folga = Decimal(0), _CENTAVO * (len(linhas) + 1)
    for (item, vu0, q, _), pre in zip(linhas, antes):
        if not q:
            continue
        vus = precos.get(str(item)) or {}
        atual, anterior, base = (_num(vus.get(f"VU_C{k}")) for k in (n, n - 1, primeiro - 1))
        for k, vu in ((n, atual), (n - 1, anterior), (primeiro - 1, base)):
            # O histórico arredonda o preço a cada ciclo: um centavo por arredondamento.
            if vu is not None and cic[k]["fator"] and abs(vu - vu0 * cic[k]["fator"]) > _CENTAVO * (k + 1):
                raise _Pendencia(MOTIVO_PRECO.format(c=f"C{n}", item=item))
        if atual is None or anterior is None or base is None:
            return False
        total += (q - pre) * (atual - base) + pre * (anterior - base)
        folga += _CENTAVO * (n + 1) * q  # mesma folga dos preços do histórico
    if abs(total - devido) > folga:
        raise _Pendencia(MOTIVO_CONFERENCIA.format(c=f"C{n}"))
    return folga <= abs(devido)  # preço baixo e quantidade grande: a folga nada comprova


def _devido_no_ciclo(n, cic, linhas, corte, bloco, ajuste, precos, zero_informado, vazios=(),
                     consumo_anterior=False) -> tuple[Decimal, bool]:
    nome, dados = f"C{n}", cic[n]
    acumulado = _em_apuracao(cic, n)
    com_consumo = any(q for _, _, q, _ in linhas)
    if not dados["sim"]:
        if acumulado != 1 and com_consumo:
            raise _Pendencia(MOTIVO_POSTERIOR.format(c=nome))
        return Decimal(0), True
    if dados["pct"] is None or not dados["fator"]:
        raise _Pendencia(MOTIVO_FATOR.format(c=nome))
    if acumulado == 1:
        return Decimal(0), True  # nenhum reajuste devido (precluso): não depende do consumo
    anteriores = _em_apuracao(cic, n - 1)
    ajustado = (ajuste or {}).get("status") == "AJUSTE APLICADO"
    if not linhas and not ajustado:
        if zero_informado == nome or (corte and dados["ef"] and dados["ef"] > corte and anteriores == 1):
            return Decimal(0), True
        raise _Pendencia(MOTIVO_CONSUMO.format(c=nome))
    if vazios and not (corte and dados["ef"] and dados["ef"] > corte and anteriores == 1):
        lista = ", ".join(map(str, vazios[:5])) + (f" e mais {len(vazios) - 5}" if len(vazios) > 5 else "")
        raise _Pendencia(MOTIVO_VAZIOS.format(c=nome, itens=lista))
    if dados["pct"] and dados["ef"] and dados["ini"] and dados["ef"] < dados["ini"] and consumo_anterior:
        raise _Pendencia(MOTIVO_EFEITO_ANTES.format(c=nome, ef=_br(dados["ef"]), ini=_br(dados["ini"])))
    antes = _antes_do_efeito(n, dados, linhas, corte)
    if not com_consumo and not ajustado:
        return Decimal(0), True
    for k in range(1, n):
        if cic[k]["sim"] and cic[k]["pct"]:
            if cic[k]["ef"] is None or dados["ini"] is None:
                raise _Pendencia(MOTIVO_EFEITO.format(c=f"C{k}" if cic[k]["ef"] is None else nome))
            if cic[k]["ef"] > dados["ini"]:
                raise _Pendencia(MOTIVO_ANTERIOR.format(c=nome, a=f"C{k}"))
    if ajustado:
        if anteriores == 1 and not any(antes):
            return _num(bloco.get("retroativo")) or Decimal(0), True
        if anteriores == 1 and antes == [q for _, _, q, _ in linhas]:
            return Decimal(0), True
        raise _Pendencia(MOTIVO_DEDUCAO.format(c=nome))
    formalizado = dados["fator"] / acumulado
    depois = sum(((q - a) * vu for (_, vu, q, _), a in zip(linhas, antes)), Decimal(0))
    previo = sum((a * vu for (_, vu, _, _), a in zip(linhas, antes)), Decimal(0))
    devido = _centavos(depois * (dados["fator"] - formalizado)) + _centavos(
        previo * formalizado * (anteriores - 1))
    return devido, _conferir_precos(n, cic, linhas, antes, precos, devido)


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
    cic, por_ciclo, motivos, conferido = _ciclos(leitura, ciclos), {}, [], True
    itens = (leitura.get("itens_consumidos_v10") or {}).get("itens") or []
    corte = _data((leitura.get("controle") or {}).get("data_corte"))
    precos = {str(i.get("item")): i.get("vu_ciclos") or {}
              for i in (leitura.get("historico_vu") or {}).get("itens") or []}
    zero = (leitura.get("previa_vta_formalizado") or {}).get("ciclo_consumo_zero")
    if not any(cic[n]["sim"] for n in range(1, 5)):
        return _saida(INDISPONIVEL, [MOTIVO_SEM_CICLO])
    if not itens and not zero:
        return _saida(INDISPONIVEL, [MOTIVO_SEM_CONSUMO])
    for n in range(1, 5):
        nome = f"C{n}"
        try:
            devido, dupla = _devido_no_ciclo(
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
        conferido = conferido and dupla
    if falha:
        motivos.append(MOTIVO_AJUSTE)
    if motivos:
        return _saida(PENDENTE, motivos, por_ciclo)
    total = round(sum(por_ciclo.values()), 2)
    return {**_saida(VALIDADO if any(por_ciclo.values()) else ZERO, [], por_ciclo, total),
            "conferido_por_precos": conferido}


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
