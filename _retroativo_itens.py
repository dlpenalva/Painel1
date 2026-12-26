"""Retroativo do método Itens Consumidos: valor devido e validação própria.

Um VTA correto não comprova o retroativo. O devido é só o reajuste em apuração sobre o
consumo sujeito a ele, medido contra o último preço formalizado:

    devido no ciclo = consumo a partir do efeito × (preço do ciclo − preço formalizado)

O preço formalizado é o do ciclo sem os reajustes em apuração (F ÷ A), e não o preço
original. Ciclo fora da apuração não gera retroativo. O consumo anterior ao efeito só
recebe os reajustes em apuração dos ciclos anteriores, se houver.

Preço do ciclo é o preço unitário de faturamento. O valor por ele é comparado com o valor pelo
fator sem arredondar: se divergem, o retroativo fica pendente (ver ``_conferir_precisao``).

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
RETROATIVO_PENDENTE = "Pendente de confirmação"

COLUNA_ANTES = {1: "AQ", 2: "AR", 3: "AS", 4: "AT"}
_CENTAVO = Decimal("0.01")
_SIM = {"sim", "s", "true", "1", "yes"}

ORIENTACAO = "Complete ou corrija a Coleta, recalcule no Excel, salve e reenvie."
ORIENTACAO_PRECISAO = (
    "Solicite à área gestora a regra do contrato para as casas decimais do preço (arredondamento ou corte) e junte a "
    "comprovação ao processo. Esta versão da Coleta não registra essa regra; digitar o preço na planilha não a comprova. "
    "Até lá, o retroativo permanece pendente e Termo, minuta e DOU, bloqueados.")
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
    "{c}: a precisão do preço unitário reajustado não está comprovada e altera o valor. Sem arredondar o preço, o "
    "retroativo do ciclo é {fator}; pelos preços a duas casas, {preco}{informado}. Diferença de até {dif}. Maior efeito "
    "no item {item}: preço de {vu_fator} ou {vu}.")
MOTIVO_PRECISAO_DEDUCAO = " Há também dedução ou valor pago informado, que os dados não separam por item."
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
    """Falta de prova; ``precisao`` quando o motivo é a precisão do preço."""

    def __init__(self, motivo: str, precisao: bool = False):
        super().__init__(motivo)
        self.precisao = precisao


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
    """O preço do histórico é o reajustado, a menos da última casa, sem acumular folga por ciclo.

    Aceita o cálculo direto (preço original × fator) ou o encadeado (preço anterior × percentual).
    """
    vus = reg.get("vu_ciclos") or {}
    vu = _num(vus.get(f"VU_C{k}"))
    if vu is None or not cic[k]["fator"]:
        return vu is not None
    casas = _casas(vu) if f"VU_C{k}" in (reg.get("vu_informados") or ()) else 2
    unidade = Decimal(1).scaleb(-casas)
    if abs(vu - vu0 * cic[k]["fator"]) < unidade:
        return True
    anterior = _num(vus.get(f"VU_C{k - 1}")) if k else None
    return (anterior is not None and cic[k]["pct"] is not None and _preco_coerente(reg, cic, vu0, k - 1)
            and abs(vu - anterior * (1 + cic[k]["pct"])) < unidade)


def _precos_do_ciclo(reg, cic, vu0, k, fator, item, n) -> tuple[Decimal, Decimal, Decimal, bool]:
    """(sem arredondar, a duas casas, informado, lido do histórico). k None: fora do histórico."""
    exato = vu0 * fator
    vu = _num((reg.get("vu_ciclos") or {}).get(f"VU_C{k}")) if k is not None else None
    if vu is None:
        duas = exato if k == 0 else _centavos(exato)
        return exato, duas, duas, k == 0
    if not _preco_coerente(reg, cic, vu0, k):
        raise _Pendencia(MOTIVO_PRECO.format(c=f"C{n}", item=item))
    informado = k and f"VU_C{k}" in (reg.get("vu_informados") or ())
    return exato, (_centavos(exato) if informado else vu), vu, True


def _conferir_precisao(n, cic, linhas, antes, precos) -> dict[str, Any]:
    """Exige que a precisão do preço unitário seja indiferente para o retroativo do ciclo.

    Compara, item a item, o valor sem arredondar o preço com o valor pelos preços a duas casas e,
    se houver, pelo preço digitado em historico_VU. A Coleta 12.24 não registra a regra do
    contrato e o preço digitado é só informado: nenhum dos critérios prevalece quando divergem.
    """
    primeiro = next(k for k in range(1, n + 1) if cic[k]["sim"] and cic[k]["pct"])
    intercalado = any(not cic[k]["sim"] and cic[k]["pct"] for k in range(primeiro, n + 1))
    f_atual = cic[n]["fator"]
    f_base = f_atual / _em_apuracao(cic, n)
    f_anterior = f_base * _em_apuracao(cic, n - 1)
    totais, efeitos, conferido, maior = [Decimal(0)] * 3, [Decimal(0)] * 3, True, None
    for (item, vu0, q, _), pre in zip(linhas, antes):
        if not q:
            continue
        reg = precos.get(str(item)) or {}
        atual = _precos_do_ciclo(reg, cic, vu0, n, f_atual, item, n)
        base = _precos_do_ciclo(reg, cic, vu0, None if intercalado else primeiro - 1, f_base, item, n)
        anterior = _precos_do_ciclo(reg, cic, vu0, n - 1, f_anterior, item, n) if pre else base
        conferido = conferido and atual[3] and base[3] and anterior[3]
        valores = [(q - pre) * (atual[i] - base[i]) + pre * (anterior[i] - base[i]) for i in range(3)]
        for i, valor in enumerate(valores):
            totais[i] += valor
            efeitos[i] += abs(valor - valores[0])  # desvios opostos entre itens não se compensam
        efeito = max(abs(v - valores[0]) for v in valores)
        if maior is None or efeito > maior[0]:
            maior = (efeito, item, atual)
    fator, duas, informado = map(_centavos, totais)
    if max(efeitos) < _CENTAVO:
        return dict(pelo_fator=float(fator), pelo_preco=float(duas), conferido=conferido)
    texto = (f"; pelo preço digitado em historico_VU, {_reais(informado)} (informado, sem comprovação documental)"
             if informado != duas else "")
    valores = (fator, duas, informado)
    raise _Pendencia(MOTIVO_PRECISAO.format(
        c=f"C{n}", fator=_reais(fator), preco=_reais(duas), informado=texto, dif=_reais(max(valores) - min(valores)),
        item=maior[1], vu_fator=_reais(maior[2][0], 6), vu=_reais(maior[2][1], 6)), precisao=True)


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
            try:
                detalhe = _conferir_precisao(n, cic, linhas, antes, precos)
            except _Pendencia as pendencia:
                if pendencia.precisao:
                    raise _Pendencia(f"{pendencia}{MOTIVO_PRECISAO_DEDUCAO}", precisao=True) from None
                raise
            return _num(bloco.get("retroativo")) or Decimal(0), detalhe
        if anteriores == 1 and antes == [q for _, _, q, _ in linhas]:
            return Decimal(0), {}
        raise _Pendencia(MOTIVO_DEDUCAO.format(c=nome))
    formalizado = dados["fator"] / acumulado
    depois = sum(((q - a) * vu for (_, vu, q, _), a in zip(linhas, antes)), Decimal(0))
    previo = sum((a * vu for (_, vu, _, _), a in zip(linhas, antes)), Decimal(0))
    devido = _centavos(depois * (dados["fator"] - formalizado)) + _centavos(
        previo * formalizado * (anteriores - 1))
    return devido, _conferir_precisao(n, cic, linhas, antes, precos)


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
    so_precisao = True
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
            so_precisao = so_precisao and pendencia.precisao
            continue
        por_ciclo[nome] = float(devido)
        if detalhe:
            precisao[nome] = detalhe
    if falha:
        motivos.append(MOTIVO_AJUSTE)
    if motivos:
        saida = _saida(PENDENTE, motivos, por_ciclo)
        if so_precisao and not falha:
            saida["mensagem"] = saida["mensagem"].replace(ORIENTACAO, ORIENTACAO_PRECISAO)
        return saida
    total = round(sum(por_ciclo.values()), 2)
    return {**_saida(VALIDADO if any(por_ciclo.values()) else ZERO, [], por_ciclo, total),
            "conferido_por_precos": all(p["conferido"] for p in precisao.values()),
            "precisao": precisao}


def sem_retroativo_nao_validado(composicao, avaliacao):
    """Cópia da composição de pagamento pendente sem o retroativo que a avaliação não validou.

    O valor por ciclo dessas tabelas vem da planilha; exibi-lo com a apuração pendente daria
    aparência de validação.
    """
    if not composicao or not avaliacao or avaliacao.get("situacao") in PUBLICAVEIS:
        return composicao
    return {**composicao, "retroativo_sobre_pago_novas_modalidades": None,
            "linhas": [{**linha, "retroativo": None} for linha in composicao.get("linhas") or []]}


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
