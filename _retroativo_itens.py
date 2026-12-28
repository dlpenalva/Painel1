"""Retroativo do método Itens Consumidos: valor devido e validação própria.

Um VTA correto não comprova o retroativo. O devido é só o reajuste em apuração sobre o
consumo sujeito a ele, medido contra o último preço formalizado:

    devido no ciclo = consumo a partir do efeito × (preço do ciclo − preço formalizado)

O preço formalizado é o do ciclo sem os reajustes em apuração (F ÷ A), e não o preço
original. Ciclo fora da apuração não gera retroativo. O consumo anterior ao efeito só
recebe os reajustes em apuração dos ciclos anteriores, se houver.

Preço do ciclo é o preço unitário de faturamento. O valor por ele é comparado com o valor pelo
fator sem arredondar: se divergem, o retroativo fica pendente (ver ``_conferir_precisao``).

Ciclo "Não" não quer dizer precluso. Com percentual 0, ele não tem índice próprio, mas o consumo
nele recebe os reajustes anteriores em apuração. Com outro percentual, ou sem percentual, falta
informação e o valor fica pendente. O preço comprovado do instrumento (itens_Remanesc!BQ) substitui o
calculado como preço formalizado.

Esta é a única fonte do retroativo de Itens em Python; a planilha a confere, e não a substitui.
Nada é presumido: sem prova suficiente o valor fica pendente e a formalização, bloqueada.
A planilha antiga não é usada como prova, porque sua fórmula ignora o consumo anterior ao
efeito e, com ciclos conjuntos, mede só o percentual do próprio ciclo.
"""
from __future__ import annotations

from collections.abc import Mapping
from datetime import date, datetime
from decimal import ROUND_DOWN, ROUND_HALF_UP, Decimal, InvalidOperation
from typing import Any

from dateutil.relativedelta import relativedelta

VALIDADO = "VALIDADO"
ZERO = "ZERO_COMPROVADO"
PENDENTE = "PENDENTE"
INDISPONIVEL = "INDISPONIVEL"
PUBLICAVEIS = (VALIDADO, ZERO)
RETROATIVO_PENDENTE = "Pendente de confirmação"

COLUNA_ANTES = {1: "AQ", 2: "AR", 3: "AS", 4: "AT"}
_CENTAVO = Decimal("0.01")
REGRAS_PRECO = {
    **{f"Arredondar em {n} casas": ("ARREDONDAR", n) for n in (2, 3, 4)},
    **{f"Cortar em {n} casas": ("CORTAR", n) for n in (2, 3, 4)},
    "Sem arredondar": ("EXATO", None)}
_DUAS_CASAS, _CORTE = ("ARREDONDAR", 2), ("CORTAR", 2)
REGRA_DO_VTA = "Arredondar em 2 casas"  # como historico_VU calcula o preço sem outra regra comprovada
MOTIVO_VTA_OUTRA_REGRA = (
    "Há preço em historico_VU diferente do obtido pela regra do contrato ({regra}). Restaure a fórmula e reenvie a "
    "Coleta. Até lá, o VTA permanece preliminar e a formalização, bloqueada.")
MOTIVO_PRECO_ANTERIOR = (
    "{c}: o último preço formalizado não está comprovado e a regra atual não se aplica a ele. Em CONTROLE!G17, escolha o "
    "Último VTA formalizado e informe o preço do instrumento em itens_Remanesc!BQ, com todas as casas.")
_SIM = {"sim", "s", "true", "1", "yes"}

ORIENTACAO = "Complete ou corrija a Coleta, recalcule no Excel, salve e reenvie."
ORIENTACAO_REGRA = (
    "Informe em CONTROLE!B20 a regra do contrato para as casas do preço e em CONTROLE!G20 a cláusula ou o documento "
    "que a comprova. Até lá, o retroativo permanece pendente e Termo, minuta e DOU, bloqueados.")
ORIENTACAO_PRECISAO = (
    "Solicite à área gestora a regra do contrato para as casas decimais do preço (arredondamento ou corte) e junte a "
    "comprovação ao processo. Esta versão da Coleta não registra essa regra; digitar o preço na planilha não a comprova. "
    "Até lá, o retroativo permanece pendente e Termo, minuta e DOU, bloqueados.")
MOTIVO_CONSUMO = ("{c}: o consumo do ciclo não foi informado. Informe as quantidades consumidas; se não "
                  "houve consumo, digite 0.")
MOTIVO_EFEITO = "{c}: falta a data de início do efeito financeiro ou do ciclo."
MOTIVO_EFEITO_DIVERGENTE = ("{c}: a data de início do efeito em parametros é diferente da data com que a Coleta foi gerada. "
                            "Gere a Coleta com a data correta em vez de alterá-la na planilha.")
MOTIVO_ANTES = ("{c}: o efeito financeiro começa em {ef}, depois do início do ciclo ({ini}). Informe em "
                "itens_Consumidos!{col} a quantidade de cada item consumida antes do efeito (0 se não houve).")
MOTIVO_ANTES_INVALIDO = ("{c}: a quantidade anterior ao efeito, em itens_Consumidos!{col}, deve ser um número "
                         "entre 0 e o consumo do item no ciclo.")
MOTIVO_ANTES_SEM_CABIMENTO = ("{c}: há consumo anterior ao efeito em itens_Consumidos!{col}, mas o efeito já "
                              "vigorava no início do ciclo. Confira as datas ou apague essas quantidades.")
MOTIVO_ANTERIOR = ("{c}: o efeito de {a}, também em apuração, começa em {ef}, dentro de {c}. Os dados não separam o "
                   "consumo sujeito a cada reajuste. Informe a posição dos itens em {ef}: o remanescente de {c} em "
                   "itens_Remanesc, com essa data em parametros, coluna I, e a posição na data de corte.")
MOTIVO_POSTERIOR = ("{c}: o ciclo não está na apuração, mas tem percentual de {pct} e é posterior a reajuste ainda em "
                    "apuração. Informe se {c} já foi formalizado e sobre qual preço unitário; se foi precluso, o "
                    "percentual é 0; se também está em análise, marque Sim.")
MOTIVO_SITUACAO = ("{c}: o ciclo é posterior a reajuste em apuração e está sem percentual. Informe em parametros o "
                   "percentual do ciclo (0 quando precluso ou sem reajuste).")
MOTIVO_NEUTRO = ("{c}: o ciclo está marcado Não e com percentual 0, é posterior a reajuste em apuração e não está indicado como "
                 "PRECLUSO em parametros!G. Confirme se é precluso; se não for, informe o percentual e o preço unitário vigente.")
MOTIVO_DUPLICIDADE = ("{c}: marcado Sim, mas a situação em parametros!G diz que já foi formalizado. Confirme, para não contar o "
                      "mesmo reajuste duas vezes.")
MOTIVO_SEQUENCIA = ("{c}: as datas ou os fatores dos ciclos em parametros não formam sequência contínua, e o alcance do reajuste "
                    "anterior não está demonstrado. Confira início, fim, percentual e fator de cada ciclo.")
MOTIVO_VTA_SEM_REGRA = ("As casas decimais do preço reajustado alteram o Valor Total Atualizado (VTA) e a regra do contrato não está "
                        "comprovada. Informe-a em CONTROLE!B20 e a cláusula ou o documento em CONTROLE!G20. Até lá, o VTA permanece preliminar.")
MOTIVO_VTA_PRECO_ANTERIOR = ("O último preço formalizado não está comprovado e altera o VTA. Informe-o em itens_Remanesc!BQ, com todas "
                             "as casas do instrumento. Até lá, o VTA permanece preliminar.")
MOTIVO_VTA_SEM_POSICAO = ("O consumo anterior ao efeito de um reajuste em apuração ainda não foi separado, e isso altera o VTA. "
                          "Até lá, ele permanece preliminar.")
MOTIVO_VTA_ADITIVO_REPETIDO = (
    "Há alteração contratual repetida na aba aditivos (mesmo item, data, tipo e quantidade), que pode contar a quantidade em dobro. "
    "Exclua a repetição ou, se forem duas alterações, some-as em uma linha. Até lá, o VTA não é oficial.")
MOTIVO_VTA_DATA_ALTERADA = (
    "A data de início do efeito, em parametros, coluna H, foi alterada depois de gerada a Coleta. "
    "Restaure a data original ou gere nova Coleta com a data correta. Até lá, o VTA não é oficial.")
MOTIVO_REGRA_SEM_DOCUMENTO = ("{c}: a regra das casas do preço foi escolhida em CONTROLE!B20, mas falta em CONTROLE!G20 a "
                              "cláusula ou o documento que a comprova.")
MOTIVO_DIGITADO = ("{c}: há preço digitado em historico_VU diferente do obtido pela regra do contrato ({regra}). Confira "
                   "o preço com o documento.")
MOTIVO_APOS_VIGENTE = ("{c}: há consumo em ciclo posterior ao vigente (C{v}). Confira o ciclo em CONTROLE!B2, a data de corte "
                       "e as quantidades.")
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
MOTIVO_REGRA_DEDUCAO = ("{c}: há dedução ou valor pago informado e os dados não a separam por item. Sem isso, a regra das "
                        "casas do preço não pode ser aplicada. Informe a dedução por item em documento próprio.")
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


def _liquidar(valor: Decimal) -> Decimal:
    """Centavos como na planilha: a 10ª casa absorve o resíduo binário antes do arredondamento."""
    return _centavos(valor.quantize(Decimal("1e-10"), ROUND_HALF_UP))


def _reais(valor, casas=2) -> str:
    """R$ com pelo menos duas casas, sem zeros à direita além delas."""
    numero = Decimal(str(valor)).quantize(Decimal(1).scaleb(-casas), ROUND_HALF_UP)
    texto = f"{abs(numero):,.{min(casas, _casas(numero)) if numero else 2}f}"
    return ("-" if numero < 0 else "") + "R$ " + texto.replace(",", "X").replace(".", ",").replace("X", ".")


def _br(d: date) -> str:
    return d.strftime("%d/%m/%Y")


MOTIVO_VAZIOS = ("{c}: há itens sem consumo informado ({itens}). Preencha a quantidade em itens_Consumidos; "
                 "se não houve consumo, digite 0.")
MOTIVO_EFEITO_ANTES = ("{c}: o efeito financeiro ({ef}) é anterior ao início do ciclo ({ini}) e o consumo do ciclo "
                       "anterior não é zero comprovado; falta separar a parcela dele sujeita ao reajuste.")


class _Pendencia(Exception):
    """Falta de prova; ``precisao`` quando o motivo é a precisão do preço."""

    def __init__(self, motivo: str, precisao: bool = False):
        super().__init__(motivo)
        self.precisao = precisao


def ler_regra(texto: Any) -> tuple[str, int | None] | None:
    """("ARREDONDAR"|"CORTAR", casas), ("EXATO", None) ou None quando não informada."""
    if texto in REGRAS_PRECO:
        return REGRAS_PRECO[texto]
    return None


def _pela_regra(valor: Decimal, regra) -> Decimal:
    modo, casas = regra
    if modo == "EXATO":
        return valor
    # Igual à planilha: a 10ª casa absorve o resíduo binário do fator (55,49999999999999 é 55,50).
    valor = valor.quantize(Decimal("1e-10"), ROUND_HALF_UP)
    return valor.quantize(Decimal(1).scaleb(-casas), ROUND_DOWN if modo == "CORTAR" else ROUND_HALF_UP)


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
            fim=_data(reg.get("data_fim")),
            situacao=str(reg.get("situacao") or "").upper(),
            tudo_antes=((((leitura.get("continuidade_1244") or {}).get("antes_do_efeito") or {}).get(f"C{n}") or {})
                        .get("tudo") is True),
            fator_gravado=_num(reg.get("fator_acumulado_bruto")),
            # Sem recorrer a outra fonte: quando as datas da Coleta divergem, o leitor omite esta.
            ef=_data(reg.get("inicio_efeito_financeiro")),
            contestada=reg.get("inicio_efeito_financeiro") is None
            and reg.get("inicio_efeito_financeiro_parametros") is not None)
    return saida


def _em_apuracao(cic: Mapping[int, dict[str, Any]], ate: int) -> Decimal:
    """A: produto dos reajustes em apuração até o ciclo."""
    fator = Decimal(1)
    for n in range(1, ate + 1):
        if cic[n]["sim"] and cic[n]["pct"] is not None:
            fator *= 1 + cic[n]["pct"]
    return fator


def _exigir_intervalo_precluso(n, cic, corte, com_consumo) -> None:
    """"Não" com percentual 0 só transporta o reajuste anterior quando a preclusão e a sequência estão demonstradas."""
    situacao = cic[n]["situacao"]
    if "PRECLUSO" not in situacao or "NÃO PRECLUSO" in situacao or "NAO PRECLUSO" in situacao:
        raise _Pendencia(MOTIVO_NEUTRO.format(c=f"C{n}"))
    for k in range(1, n + 1):
        reg, anterior = cic[k], cic[k - 1]
        if k < n and reg["sim"] and "FORMALIZADO" in reg["situacao"]:
            raise _Pendencia(MOTIVO_DUPLICIDADE.format(c=f"C{k}"))
        if _em_apuracao(cic, k - 1) == 1:
            continue  # antes do primeiro reajuste em apuração, nada a transportar
        dias = (reg["ini"] - (anterior["fim"] or anterior["ini"])).days if reg["ini"] and anterior["ini"] else None
        continuo = dias == 1 if anterior["fim"] else dias in (365, 366)
        # RP-7: o ciclo seguinte também pode começar 12 meses depois do efeito tardio do anterior.
        ef = anterior.get("ef")
        continuo = continuo or bool(ef and reg["ini"] and anterior["ini"] and ef > anterior["ini"]
                                    and reg["ini"] == ef + relativedelta(months=12))
        # Tolerância só para o resíduo binário do produto dos fatores.
        coerente = reg["pct"] is not None and reg["fator"] and anterior["fator"] and all(
            abs(f - anterior["fator"] * (1 + reg["pct"])) < Decimal("1e-9") for f in (reg["fator"], reg["fator_gravado"]) if f)
        if not continuo or not coerente:
            raise _Pendencia(MOTIVO_SEQUENCIA.format(c=f"C{n}"))
    if com_consumo and corte and cic[n]["ini"] > corte:
        raise _Pendencia(MOTIVO_SEQUENCIA.format(c=f"C{n}"))


def _nada_vigora(dados, corte) -> bool:
    """O reajuste do ciclo só começa depois do corte ou já dentro do ciclo seguinte."""
    return bool(dados["ef"] and (corte and dados["ef"] > corte or dados.get("tudo_antes")))


def _antes_dos_anteriores(n, cic, linhas, antes, corte, contrato) -> list[tuple[int, list[Decimal]]]:
    """[(k, quantidades)]: consumo do ciclo n anterior ao efeito do reajuste k, quando ele começa dentro de n.

    Vem do consumo já separado (efeitos na mesma data) ou da posição contada na data do efeito de k. As duas
    fontes medem a mesma quantidade e nunca se somam.
    """
    dados, saida, maximo = cic[n], [], None
    posicoes = (contrato.get("posicoes") or {}).get(f"C{n}") or {}
    for k in range(1, n):
        ef = cic[k]["ef"]
        if not (cic[k]["sim"] and cic[k]["pct"]):
            continue
        fora_de_ordem = (maximo and maximo > ef) or (dados["pct"] and dados["ef"] and ef > dados["ef"])
        if ef > dados["ini"]:
            maximo = ef
        elif not fora_de_ordem:
            continue
        pendencia = _Pendencia(MOTIVO_ANTERIOR.format(c=f"C{n}", a=f"C{k}", ef=_br(ef)))
        if fora_de_ordem:
            raise pendencia
        if corte and ef > corte:
            quantidades = [q for _, _, q, _ in linhas]
        elif dados["pct"] and ef == dados["ef"]:
            quantidades = antes
        elif posicoes.get("data") == ef:
            quantidades = [_num(posicoes["itens"].get(str(item))) for item, *_ in linhas]
            limites = antes if dados["pct"] and any(antes) else [q for _, _, q, _ in linhas]
            if dados["pct"] and dados["ef"] > ef and not _nada_vigora(dados, corte):
                limites = antes
            if any(b is None or not 0 <= b <= limite for b, limite in zip(quantidades, limites)):
                raise pendencia
        else:
            raise pendencia
        saida.append((k, quantidades))
    return saida


def _antes_do_efeito(n, dados, linhas, corte) -> list[Decimal]:
    """Quantidade de cada linha consumida antes do efeito do próprio ciclo."""
    ini, ef, nome = dados["ini"], dados["ef"], f"C{n}"
    if not dados["pct"]:
        return [Decimal(0)] * len(linhas)  # sem reajuste próprio, o efeito não muda o preço
    if ef is None or ini is None:
        raise _Pendencia((MOTIVO_EFEITO_DIVERGENTE if dados.get("contestada") else MOTIVO_EFEITO).format(c=nome))
    if _nada_vigora(dados, corte):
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


def _preco_coerente(reg, cic, vu0, k, exato=None) -> bool:
    """O preço do histórico é o reajustado, a menos da última casa, sem acumular folga por ciclo.

    Aceita o cálculo direto (preço original × fator) ou o encadeado (preço anterior × percentual).
    """
    vus = reg.get("vu_ciclos") or {}
    vu = _num(vus.get(f"VU_C{k}"))
    if vu is None or not cic[k]["fator"]:
        return vu is not None
    casas = _casas(vu) if f"VU_C{k}" in (reg.get("vu_informados") or ()) else 2
    unidade = Decimal(1).scaleb(-casas)
    if abs(vu - (vu0 * cic[k]["fator"] if exato is None else exato)) < unidade:
        return True
    if exato is not None:
        return False  # preço comprovado (BQ): a cadeia parte dele, e não do preço original
    anterior = _num(vus.get(f"VU_C{k - 1}")) if k else None
    return (anterior is not None and cic[k]["pct"] is not None and _preco_coerente(reg, cic, vu0, k - 1)
            and abs(vu - anterior * (1 + cic[k]["pct"])) < unidade)


def _precos_do_ciclo(reg, cic, vu0, k, fator, item, n, bq=None, pela_regra=False) -> tuple[Decimal, Decimal, Decimal, bool]:
    """(sem arredondar, a duas casas, informado, lido do histórico). k None: fora do histórico.

    ``bq``: (preço comprovado, reajuste em apuração até k). Substitui preço original × fator.
    ``pela_regra``: o histórico já traz o preço pela regra do contrato, e não a duas casas.
    """
    exato = vu0 * fator if bq is None else bq[0] * bq[1]
    vu = _num((reg.get("vu_ciclos") or {}).get(f"VU_C{k}")) if k is not None else None
    if vu is None:
        duas = exato if k == 0 or (bq and bq[1] == 1) else _pela_regra(exato, _DUAS_CASAS)
        return exato, duas, duas, k == 0
    if not _preco_coerente(reg, cic, vu0, k, exato if bq else None):
        raise _Pendencia(MOTIVO_PRECO.format(c=f"C{n}", item=item))
    informado = k and f"VU_C{k}" in (reg.get("vu_informados") or ())
    return exato, (_pela_regra(exato, _DUAS_CASAS) if informado or pela_regra else vu), vu, True


def _conferir_precisao(n, cic, linhas, antes, precos, contrato, tardios=()) -> dict[str, Any]:
    """Exige que a precisão do preço unitário seja indiferente para o retroativo do ciclo.

    Compara, item a item, o valor sem arredondar o preço com o valor pelos preços a duas casas e,
    se houver, pelo preço digitado em historico_VU, que é só informado. Quando divergem, prevalece a
    regra do contrato com o documento que a comprova (CONTROLE!B20 e G20, Coleta 12.26); sem ela,
    nenhum dos critérios é escolhido.
    """
    regra, documento, bqs = contrato["regra"], contrato["documento"], contrato["bq"]
    primeiro = next(k for k in range(1, n + 1) if cic[k]["sim"] and cic[k]["pct"])
    intercalado = any(not cic[k]["sim"] and cic[k]["pct"] for k in range(primeiro, n + 1))
    f_atual = cic[n]["fator"]
    f_base = f_atual / _em_apuracao(cic, n)
    f_anterior = f_base * _em_apuracao(cic, n - 1)
    a_atual, a_anterior = _em_apuracao(cic, n), _em_apuracao(cic, n - 1)
    # Antes e depois do efeito são liquidados em parcelas separadas, em centavos.
    depois, previo, efeitos, conferido, maior = [Decimal(0)] * 4, [Decimal(0)] * 4, [Decimal(0)] * 4, True, None
    retirado, regra_retirado = [Decimal(0)] * 4, Decimal(0)
    regra_depois = regra_previo = digitado = centavos_item = sem_prova = Decimal(0)
    pela_regra = bool(regra and documento)
    for i_linha, ((item, vu0, q, _), pre) in enumerate(zip(linhas, antes)):
        if not q:
            continue
        reg = precos.get(str(item)) or {}
        bq = bqs.get(str(item))
        comprovado = lambda fator: None if bq is None else (bq, fator)
        atual = _precos_do_ciclo(reg, cic, vu0, n, f_atual, item, n, comprovado(a_atual), pela_regra and a_atual != 1)
        base = _precos_do_ciclo(reg, cic, vu0, None if intercalado else primeiro - 1, f_base, item, n,
                                comprovado(Decimal(1)))
        anterior = (_precos_do_ciclo(reg, cic, vu0, n - 1, f_anterior, item, n, comprovado(a_anterior),
                                     pela_regra and a_anterior != 1)
                    if pre else base)

        def precos_pela(criterio):
            # Preço original ou comprovado é o do contrato: não se arredonda de novo. A regra atual também
            # não alcança o preço já formalizado e não comprovado: vale o usado na planilha.
            if bq is not None or round(f_base, 10) == 1:
                r_base = base[0]
            else:
                r_base = _pela_regra(base[0], _CORTE) if criterio == _CORTE and criterio != regra else base[1]
            return (_pela_regra(atual[0], criterio), r_base,
                    r_base if a_anterior == 1 else _pela_regra(anterior[0], criterio))

        # Reajuste anterior com efeito dentro deste ciclo: sai do que foi consumido antes desse efeito.
        degraus = []
        for k, quantidades in tardios:
            if quantidades[i_linha]:
                a_k, a_ate = _em_apuracao(cic, k), _em_apuracao(cic, k - 1)
                degraus.append((quantidades[i_linha], a_ate,
                                _precos_do_ciclo(reg, cic, vu0, k, f_base * a_k, item, n, comprovado(a_k), pela_regra),
                                base if a_ate == 1 else _precos_do_ciclo(
                                    reg, cic, vu0, k - 1, f_base * a_ate, item, n, comprovado(a_ate), pela_regra)))

        def retirar(preco, r_base):
            """``preco``: valor de cada par (exato, duas casas, informado) pelo critério em conferência."""
            return sum((b * (preco(de) - (r_base if a_ate == 1 else preco(ate))) for b, a_ate, de, ate in degraus), Decimal(0))

        parcelas = lambda p, b, a: ((q - pre) * (p - b), pre * (a - b))
        if regra:
            r_atual, r_base, r_anterior = precos_pela(regra)
            sem_prova += q * abs(base[0] - r_base)
            novo, velho = parcelas(r_atual, r_base, r_anterior)
            regra_depois, regra_previo = regra_depois + novo, regra_previo + velho
            regra_retirado += retirar(lambda x: _pela_regra(x[0], regra), r_base)
            digitado += sum(x[2] != x[1] and abs(x[2] - _pela_regra(x[0], regra)) >= Decimal("1e-9")
                            for _, a_ate, de, ate in degraus for x in ((de,) if a_ate == 1 else (de, ate)))
            if any(x[2] != x[1] and abs(x[2] - r) >= Decimal("1e-9")
                   for x, r in ((atual, r_atual), (base, r_base), (anterior, r_anterior))):
                digitado += 1
        conferido = conferido and atual[3] and base[3] and anterior[3]
        pares = [parcelas(atual[i], base[i], anterior[i]) for i in range(3)]
        # O corte é o critério que mais se afasta: sendo indiferente, 3 e 4 casas também são.
        pares.append(parcelas(*precos_pela(_CORTE)))
        menos = [retirar(lambda x, i=i: x[i], base[i]) for i in range(3)]
        menos.append(retirar(lambda x: _pela_regra(x[0], _CORTE), precos_pela(_CORTE)[1]))
        valores = [novo + velho - m for (novo, velho), m in zip(pares, menos)]
        centavos = list(map(_liquidar, valores))
        centavos_item = max(centavos_item, max(centavos) - min(centavos))
        for i, valor in enumerate(valores):
            depois[i], previo[i] = depois[i] + pares[i][0], previo[i] + pares[i][1]
            retirado[i] += menos[i]
            efeitos[i] += abs(valor - valores[0])  # desvios opostos entre itens não se compensam
        efeito = max(abs(v - valores[0]) for v in valores)
        if maior is None or efeito > maior[0]:
            maior = (efeito, item, atual)
    fator, duas, informado, corte = (_liquidar(d) + _liquidar(p) - _liquidar(m) for d, p, m in zip(depois, previo, retirado))
    # Um desvio menor que um centavo ainda pode mudar o centavo devido (0,00481 é R$ 0,00; 0,0052 é R$ 0,01).
    if max(efeitos) < _CENTAVO and not centavos_item and fator == duas == informado == corte:
        return dict(pelo_fator=float(fator), pelo_preco=float(duas), conferido=conferido,
                    devido=fator)
    if regra and documento:
        if digitado:
            raise _Pendencia(MOTIVO_DIGITADO.format(c=f"C{n}", regra=contrato["texto"]))
        if regra != _DUAS_CASAS and sem_prova.quantize(Decimal("1e-6")) >= _CENTAVO:
            raise _Pendencia(MOTIVO_PRECO_ANTERIOR.format(c=f"C{n}"))
        return dict(pelo_fator=float(fator), pelo_preco=float(duas), conferido=conferido, devido=_liquidar(regra_depois) + _liquidar(regra_previo) - _liquidar(regra_retirado),
                    regra=contrato["texto"], documento=documento)
    if regra:
        raise _Pendencia(MOTIVO_REGRA_SEM_DOCUMENTO.format(c=f"C{n}"))
    texto = (f"; pelo preço digitado em historico_VU, {_reais(informado)} (informado, sem comprovação documental)"
             if informado != duas else "")
    valores = (fator, duas, informado)
    if max(valores) == min(valores):
        valores += (corte,)
    if corte != duas:
        texto = f"; com o preço cortado em duas casas, {_reais(corte)}{texto}"
    raise _Pendencia(MOTIVO_PRECISAO.format(
        c=f"C{n}", fator=_reais(fator), preco=_reais(duas), informado=texto, dif=_reais(max(valores) - min(valores) or centavos_item),
        item=maior[1], vu_fator=_reais(maior[2][0], 6), vu=_reais(maior[2][1], 6)), precisao=True)


def _devido_no_ciclo(n, cic, linhas, corte, bloco, ajuste, precos, zero_informado, contrato, vazios=(),
                     consumo_anterior=False, consumo_posterior=False) -> tuple[Decimal, dict[str, Any]]:
    nome, dados = f"C{n}", cic[n]
    acumulado = _em_apuracao(cic, n)
    com_consumo = any(q for _, _, q, _ in linhas)
    if not dados["sim"]:
        if acumulado == 1 or (not com_consumo and (
                n > contrato["vigente"] or linhas and not vazios and dados["pct"] == 0 and not consumo_posterior)):
            return Decimal(0), {}
        if dados["pct"] is None:
            raise _Pendencia(MOTIVO_SITUACAO.format(c=nome))
        if dados["pct"]:
            pct = f"{dados['pct'] * 100:.2f}%".replace(".", ",")
            raise _Pendencia(MOTIVO_POSTERIOR.format(c=nome, pct=pct))
        if com_consumo and contrato["vigente"] and n > contrato["vigente"]:
            raise _Pendencia(MOTIVO_APOS_VIGENTE.format(c=nome, v=contrato["vigente"]))
        # Percentual 0: sem índice próprio, mas alcançado pelos reajustes anteriores em apuração.
        _exigir_intervalo_precluso(n, cic, corte, com_consumo)
    if dados["pct"] is None or not dados["fator"]:
        raise _Pendencia(MOTIVO_FATOR.format(c=nome))
    if acumulado == 1:
        return Decimal(0), {}  # nenhum reajuste devido (precluso): não depende do consumo
    anteriores = _em_apuracao(cic, n - 1)
    ajustado = (ajuste or {}).get("status") == "AJUSTE APLICADO"
    if ajustado and dados["pct"] and _nada_vigora(dados, corte) and anteriores == 1:
        return Decimal(0), {}  # nenhum reajuste vigora até a data de corte
    if not linhas and not ajustado:
        if zero_informado == nome or (_nada_vigora(dados, corte) and anteriores == 1):
            return Decimal(0), {}
        raise _Pendencia(MOTIVO_CONSUMO.format(c=nome))
    if vazios and not (_nada_vigora(dados, corte) and anteriores == 1):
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
                motivo = MOTIVO_EFEITO_DIVERGENTE if cic[k].get("contestada") else MOTIVO_EFEITO
                raise _Pendencia(motivo.format(c=f"C{k}" if cic[k]["ef"] is None else nome))
    tardios = _antes_dos_anteriores(n, cic, linhas, antes, corte, contrato) if anteriores != 1 else []
    if ajustado:
        if anteriores == 1 and not any(antes):
            try:
                detalhe = _conferir_precisao(n, cic, linhas, antes, precos, contrato)
            except _Pendencia as pendencia:
                if pendencia.precisao:
                    raise _Pendencia(f"{pendencia}{MOTIVO_PRECISAO_DEDUCAO}", precisao=True) from None
                raise
            if "regra" in detalhe and contrato["regra"][0] != "EXATO":
                # O valor pago não diz em quais itens está a dedução: a regra não é aplicável item a item.
                raise _Pendencia(MOTIVO_REGRA_DEDUCAO.format(c=nome))
            detalhe.pop("devido")
            return _num(bloco.get("retroativo")) or Decimal(0), detalhe
        if anteriores == 1 and antes == [q for _, _, q, _ in linhas]:
            return Decimal(0), {}
        raise _Pendencia(MOTIVO_DEDUCAO.format(c=nome))
    detalhe = _conferir_precisao(n, cic, linhas, antes, precos, contrato, tardios)
    return detalhe.pop("devido"), detalhe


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


def _contrato(leitura) -> dict[str, Any]:
    """Regra das casas do preço, documento que a comprova, preços comprovados (BQ) e ciclo vigente."""
    dados = leitura.get("consolidacao_1245") or {}
    vigente = str((leitura.get("controle") or {}).get("ciclo_vigente") or "").strip().upper()
    regra = ler_regra(dados.get("regra"))
    return dict(regra=regra, texto=dados.get("regra") if regra else None,
                documento=str(dados.get("documento") or "").strip() or None, posicoes=dados.get("posicoes") or {},
                bq={k: v for k, v in ((str(i), _num(x)) for i, x in (dados.get("vu_formalizado") or {}).items()) if v},
                vigente=int(vigente[1]) if vigente[:1] == "C" and vigente[1:].isdigit() else 0)


def avaliar(leitura: Mapping[str, Any], ciclos: Mapping[str, Any], ajustes: Mapping[str, Any],
            falha: bool = False) -> dict[str, Any]:
    """Situação, valor e parcelas do retroativo. ``valor`` é None quando não publicável."""
    cic, por_ciclo, motivos, precisao = _ciclos(leitura, ciclos), {}, [], {}
    so_precisao = True
    itens = (leitura.get("itens_consumidos_v10") or {}).get("itens") or []
    corte = _data((leitura.get("controle") or {}).get("data_corte"))
    precos = {str(i.get("item")): i
              for i in (leitura.get("historico_vu") or {}).get("itens") or []}
    contrato = _contrato(leitura)
    zero = (leitura.get("previa_vta_formalizado") or {}).get("ciclo_consumo_zero")
    if not any(cic[n]["sim"] for n in range(1, 5)):
        return _saida(INDISPONIVEL, [MOTIVO_SEM_CICLO])
    if not itens and not zero:
        return _saida(INDISPONIVEL, [MOTIVO_SEM_CONSUMO])
    for n in range(1, 5):
        nome = f"C{n}"
        try:
            devido, detalhe = _devido_no_ciclo(
                n, cic, _linhas_do_ciclo(leitura, n) if _em_apuracao(cic, n) != 1 else [], corte,
                ((ciclos.get(nome) or {}).get("retroativo") or {}).get("consumidos") or {},
                ajustes.get(nome), precos, zero, contrato,
                vazios=[i.get("item") for i in itens if _qtd(i, n) in (None, "")],
                consumo_anterior=any(_num(_qtd(i, n - 1)) != 0 for i in itens),  # vazio não é zero
                consumo_posterior=any(_num(_qtd(i, k)) for k in range(n + 1, 5) for i in itens))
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
            nova = (leitura.get("consolidacao_1245") or {}).get("aceita_regra")
            saida["mensagem"] = saida["mensagem"].replace(ORIENTACAO, ORIENTACAO_REGRA if nova else ORIENTACAO_PRECISAO)
        return saida
    total = round(sum(por_ciclo.values()), 2)
    return {**_saida(VALIDADO if any(por_ciclo.values()) else ZERO, [], por_ciclo, total),
            "conferido_por_precos": all(p["conferido"] for p in precisao.values()),
            "precisao": precisao, **_regra_aplicada(precisao)}


def _regra_aplicada(precisao) -> dict[str, Any]:
    regra = next((p["regra"] for p in precisao.values() if p.get("regra")), None)
    if not regra:
        return {}
    documento = next(p["documento"] for p in precisao.values() if p.get("regra"))
    return {"regra": regra, "documento_da_regra": documento}


def conferir_com_planilha(avaliacao, consolidacao) -> dict[str, Any] | None:
    """Coleta 12.26: pendência registrada na planilha retira a validação feita em Python, e o motivo aparece.

    Também traz da planilha o efeito das casas do preço no VTA, que pode existir sem nenhum retroativo.
    """
    if avaliacao and (consolidacao or {}).get("vta_com_outra_regra"):
        avaliacao = {**avaliacao, "regra": consolidacao["regra"], "vta_com_outra_regra": True}
    elif avaliacao and (consolidacao or {}).get("vta_sem_regra"):
        avaliacao = {**avaliacao, "vta_sem_regra": True}
    if not avaliacao or avaliacao.get("situacao") not in PUBLICAVEIS:
        return avaliacao
    pendentes = [t for t in ((consolidacao or {}).get("pendencias") or {}).values() if t]
    return _saida(PENDENTE, pendentes, avaliacao.get("por_ciclo")) if pendentes else avaliacao


def sem_retroativo_nao_validado(composicao, avaliacao):
    """Cópia da composição de pagamento pendente sem o retroativo que a avaliação não validou.

    O valor por ciclo dessas tabelas vem da planilha; exibi-lo com a apuração pendente daria
    aparência de validação.
    """
    if not composicao or not avaliacao or avaliacao.get("situacao") in PUBLICAVEIS:
        return composicao
    return {**composicao, "retroativo_sobre_pago_novas_modalidades": None,
            "linhas": [{**linha, **({"retroativo": None} if "retroativo" in linha else {})} for linha in composicao.get("linhas") or []]}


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
        return MOTIVO_VTA_SEM_REGRA if avaliacao.get("vta_sem_regra") else None
    return (avaliacao or {}).get("mensagem") or MENSAGEM_AUSENTE
