from __future__ import annotations

from typing import Any


STATUS_INSUFICIENTE = "INFORMACAO_INSUFICIENTE"
STATUS_PARCIAL = "APURACAO_PARCIAL"
STATUS_BLOQUEADO = "BLOQUEADO_PARA_FORMALIZACAO"
STATUS_VALIDACAO = "PRONTO_PARA_VALIDACAO_FISCAL"
STATUS_FORMALIZACAO = "APTO_PARA_FORMALIZACAO"

_METODOS = ("financeiro", "pc", "consumidos")

# Coleta gerada antes da regra petrea do percentual oficial (2 casas): os
# valores financeiros gravados pelo Excel usam o percentual/fator bruto.
MENSAGEM_COLETA_PRECISAO_ANTERIOR = (
    "Esta Coleta foi gerada com precisão de reajuste anterior à regra vigente. "
    "Os valores financeiros gravados no arquivo podem divergir dos valores "
    "calculados com o percentual oficial de duas casas. Regere a Coleta e faça "
    "novo upload antes da formalização."
)

# Competencia paga sem EFEITO_FINANCEIRO valido nao comprova retroativo zero.
MENSAGEM_EFEITO_FINANCEIRO_PENDENTE = (
    "Há competência paga na aba financeiro sem EFEITO FINANCEIRO válido "
    "(\"Sim\" com diferença calculada ou \"Não\"). Sem essa informação o "
    "retroativo e o VTA não estão comprovados. Preencha a coluna, salve no Excel "
    "e reenvie antes da formalização."
)

# STATUS-CANON-1.1: CONTROLE!B1 -> metodo da apuracao. A fonte de execucao a
# consultar depende dele; nao existe fonte universal.
_MODO_PARA_METODO = {
    "pc": "pc",
    "pcs": "pc",
    "pedido de compra": "pc",
    "pedidos de compra": "pc",
    "principal": "financeiro",
    "financeiro": "financeiro",
    "base financeira": "financeiro",
    "d": "consumidos",
    "consumidos": "consumidos",
    "itens consumidos": "consumidos",
}


def _metodo_da_apuracao(leitura: dict[str, Any]) -> str | None:
    modo = str((leitura.get("controle") or {}).get("modo") or "").strip().lower()
    return _MODO_PARA_METODO.get(modo)


def _fonte_execucao_legivel(leitura: dict[str, Any], metodo: str | None) -> bool:
    """A fonte de execucao do metodo selecionado foi lida E contem registros.

    Esse e o discriminante entre ZERO CONHECIDO e EXECUCAO DESCONHECIDA. Se a
    aba de execucao do metodo esta legivel e preenchida, um ciclo sem nenhum
    registro nela significa que naquele ciclo nao houve execucao — e nao que a
    informacao esteja faltando. Fonte vazia, ilegivel ou metodo indeterminado
    devolvem False (fail-closed): a duvida permanece.

    Nao consulta o status da apuracao nem valores de RESULTADOS/
    MEMORIA_RESULTADOS: olha exatamente a aba que alimenta a execucao.
    """
    if metodo == "pc":
        bloco = leitura.get("itens_pc_v10") or leitura.get("itens_pc") or {}
        return bool(bloco.get("ok")) and bool(bloco.get("itens"))
    if metodo == "financeiro":
        # `informado` ja separa zero informado de celula vazia na origem.
        return any(
            linha.get("informado")
            for linha in (leitura.get("financeiro") or [])
            if isinstance(linha, dict)
        )
    if metodo == "consumidos":
        bloco = leitura.get("itens_consumidos_v10") or leitura.get("itens_d") or {}
        return bool(bloco.get("ok")) and bool(bloco.get("itens"))
    return False


def _numero(valor: Any) -> float | None:
    try:
        if valor in (None, ""):
            return None
        return float(valor)
    except (TypeError, ValueError):
        return None


def _sim(valor: Any) -> bool:
    return str(valor or "").strip().lower() in {"sim", "s", "yes", "true", "1"}


def _unicos(valores: list[str]) -> list[str]:
    saida: list[str] = []
    for valor in valores:
        texto = str(valor or "").strip()
        if texto and texto not in saida:
            saida.append(texto)
    return saida


def _mensagem_blocos_nao_reproduziveis(compat: dict[str, Any]) -> str:
    return (
        "Esta Coleta pertence a uma versão anterior e o(s) bloco(s) "
        + ", ".join(sorted(compat.get("blocos_nao_reproduziveis") or {}))
        + " não puderam ser reproduzidos com segurança; os valores "
        "derivados dele não são adotados."
    )


# ---------------------------------------------------------------------------
# R9/R11 (12.37) — suficiencia e independencia dos resultados.
# Cada bloqueio documental "duro" passa a declarar o seu ESCOPO:
#   * global    -> compatibilidade/legado: nenhum valor do arquivo e adotado e
#                  nenhum documento e gerado (RP-8), como antes;
#   * resultado -> bloqueia somente os resultados economicos listados em
#                  `afeta`; os demais seguem validados pela propria evidencia.
# e a CATEGORIA da insuficiencia (ausencia, contradicao, indeterminacao...).
# Motivo desconhecido e tratado como global (fail-closed).
# ---------------------------------------------------------------------------
ESCOPO_GLOBAL = "global"
ESCOPO_RESULTADO = "resultado"

CATEGORIA_AUSENTE = "ausente"
CATEGORIA_CONTRADITORIO = "contraditorio"
CATEGORIA_INDETERMINAVEL = "indeterminavel"
CATEGORIA_COMPATIBILIDADE = "compatibilidade"
CATEGORIA_HOMOLOGACAO = "homologacao"
# 12.38: diferença econômica não esclarecida — o valor fica disponível só
# para análise, identificado como pendente; a formalização é bloqueada.
CATEGORIA_PENDENTE_CONFIRMACAO = "pendente_confirmacao"

RESULTADOS_ECONOMICOS = (
    "percentual", "precos_atualizados", "retroativo", "potencial", "saldo", "vta",
)

MENSAGEM_FINANCEIRO_PENDENTE = (
    "Execução pendente no Financeiro: modalidade candidata em homologação; "
    "emissão formal bloqueada."
)
MENSAGEM_PREVIA_INTEGRADA = (
    "Último VTA formalizado: fonte incremental em homologação; emissão formal bloqueada."
)
MENSAGEM_SALDO_TEMPORAL = (
    "Reconstrução temporal PC/Itens em homologação; emissão formal bloqueada."
)
MENSAGEM_COMPROMETIDO = "Saldo comprometido não demonstrado na mesma data de corte."
MENSAGEM_AUDITORIA_C4_GENERICA = "VTA sem referência temporal ou preços comprovados."


def _classificar_motivo_auditoria(motivo: str) -> tuple[str, tuple[str, ...], str]:
    """Escopo das travas economicas/temporais que fecham o VTA (BF5/C4).

    Mapeamento por igualdade com os textos canonicos das travas — nunca por
    palavra-chave. O que cada trava compromete foi demonstrado nas versoes que
    a criaram (docs/REGRAS_PRIMARIAS_CL8US.md): E3/E4 e a divergencia 12.36
    fecham so a composicao do VTA; E1/E7/A3N/T fecham tambem o saldo; E6 fecha VTA
    e retroativo (a execucao recebe o fator integral); P (C4 isolado) deixa sem
    prova a cadeia de precos, logo tudo que depende do fator acumulado.
    PE (fechamento 12.37): o proprio motivo declara que execucao E saldo nao
    puderam ser valorizados pelos precos vigentes no corte — o saldo exposto
    anteciparia o reajuste com efeito posterior (EPE_N_dois_pendentes_pc:
    41.017,34 x 39.258,00 no corte), logo fecha tambem o saldo.
    """
    from _itens_posicao_1214 import MOTIVO_A3N
    from _travas_economicas_1233 import (
        MOTIVO_E1, MOTIVO_E3, MOTIVO_E4, MOTIVO_E6, MOTIVO_E7, MOTIVO_PE, MOTIVO_PRECO,
    )
    from _travas_temporais_1236 import MOTIVO_DIVERGENCIA
    from _vta_referencia_financeiro_segura import MOTIVO_P, MOTIVO_T

    mapa = {
        # T: execucao e saldo na mesma referencia nao comprovados — o saldo
        # exposto seria o da abertura, nao o da posicao aceita (12.36, caso 04).
        MOTIVO_T: (("vta", "saldo"), CATEGORIA_INDETERMINAVEL),
        MOTIVO_P: (("vta", "precos_atualizados", "saldo", "retroativo", "potencial"),
                   CATEGORIA_INDETERMINAVEL),
        MOTIVO_E1: (("vta", "saldo"), CATEGORIA_AUSENTE),
        MOTIVO_PRECO: (("vta", "saldo", "precos_atualizados"), CATEGORIA_AUSENTE),
        MOTIVO_E3: (("vta",), CATEGORIA_INDETERMINAVEL),
        MOTIVO_E4: (("vta",), CATEGORIA_INDETERMINAVEL),
        MOTIVO_E6: (("vta", "retroativo"), CATEGORIA_INDETERMINAVEL),
        MOTIVO_E7: (("vta", "saldo"), CATEGORIA_CONTRADITORIO),
        MOTIVO_A3N: (("vta", "saldo"), CATEGORIA_CONTRADITORIO),
        MOTIVO_PE: (("vta", "saldo"), CATEGORIA_INDETERMINAVEL),
        "VTA bloqueado pelas travas econômicas da Coleta.": (("vta",), CATEGORIA_INDETERMINAVEL),
    }
    texto = str(motivo or "")
    if texto in mapa:
        afeta, categoria = mapa[texto]
        return ESCOPO_RESULTADO, afeta, categoria
    if texto.startswith(MOTIVO_DIVERGENCIA[:60]):
        return ESCOPO_RESULTADO, ("vta",), CATEGORIA_CONTRADITORIO
    return ESCOPO_GLOBAL, RESULTADOS_ECONOMICOS, CATEGORIA_INDETERMINAVEL


def classificar_bloqueios_documentais(leitura: dict[str, Any]) -> list[dict[str, Any]]:
    """Bloqueios documentais duros com escopo e categoria (R9/R11, 12.37).

    Mesma lista, na mesma ordem, de `mensagens_bloqueio_documental_duro`.
    """
    compat = leitura.get("compatibilidade_formalizacao") or {}
    itens: list[dict[str, Any]] = []

    def _add(mensagem: str, escopo: str, afeta: tuple[str, ...], categoria: str) -> None:
        itens.append({"mensagem": mensagem, "escopo": escopo,
                      "afeta": list(afeta), "categoria": categoria})

    restricoes = [
        str(r.get("mensagem"))
        for r in (leitura.get("compatibilidade_restricoes") or [])
        if isinstance(r, dict) and r.get("mensagem")
    ]
    if compat.get("blocos_nao_reproduziveis"):
        _add(_mensagem_blocos_nao_reproduziveis(compat), ESCOPO_GLOBAL,
             RESULTADOS_ECONOMICOS, CATEGORIA_COMPATIBILIDADE)
    for restricao in restricoes:
        _add(restricao, ESCOPO_GLOBAL, RESULTADOS_ECONOMICOS, CATEGORIA_COMPATIBILIDADE)
    ciclos_precisao_bruta = list(
        (leitura.get("parametros_v10") or {}).get("ciclos_precisao_bruta") or []
    )
    if (
        _metodo_da_apuracao(leitura) == "financeiro"
        and ciclos_precisao_bruta
        and not compat.get("elegivel")
        and not itens
    ):
        _add(MENSAGEM_COLETA_PRECISAO_ANTERIOR, ESCOPO_GLOBAL,
             RESULTADOS_ECONOMICOS, CATEGORIA_COMPATIBILIDADE)
    if _metodo_da_apuracao(leitura) == "financeiro" and leitura.get("financeiro_efeito_pendente"):
        # Competencia paga sem EFEITO FINANCEIRO: retroativo e VTA sem prova;
        # percentual, precos e saldo nao dependem dessa coluna.
        _add(MENSAGEM_EFEITO_FINANCEIRO_PENDENTE, ESCOPO_RESULTADO,
             ("retroativo", "vta"), CATEGORIA_AUSENTE)
    if (leitura.get("financeiro_pendente") or {}).get("ativo"):
        _add(MENSAGEM_FINANCEIRO_PENDENTE, ESCOPO_RESULTADO,
             ("retroativo", "potencial", "vta"), CATEGORIA_HOMOLOGACAO)
    previa = leitura.get("previa_vta_formalizado") or {}
    if previa.get("modo_integrado") and previa.get("divergencia"):
        _add(previa["divergencia"], ESCOPO_RESULTADO, ("vta",), CATEGORIA_PENDENTE_CONFIRMACAO)
    elif previa.get("modo_integrado") and previa.get("homologada") is not True:
        # Coleta anterior às conferências da modalidade, ou cálculo indisponível.
        _add(MENSAGEM_PREVIA_INTEGRADA, ESCOPO_RESULTADO, ("vta",), CATEGORIA_HOMOLOGACAO)
    if (leitura.get("saldo_temporal_comum") or {}).get("ativo"):
        _add(MENSAGEM_SALDO_TEMPORAL, ESCOPO_RESULTADO, ("vta", "saldo"), CATEGORIA_HOMOLOGACAO)
    classe=((leitura.get("objeto_processo") or {}).get("memoria_por_ciclo") or {}).get("classificacao_economica") or {}
    if (leitura.get("comprometido_comum") or {}).get("ativo") and not classe.get("comprometido_disponivel"):
        _add(MENSAGEM_COMPROMETIDO, ESCOPO_RESULTADO, ("vta", "saldo"), CATEGORIA_AUSENTE)
    auditoria_c4 = leitura.get("auditoria_c4_referencia") or {}
    if auditoria_c4.get("bloqueado"):
        motivos = auditoria_c4.get("motivos") or []
        if not motivos:
            _add(MENSAGEM_AUDITORIA_C4_GENERICA, ESCOPO_GLOBAL,
                 RESULTADOS_ECONOMICOS, CATEGORIA_INDETERMINAVEL)
        for motivo in motivos:
            escopo, afeta, categoria = _classificar_motivo_auditoria(motivo)
            _add(motivo, escopo, afeta, categoria)
    # A diferença econômica limita apenas o VTA e não substitui uma trava
    # que já impedia a apuração. Os demais resultados mantêm sua evidência.
    from _conferencias_execucao import mensagem_bloqueio_conferencia
    mensagem_conf = mensagem_bloqueio_conferencia(leitura.get("conferencia_economica"))
    if mensagem_conf:
        _add(mensagem_conf, ESCOPO_RESULTADO, ("vta",), CATEGORIA_PENDENTE_CONFIRMACAO)
    return itens


def mensagens_bloqueio_documental_duro(leitura: dict[str, Any]) -> list[str]:
    """Bloqueios que impedem a GERACAO dos documentos formalizadores.

    Sao os casos em que o valor que o documento publicaria seria o do XLS
    legado ou estaria incompleto: precisao anterior NAO compatibilizada
    (Financeiro), restricao de modelo (ex.: aditivo no L2) e bloco que nao
    reproduz o cache. Uma unica fonte: a pagina e o runtime apenas consomem.
    R11 (12.37): o escopo de cada um esta em `classificar_bloqueios_documentais`.
    """
    return [item["mensagem"] for item in classificar_bloqueios_documentais(leitura)]


def mensagens_bloqueio_documental_global(leitura: dict[str, Any]) -> list[str]:
    """Somente os bloqueios duros de escopo GLOBAL (compatibilidade/legado)."""
    return [
        item["mensagem"] for item in classificar_bloqueios_documentais(leitura)
        if item["escopo"] == ESCOPO_GLOBAL
    ]


def avaliar_entrega_segura(
    leitura: dict[str, Any],
    confirmacao_fiscal: bool = False,
    confirmacao_gcc: bool = False,
) -> dict[str, Any]:
    """Classifica o que pode ser exibido ou formalizado sem inventar lacunas."""
    if not isinstance(leitura, dict) or not leitura.get("ok"):
        return {
            "status": STATUS_INSUFICIENTE,
            "pode_confirmar": False,
            "pode_formalizar": False,
            "bloqueios": ["O arquivo não foi lido com sucesso."],
            "pendencias": [],
            "informacoes": [],
            "indices": [],
            "retroativo": {},
            "remanescentes": {},
        }

    objeto = leitura.get("objeto_processo") or {}
    memoria = objeto.get("memoria_por_ciclo") or {}
    por_memoria = {
        str(c.get("ciclo") or "").upper(): c
        for c in memoria.get("ciclos") or []
    }
    parametros = (leitura.get("parametros_v10") or {}).get("por_ciclo") or {}

    indices: list[dict[str, Any]] = []
    ciclos_apuracao: list[str] = []
    ciclos_indice_incompleto: list[str] = []
    for ciclo in ("C1", "C2", "C3", "C4"):
        reg = parametros.get(ciclo) or {}
        computar_raw = reg.get("computar_nesta_apuracao")
        computar = _sim(computar_raw) if computar_raw not in (None, "") else False
        if not computar:
            continue
        ciclos_apuracao.append(ciclo)
        indice = _numero(reg.get("percentual_reajuste"))
        if indice is None:
            indice = _numero(reg.get("fator_proprio"))
        fator = _numero(reg.get("fator_acumulado"))
        completo = indice is not None and fator is not None and fator > 0
        if not completo:
            ciclos_indice_incompleto.append(ciclo)
        indices.append({
            "ciclo": ciclo,
            "indice_ciclo": indice,
            "fator_acumulado": fator,
            "indice_acumulado": fator - 1.0 if fator is not None else None,
            "completo": completo,
        })

    evidencias_por_metodo = {metodo: 0 for metodo in _METODOS}
    for ciclo in por_memoria.values():
        retro = ciclo.get("retroativo") or {}
        for metodo in _METODOS:
            evidencias_por_metodo[metodo] += int(
                (retro.get(metodo) or {}).get("evidencias") or 0
            )
    # STATUS-CANON-1.1: um ciclo sem registro de execucao so pode ser lido como
    # ZERO CONHECIDO quando a fonte de execucao do metodo esta legivel e
    # preenchida. Caso contrario continua sendo EXECUCAO DESCONHECIDA.
    metodo_apuracao = _metodo_da_apuracao(leitura)
    execucao_conhecida = _fonte_execucao_legivel(leitura, metodo_apuracao)

    retro_ciclos: list[dict[str, Any]] = []
    ciclos_sem_evidencia: list[str] = []
    ciclos_execucao_zero: list[str] = []
    for ciclo in ciclos_apuracao:
        retro_metodos = (por_memoria.get(ciclo) or {}).get("retroativo") or {}
        metodos_elegiveis = ("consumidos",) if (memoria.get("ajustes_execucao_resumo") or {}).get("pagamento_pendente") else _METODOS
        metodo_ciclo = next((
            m for m in metodos_elegiveis
            if int((retro_metodos.get(m) or {}).get("evidencias") or 0) > 0
        ), None)
        if metodo_ciclo is None:
            if execucao_conhecida:
                ciclos_execucao_zero.append(ciclo)
            else:
                ciclos_sem_evidencia.append(ciclo)
            continue
        reg = retro_metodos.get(metodo_ciclo) or {}
        retro_ciclos.append({
            "ciclo": ciclo,
            "metodo": metodo_ciclo,
            "evidencias": int(reg.get("evidencias") or 0),
            "base_original": _numero(reg.get("base_original")),
            "valor_atualizado": _numero(reg.get("valor_atualizado")),
            "retroativo": _numero(reg.get("retroativo")),
        })
    metodos_usados = _unicos([r["metodo"] for r in retro_ciclos])
    metodo = (
        metodos_usados[0] if len(metodos_usados) == 1
        else "misto_por_ciclo" if metodos_usados else None
    )
    subtotal_retroativo = round(
        sum(r.get("retroativo") or 0.0 for r in retro_ciclos), 2
    ) if retro_ciclos and all(r.get("retroativo") is not None for r in retro_ciclos) else None

    residuais = [
        (por_memoria.get(ciclo) or {}).get("residuais") or {}
        for ciclo in ("C0", "C1", "C2", "C3", "C4")
    ]
    itens_residuais = sum(int(r.get("itens") or 0) for r in residuais)
    valor_residual = round(sum(_numero(r.get("valor_atualizado")) or 0.0 for r in residuais), 2)
    potencial = memoria.get("vta") or {}
    vta = _numero(potencial.get("valor_total_atualizado"))
    # No método Consumidos, o saldo vem da mesma base física do VTA.
    prova_pendente = leitura.get("validacao_pagamento_pendente") or {}
    remanescente_demonstrado = bool(itens_residuais)
    if prova_pendente.get("valido") and metodo_apuracao == "consumidos":
        saldo = (prova_pendente.get("composicao") or {}).get("saldo_remanescente")
        saldo_motor = memoria.get("saldo_consumidos_pendente") or {}
        if saldo is not None and saldo_motor.get("itens") and saldo == saldo_motor.get("valor_atualizado"):
            remanescente_demonstrado = True
            valor_residual = saldo

    pend_obj = objeto.get("pendencias") or {}
    bloqueios = list(pend_obj.get("bloqueantes") or [])
    pendente = (memoria.get("ajustes_execucao_resumo") or {}).get("pagamento_pendente")
    if pendente and not (leitura.get("validacao_pagamento_pendente") or {}).get("valido"):
        bloqueios.append("Pagamento pendente: emissão bloqueada enquanto as parcelas não forem comprovadas.")
    if pendente and metodo_apuracao != "consumidos":
        bloqueios.append("Pagamento pendente exige o método Itens Consumidos.")
    pendencias = list(pend_obj.get("advertencias") or [])
    pendencias.extend(pend_obj.get("ressalvas") or [])
    # Fatos apurados que merecem ser ditos, mas que nao sao pendencia nenhuma.
    informacoes: list[str] = []

    reconciliacao = leitura.get("reconciliacao") or {}
    if reconciliacao.get("bloqueia_formalizacao"):
        bloqueios.append("Há divergência material de execução pendente de decisão da GCC.")
    rec_evidencias = leitura.get("reconciliacao_evidencias_sombra") or {}
    if rec_evidencias.get("divergencias_materiais"):
        bloqueios.append("Há divergência material entre evidências ainda não equalizada pela GCC.")
    # R9 (12.37): bloqueios que comprovadamente NAO dizem respeito a execucao
    # registrada por ciclo (fecham so o VTA ou o percentual). So eles deixam de
    # rebaixar um zero conhecido a "sem evidencia"; qualquer outro bloqueio
    # (contradicao de execucao, saldo, divergencia, motivo desconhecido)
    # continua rebaixando — um zero contraditorio permanece bloqueado.
    independentes_execucao: set[str] = set()
    composicao = leitura.get("composicao_vta") or {}
    # Composição incremental calculada: o bloqueio é só da homologação e tem mensagem própria.
    incremental_calculada = (composicao.get("disponivel") and composicao.get("fonte_vta") == "ultimo_formalizado"
                             and (leitura.get("previa_vta_formalizado") or {}).get("modo_integrado"))
    if composicao.get("bloqueia_formalizacao") and not incremental_calculada:
        bloqueios.append("A composição do valor contratual possui diferença material pendente.")
        independentes_execucao.add("A composição do valor contratual possui diferença material pendente.")
    # REGRA PETREA — Coleta antiga (metodo Financeiro): os valores financeiros
    # gravados pelo Excel foram calculados com o percentual/fator BRUTO do
    # ciclo. O runtime nao os recalcula silenciosamente; a leitura e o
    # diagnostico seguem disponiveis, mas a formalizacao fica bloqueada ate a
    # Coleta ser regenerada pela regra vigente. (No metodo PC o mesmo efeito
    # ja decorre da reconciliacao XLS x Python.)
    ciclos_precisao_bruta = list(
        (leitura.get("parametros_v10") or {}).get("ciclos_precisao_bruta") or []
    )
    # Etapa 3/03: a precisao anterior so deixa de bloquear quando a decisao
    # canonica de compatibilidade a COMPROVOU (blocos reproduzidos, nenhuma
    # restricao, divergencias XLS x Python integralmente explicadas pela causa).
    # Em qualquer outro caso a regra petrea segue valendo, como antes.
    # O motivo ESPECIFICO (restricao de modelo, bloco nao reproduzivel) substitui
    # a orientacao generica de regerar a Coleta; sem motivo especifico a regra
    # petrea continua valendo como antes.
    compat = leitura.get("compatibilidade_formalizacao") or {}
    compatibilizada = bool(compat.get("elegivel"))
    for item_bloqueio in classificar_bloqueios_documentais(leitura):
        mensagem = item_bloqueio["mensagem"]
        if mensagem not in bloqueios:
            bloqueios.append(mensagem)
        if item_bloqueio["escopo"] == ESCOPO_RESULTADO and set(item_bloqueio["afeta"]) <= {"vta"}:
            independentes_execucao.add(mensagem)
    if compatibilizada:
        informacoes.append(compat.get("mensagem") or "")
    posicao = leitura.get("posicao_contratual") or {}
    # VTA-C2.2 (item 8-10): posicao_contratual e derivada de itens_Remanesc,
    # sheet exclusiva de Financeiro/PC. No metodo Consumido ela e legitimamente
    # vazia (nenhum item la), e "" cacheado pelo Excel real vira None no
    # openpyxl (data_only) — indistinguivel de "nunca recalculado" pelo
    # heuristico desta funcao. Provado empiricamente: um arquivo Consumido
    # recalculado de fato no Excel real (CalculateFullRebuild) ainda acusa
    # cache_ausente=True. Como o VTA canonico do Consumido nunca le
    # posicao_contratual (fórmulas F20/C33/D33/B26 só leem itens_Consumidos),
    # essa aba e inaplicavel ao metodo e sua ausencia nao pode bloquear.
    if posicao.get("cache_ausente") and metodo != "consumidos":
        bloqueios.append(
            "A aba posicao_contratual não tem valores calculados: o arquivo não foi "
            "recalculado pelo Excel. Abra o XLS no Excel, salve e reenvie antes de "
            "qualquer formalização."
        )
    reconc_xls = leitura.get("reconciliacao_xls_python") or {}
    for div in reconc_xls.get("divergencias_relevantes") or []:
        bloqueios.append(
            f"Divergência relevante XLS × Python em {div.get('campo')} "
            f"({div.get('rotulo')}): XLS={div.get('xls')} vs Python={div.get('python')}. "
            "Nenhum dos resultados é adotado automaticamente; equalizar antes de formalizar."
        )
    if ciclos_indice_incompleto:
        mensagem_indice = (
            "Índice ou fator acumulado ausente em: " + ", ".join(ciclos_indice_incompleto) + "."
        )
        bloqueios.append(mensagem_indice)
        independentes_execucao.add(mensagem_indice)
    if not ciclos_apuracao:
        bloqueios.append("Nenhum ciclo foi marcado para esta apuração.")

    # Fail-closed: havendo bloqueio material que possa envolver a execucao, o
    # ciclo volta a ser tratado como nao confirmado. R9 (12.37): bloqueio que
    # comprovadamente so fecha o VTA (ou o percentual) nao contradiz o zero.
    bloqueios_dependentes_execucao = [b for b in bloqueios if b not in independentes_execucao]
    if bloqueios_dependentes_execucao and ciclos_execucao_zero:
        indeterminados = set(ciclos_sem_evidencia) | set(ciclos_execucao_zero)
        ciclos_sem_evidencia = [c for c in ciclos_apuracao if c in indeterminados]
        ciclos_execucao_zero = []

    if ciclos_sem_evidencia:
        pendencias.append(
            "Sem evidência de execução registrada em " + ", ".join(ciclos_sem_evidencia)
            + "; o fiscal deve confirmar que não houve execução ou complementar o XLS."
        )
    # ZERO CONHECIDO nao e pendencia: e informacao. Sem pedido de confirmacao ao
    # fiscal e sem pedido de complementacao do XLS.
    for ciclo in ciclos_execucao_zero:
        informacoes.append(
            f"Não houve execução registrada em {ciclo}. Para a apuração, foi "
            "considerado R$ 0,00 no ciclo."
        )
    if not remanescente_demonstrado:
        pendencias.append(
            "O saldo por ciclo não foi demonstrado. O VTA parte do último valor formalizado e não depende dele."
            if incremental_calculada else
            "Remanescentes não demonstrados; o valor futuro e o VTA permanecem indisponíveis."
        )
    # Quando TODOS os ciclos da apuracao tiveram execucao zero conhecida nao ha
    # metodo com evidencia — e esse e o resultado correto, nao uma lacuna. Dizer
    # que "nenhuma evidencia permite apurar retroativo" seria a mesma falsa
    # pendencia com outro texto.
    execucao_zero_integral = bool(
        ciclos_apuracao and ciclos_execucao_zero and not ciclos_sem_evidencia
    )
    if metodo is None and not execucao_zero_integral:
        pendencias.append(
            "Nenhuma evidência financeira, PC pago definitivo ou consumo pago permite apurar retroativo."
        )

    bloqueios = _unicos(bloqueios)
    pendencias = _unicos(pendencias)
    informacoes = _unicos(informacoes)
    pode_confirmar = bool(
        ciclos_apuracao and not ciclos_indice_incompleto and metodo and not bloqueios
    )
    # Esta política classifica a apuração; a liberação documental também
    # exige a conclusão efetiva do XLS (materializada após a leitura).
    gate_pendente = leitura.get("liberacao_documental_pagamento_pendente")
    if pendente and isinstance(gate_pendente, dict) and not gate_pendente.get("liberada"):
        bloqueios = _unicos(bloqueios + list(gate_pendente.get("motivos") or []))
        pode_confirmar = False
    pode_formalizar = bool(pode_confirmar and confirmacao_fiscal and confirmacao_gcc)

    if pode_formalizar:
        status = STATUS_FORMALIZACAO
    elif bloqueios:
        status = STATUS_BLOQUEADO
    elif not ciclos_apuracao or metodo is None:
        status = STATUS_INSUFICIENTE
    elif ciclos_sem_evidencia or not remanescente_demonstrado or vta is None:
        status = STATUS_PARCIAL
    else:
        status = STATUS_VALIDACAO

    nao_divulgar: list[str] = []
    if not pode_formalizar:
        nao_divulgar.extend([
            "retroativo total como valor definitivo",
            "VTA como valor formalizado",
            "e-mail final ao fornecedor",
            "documentos destinados à formalização",
        ])
    if vta is None:
        nao_divulgar.append("valor total atualizado por ausência de remanescente seguro")

    return {
        "status": status,
        "pode_confirmar": pode_confirmar,
        "pode_formalizar": pode_formalizar,
        "confirmacao_fiscal": bool(confirmacao_fiscal),
        "confirmacao_gcc": bool(confirmacao_gcc),
        "bloqueios": bloqueios,
        "pendencias": pendencias,
        "informacoes": informacoes,
        "indices": indices,
        "ciclos_apuracao": ciclos_apuracao,
        "retroativo": {
            "metodo": metodo,
            "evidencias_por_metodo": evidencias_por_metodo,
            "ciclos_com_evidencia": retro_ciclos,
            "ciclos_sem_evidencia": ciclos_sem_evidencia,
            "ciclos_execucao_zero": ciclos_execucao_zero,
            # R9 (12.37): por que um zero conhecido voltou a "sem evidencia".
            "zero_rebaixado_por": (
                _unicos(bloqueios_dependentes_execucao)
                if ciclos_sem_evidencia and bloqueios_dependentes_execucao else []
            ),
            "subtotal_evidencias_recebidas": subtotal_retroativo,
            "total_definitivo": subtotal_retroativo if pode_formalizar else None,
        },
        "remanescentes": {
            "itens_com_fotografia": itens_residuais,
            "valor_atualizado_identificado": valor_residual if remanescente_demonstrado else None,
            "vta_calculado": vta,
            "vta_divulgavel": vta if pode_formalizar else None,
        },
        "nao_divulgar": _unicos(nao_divulgar),
    }
