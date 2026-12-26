"""Projeção única das parcelas experimentais e proteção de emissão.

Somente leitura da memória canônica; nunca recalcula grandezas.
"""
from __future__ import annotations

MOTIVO_PREVIA = "Pagamento pendente experimental: emissão formal bloqueada até homologação integrada."


def projetar_pagamento_pendente(memoria: dict, campos_nc) -> dict | None:
    """Somente projeta a memoria do motor; nunca calcula ou valida pagamento."""
    resumo = (memoria.get("ajustes_execucao_resumo") or {}).get("pagamento_pendente")
    if not resumo:
        return None
    negativa = bool(resumo.get("potencial_negativo_pendente_decisao"))
    disponivel = bool(resumo.get("disponivel")) and not bool(campos_nc)
    registros = memoria.get("ajustes_execucao_por_ciclo") or {}
    linhas = []
    for ciclo in resumo.get("ciclos") or []:
        registro = registros.get(ciclo) or {}
        linha = {"ciclo": ciclo, "status": registro.get("status")}
        if disponivel and registro.get("status") == "AJUSTE APLICADO":
            for campo in ("valor_pago_considerado", "glosa", "principal_pendente",
                          "retroativo", "retroativo_potencial_apurado"):
                linha[campo] = registro.get(campo)
        linhas.append(linha)
    return {
        "disponivel": disponivel,
        "potencial_negativo_pendente_decisao": negativa,
        "linhas": linhas,
        "principal_pendente": resumo.get("principal_pendente") if disponivel else None,
        "retroativo_potencial_apurado": resumo.get("retroativo_potencial_apurado") if disponivel else None,
    }


def bloquear_saidas_experimentais(capacidades: dict, memoria: dict, gate: dict | None = None) -> None:
    """Nesta fase só saem a prévia do Sumário e o Saneador com ressalvas.

    Preserva bloqueios preexistentes, inclusive bloqueio duro do Sumário.
    Módulos independentes não recebem autorização para usar dados experimentais.
    """
    if not (memoria.get("ajustes_execucao_resumo") or {}).get("pagamento_pendente"):
        return
    documentos = capacidades.get("documentos") or {}
    liberada = bool((gate or {}).get("liberada"))
    for chave, doc in documentos.items():
        if liberada and chave in ("sumario_executivo", "termo_apostila", "despacho_saneador"):
            # Preserva o estado prévio, inclusive bloqueios documentais duros.
            continue
        if chave == "sumario_executivo":
            if doc.get("habilitado"):
                doc.update(estado="parcial", rotulo="Prévia experimental",
                           classificacao="PRÉVIA EXPERIMENTAL", motivo=MOTIVO_PREVIA)
            continue
        if chave == "despacho_saneador":
            # Documento de análise (12.45): sai com ressalvas, sem perder bloqueio anterior.
            if doc.get("habilitado"):
                doc.update(estado="parcial", rotulo="Disponível com ressalvas",
                           motivo="Os valores não validados aparecem destacados nas pendências.")
            continue
        if chave in ("avaliacao_aditivos", "infos_previas", "checklist_processual"):
            continue
        if doc.get("habilitado"):
            doc.update(habilitado=False, estado="bloqueado",
                       rotulo="Bloqueado para formalização",
                       classificacao="BLOQUEADO PARA FORMALIZAÇÃO",
                       motivo=MOTIVO_PREVIA)
    resumo = capacidades.get("resumo")
    if isinstance(resumo, dict):
        if not liberada:
            resumo["apuracao_integral"] = False
        resumo["documentos_habilitados"] = sum(bool(doc.get("habilitado")) for doc in documentos.values())
