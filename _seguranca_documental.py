"""Trava única: só um VTA validado entra como oficial em documento de formalização.

A tela, a Central de Arquivos e os próprios geradores consultam esta regra. Ela
não calcula nem altera valores: lê a conclusão que a apuração já produziu e usa a
mesma definição de "VTA em análise" exibida no painel (RP-13).

Documentos de formalização: Termo de Apostila, minuta de apostilamento e extrato
do DOU. Sumário, Saneador e relatórios seguem disponíveis, com o valor
identificado como não validado.
"""
from __future__ import annotations

from collections.abc import Mapping
from typing import Any

DOCUMENTOS_FORMALIZACAO = ("termo_apostila", "minuta_apostilamento", "dou")
STATUS_VTA_EM_ANALISE = ("PENDENTE DE CONFIRMAÇÃO", "REVISE")

VTA_OFICIAL = "oficial"
VTA_EM_ANALISE = "em análise"
VTA_INDISPONIVEL = "indisponível"

ROTULO_NAO_VALIDADO = "em análise, não validado"
# Marca gravada na apuração quando os documentos receberiam o VTA como PRÉVIA.
CHAVE_VTA_EM_PREVIA = "vta_documental_em_previa"
MENSAGEM_VTA_INDISPONIVEL = "O Valor Total Atualizado (VTA) não está disponível nesta apuração."
MENSAGEM_VTA_EM_ANALISE = "O Valor Total Atualizado (VTA) está em análise e ainda não foi validado."


class VtaNaoOficialError(ValueError):
    """Tentativa de gerar documento de formalização sem VTA validado."""


def situacao_vta(resultado: Mapping[str, Any] | None) -> dict[str, Any]:
    """Situação documental do VTA: oficial, em análise ou indisponível.

    ``avaliado=False`` indica que não há apuração processada (modelo em branco ou
    leitura parcial): sem conclusão, nada é afirmado sobre o VTA.
    """
    resultado = resultado if isinstance(resultado, Mapping) else {}
    consolidado = resultado.get("resultado_consolidado")
    if not isinstance(consolidado, Mapping) or not consolidado:
        return {"avaliado": False, "oficial": False, "situacao": None, "motivo": ""}

    motivos = [str(m) for m in resultado.get("bloqueios_formalizacao") or [] if m]
    formalizacao = consolidado.get("formalizacao") or {}
    matriz = ((resultado.get("suficiencia_resultados") or {}).get("resultados") or {}).get("vta") or {}
    status = str(consolidado.get("status_confiabilidade") or "").strip().upper()

    if consolidado.get("vta") is None:
        situacao, padrao = VTA_INDISPONIVEL, MENSAGEM_VTA_INDISPONIVEL
    elif (resultado.get(CHAVE_VTA_EM_PREVIA) or resultado.get("formalizacao_bloqueada") or motivos or formalizacao.get("bloqueada")
          or status in STATUS_VTA_EM_ANALISE or (matriz and not matriz.get("valido"))):
        situacao, padrao = VTA_EM_ANALISE, MENSAGEM_VTA_EM_ANALISE
    else:
        return {"avaliado": True, "oficial": True, "situacao": VTA_OFICIAL, "motivo": ""}
    detalhe = next(iter(motivos), "") or next(iter(matriz.get("motivos") or []), "") or str(
        consolidado.get("mensagem_status") or "")
    return {"avaliado": True, "oficial": False, "situacao": situacao,
            "motivo": f"{padrao} {detalhe}".strip()}


def vta_nao_validado(resultado: Mapping[str, Any] | None) -> bool:
    """True somente quando a apuração existe e o VTA dela não é oficial."""
    situacao = situacao_vta(resultado)
    return situacao["avaliado"] and not situacao["oficial"]


def exigir_vta_oficial(resultado: Mapping[str, Any] | None, *, previa: Any = None) -> None:
    """Interrompe a geração de documento de formalização sem VTA validado.

    ``previa`` recebe o valor que o documento imprimiria como PRÉVIA: um valor
    preliminar também não formaliza, mesmo em leitura sem conclusão consolidada.
    """
    if vta_nao_validado(resultado):
        raise VtaNaoOficialError("Emissão bloqueada: " + situacao_vta(resultado)["motivo"])
    if previa is not None:
        raise VtaNaoOficialError("Emissão bloqueada: " + MENSAGEM_VTA_EM_ANALISE)


def aplicar_trava_documental(resultado: dict[str, Any]) -> None:
    """Fecha, nas capacidades, os documentos que publicariam um VTA não oficial."""
    motivo = situacao_vta(resultado)["motivo"] if vta_nao_validado(resultado) else ""
    if not motivo:
        # O selo próprio do VTA pode rebaixá-lo a PRÉVIA mesmo sem outro bloqueio.
        from _sumario_executivo import montar_dados_sumario_executivo
        sintese = montar_dados_sumario_executivo(resultado).get("sintese") or {}
        if sintese.get("vta") is not None or sintese.get("vta_previa") is None:
            return
        # A marca leva a mesma conclusão às páginas e aos três geradores.
        resultado[CHAVE_VTA_EM_PREVIA] = True
        motivo = situacao_vta(resultado)["motivo"]
    documentos = (resultado.get("capacidades") or {}).get("documentos") or {}
    for chave in DOCUMENTOS_FORMALIZACAO:
        documento = documentos.get(chave)
        if documento and documento.get("habilitado"):
            documento.update(habilitado=False, estado="bloqueado",
                             rotulo="Bloqueado para formalização",
                             classificacao="BLOQUEADO PARA FORMALIZAÇÃO", motivo=motivo)


def documento_formalizacao_liberado(resultado: Mapping[str, Any] | None, chave: str) -> bool:
    """Decisão para a interface: apuração processada, VTA oficial e card habilitado."""
    if not situacao_vta(resultado)["oficial"]:
        return False
    documento = (((resultado or {}).get("capacidades") or {}).get("documentos") or {}).get(chave)
    return True if documento is None else bool(documento.get("habilitado"))


def rotulo_vta(resultado: Mapping[str, Any] | None, rotulo: str) -> str:
    """Rótulo do VTA em documento de análise, com a ressalva quando não oficial."""
    situacao = situacao_vta(resultado)
    if not situacao["avaliado"] or situacao["oficial"]:
        return rotulo
    return f"{rotulo} ({ROTULO_NAO_VALIDADO if situacao['situacao'] == VTA_EM_ANALISE else VTA_INDISPONIVEL})"
