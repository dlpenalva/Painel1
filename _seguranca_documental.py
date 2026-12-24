"""Trava única: só um VTA comprovadamente validado formaliza (RP-13).

A tela, a Central de Arquivos e os próprios geradores consultam ``situacao_vta``.
Ela não calcula nem altera valores: lê as conclusões que a apuração já produziu.

Autorização expressa: o VTA só é oficial quando TODAS as evidências positivas
existem. Ausência de bloqueio, status desconhecido ou evidência faltante nunca
autorizam. Um valor preliminar, em qualquer campo, não é lido aqui e portanto
nunca autoriza.

Documentos de formalização: Termo de Apostila, minuta de apostilamento e extrato
do DOU. Sumário, Saneador e relatórios seguem disponíveis, com o valor
identificado como não validado.
"""
from __future__ import annotations

from collections.abc import Mapping
from typing import Any

from _conferencias_execucao import CE_IMPEDE_FORMALIZACAO
from _resultado_consolidado import (
    ORIGEM_STATUS_MOTOR_PYTHON, ORIGEM_STATUS_RESULTADOS,
    STATUS_BASE_INSUFICIENTE, STATUS_CONFERIR, STATUS_CONFIAVEL, STATUS_ESTIMADO, STATUS_RESSALVAS,
)

DOCUMENTOS_FORMALIZACAO = ("termo_apostila", "minuta_apostilamento", "dou")

# Únicas conclusões que afirmam a validação. As demais conclusões conhecidas, e
# qualquer texto fora do vocabulário canônico, não autorizam.
STATUS_VALIDADOS = (STATUS_CONFIAVEL, STATUS_RESSALVAS)

VTA_OFICIAL = "oficial"
VTA_EM_ANALISE = "em análise"
VTA_INDISPONIVEL = "indisponível"

ROTULO_NAO_VALIDADO = "em análise, não validado"
# Marca gravada na apuração quando os documentos receberiam o VTA como PRÉVIA.
CHAVE_VTA_EM_PREVIA = "vta_documental_em_previa"
MENSAGEM_SEM_APURACAO = "Não há apuração concluída que valide o Valor Total Atualizado (VTA)."
MENSAGEM_VTA_INDISPONIVEL = "O Valor Total Atualizado (VTA) não está disponível nesta apuração."
MENSAGEM_VTA_EM_ANALISE = "O Valor Total Atualizado (VTA) está em análise e ainda não foi validado."
MENSAGEM_REQUISITO = "A formalização depende de resultado obrigatório ainda não emitido."

_MOTIVO_STATUS = {
    STATUS_CONFERIR: "Há diferença a esclarecer nas conferências que sustentam o VTA (situação CONFERIR).",
    STATUS_ESTIMADO: "O saldo remanescente que compõe o VTA foi estimado (situação ESTIMADO).",
    STATUS_BASE_INSUFICIENTE: (
        "Faltou base para conferir a execução que sustenta o VTA, e a conferência integral do "
        "contrato até a data de corte não foi demonstrada (situação BASE INSUFICIENTE)."
    ),
}


class VtaNaoOficialError(ValueError):
    """Tentativa de gerar documento de formalização sem VTA validado."""


def _mapa(valor: Any) -> Mapping[str, Any]:
    return valor if isinstance(valor, Mapping) else {}


def _numero(valor: Any) -> float | None:
    return float(valor) if isinstance(valor, (int, float)) and not isinstance(valor, bool) else None


def _identidade_integral_ate_o_corte(conferencia: Mapping[str, Any]) -> bool:
    """Execução + saldo físico recompõem, ao centavo, o contrato até o corte.

    É a prova canônica da RP-13. Com ela, a falta de base para comparar um período
    isolado é complementar: não resta parcela do VTA sem demonstração.
    """
    base, execucao, saldo, diferenca = (
        _numero(conferencia.get(c)) for c in ("base_original", "execucao", "saldo_original", "diferenca"))
    corte = conferencia.get("corte")
    return (
        conferencia.get("quadro_fiscal") is True
        and None not in (base, execucao, saldo, diferenca)
        and round(diferenca, 2) == 0 and round(execucao + saldo - base, 2) == 0
        and bool(corte) and conferencia.get("cobertura") == corte
    )


def _pendencia_do_vta(resultado: Mapping[str, Any], consolidado: Mapping[str, Any]) -> str | None:
    """Primeira evidência positiva que falta ao VTA; None quando todas existem."""
    from _sumario_executivo import _selo_vta_validado

    # 1. Nenhum bloqueio declarado pela apuração.
    motivos = [str(m) for m in resultado.get("bloqueios_formalizacao") or [] if m]
    if motivos or resultado.get("formalizacao_bloqueada") or _mapa(consolidado.get("formalizacao")).get("bloqueada"):
        return next(iter(motivos), "") or "Há bloqueio explícito à formalização."

    # 2. Conferência econômica sem diferença pendente.
    conferencia = _mapa(resultado.get("conferencia_economica") or consolidado.get("conferencia_economica"))
    if conferencia.get("impede_formalizacao") or conferencia.get("status") in CE_IMPEDE_FORMALIZACAO:
        return str(conferencia.get("mensagem") or "Conferência econômica pendente.")

    # 3. Selo próprio do VTA e confiabilidade do campo.
    diagnostico = _mapa(_mapa(resultado.get("diagnostico_coleta")).get("metadados"))
    selos = resultado.get("status_resultados") or diagnostico.get("status_resultados")
    if resultado.get(CHAVE_VTA_EM_PREVIA) or not _selo_vta_validado(_mapa(selos)):
        return "O cálculo do VTA não traz o selo de validação da Coleta."
    if "VTA_FINAL" in (resultado.get("campos_nao_confiaveis_documentos") or []):
        return "O VTA diverge entre a Coleta e a apuração."

    # 4. Suficiência demonstrada especificamente para o VTA.
    matriz = _mapa(_mapa(_mapa(resultado.get("suficiencia_resultados")).get("resultados")).get("vta"))
    if matriz.get("valido") is not True:
        return next((str(m) for m in matriz.get("motivos") or [] if m), "") or (
            "A suficiência da base do VTA não foi demonstrada.")

    # 5. Conclusão afirmativa, igual no painel e na apuração que lhe deu origem.
    rotulo = consolidado.get("status_confiabilidade")
    apuracao = _mapa(consolidado.get("status_apuracao"))
    if apuracao.get("origem") == ORIGEM_STATUS_MOTOR_PYTHON:
        # Sem o status gravado, as conferências que geram CONFERIR e BASE
        # INSUFICIENTE não foram examinadas: a política interna não as substitui.
        return ("A situação da apuração não está gravada na Coleta. Abra o arquivo no Excel, "
                "recalcule, salve e reenvie.")
    concluida = (apuracao.get("disponivel") is True and apuracao.get("conclusivo") is True
                 and apuracao.get("origem") == ORIGEM_STATUS_RESULTADOS)
    if concluida and rotulo in STATUS_VALIDADOS and apuracao.get("codigo") in STATUS_VALIDADOS:
        return None
    if (concluida and rotulo == apuracao.get("codigo") == STATUS_BASE_INSUFICIENTE
            and _identidade_integral_ate_o_corte(conferencia)):
        return None
    return _MOTIVO_STATUS.get(rotulo) or str(consolidado.get("mensagem_status") or "") or (
        "A situação da apuração não comprova a validação do VTA.")


def situacao_vta(resultado: Mapping[str, Any] | None) -> dict[str, Any]:
    """Fonte única da decisão documental.

    - ``avaliado``: existe conclusão consolidada para examinar;
    - ``oficial``: o VTA tem todas as evidências positivas de validação;
    - ``formaliza``: VTA oficial e demais resultados obrigatórios emitidos;
    - ``situacao`` e ``motivo``: explicação para a tela e para os documentos.
    """
    resultado = _mapa(resultado)
    consolidado = _mapa(resultado.get("resultado_consolidado"))
    saida = {"avaliado": bool(consolidado), "oficial": False, "formaliza": False,
             "situacao": None, "motivo": MENSAGEM_SEM_APURACAO}
    if not consolidado:
        return saida
    pendencia = _pendencia_do_vta(resultado, consolidado)
    if _numero(consolidado.get("vta")) is None:
        detalhe = pendencia or str(consolidado.get("mensagem_status") or "")
        return {**saida, "situacao": VTA_INDISPONIVEL, "motivo": f"{MENSAGEM_VTA_INDISPONIVEL} {detalhe}".strip()}
    if pendencia is not None:
        return {**saida, "situacao": VTA_EM_ANALISE, "motivo": f"{MENSAGEM_VTA_EM_ANALISE} {pendencia}".strip()}
    saida.update(oficial=True, situacao=VTA_OFICIAL)
    suficiencia = _mapa(resultado.get("suficiencia_resultados"))
    if suficiencia.get("formalizacao_possivel") is not True:
        faltam = [_mapa(_mapa(suficiencia.get("resultados")).get(c)).get("rotulo") or c
                  for c in suficiencia.get("indispensaveis_bloqueados") or []]
        return {**saida, "motivo": MENSAGEM_REQUISITO + (f" Falta: {', '.join(faltam)}." if faltam else "")}
    return {**saida, "formaliza": True, "motivo": ""}


def vta_nao_validado(resultado: Mapping[str, Any] | None) -> bool:
    """Para documentos de análise: a apuração existe e o VTA dela não é oficial."""
    situacao = situacao_vta(resultado)
    return situacao["avaliado"] and not situacao["oficial"]


def exigir_vta_oficial(resultado: Mapping[str, Any] | None) -> None:
    """Interrompe a geração de documento de formalização sem autorização expressa."""
    situacao = situacao_vta(resultado)
    if not situacao["formaliza"]:
        raise VtaNaoOficialError("Emissão bloqueada: " + situacao["motivo"])


def aplicar_trava_documental(resultado: dict[str, Any]) -> None:
    """Leva a decisão às capacidades e à situação de formalização exibida."""
    if situacao_vta(resultado)["oficial"]:
        # A projeção documental pode rebaixar o VTA a PRÉVIA por outro caminho.
        from _sumario_executivo import montar_dados_sumario_executivo
        sintese = montar_dados_sumario_executivo(resultado).get("sintese") or {}
        if sintese.get("vta") is None:
            resultado[CHAVE_VTA_EM_PREVIA] = True
    situacao = situacao_vta(resultado)
    if situacao["formaliza"]:
        return
    documentos = _mapa(_mapa(resultado.get("capacidades")).get("documentos"))
    for chave in DOCUMENTOS_FORMALIZACAO:
        documento = documentos.get(chave)
        if documento and documento.get("habilitado"):
            documento.update(habilitado=False, estado="bloqueado",
                             rotulo="Bloqueado para formalização",
                             classificacao="BLOQUEADO PARA FORMALIZAÇÃO", motivo=situacao["motivo"])
    # O painel não pode dizer "sem bloqueio" enquanto os documentos são recusados.
    formalizacao = _mapa(resultado.get("resultado_consolidado")).get("formalizacao")
    if isinstance(formalizacao, dict) and formalizacao.get("status") == "SEM BLOQUEIO":
        formalizacao.update(status="AGUARDA CONFIRMAÇÃO", mensagem=situacao["motivo"])


def documento_formalizacao_liberado(resultado: Mapping[str, Any] | None, chave: str) -> bool:
    """Decisão para a interface: autorização expressa e card habilitado."""
    if not situacao_vta(resultado)["formaliza"]:
        return False
    documento = _mapa(_mapa(_mapa(resultado).get("capacidades")).get("documentos")).get(chave)
    return True if documento is None else bool(documento.get("habilitado"))


def rotulo_vta(resultado: Mapping[str, Any] | None, rotulo: str) -> str:
    """Rótulo do VTA em documento de análise, com a ressalva quando não oficial."""
    situacao = situacao_vta(resultado)
    if not situacao["avaliado"] or situacao["oficial"]:
        return rotulo
    return f"{rotulo} ({ROTULO_NAO_VALIDADO if situacao['situacao'] == VTA_EM_ANALISE else VTA_INDISPONIVEL})"
