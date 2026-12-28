"""Trava única: só um VTA comprovadamente validado formaliza (RP-13).

A tela, a Central de Arquivos e os próprios geradores consultam ``situacao_vta``.
Ela não calcula nem altera valores: lê as conclusões que a apuração já produziu.

Autorização expressa: o VTA só é oficial quando TODAS as evidências positivas
existem. Ausência de bloqueio, status desconhecido ou evidência faltante nunca
autorizam. O valor preliminar tem campo próprio (``vta_preliminar``), só descreve a
situação e nunca autoriza.

Documentos de formalização: Termo de Apostila, minuta de apostilamento e extrato
do DOU. Sumário, Saneador e relatórios seguem disponíveis, com o valor
identificado como não validado.
"""
from __future__ import annotations

from collections.abc import Mapping
from typing import Any

from _conferencia_incremental_1243 import incremental_comprovado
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
VTA_PRELIMINAR = "preliminar"
VTA_INDISPONIVEL = "indisponível"

ROTULO_NAO_VALIDADO = "preliminar, não validado"
# Marca gravada na apuração quando os documentos receberiam o VTA como PRÉVIA.
CHAVE_VTA_EM_PREVIA = "vta_documental_em_previa"
MENSAGEM_SEM_APURACAO = "Não há apuração concluída que valide o Valor Total Atualizado (VTA)."
MENSAGEM_VTA_INDISPONIVEL = "O Valor Total Atualizado (VTA) não está disponível nesta apuração."
MENSAGEM_VTA_PRELIMINAR = "O Valor Total Atualizado (VTA) é preliminar e ainda não foi validado."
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


def _bloqueios_de_homologacao(resultado: Mapping[str, Any]) -> set[str]:
    """Modalidade em homologação impede documentos, mas não diz que o VTA está errado."""
    from _politica_entrega_segura import CATEGORIA_HOMOLOGACAO
    return {str(b.get("mensagem")) for b in resultado.get("bloqueios_documentais_classificados") or []
            if isinstance(b, Mapping) and b.get("categoria") == CATEGORIA_HOMOLOGACAO and b.get("mensagem")}


def _fonte_incremental_em_homologacao(homologacao: set[str]) -> bool:
    from _politica_entrega_segura import MENSAGEM_PREVIA_INTEGRADA
    return MENSAGEM_PREVIA_INTEGRADA in homologacao


CHAVES_DAS_CASAS = ("vta_com_outra_regra", "vta_sem_regra", "preco_anterior_sem_prova", "efeito_sem_posicao",
                    "aditivo_repetido", "data_efeito_alterada", "regra")


def _pendencia_do_vta(resultado: Mapping[str, Any], consolidado: Mapping[str, Any]) -> str | None:
    """Primeira evidência positiva que falta ao VTA; None quando todas existem."""
    from _sumario_executivo import _selo_vta_validado

    # 0. Data do efeito trocada na planilha: é a causa, e explica melhor do que os seus reflexos no cálculo.
    if _mapa(resultado.get("consolidacao_1245")).get("data_efeito_alterada"):
        from _retroativo_itens import MOTIVO_VTA_DATA_ALTERADA
        return MOTIVO_VTA_DATA_ALTERADA

    # 1. Nenhum bloqueio declarado, salvo o de homologação, que só alcança os documentos.
    homologacao = _bloqueios_de_homologacao(resultado)
    motivos = [str(m) for m in resultado.get("bloqueios_formalizacao") or [] if m]
    bloqueada = resultado.get("formalizacao_bloqueada") or _mapa(consolidado.get("formalizacao")).get("bloqueada")
    impeditivos = [m for m in motivos if m not in homologacao]
    # A causa do próprio resultado explica melhor do que o aviso global ou o genérico.
    ordem = {str(b.get("mensagem")): int(b.get("escopo") != "resultado")
             for b in resultado.get("bloqueios_documentais_classificados") or [] if isinstance(b, Mapping)}
    impeditivos.sort(key=lambda m: ordem.get(m, 2))
    if impeditivos or (bloqueada and not motivos):
        return next(iter(impeditivos), "") or "Há bloqueio explícito à formalização."

    # 2. Conferência econômica sem diferença pendente.
    conferencia = _mapa(resultado.get("conferencia_economica") or consolidado.get("conferencia_economica"))
    if conferencia.get("impede_formalizacao") or conferencia.get("status") in CE_IMPEDE_FORMALIZACAO:
        return str(conferencia.get("mensagem") or "Conferência econômica pendente.")

    # 3. Selo próprio do VTA e confiabilidade do campo.
    if resultado.get("vta_indisponivel_na_coleta"):
        return str(resultado["vta_indisponivel_na_coleta"])
    diagnostico = _mapa(_mapa(resultado.get("diagnostico_coleta")).get("metadados"))
    selos = resultado.get("status_resultados") or diagnostico.get("status_resultados")
    if resultado.get(CHAVE_VTA_EM_PREVIA) or not _selo_vta_validado(_mapa(selos)):
        return "O cálculo do VTA não traz o selo de validação da Coleta."
    if "VTA_FINAL" in (resultado.get("campos_nao_confiaveis_documentos") or []):
        return "O VTA diverge entre a Coleta e a apuração."

    # Casas do preço: sem regra comprovada, ou com preço fora dela, o VTA dos três métodos é preliminar.
    casas = {**_mapa(resultado.get("retroativo_itens")), **{
        k: v for k, v in _mapa(resultado.get("consolidacao_1245")).items() if k in CHAVES_DAS_CASAS and v}}
    if casas.get("vta_com_outra_regra"):
        from _retroativo_itens import MOTIVO_VTA_OUTRA_REGRA
        return MOTIVO_VTA_OUTRA_REGRA.format(regra=casas.get("regra"))
    if casas.get("efeito_sem_posicao"):
        from _retroativo_itens import MOTIVO_VTA_SEM_POSICAO
        return MOTIVO_VTA_SEM_POSICAO
    if casas.get("aditivo_repetido"):
        from _retroativo_itens import MOTIVO_VTA_ADITIVO_REPETIDO
        return MOTIVO_VTA_ADITIVO_REPETIDO
    if casas.get("vta_sem_regra"):
        from _retroativo_itens import MOTIVO_VTA_PRECO_ANTERIOR, MOTIVO_VTA_SEM_REGRA
        return MOTIVO_VTA_PRECO_ANTERIOR if casas.get("preco_anterior_sem_prova") else MOTIVO_VTA_SEM_REGRA

    # 4. Suficiência demonstrada especificamente para o VTA.
    matriz = _mapa(_mapa(_mapa(resultado.get("suficiencia_resultados")).get("resultados")).get("vta"))
    motivos_matriz = {str(m) for m in matriz.get("motivos") or [] if m}
    if matriz.get("valido") is not True and not (motivos_matriz and motivos_matriz <= homologacao):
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
            and (_identidade_integral_ate_o_corte(conferencia)
                 # Ciclos já consolidados no último VTA formalizado não precisam ser reconstruídos.
                 or incremental_comprovado(resultado, consolidado.get("vta")))):
        return None
    if rotulo == STATUS_BASE_INSUFICIENTE and _fonte_incremental_em_homologacao(homologacao):
        return ("O valor parte do último VTA formalizado; não é preciso reconstruir os ciclos anteriores. "
                "Esta Coleta não traz as conferências dessa modalidade: gere a Coleta novamente para validá-lo.")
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
        if _numero(resultado.get("vta_preliminar")) is not None:
            return {**saida, "situacao": VTA_PRELIMINAR,
                    "motivo": f"{MENSAGEM_VTA_PRELIMINAR} {pendencia or ''}".strip()}
        detalhe = pendencia or str(consolidado.get("mensagem_status") or "")
        return {**saida, "situacao": VTA_INDISPONIVEL, "motivo": f"{MENSAGEM_VTA_INDISPONIVEL} {detalhe}".strip()}
    if pendencia is not None:
        return {**saida, "situacao": VTA_PRELIMINAR, "motivo": f"{MENSAGEM_VTA_PRELIMINAR} {pendencia}".strip()}
    saida.update(oficial=True, situacao=VTA_OFICIAL)
    homologacao = sorted(_bloqueios_de_homologacao(resultado))
    if homologacao or resultado.get("formalizacao_bloqueada"):
        return {**saida, "motivo": " ".join(homologacao) or MENSAGEM_REQUISITO}
    suficiencia = _mapa(resultado.get("suficiencia_resultados"))
    if suficiencia.get("formalizacao_possivel") is not True:
        faltam = [_mapa(_mapa(suficiencia.get("resultados")).get(c)).get("rotulo") or c
                  for c in suficiencia.get("indispensaveis_bloqueados") or []]
        return {**saida, "motivo": MENSAGEM_REQUISITO + (f" Falta: {', '.join(faltam)}." if faltam else "")}
    # O VTA correto não comprova o retroativo: no método Itens ele tem validação própria.
    from _retroativo_itens import pendencia_para_formalizar
    pendencia = pendencia_para_formalizar(resultado)
    if pendencia:
        return {**saida, "motivo": pendencia, "retroativo_pendente": True}
    return {**saida, "formaliza": True, "motivo": ""}


def status_do_painel(resultado: Mapping[str, Any] | None, status: str) -> str:
    """Painel e VTA dizem o mesmo: sem VTA oficial, nunca VALIDADO (igual a RESULTADOS!G6)."""
    decisao = situacao_vta(resultado)
    situacao = decisao["situacao"]
    if decisao.get("retroativo_pendente") and str(status or "").startswith("VALIDADO"):
        return "PENDENTE DE CONFIRMAÇÃO"  # o VTA é oficial, mas a apuração ainda não está validada
    if situacao in (None, VTA_OFICIAL) or not str(status or "").startswith("VALIDADO"):
        return status
    return "CONFERIR" if situacao == VTA_PRELIMINAR else "BASE INSUFICIENTE"


def rotulo_situacao_vta(resultado: Mapping[str, Any] | None) -> str:
    """Nome da situação, igual ao de RESULTADOS!B8."""
    from _conferencia_fiscal_1243 import (
        VTA_INDISPONIVEL_BASE, VTA_OFICIAL_VALIDADO, VTA_PRELIMINAR_NAO_VALIDADO)
    return {VTA_OFICIAL: VTA_OFICIAL_VALIDADO, VTA_PRELIMINAR: VTA_PRELIMINAR_NAO_VALIDADO}.get(
        situacao_vta(resultado)["situacao"], VTA_INDISPONIVEL_BASE)


def vta_nao_validado(resultado: Mapping[str, Any] | None) -> bool:
    """Para documentos de análise: a apuração existe e o VTA dela não é oficial."""
    situacao = situacao_vta(resultado)
    return situacao["avaliado"] and not situacao["oficial"]


def exigir_vta_oficial(resultado: Mapping[str, Any] | None) -> None:
    """Interrompe a geração de documento de formalização sem autorização expressa."""
    situacao = situacao_vta(resultado)
    if not situacao["formaliza"]:
        raise VtaNaoOficialError("Emissão bloqueada: " + situacao["motivo"])


def vta_para_exibicao(resultado: Mapping[str, Any] | None) -> float | None:
    """Valor a mostrar em tela ou documento de análise, sempre com ``rotulo_vta``."""
    resultado = _mapa(resultado)
    consolidado = _mapa(resultado.get("resultado_consolidado"))
    # Sem Coleta consolidada (cálculo manual da tela), vale o total da própria tela.
    oficial = _numero(consolidado.get("vta") if consolidado else resultado.get("valor_atualizado_contrato"))
    return oficial if oficial is not None else _numero(resultado.get("vta_preliminar"))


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
    return f"{rotulo} ({ROTULO_NAO_VALIDADO if situacao['situacao'] == VTA_PRELIMINAR else VTA_INDISPONIVEL})"
