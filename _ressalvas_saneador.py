"""Ressalvas do Despacho Saneador (12.45).

O Saneador é documento de análise: com base suficiente, sai com as pendências à vista. Só é
recusado quando não há o que analisar. Nenhum valor é calculado aqui, e o Termo, a minuta e o
extrato do DOU continuam sob as próprias travas.
"""
from __future__ import annotations

from math import isfinite
from typing import Any

RECUSA = ("O Despacho Saneador não pode ser gerado: a Coleta não traz nenhum ciclo com percentual apurado "
          "nem valor calculado. Preencha os ciclos na aba parametros e reenvie a Coleta.")
MOTIVO_MODALIDADE = "Modalidade de apuração ainda não homologada."
PROVIDENCIA_MODALIDADE = "Conferir os valores com a área gestora antes de formalizar."
MOTIVO_PAGAMENTO = "Há consumo com pagamento pendente, ainda sem confirmação da área gestora."
PROVIDENCIA_PAGAMENTO = "Confirmar a execução, os pagamentos e a exigibilidade das parcelas."
_LINHAS_PAGAMENTO = (("principal_pendente", "Principal executado não pago"),
                     ("retroativo_potencial_apurado", "Retroativo potencial apurado, não reconhecido"))


def _num(valor: Any) -> float | None:
    if isinstance(valor, bool) or not isinstance(valor, (int, float)) or not isfinite(valor):
        return None
    return float(valor)


def ativa(dados: dict) -> bool:
    """Modalidade cujos valores só podem aparecer como não validados."""
    return not dados.get("_modo_branco") and bool(
        dados.get("parcelas_candidatas") or dados.get("pagamento_pendente_experimental"))


def valores(dados: dict) -> list[tuple[str, float]]:
    """(descrição, valor) já calculados pela apuração e ainda não validados."""
    saida = [(str(r.get("descricao")), _num(r.get("valor")))
             for r in (dados.get("parcelas_candidatas") or {}).get("linhas") or []]
    if not saida:
        previa = dados.get("pagamento_pendente_experimental") or {}
        previa = previa if isinstance(previa, dict) else {}
        saida = [(rotulo, _num(previa.get(chave))) for chave, rotulo in _LINHAS_PAGAMENTO]
    return [(rotulo, valor) for rotulo, valor in saida if valor is not None]


def exigir_base(dados: dict) -> None:
    """Recusa só quando não existe ciclo apurado nem valor calculado."""
    com_percentual = any(_num(c.get("percentual_reajuste")) is not None
                         for c in dados.get("ciclos_computados") or [])
    if ativa(dados) and not com_percentual and not valores(dados):
        raise ValueError(RECUSA)


def segregar(dados: dict) -> None:
    """O VTA da modalidade não homologada nunca é apresentado como oficial."""
    if ativa(dados) and dados.get("vta") is not None:
        dados["vta_previa"], dados["vta"] = dados["vta"], None


def quadro(dados: dict) -> list[tuple[str, float]]:
    """Linhas do Quadro 2 com ressalvas; o VTA preliminar aparece uma única vez."""
    linhas = valores(dados)
    vta = _num(dados.get("vta_previa"))
    if vta is not None and not any(rotulo.startswith("VTA") for rotulo, _ in linhas):
        linhas.append(("Valor Total Atualizado do Contrato", vta))
    return linhas


def pendencias(dados: dict) -> list[tuple[str, str, str]]:
    """(informação, motivo, providência) da modalidade; vazio nas demais apurações."""
    if not ativa(dados):
        return []
    informacao = ("Valores do Quadro 2, calculados e ainda não validados" if quadro(dados)
                  else "Valores econômicos da apuração, ainda não calculados")
    saida = []
    if dados.get("parcelas_candidatas"):
        saida.append((informacao, MOTIVO_MODALIDADE, PROVIDENCIA_MODALIDADE))
    if dados.get("pagamento_pendente_experimental"):
        saida.append((informacao, MOTIVO_PAGAMENTO, PROVIDENCIA_PAGAMENTO))
    return saida
