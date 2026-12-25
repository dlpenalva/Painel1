"""Classificação esperada do VTA (RP-13) para os verificadores do gate econômico.

A situação vem do que foi declarado antes para cada cenário: ``CASOS`` e ``PRELIMINARES``
(``tests/test_economia_independente_libreoffice.py``) e ``ESPERADOS``
(``homologacao_1236.py``). Nunca do resultado conferido. Arquivo sem cenário declarado é
recusado: nenhum VTA passa por ser "oficial ou preliminar".
"""
from __future__ import annotations

import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[2]
OFICIAL, PRELIMINAR, INDISPONIVEL = "oficial", "preliminar", "indisponível"
# Textos da RP-13 (docs/REGRAS_PRIMARIAS_CL8US.md), escritos aqui para não copiar o produto.
CH5 = {OFICIAL: "OFICIAL", PRELIMINAR: "PRELIMINAR", INDISPONIVEL: "INDISPONIVEL"}
ROTULO = {OFICIAL: "VTA OFICIAL VALIDADO", PRELIMINAR: "VTA PRELIMINAR — NÃO VALIDADO",
          INDISPONIVEL: "VTA INDISPONÍVEL — BASE INSUFICIENTE"}
FORMALIZACAO = ("termo_apostila", "minuta_apostilamento", "dou")


def classificacao_esperada(arquivo: str) -> tuple[str, str | None]:
    """(situação, status em RESULTADOS!G6 que justifica o preliminar) do cenário declarado."""
    nome = Path(arquivo).name
    if nome.startswith("homolog_"):
        from homologacao_1236 import ESPERADOS
        esperado = ESPERADOS[nome.removeprefix("homolog_")]
        if esperado["vta"] is None:
            return INDISPONIVEL, None
        return (PRELIMINAR, esperado["preliminar"]) if "preliminar" in esperado else (OFICIAL, None)
    if not nome.startswith("gate_"):
        raise KeyError(f"cenário sem classificação declarada: {nome}")
    if str(RAIZ / "tests") not in sys.path:
        sys.path.append(str(RAIZ / "tests"))
    from test_economia_independente_libreoffice import CASOS, PRELIMINARES
    cid = nome.removeprefix("gate_").removesuffix(".xlsx")
    modo = CASOS[cid][3]
    if cid in PRELIMINARES:
        return PRELIMINAR, PRELIMINARES[cid][0]
    # "oraculo_ou_fechado": Financeiro com aditivos sem movimentos confirmados (AD_acr_fin e
    # AD_sup_fin), que fecham; são os dois únicos skips autorizados da composição.
    return (INDISPONIVEL if modo in ("fechado", "oraculo_ou_fechado") else OFICIAL), None


def _numero(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _igual(a, b) -> bool:
    return _numero(a) and _numero(b) and abs(float(a) - float(b)) <= 0.005


def ler_situacao(wb) -> dict:
    """Células que declaram a situação na Coleta recalculada."""
    return {"B26": wb["MEMORIA_RESULTADOS"]["B26"].value, "CH5": wb["MEMORIA_RESULTADOS"]["CH5"].value,
            "B8": wb["RESULTADOS"]["B8"].value, "G6": wb["RESULTADOS"]["G6"].value}


def conferir_situacao(xl: dict, resultado: dict, esperada: tuple[str, str | None]) -> list[str]:
    """Valor, classificação, justificativa e bloqueio documental exigidos para a situação."""
    from _seguranca_documental import (
        MENSAGEM_VTA_INDISPONIVEL, MENSAGEM_VTA_PRELIMINAR, VtaNaoOficialError, exigir_vta_oficial, situacao_vta)
    situacao, status = esperada
    decisao, b26 = situacao_vta(resultado), xl["B26"]
    oficial, preliminar = resultado.get("valor_atualizado_contrato"), resultado.get("vta_preliminar")
    consolidado = (resultado.get("resultado_consolidado") or {}).get("vta")
    achados = []
    if (xl["CH5"], decisao["situacao"]) != (CH5[situacao], situacao):
        achados.append(f"situação esperada {situacao}: Excel {xl['CH5']}, Python {decisao['situacao']} "
                       f"({decisao['motivo']})")
    if xl["B8"] != ROTULO[situacao]:
        achados.append(f"RESULTADOS!B8 {xl['B8']!r} != {ROTULO[situacao]!r}")
    if situacao == OFICIAL:
        if not (_igual(oficial, b26) and _igual(consolidado, b26)):
            achados.append(f"VTA oficial Excel {b26} != Python {oficial} / consolidado {consolidado}")
    else:
        if oficial is not None or consolidado is not None:
            achados.append(f"VTA {situacao} em campo oficial: {oficial} / {consolidado}")
        generica = MENSAGEM_VTA_PRELIMINAR if situacao == PRELIMINAR else MENSAGEM_VTA_INDISPONIVEL
        motivo = decisao["motivo"]
        if not motivo.startswith(generica) or not motivo.removeprefix(generica).strip():
            achados.append(f"VTA {situacao} sem justificativa: {motivo!r}")
        if situacao == PRELIMINAR:
            if not _igual(preliminar, b26):
                achados.append(f"VTA preliminar Excel {b26} != Python {preliminar}")
            if xl["G6"] != status or status not in motivo:
                achados.append(f"justificativa esperada {status}: Excel {xl['G6']}, Python {motivo!r}")
        elif b26 not in (None, "") or preliminar is not None:
            achados.append(f"VTA indisponível com valor: Excel {b26}, preliminar {preliminar}")
        if decisao["formaliza"]:
            achados.append(f"VTA {situacao} autoriza formalização")
    # Documentos: sem autorização, os geradores recusam e a tela não habilita nenhum.
    try:
        exigir_vta_oficial(resultado)
        recusa = False
    except VtaNaoOficialError:
        recusa = True
    if recusa is decisao["formaliza"]:
        achados.append(f"recusa do gerador {recusa} x formaliza {decisao['formaliza']}")
    documentos = (resultado.get("capacidades") or {}).get("documentos") or {}
    liberados = [d for d in FORMALIZACAO if (documentos.get(d) or {}).get("habilitado")]
    if not decisao["formaliza"] and liberados:
        achados.append(f"documentos de formalização liberados: {liberados}")
    return achados
