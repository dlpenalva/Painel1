"""Cl8us 12.37 / Coleta 12.18 — R7: terminologia de deduções.

Rótulos visíveis: "Dedução definitiva", "Valor da dedução" e
"Pago + dedução + pendência". Identificadores internos (tipo canônico
"Glosa", cabeçalho financeiro!O1 GLOSA_DEFINITIVA) e a leitura dos rótulos
anteriores ("Outros", "Glosa", "Pago + outros + pendência") são preservados.
"""
from __future__ import annotations

import io
import re

import pytest
from openpyxl import load_workbook

from _coleta_oficial import obter_coleta_oficial_bytes
from _terminologia_deducao import (
    DEDUCAO_DEFINITIVA, PAGO_DEDUCAO_PENDENCIA, VALOR_DA_DEDUCAO, reescrever_formula,
)

# Expressões visíveis da terminologia anterior, sempre ligadas a deduções.
_LEGADO_VISIVEL = (
    "Pago + outros + pendência", "Pago + glosa + pendência", "VALOR PAGO / OUTROS",
    "Outros — total", "OUTROS INFORMADOS", "OUTROS NEGATIVOS", "OUTROS MAIORES",
    "GLOSA NEGATIVA", "GLOSA MAIOR", "REVISAR: OUTROS", "REVISAR: GLOSA",
)
_GLOSA = re.compile(r"\bglosas?\b", re.IGNORECASE)
# Identificador interno preservado (leitor confere o cabeçalho por igualdade).
_IDENTIFICADORES = {("financeiro", "O1")}


@pytest.fixture(scope="module")
def coleta():
    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    yield wb
    wb.close()


def _literais(formula: str) -> list[str]:
    return [m.replace('""', '"') for m in re.findall(r'"((?:[^"]|"")*)"', formula)]


def test_r7_coleta_sem_terminologia_antiga_visivel(coleta):
    achados = []
    for ws in coleta.worksheets:
        for linha in ws.iter_rows():
            for cel in linha:
                v = cel.value
                if not isinstance(v, str) or (ws.title, cel.coordinate) in _IDENTIFICADORES:
                    continue
                if v.startswith("="):
                    # Em fórmulas, só as mensagens exibidas (comparações com os
                    # rótulos anteriores continuam, para ler Coletas antigas).
                    textos = [t for t in _literais(v) if t.startswith("REVISAR")]
                else:
                    textos = [v]
                for t in textos:
                    if any(x in t for x in _LEGADO_VISIVEL) or _GLOSA.search(t):
                        achados.append((ws.title, cel.coordinate, t[:80]))
        for dv in ws.data_validations.dataValidation:
            lista = str(dv.formula1 or "")
            if any(x in lista for x in _LEGADO_VISIVEL) or "Outros" in lista or _GLOSA.search(lista):
                achados.append((ws.title, str(dv.sqref), lista[:80]))
    assert not achados, achados


def test_r7_coleta_exibe_os_rotulos_novos(coleta):
    dvs = [dv for dv in coleta["itens_Consumidos"].data_validations.dataValidation
           if str(dv.sqref) == "Z2:Z6"]
    assert len(dvs) == 1
    assert DEDUCAO_DEFINITIVA in dvs[0].formula1 and PAGO_DEDUCAO_PENDENCIA in dvs[0].formula1
    textos = " ".join(str(c.value) for ws in coleta.worksheets for linha in ws.iter_rows()
                      for c in linha if isinstance(c.value, str) and not c.value.startswith("="))
    assert VALOR_DA_DEDUCAO in textos


def test_r7_identificador_interno_preservado(coleta):
    # 12.38: o cabeçalho é conteúdo visível — passa a DEDUCAO_DEFINITIVA; o
    # cabeçalho anterior continua aceito na leitura das Coletas 12.14 a 12.37.
    from _financeiro_pendente_1214 import HEADERS, HEADERS_ANTERIORES
    # 12.43: rótulo em linguagem simples; o identificador é a última linha.
    assert coleta["financeiro"]["O1"].value.splitlines()[-1] == "DEDUCAO_DEFINITIVA"
    assert HEADERS[2] == "DEDUCAO_DEFINITIVA"
    assert HEADERS_ANTERIORES[0][2] == "GLOSA_DEFINITIVA"
    assert HEADERS_ANTERIORES[0][:2] + HEADERS_ANTERIORES[0][3:] == HEADERS[:2] + HEADERS[3:]


def test_r7_rotulos_anteriores_continuam_lidos():
    from _consumo_pagamento_pendente import normalizar_tipo_pendencia
    from _leitor_masterfile_v10 import OPCOES_AJUSTE_TIPO, _TIPOS_AJUSTE_EXECUCAO
    canonico = normalizar_tipo_pendencia(PAGO_DEDUCAO_PENDENCIA)
    assert canonico is not None
    assert normalizar_tipo_pendencia("Pago + outros + pendência") == canonico
    for rotulo in ("dedução definitiva", "deducao definitiva", "glosa", "outros"):
        assert _TIPOS_AJUSTE_EXECUCAO[rotulo] == "Glosa"
    assert DEDUCAO_DEFINITIVA in OPCOES_AJUSTE_TIPO and "Outros" not in OPCOES_AJUSTE_TIPO


@pytest.mark.parametrize("antes,novo,anterior", [
    ('=IF($Z2="Outros",1,0)', '$Z2="Dedução definitiva"', '$Z2="Outros"'),
    ('=IF($Z2="Pago + outros + pendência",1,0)', '$Z2="Pago + dedução + pendência"',
     '$Z2="Pago + outros + pendência"'),
])
def test_r7_formulas_aceitam_os_dois_rotulos_e_migracao_idempotente(antes, novo, anterior):
    depois = reescrever_formula(antes)
    assert novo in depois and anterior in depois
    assert reescrever_formula(depois) == depois


def test_r7_outros_sem_relacao_com_deducao_nao_muda(coleta):
    formula = '=IF(A2="Outros","Outros","")'
    assert reescrever_formula(formula) == formula
    # RESULTADOS!D18 (RP-1): "Outros R$" é o potencial de PCs já contemplado (BP4).
    d18 = coleta["RESULTADOS"]["D18"].value
    assert '). Outros R$ "&TEXT(N(MEMORIA_RESULTADOS!$BP$4)' in d18
    assert "dedução" not in d18
