"""Guarda (CI, sem Excel) da etapa de estresse do validador visual.

`tools/validar_visual_resultados_v3.py --estresse` escreve 999.999.999,99 nas
celulas monetarias da RESULTADOS. A lista de alvos ficou na geometria da
Coleta 12.1 depois que a 12.5 (PR #193, db516bb) inverteu os blocos SALDO
REMANESCENTE e PCs: C67:C72 passaram a ser DATAS, e o Excel real falhava ao
ler o valor (DISP_E_OVERFLOW) em 3 testes (121 test_K, retro test_12,
executivo_v3). Estes testes leem o template com openpyxl e travam o contrato:
todo alvo e monetario e o validador cobre a area de impressao inteira.
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "tools"))

import validar_visual_resultados_v3 as validador  # noqa: E402

TEMPLATE = RAIZ / "templates" / "COLETA_REAJUSTE_OFICIAL.xlsx"


@pytest.fixture(scope="module")
def resultados():
    return load_workbook(TEMPLATE)[validador.ABA]


def test_alvos_do_estresse_sao_todos_monetarios(resultados):
    for endereco in validador.ALVOS_ESTRESSE:
        formato = str(resultados[endereco].number_format)
        assert '"R$"' in formato, (endereco, formato)
        assert "dd/mm" not in formato.lower() and "yy" not in formato.lower(), (
            endereco, formato)


def test_alvos_sem_repeticao_e_dentro_da_area_validada(resultados):
    alvos = validador.ALVOS_ESTRESSE
    assert len(alvos) == len(set(alvos))
    for endereco in alvos:
        coluna, linha = endereco[0], int(endereco[1:])
        assert coluna in validador.COLUNAS and 1 <= linha <= validador.ULTIMA, endereco


def test_datas_do_saldo_remanescente_nao_sao_estressadas(resultados):
    # PR #193: SALDO REMANESCENTE — EVOLUCAO em B65:G72, DATA em C67:C72.
    assert resultados["B65"].value == "SALDO REMANESCENTE — EVOLUÇÃO"
    for linha in range(67, 73):
        assert "dd/mm" in str(resultados[f"C{linha}"].number_format)
        assert f"C{linha}" not in validador.ALVOS_ESTRESSE
        assert f"D{linha}" in validador.ALVOS_ESTRESSE      # saldo em R$


def test_ultima_linha_validada_e_a_da_area_de_impressao(resultados):
    # PR #193: "a area de impressao continua $B$1:$G$83 (o bloco PCs termina na 83)".
    area = str(resultados.print_area)
    assert area.endswith("$G$83"), area
    assert validador.ULTIMA == 83
