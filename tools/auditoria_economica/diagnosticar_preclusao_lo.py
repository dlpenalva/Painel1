"""Reproduz os testes nativos de preclusão no LibreOffice, sem alterar asserções.

Execução diagnóstica em Linux: não substitui homologação Excel/Windows.
O mesmo script é usado na base e na candidata. Preserva o exit code do pytest.
"""
from __future__ import annotations
import json
import os
from pathlib import Path
import sys
from unittest.mock import patch

import pytest
from openpyxl import load_workbook

ROOT = Path.cwd()
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "tools" / "auditoria_economica"))
os.environ["RUN_EXCEL_INTEGRATION"] = "1"
os.environ["RUN_AUDITORIA_LO"] = "1"
os.environ.pop("RUN_AUDITORIA_EXCEL", None)

from harness import recalcular
from tests import test_coleta_oficial_runtime_excel as runtime_excel

CELULAS = {
    "MEMORIA_RESULTADOS": ("B4", "B26", "T20", "T25", "T26", "T49", "D20",
        "B21", "B35", "C35", "D35", "D33", "AL18", "AL19", "AL11", "BB2",
        "BD2", "BD3", "BD6", "BD7", "BD8", "BD9", "BE201",
        "BF2", "BF3", "BF4", "BF5", "BF6", "BF9", "BF10", "BF11"),
    "CONTROLE": ("B1", "B2", "B3", "G17", "G29"),
    "CICLO_EM_EXECUCAO": ("C3", "D5", "C13", "K13", "P13", "Q13"),
    "itens_Remanesc": ("A2", "B2", "C2", "E2", "G2", "I2", "K2", "BO2"),
}


def recalcular_diagnostico(caminho):
    recalcular([caminho])
    w = load_workbook(caminho, data_only=True)
    try:
        registro = {aba: {cel: w[aba][cel].value for cel in enderecos}
                    for aba, enderecos in CELULAS.items()}
    finally:
        w.close()
    print("DIAGNOSTICO_PRECLUSAO", json.dumps(
        {"arquivo": Path(caminho).name, "celulas": registro},
        ensure_ascii=False, default=str), flush=True)


if __name__ == "__main__":
    with patch.object(runtime_excel, "_recalcular_excel", recalcular_diagnostico):
        raise SystemExit(pytest.main([
            "-vv", "-s", "--tb=short", "-rA", "-k", "nativo",
            "tests/test_preclusao_fator_anterior_1214.py",
            "--junitxml=diagnostico-preclusao.xml",
        ]))
