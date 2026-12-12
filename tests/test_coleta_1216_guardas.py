"""Coleta 12.16: ausência de ciclo não é fator comprovado."""
import io
import os
from datetime import date
from pathlib import Path
import sys

import pytest
from openpyxl import load_workbook

from _coleta_oficial import obter_coleta_oficial_bytes
from tests.test_vta_referencia_financeiro_segura import _base
from _vta_referencia_financeiro_segura import instalar_referencia_segura


def test_guardas_estruturais_e_altura():
    w = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    m = w["MEMORIA_RESULTADOS"]
    for addr in ("BD6", "BE201"):
        assert m[addr].value.startswith('=IF(AND(NOT(ISNUMBER($T$20)),$T$20=""),"",')
        assert m[addr].value.count("(") == m[addr].value.count(")")
    assert "NA()" in m["BE201"].value
    assert "ISNUMBER($BE$201)" in m["BE2"].value
    assert "ISNUMBER($BE$201)" in m["BD7"].value
    assert w["RESULTADOS"].row_dimensions[66].height >= 30
    w.close()


_LO = os.environ.get("RUN_AUDITORIA_LO") == "1" or os.environ.get("RUN_AUDITORIA_EXCEL") == "1"


@pytest.mark.skipif(not _LO, reason="Oráculo opt-in (LibreOffice ou Excel nativo)")
def test_lo_guardas_vazio_e_fator_invalido(tmp_path):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools" / "auditoria_economica"))
    from harness import recalcular

    caminhos = []
    vazio = tmp_path / "vazio.xlsx"
    vazio.write_bytes(obter_coleta_oficial_bytes())
    caminhos.append(vazio)
    for nome, invalido in (("valido", False), ("invalido", True)):
        w = _base()
        w.create_sheet("GRAFICOS")
        p, m = w["parametros"], w["MEMORIA_RESULTADOS"]
        for a in ("T49", "B26", "E26", "W52"):
            m[a] = "=1"
        w["RESULTADOS_DETALHE"]["B3"] = "=1"
        p["H3"], p["H4"] = date(2024, 1, 1), date(2025, 1, 1)
        if invalido:
            p["H4"] = None
        s = w["CICLO_EM_EXECUCAO"]
        for a, v in {"A13": "I1", "D13": 10, "F13": 1146.6, "K13": "OK",
                     "P13": "C4", "Q13": date(2027, 1, 1)}.items():
            s[a] = v
        instalar_referencia_segura(w)
        caminho = tmp_path / (nome + ".xlsx")
        w.save(caminho)
        w.close()
        caminhos.append(caminho)
    # C0 é um ciclo válido, não pode ser confundido com ausência.
    w = _base()
    w.create_sheet("GRAFICOS")
    m = w["MEMORIA_RESULTADOS"]
    m["T20"] = 0
    for a in ("T49", "B26", "E26", "W52"):
        m[a] = "=1"
    w["RESULTADOS_DETALHE"]["B3"] = "=1"
    instalar_referencia_segura(w)
    c0 = tmp_path / "c0.xlsx"
    w.save(c0)
    w.close()
    caminhos.append(c0)
    recalcular(caminhos)
    w = load_workbook(vazio, data_only=True)
    m = w["MEMORIA_RESULTADOS"]
    assert m["BD6"].value in (None, "")
    assert m["BE201"].value in (None, "")
    assert m["BD7"].value in (False, 0)
    assert not [(s.title, c.coordinate, c.value) for s in w for row in s.iter_rows()
                for c in row if c.data_type == "e"]
    w.close()
    w = load_workbook(caminhos[1], data_only=True)
    m = w["MEMORIA_RESULTADOS"]
    assert m["BD6"].value == 1
    assert m["BE201"].value == pytest.approx(1.092, abs=1e-10)
    assert m["BE2"].value == pytest.approx(1092, abs=.005)
    w.close()
    w = load_workbook(caminhos[2], data_only=True)
    m = w["MEMORIA_RESULTADOS"]
    assert m["BE201"].value == "#N/A"
    assert m["BE2"].value == "#N/A"
    assert m["BD7"].value in (False, 0)
    assert m["BD2"].value == "BLOQUEADO"
    w.close()
    w = load_workbook(c0, data_only=True)
    m = w["MEMORIA_RESULTADOS"]
    assert m["BD6"].value == 0
    assert m["BE201"].value == 1
    w.close()
