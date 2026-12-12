"""Critérios de classificação da matriz das 19 falhas (tools/matriz_falhas_pr220.py)."""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
import matriz_falhas_pr220 as m  # noqa: E402


def _r(resultado, assinatura=""):
    return {"resultado": resultado, "assinatura": assinatura}


def test_classificacao_nao_presume_preexistencia():
    assert m._classificar(_r("failed", "assert None == 1"), _r("failed", "assert None == 1")) == "PREEXISTENTE"
    assert m._classificar(_r("failed", "com_error 0x80010001"), _r("failed", "assert None == 1")) == "INCONCLUSIVA"
    assert m._classificar(_r("passed"), _r("failed", "x")) == "REGRESSAO_POTENCIAL"
    assert m._classificar(None, _r("failed", "x")) == "INCONCLUSIVA"
    assert m._classificar(_r("skipped"), _r("failed", "x")) == "INCONCLUSIVA"
    assert m._classificar(_r("failed", "x"), _r("passed")) == "CORRIGIDA_NA_CANDIDATA"


def test_lista_tem_as_19_falhas_sem_repeticao():
    todos = [n for g in m.GRUPOS.values() for n in g]
    assert len(todos) == 19 == len(set(todos))
    assert [len(m.GRUPOS[g]) for g in ("preclusao", "conteudo_legado", "overflow_validador")] == [10, 6, 3]


def test_junit_vira_nodeid_e_assinatura(tmp_path):
    xml = tmp_path / "r.xml"
    xml.write_text('<testsuites><testsuite><testcase classname="tests.test_a" name="test_x[p]">'
                   '<failure message="assert None == 2&#10;mais">t</failure></testcase>'
                   '<testcase classname="tests.test_a" name="test_y"/></testsuite></testsuites>',
                   encoding="utf-8")
    casos = m._ler_junit(xml)
    assert casos["tests/test_a.py::test_x[p]"] == _r("failed", "assert None == 2")
    assert casos["tests/test_a.py::test_y"] == _r("passed")
