"""Critérios do consolidador da validação Windows (tools/consolidar_validacao_excel_com.py)."""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools"))
from consolidar_validacao_excel_com import consolidar  # noqa: E402

XML_OK = """<testsuites><testsuite><testcase classname="tests.t" name="a" time="1.0"/>
<testcase classname="tests.t" name="b" time="2.0"><skipped/></testcase></testsuite></testsuites>"""
XML_FALHA = """<testsuites><testsuite><testcase classname="tests.t" name="a" time="1.0">
<failure message="x"/></testcase></testsuite></testsuites>"""
SESSAO_OK = "[excel_com] pid=10 repeticoes_filtro=1 cancelamentos=0 maior_espera_ms=0 eventos=quit_ok;processo_encerrado"


def _pasta(tmp_path, etapas, arquivos, antes="", depois=""):
    (tmp_path / "etapas.txt").write_text("\n".join(etapas) + "\n", encoding="utf-8")
    for nome, texto in arquivos.items():
        (tmp_path / nome).write_text(texto, encoding="utf-8")
    (tmp_path / "excel_antes.csv").write_text(antes, encoding="utf-8")
    (tmp_path / "excel_depois.csv").write_text(depois, encoding="utf-8")
    return tmp_path


def test_aprova_rodada_limpa(tmp_path):
    p = _pasta(tmp_path, ["01_x|direto|tests\\t.py|0"],
               {"01_x.xml": XML_OK, "01_x.log": SESSAO_OK + "\nPASSED tests/t.py::c[-2147418111]\n"})
    codigo, resumo = consolidar(p)
    assert codigo == 0 and "aprovados=1" in resumo and "pulados=1" in resumo
    assert "APROVADO" in (p / "RELACAO_TESTES.md").read_text(encoding="utf-8")


def test_reprova_codigo_de_saida_falha_e_avisos(tmp_path):
    p = _pasta(tmp_path, ["01_x|direto|a.py|1", "02_y|indireto|b.py|0", "03_z|importa|c.py|0"],
               {"01_x.xml": XML_FALHA, "01_x.log": "",
                "02_y.xml": XML_OK, "02_y.log": "Windows fatal exception: code 0x80010108\n",
                "03_z.xml": XML_OK, "03_z.log": "Windows fatal exception: code 0x80010108\n"})
    codigo, _ = consolidar(p)
    texto = (p / "RELACAO_TESTES.md").read_text(encoding="utf-8")
    assert codigo == 1
    assert "01_x: código de saída 1" in texto and "01_x: 1 falha(s)" in texto
    assert "02_y: 0× 0x80010001 e 1× 'Windows fatal exception'" in texto
    assert "03_z:" not in texto.split("### Problemas")[1].split("## Etapas")[0]  # sem helper: só relata


def test_reprova_sessao_sem_encerramento_e_excel_residual(tmp_path):
    p = _pasta(tmp_path, ["01_x|direto|a.py|0"],
               {"01_x.xml": XML_OK, "01_x.log": "[excel_com] pid=1 eventos=quit_ok;processo_privado_terminado\n"},
               antes='"EXCEL.EXE","100","Console","1","10 K"\n',
               depois='"EXCEL.EXE","100","Console","1","10 K"\n"EXCEL.EXE","200","Console","1","10 K"\n')
    codigo, _ = consolidar(p)
    texto = (p / "RELACAO_TESTES.md").read_text(encoding="utf-8")
    assert codigo == 1 and "sem processo_encerrado" in texto and "['200']" in texto


def test_sessoes_simuladas_da_infra_nao_contam_como_excel_real(tmp_path):
    simulada = "[excel_com] pid=777 eventos=quit_respondeu_0x80010108;processo_privado_terminado\n"
    p = _pasta(tmp_path, ["01_infra|infra|tests\\test_excel_com_infra.py|0", "02_x|direto|a.py|0"],
               {"01_infra.xml": XML_OK, "01_infra.log": simulada,
                "02_x.xml": XML_OK, "02_x.log": simulada})
    codigo, _ = consolidar(p)
    texto = (p / "RELACAO_TESTES.md").read_text(encoding="utf-8")
    assert codigo == 1  # a mesma linha numa etapa com Excel real continua reprovando
    assert "02_x: 1 sessão(ões) sem processo_encerrado" in texto
    assert "01_infra:" not in texto.split("### Problemas")[1].split("## Etapas")[0]
