"""Gate diferencial candidata × base: reprova o que a produção não tem."""
from __future__ import annotations

import json
from pathlib import Path

from tools.gate_diferencial_regressao import main


def _junit(pasta: Path, nome: str, casos: dict[str, str]) -> None:
    pasta.mkdir(parents=True, exist_ok=True)
    corpo = []
    for chave, estado in casos.items():
        classe, teste = chave.split("::")
        filho = ""
        if estado.startswith("falha"):
            filho = f'<failure message="{estado}">corpo {estado}</failure>'
        elif estado == "pulado":
            filho = '<skipped message="x"/>'
        corpo.append(f'<testcase classname="{classe}" name="{teste}">{filho}</testcase>')
    (pasta / nome).write_text(
        "<testsuites><testsuite>" + "".join(corpo) + "</testsuite></testsuites>",
        encoding="utf-8",
    )


def _versao(caminho: Path, cl8us: str, coleta: str) -> Path:
    caminho.write_text(f'CL8US_VERSION = "{cl8us}"\nCOLETA_VERSION = "{coleta}"\n', encoding="utf-8")
    return caminho


def _rodar(tmp_path: Path, cand: dict, base: dict, classificadas=None) -> tuple[int, str]:
    _junit(tmp_path / "c", "c.xml", cand)
    _junit(tmp_path / "b", "b.xml", base)
    clas = tmp_path / "clas.json"
    clas.write_text(json.dumps({"classificadas": classificadas or {}}), encoding="utf-8")
    resumo = tmp_path / "resumo.md"
    if resumo.exists():
        resumo.unlink()
    codigo = main([
        "--candidata", str(tmp_path / "c"), "--base", str(tmp_path / "b"),
        "--versao-candidata", str(_versao(tmp_path / "vc.py", "12.33", "12.14")),
        "--versao-base", str(_versao(tmp_path / "vb.py", "12.32", "12.13")),
        "--classificadas", str(clas), "--fatias", "1", "--resumo", str(resumo),
    ])
    return codigo, resumo.read_text(encoding="utf-8")


def test_falha_preexistente_identica_nao_bloqueia_mas_e_listada(tmp_path):
    codigo, texto = _rodar(
        tmp_path,
        {"t::a": "aprovado", "t::v": "falha 12.33"},
        {"t::a": "aprovado", "t::v": "falha 12.32"},
    )
    assert codigo == 0
    assert "preexistente_identica (informativo): 1" in texto
    assert "pendentes de decisão" in texto


def test_falha_nova_bloqueia(tmp_path):
    codigo, texto = _rodar(tmp_path, {"t::a": "falha x"}, {"t::a": "aprovado"})
    assert codigo == 1 and "nova_falha (BLOQUEANTE): 1" in texto


def test_corpo_divergente_bloqueia_sem_classificacao(tmp_path):
    cand, base = {"t::a": "falha C9"}, {"t::a": "falha C13"}
    assert _rodar(tmp_path, cand, base)[0] == 1
    classificadas = {"t::a": {"classe": "c", "justificativa": "j"}}
    codigo, texto = _rodar(tmp_path, cand, base, classificadas)
    assert codigo == 0 and "divergente_classificada (informativo): 1" in texto


def test_teste_removido_ou_novo_skip_bloqueia(tmp_path):
    assert _rodar(tmp_path, {}, {"t::a": "aprovado"})[0] == 1
    assert _rodar(tmp_path, {"t::a": "pulado"}, {"t::a": "aprovado"})[0] == 1


def test_teste_novo_aprovado_e_correcao_nao_bloqueiam(tmp_path):
    codigo, texto = _rodar(
        tmp_path, {"t::novo": "aprovado", "t::b": "aprovado"}, {"t::b": "falha y"},
    )
    assert codigo == 0 and "corrigida_na_candidata (informativo): 1" in texto
