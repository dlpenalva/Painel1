"""Gate diferencial candidata × base: reprova o que a produção não tem.

Inclui testes negativos: a classificação vale só para a evidência auditada
(assinatura), uma falha não pode virar skip ou desaparecer, e a normalização
não pode neutralizar diferenças econômicas.
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest

from tools.gate_diferencial_regressao import assinatura, main, normalizador

NORM = normalizador(["12.33", "12.14"], ["12.32", "12.13"])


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


def _assinada(estado_cand: str, estado_base: str, classe: str = "c") -> dict:
    corpo = lambda e: NORM(f"{e}\ncorpo {e}")
    return {"classe": classe, "justificativa": "auditada",
            "assinatura_candidata": assinatura(corpo(estado_cand)),
            "assinatura_base": assinatura(corpo(estado_base))}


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
        {"t::a": "aprovado", "t::v": "falha '12.33'"},
        {"t::a": "aprovado", "t::v": "falha '12.32'"},
    )
    assert codigo == 0
    assert "preexistente_identica (informativo): 1" in texto
    assert "pendentes de decisão" in texto


def test_falha_nova_bloqueia(tmp_path):
    codigo, texto = _rodar(tmp_path, {"t::a": "falha x"}, {"t::a": "aprovado"})
    assert codigo == 1 and "nova_falha (BLOQUEANTE): 1" in texto


def test_falha_de_teste_novo_bloqueia(tmp_path):
    codigo, texto = _rodar(tmp_path, {"t::novo": "falha x"}, {})
    assert codigo == 1 and "nova_falha (BLOQUEANTE): 1" in texto


def test_divergencia_aceita_somente_com_a_assinatura_auditada(tmp_path):
    cand, base = {"t::a": "falha C9"}, {"t::a": "falha C13"}
    assert _rodar(tmp_path, cand, base)[0] == 1
    codigo, texto = _rodar(tmp_path, cand, base, {"t::a": _assinada("falha C9", "falha C13")})
    assert codigo == 0 and "divergente_classificada (informativo): 1" in texto


def test_divergencia_classificada_que_muda_de_conteudo_bloqueia(tmp_path):
    auditada = {"t::a": _assinada("falha C9", "falha C13")}
    codigo, texto = _rodar(tmp_path, {"t::a": "falha C10"}, {"t::a": "falha C13"}, auditada)
    assert codigo == 1 and "classificacao_desatualizada (BLOQUEANTE): 1" in texto
    # A mudança do lado da base também invalida a evidência auditada.
    codigo, texto = _rodar(tmp_path, {"t::a": "falha C9"}, {"t::a": "falha C14"}, auditada)
    assert codigo == 1 and "classificacao_desatualizada (BLOQUEANTE): 1" in texto


def test_classificacao_sem_assinatura_e_recusada(tmp_path):
    with pytest.raises(SystemExit, match="assinatura_candidata"):
        _rodar(tmp_path, {"t::a": "falha C9"}, {"t::a": "falha C13"},
               {"t::a": {"classe": "c", "justificativa": "j"}})


def test_classificacao_orfa_bloqueia(tmp_path):
    codigo, texto = _rodar(tmp_path, {"t::a": "aprovado"}, {"t::a": "aprovado"},
                           {"t::a": _assinada("falha C9", "falha C13")})
    assert codigo == 1 and "classificacao_orfa (BLOQUEANTE): 1" in texto


@pytest.mark.parametrize("estado_base", ["aprovado", "falha y"])
def test_aprovado_ou_reprovado_que_vira_skip_bloqueia(tmp_path, estado_base):
    codigo, texto = _rodar(tmp_path, {"t::a": "pulado"}, {"t::a": estado_base})
    assert codigo == 1 and "novo_skip (BLOQUEANTE): 1" in texto


def test_skip_classificado_nao_e_isento(tmp_path):
    codigo, texto = _rodar(tmp_path, {"t::a": "pulado"}, {"t::a": "falha y"},
                           {"t::a": _assinada("falha y", "falha y")})
    assert codigo == 1 and "novo_skip (BLOQUEANTE): 1" in texto


@pytest.mark.parametrize("estado_base", ["aprovado", "falha y", "pulado"])
def test_teste_removido_bloqueia_qualquer_que_seja_o_estado_na_base(tmp_path, estado_base):
    codigo, texto = _rodar(tmp_path, {}, {"t::a": estado_base})
    assert codigo == 1 and "removido (BLOQUEANTE): 1" in texto


def test_teste_novo_aprovado_e_correcao_nao_bloqueiam(tmp_path):
    codigo, texto = _rodar(
        tmp_path, {"t::novo": "aprovado", "t::b": "aprovado"}, {"t::b": "falha y"},
    )
    assert codigo == 0 and "corrigida_na_candidata (informativo): 1" in texto


@pytest.mark.parametrize("cand, base", [
    ("assert 12.33 == 10.0", "assert 12.32 == 10.0"),          # float igual à versão
    ("assert 12.14 == 10.0", "assert 12.13 == 10.0"),
    ("R$ 1.718,27", "R$ 1.718,26"),                            # moeda BR
    ("assert 16888.59 == 27198.15", "assert 16888.59 == 27198.16"),
    ("valor 1.5s", "valor 1.6s"),                              # não é duração "in N.Ns"
    ("total 112.33", "total 112.32"),
])
def test_normalizacao_nao_neutraliza_diferenca_economica(cand, base):
    assert NORM(cand) != NORM(base)


@pytest.mark.parametrize("cand, base", [
    ("assert ('12.33' == '12.6'", "assert ('12.32' == '12.6'"),
    ("Cl8us 12.33 / Coleta 12.14", "Cl8us 12.32 / Coleta 12.13"),
    ("at 0x7f12ab34", "at 0x55aa00ff"),
    ("tests/test_x.py:339: in f", "tests/test_x.py:314: in f"),
    ("1 failed in 3.21s", "1 failed in 9.87s"),
])
def test_normalizacao_neutraliza_somente_ruido(cand, base):
    assert NORM(cand) == NORM(base)
