"""Guardas locais da homologação, sem iniciar mecanismos externos."""
from collections import Counter

import pytest

from tools.homologacao import ambiente, selecao


@pytest.fixture
def limites(monkeypatch):
    for nome in ("MIN_MIB", "LIVRE_PCT", "RSS_PCT", "ESPERA_S"):
        monkeypatch.delenv(f"CL8US_HOMOLOG_{nome}", raising=False)
    return {"total": 16 * 1024 * ambiente.MIB, "disponivel": 4 * 1024 * ambiente.MIB,
            "rss": ambiente.MIB * 600}


def test_memoria_disponivel_e_ram_da_automacao(limites, monkeypatch):
    assert not ambiente.motivo_memoria(limites)
    assert "reserva" in ambiente.motivo_memoria(dict(limites, disponivel=200 * ambiente.MIB))
    assert "Automação" in ambiente.motivo_memoria(dict(limites, rss=11 * 1024 * ambiente.MIB))
    assert "indisponível" in ambiente.motivo_memoria(dict(limites, rss=None))
    monkeypatch.setenv("CL8US_HOMOLOG_MIN_MIB", "5120")
    assert "reserva" in ambiente.motivo_memoria(limites)


def test_monitor_consulta_o_proprio_processo():
    amostra = ambiente.memoria()
    assert amostra["total"] and amostra["rss"] and amostra["disponivel"] is not None, amostra


def test_espera_recuperacao_estavel(limites, monkeypatch):
    baixa = dict(limites, disponivel=0)
    amostras = iter([baixa, limites, baixa, limites, limites])
    monkeypatch.setattr(ambiente, "memoria", lambda pid: next(amostras))
    monkeypatch.setattr(ambiente.time, "sleep", lambda segundos: None)
    assert ambiente.aguardar_memoria()
    assert next(amostras, None) is None


def test_memoria_persistente_encaminha_pausa(limites, monkeypatch):
    monkeypatch.setenv("CL8US_HOMOLOG_ESPERA_S", "0")
    monkeypatch.setattr(ambiente, "memoria", lambda pid: dict(limites, disponivel=0))
    assert not ambiente.aguardar_memoria()


def test_estimativa_por_mediana_exige_amostras_de_cada_grupo():
    grupos = ["python", "nativo", "nativo"]
    historico = {"python": [5, 8, 1000], "nativo": [30, 40]}
    incerta = ambiente.previsao(grupos, historico)
    assert incerta["segundos"] is None and incerta["conclusao"] is None
    historico["nativo"].append(50)
    estimada = ambiente.previsao(grupos, historico)
    assert estimada["segundos"] == 8 + 2 * 40 and estimada["conclusao"]


def test_dependencias_office_identificadas_pelo_conteudo(tmp_path, monkeypatch):
    executavel = tmp_path / "programa.exe"
    executavel.write_bytes(b"1.0")
    monkeypatch.setattr(ambiente, "_executaveis_office", lambda: {"simulado": executavel})
    antes = ambiente.dependencias_externas()["simulado"]
    executavel.write_bytes(b"1.1")
    depois = ambiente.dependencias_externas()["simulado"]
    assert antes["caminho"] == depois["caminho"] and antes["sha256"] != depois["sha256"]


@pytest.mark.parametrize("arquivos", [
    [], ["futuro/arquivo_desconhecido.bin"], ["tools/homologacao/ambiente.py"],
    ["arquivo_removido.py"],
])
def test_selecao_incerta_preserva_catalogo_parametrizado(arquivos):
    ids = ["tests/test_estrutura.py::test_cenario[C0]", "tests/test_estrutura.py::test_cenario[C1]",
           "externo/test_integracao.py::test_complementar"]
    assert Counter(selecao.selecionar(ids, arquivos)) == Counter(ids)


def test_dependencia_transitiva_em_recomendacao(tmp_path, monkeypatch):
    for nome, conteudo in {"_retroativo.py": "", "camada.py": "import _retroativo",
                           "test_indireto.py": "import camada", "test_isolado.py": "pass"}.items():
        (tmp_path / nome).write_text(conteudo, encoding="utf-8")
    monkeypatch.setattr(selecao, "_nomes_git", lambda *args: [p.name for p in tmp_path.glob("*.py")])
    monkeypatch.setattr(selecao, "_prioridades", lambda raiz: (set(), set()))
    ids = ["test_indireto.py::test_efeito", "test_isolado.py::test_outro"]
    assert selecao.selecionar(ids, ["_retroativo.py"], tmp_path) == [ids[0]]
    assert Counter(selecao.ordenar(ids, tmp_path)) == Counter(ids)


def test_intermediaria_mantem_as_etapas_impeditivas_e_so_integracoes_afetadas(monkeypatch):
    etapas = {"a": "estrutura", "b": "economia", "c": "criticos", "d": "integracao", "e": "integracao", "f": "regressao"}
    monkeypatch.setattr(selecao, "etapa", lambda n, raiz=None: etapas[n])
    assert selecao.intermediaria(list("fedcba"), ["d", "f"]) == ["a", "b", "c", "d"]


@pytest.mark.parametrize("declarado, em_uso", [("", True), ("17", True), ("17, 42", False)])
def test_excel_do_usuario_so_e_tolerado_quando_declarado(monkeypatch, declarado, em_uso):
    import sys
    sys.path.insert(0, str(selecao.RAIZ / "tools/homologacao"))
    import homologar
    monkeypatch.setattr(homologar.os, "name", "nt")
    monkeypatch.setattr(homologar.subprocess, "check_output",
                        lambda *_: b'"EXCEL.EXE","17","Console","1","9 K"\r\n"EXCEL.EXE","42","Console","1","9 K"\r\n')
    monkeypatch.setenv("CL8US_HOMOLOG_EXCEL_DO_USUARIO", declarado)
    assert homologar.excel_em_uso() is em_uso


def test_pid_do_excel_do_usuario_nao_muda_a_identidade():
    fonte = (selecao.RAIZ / "tools/homologacao/homologar.py").read_text(encoding="utf-8")
    trecho = fonte[fonte.index("ambiente=digest("):fonte.index("def contexto")]
    assert 'if k != "CL8US_HOMOLOG_EXCEL_DO_USUARIO"' in trecho


def test_preparo_compartilhado_do_oraculo_nao_e_refeito_por_teste():
    from homologar import isolar
    raiz = selecao.RAIZ / "tests"
    oraculo = (raiz / "test_economia_independente_libreoffice.py").read_text(encoding="utf-8")
    assert not isolar(oraculo, ["excel", "libreoffice"], False)
    assert isolar("RUN_EXCEL_INTEGRATION", ["excel"], False)
    assert not isolar("RUN_EXCEL_INTEGRATION", ["excel"], True) and not isolar("", [], False)


@pytest.mark.parametrize("pedido,python,esperado", [("1", False, "1"), ("1", True, "0"), (None, False, "0")])
def test_recalculo_no_excel_so_quando_pedido(monkeypatch, tmp_path, pedido, python, esperado):
    import homologar
    monkeypatch.delenv("RUN_AUDITORIA_EXCEL", raising=False)
    if pedido:
        monkeypatch.setenv("RUN_AUDITORIA_EXCEL", pedido)
    meta = {"entrada": {"repo": str(tmp_path)}, "config": {"python": python},
            **{k: "x" for k in ("execucao", "identidade", "sha", "cl8us", "coleta")}}
    env = homologar.ambiente_pytest(meta, tmp_path, "t", tmp_path / "s.json")
    assert env["RUN_AUDITORIA_EXCEL"] == esperado and env["RUN_AUDITORIA_LO"] == ("0" if python else "1")
