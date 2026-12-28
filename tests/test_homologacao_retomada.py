"""Ensaios de interrupção e retomada pelo mesmo CLI usado no Windows, em um Git temporário."""
import json
import os
from pathlib import Path
import sqlite3
import subprocess
import sys

RAIZ = Path(__file__).resolve().parents[1]
CLI = RAIZ / "tools/homologacao/homologar.py"


def test_retomada_preserva_fases_e_recusa_outro_sha(tmp_path):
    repo = tmp_path / "repo"
    repo.mkdir()
    pasta = repo / "tests"
    pasta.mkdir()
    estado = tmp_path / "estado"
    ambiente = dict(os.environ, HOMOLOGACAO_ESTADO=str(estado), MARCADOR=str(tmp_path / "interrupcao"),
                    CL8US_HOMOLOG_MIN_MIB="16", CL8US_HOMOLOG_LIVRE_PCT="1", CL8US_HOMOLOG_RSS_PCT="100",
                    CL8US_HOMOLOG_ESPERA_S="0", PYTHONIOENCODING="utf-8", PYTHONUTF8="1", PYTHONDONTWRITEBYTECODE="1")
    # Pacote de teste fora do Git, detectado por importlib.metadata no supervisor.
    pacotes = tmp_path / "pacotes"
    metadados = pacotes / "dependencia_sintetica-1.0.dist-info" / "METADATA"
    metadados.parent.mkdir(parents=True)
    versao_inicial = "Metadata-Version: 2.1\nName: dependencia-sintetica\nVersion: 1.0\n"
    metadados.write_text(versao_inicial)
    ambiente["PYTHONPATH"] = os.pathsep.join(filter(None, (str(pacotes), ambiente.get("PYTHONPATH"))))
    (repo / "_versao.py").write_text('CL8US_VERSION = "12.45"\nCOLETA_VERSION = "12.26"\n')
    (repo / "templates").mkdir()
    template = repo / "templates/Coleta_Reajuste.xlsx"
    template.write_bytes(b"template de teste")
    # Mantém SHA e status Git invariáveis durante a troca do arquivo utilizado na execução.
    (repo / ".gitignore").write_text("templates/Coleta_Reajuste.xlsx\n__pycache__/\n")
    (repo / ".github/workflows").mkdir(parents=True)
    (repo / ".github/workflows/gate-economico-cl8us.yml").write_text(
        "jobs:\n  gate-economico-python:\n    # tests/test_prova.py\n")
    (pasta / "test_prova.py").write_text(
        "import os, sys\nfrom pathlib import Path\n"
        "def test_a():\n    assert 1 + 1 == 2\n"
        "def test_b(tmp_path):\n"
        "    arq = tmp_path / 'calculo.xlsx'\n    arq.write_bytes(b'calculado')\n"
        "    sys.audit('cl8us.homologacao.planilha_salva', str(arq))\n"
        "    marca = Path(os.environ['MARCADOR'])\n"
        "    if not marca.exists():\n        marca.touch()\n        os._exit(77)\n"
        "    assert arq.read_bytes() == b'calculado'\n"
        "def test_c(tmp_path):\n"
        "    arq = tmp_path / 'recalculo.xlsx'\n"
        "    marca = Path(os.environ['MARCADOR']).with_suffix('.recalculo')\n"
        "    arq.write_bytes(b'parcial')\n"
        "    if not marca.exists():\n        marca.touch()\n        os._exit(78)\n"
        "    arq.write_bytes(b'calculado')\n"
        "    sys.audit('cl8us.homologacao.planilha_salva', str(arq))\n"
        "    assert arq.read_bytes() == b'calculado'\n")
    def git(*args):
        subprocess.run(["git", "-C", str(repo), *args], capture_output=True, check=True)
    def cli(*args):
        return subprocess.run([sys.executable, str(CLI), *args, "--raiz", str(repo)], cwd=repo,
                              capture_output=True, env=ambiente, text=True, encoding="utf-8", timeout=45)
    git("init", "-q")
    git("add", ".")
    git("-c", "user.name=Sintetico", "-c", "user.email=teste@localhost", "commit", "-qm", "base")
    resultado = cli("dirigidos", "--alvo", "tests/test_prova.py", "--python")
    assert resultado.returncode != 0, resultado.stdout
    banco, = estado.rglob("evidencias.sqlite3")
    def eventos():
        with sqlite3.connect(banco) as db:
            return [json.loads(row[0]) for row in db.execute("select dados from eventos order by id")]
    def contar(tipo, sufixo):
        return sum(e["evento"] == tipo and (e.get("teste") or "").endswith(sufixo) for e in eventos())
    assert contar("fim", "::test_a") == 1, resultado.stdout + resultado.stderr
    assert contar("calculo_salvo", "::test_b") == 1
    assert contar("fim", "::test_b") == 0
    # Enquanto B está incompleto, ambas as mudanças externas devem impedir qualquer retomada.
    for arquivo, original, modificado in (
        (template, template.read_bytes(), b"template diferente"),
        (metadados, metadados.read_bytes(), versao_inicial.replace("Version: 1.0", "Version: 2.0").encode()),
    ):
        arquivo.write_bytes(modificado)
        resultado = cli("continuar")
        assert resultado.returncode != 0 and "mudaram" in (resultado.stderr + resultado.stdout)
        assert contar("inicio", "::test_b") == 1
        arquivo.write_bytes(original)
    # A primeira retomada conclui B, mas C cai durante o recálculo, antes do sinal de salvamento.
    resultado = cli("continuar")
    assert resultado.returncode != 0
    assert contar("inicio", "::test_c") == 1
    assert contar("calculo_salvo", "::test_c") == contar("fim", "::test_c") == 0
    resultado = cli("continuar")
    assert resultado.returncode == 0, resultado.stdout + resultado.stderr
    assert contar("inicio", "::test_c") == 2
    assert contar("calculo_salvo", "::test_c") == contar("fim", "::test_c") == 1
    assert contar("inicio", "::test_a") == 1
    assert contar("inicio", "::test_b") == 2
    assert contar("fim", "::test_b") == 1
    git("-c", "user.name=Sintetico", "-c", "user.email=teste@localhost", "commit", "--allow-empty", "-qm", "outro SHA")
    assert cli("continuar").returncode != 0
    assert contar("inicio", "::test_a") == 1
    git("checkout", "-q", "--detach", "HEAD^")
    (pasta / "test_prova.py").write_text("def test_sem_prova(): pass")
    assert cli("continuar").returncode != 0
    git("restore", "tests/test_prova.py")
    with sqlite3.connect(banco) as db:
        db.execute("update eventos set hash='registro incompleto' where id=(select max(id) from eventos)")
    assert cli("continuar").returncode != 0

    # Novo plano dirigido, com uma falha de RAM transitória e uma asserção econômica definitiva.
    (pasta / "test_prova.py").write_text(
        "import os, pytest\nfrom pathlib import Path\n"
        "def test_memoria():\n    marca = Path(os.environ['MARCADOR']).with_suffix('.ram')\n"
        "    if not marca.exists():\n        marca.touch()\n        raise MemoryError()\n"
        "@pytest.fixture\ndef falha_na_limpeza():\n"
        "    yield\n    raise MemoryError('limpeza sem memoria')\n"
        "def test_valor(falha_na_limpeza): assert 700 == 701\n"
        "@pytest.fixture\ndef excel_nao_encerra():\n"
        "    yield\n    exc = RuntimeError('Quit simulado')\n"
        "    exc.cl8us_encerramento_excel = True\n    raise exc\n"
        "def test_encerramento(excel_nao_encerra): assert 7 * 100 == 700\n")
    resultado = cli("dirigidos", "--alvo", "tests/test_prova.py", "--python")
    assert resultado.returncode != 0
    banco = estado / (estado / "ATUAL").read_text().strip() / "evidencias.sqlite3"
    assert contar("inicio", "::test_memoria") == 2
    assert contar("inicio", "::test_valor") == 1
    assert contar("inicio", "::test_encerramento") == 1
    falhas = [(e["teste"].split("::")[-1], e["fase"], e["tipo"]) for e in eventos()
              if e["evento"] == "fase" and e["resultado"] == "failed"]
    assert falhas == [
        ("test_memoria", "call", "INFRAESTRUTURA"),
        ("test_valor", "call", "ECONOMICA"),
        ("test_valor", "teardown", "INFRAESTRUTURA"),
        ("test_encerramento", "teardown", "ENCERRAMENTO_EXCEL"),
    ]
    import csv
    with (banco.parent / "RESULTADOS.csv").open(encoding="utf-8-sig", newline="") as arquivo:
        linhas = {r["teste"].split("::")[-1]: r for r in csv.DictReader(arquivo, delimiter=";")}
    assert linhas["test_valor"]["classe"] == "ECONOMICA"
    assert "700" in linhas["test_valor"]["mensagem"] and "limpeza sem memoria" in linhas["test_valor"]["mensagem"]
    assert linhas["test_encerramento"]["resultado"] == "REPROVADO"


def test_falha_economica_persiste_quando_encerramento_tambem_falha(monkeypatch):
    monkeypatch.syspath_prepend(str(CLI.parent))
    import homologar
    from plugin_homologacao import classificar
    assert classificar(MemoryError(), "economia", "call") == "INFRAESTRUTURA"
    assert classificar(AssertionError("R$ 700"), "economia", "call") == "ECONOMICA"
    exc = RuntimeError("Quit")
    exc.cl8us_encerramento_excel = True
    assert classificar(exc, "economia", "teardown") == "ENCERRAMENTO_EXCEL"
    node = "teste"
    contexto = {"teste": node, "tentativa": "1"}
    fases = [
        dict(evento="inicio"),
        dict(evento="fase", fase="call", resultado="failed", tipo="ECONOMICA",
             duracao=0.5, mensagem="Divergência", xfail=False),
        dict(evento="fase", fase="teardown", resultado="failed", tipo="ENCERRAMENTO_EXCEL",
             duracao=0.1, mensagem="Quit", xfail=False),
        dict(evento="fim"),
    ]
    res = homologar.resultados({"catalogo": [node]}, enumerate({**contexto, **f} for f in fases))
    assert (res[node]["estado"], res[node]["tipo"]) == ("REPROVADO", "ECONOMICA")


def test_cenario_reabre_base_sem_herdar_c0(monkeypatch, tmp_path):
    from unittest.mock import MagicMock
    import test_continuidade_1244 as suite
    from tests import _excel_com
    from types import SimpleNamespace
    base = tmp_path / "base.xlsx"
    salvos = {base: {}}

    def abrir(app, caminho):
        celulas = {k: SimpleNamespace(Value2=v) for k, v in salvos[caminho].items()}
        def aba(nome):
            return SimpleNamespace(ProtectContents=False, Range=lambda endereco:
                celulas.setdefault((nome, endereco), SimpleNamespace(Value2=None)))
        livro = MagicMock()
        livro.Worksheets.side_effect = aba
        def salvar(destino):
            arquivo = Path(destino)
            salvos[arquivo] = {k: cel.Value2 for k, cel in celulas.items()}
            arquivo.write_bytes(b"snapshot sintetico")
        livro.SaveCopyAs.side_effect = salvar
        return livro

    monkeypatch.setattr(_excel_com, "com_abrir", abrir)
    monkeypatch.setattr(_excel_com, "com_metodo", lambda *args: None)
    monkeypatch.setattr(suite, "base", lambda n, g8: {})
    campo = ("itens_Consumidos", "E2")
    suite._calcular(MagicMock(), base, tmp_path, {"com": (1, 0, {campo: 800}), "vazio": (1, 0, {})})
    assert salvos[tmp_path / "com.xlsx"][campo] == 800
    assert campo not in salvos[tmp_path / "vazio.xlsx"]
    assert salvos[base] == {}
