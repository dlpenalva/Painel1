"""Jornal transacional do pytest. Todas as fases usam o mesmo ID de tentativa."""
from contextlib import closing, contextmanager
import hashlib
import inspect
import json
import os
from pathlib import Path
import sqlite3
import sys
import tempfile
import time

import pytest


def serializar(dados):
    return json.dumps(dados, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def digest(dados):
    return hashlib.sha256(serializar(dados).encode("utf-8")).hexdigest()


@contextmanager
def banco(pasta):
    # O context manager nativo da conexão apenas conclui a transação.
    with closing(sqlite3.connect(pasta / "evidencias.sqlite3", timeout=10)) as conexao:
        conexao.execute("PRAGMA synchronous=FULL")
        with conexao:
            yield conexao


def iniciar_banco(pasta):
    with banco(pasta) as db:
        db.execute("CREATE TABLE eventos (id INTEGER PRIMARY KEY, dados TEXT NOT NULL, hash TEXT NOT NULL)")
        db.execute("CREATE TABLE controle (ultimo INTEGER NOT NULL)")
        db.execute("INSERT INTO controle VALUES (0)")


def gravar(pasta, contexto, evento, **campos):
    dados = dict(contexto, evento=evento, hora=time.time(), **campos)
    with banco(pasta) as db:
        db.execute("BEGIN IMMEDIATE")
        ultimo, = db.execute("SELECT ultimo FROM controle").fetchone()
        numero = ultimo + 1
        db.execute("INSERT INTO eventos(id,dados,hash) VALUES (?,?,?)",
                   (numero, serializar(dados), digest([numero, dados])))
        db.execute("UPDATE controle SET ultimo=?", (numero,))


def eventos(pasta, meta, depois=0):
    with banco(pasta) as db:
        # O leitor enxerga o contador e o intervalo no mesmo snapshot, inclusive com pytest ativo.
        db.execute("BEGIN")
        contadores = db.execute("SELECT ultimo FROM controle").fetchall()
        registros = db.execute("SELECT id,dados,hash FROM eventos WHERE id>? ORDER BY id", (depois,)).fetchall()
        if contadores != [(depois + len(registros),)]:
            raise ValueError(f"Jornal incompleto em {pasta}")
    saida = []
    for esperado, (numero, bruto, assinatura) in enumerate(registros, depois + 1):
        dados = json.loads(bruto)
        if numero != esperado or digest([numero, dados]) != assinatura or any(dados.get(k) != meta[k] for k in ("execucao","identidade","sha","cl8us","coleta")):
            raise ValueError(f"Evidência inválida na linha {numero} de {pasta}")
        saida.append((numero, dados))
    return saida


def classificar(exc, etapa, fase):
    """Só falhas explícitas de memória/SO ou RPC ocupado são elegíveis a repetição."""
    if getattr(exc, "cl8us_encerramento_excel", False):
        return "ENCERRAMENTO_EXCEL"
    if isinstance(exc, (AssertionError, pytest.fail.Exception)):
        if etapa == "economia":
            return "ECONOMICA"
        if "estrutur" in etapa.lower():
            return "ESTRUTURAL"
        return "INTEGRACAO" if etapa == "integracao" else "FUNCIONAL"
    if isinstance(exc, MemoryError) or getattr(exc, "winerror", None) in (8, 14, 1455):
        return "INFRAESTRUTURA"
    if type(exc).__name__ == "com_error":
        codigo = getattr(exc, "hresult", None)
        if codigo in (-2147418111, -2147417846):
            return "INFRAESTRUTURA"
        return "INTEGRACAO"
    if isinstance(exc, (pytest.UsageError, pytest.FixtureLookupError)):
        return "PROPRIO_TESTE"
    if isinstance(exc, (ModuleNotFoundError, ImportError)):
        return "INTEGRACAO"
    return "INDETERMINADA"


SINAIS = {
    "excel": ("RUN_EXCEL_INTEGRATION", "RUN_AUDITORIA_EXCEL", "win32com", "excel_privado", "excel nativo", "excel com"),
    "libreoffice": ("RUN_AUDITORIA_LO", "soffice", "libreoffice", "import uno", "not _lo"),
    "externa": ("golden", "arquivo_real", "arquivo real", "exemplo_real", "sgs/bcb", "serie ist", "word.application", "fitz"),
}


def perfil(item):
    """Dependências declaradas no teste, nas marcas e nas fixtures. Consulta estática: nada é executado."""
    funcoes = [item.function] + [d.func for nome in item.fixturenames
                                 for d in (item._fixtureinfo.name2fixturedefs.get(nome) or ())]
    textos = [" ".join(map(str, (*m.args, *m.kwargs.values()))) for m in item.iter_markers("skipif")]
    for funcao in funcoes:
        try:
            textos.append(inspect.getsource(funcao))
        except (OSError, TypeError):
            pass
    texto = "\n".join(textos).lower()
    return sorted(nome for nome, sinais in SINAIS.items() if any(s.lower() in texto for s in sinais))


class Jornal:
    def __init__(self, config):
        self.config = config
        self.pasta = Path(os.environ["HOMOLOGACAO_PASTA"])
        self.contexto = json.loads(os.environ["HOMOLOGACAO_CONTEXTO"])
        self.selecao = json.loads(Path(os.environ["HOMOLOGACAO_SELECAO"]).read_text(encoding="utf-8"))
        self.atual = None
        self.coletores_omitidos = []

    def registrar(self, evento, **campos):
        gravar(self.pasta, self.contexto, evento, **campos)

    def pytest_collectreport(self, report):
        if report.skipped or report.failed:
            self.coletores_omitidos.append(report.nodeid)

    def pytest_collection_finish(self, session):
        if self.coletores_omitidos:
            raise pytest.UsageError(f"Coleta incompleta: {self.coletores_omitidos}")
        if session.config.option.collectonly:
            itens = {item.nodeid: str(item.path.resolve()) for item in session.items}
            if not itens or len(itens) != len(session.items):
                raise pytest.UsageError("Catálogo vazio ou com IDs repetidos")
            self.registrar("catalogo", itens=itens, perfis={item.nodeid: perfil(item) for item in session.items})
        elif set(self.selecao) != {item.nodeid for item in session.items}:
            raise pytest.UsageError("Seleção coletada diverge do plano persistido")

    @pytest.hookimpl(trylast=True)
    def pytest_collection_modifyitems(self, config, items):
        if config.option.collectonly:
            return
        fora = [item for item in items if item.nodeid not in self.selecao]
        config.hook.pytest_deselected(items=fora)
        items[:] = [item for item in items if item.nodeid in self.selecao]

    @pytest.hookimpl(tryfirst=True)
    def pytest_runtest_protocol(self, item, nextitem):
        self._verificar_recursos()
        self.atual = item.nodeid

    def _verificar_recursos(self):
        from ambiente import memoria, motivo_memoria
        memoria_baixa = motivo_memoria(memoria(os.getpid()))
        if memoria_baixa or (self.pasta / "MEMORIA").exists():
            self.registrar("pausa_memoria", motivo=memoria_baixa or "Pressão de memória no supervisor")
            pytest.exit("Pressão de memória", returncode=2)
        if (self.pasta / "PARAR").exists():
            self.registrar("pausa", motivo="Parada solicitada")
            pytest.exit("Parada solicitada", returncode=2)

    def pytest_runtest_logstart(self, nodeid, location):
        self.registrar("inicio", teste=nodeid)

    @pytest.hookimpl(hookwrapper=True)
    def pytest_runtest_makereport(self, item, call):
        report = (yield).get_result()
        if report.failed and call.excinfo:
            from selecao import etapa
            tipo = classificar(call.excinfo.value, etapa(item.nodeid, Path(os.environ["HOMOLOGACAO_RAIZ"])), report.when)
            report.user_properties.append(("homologacao_falha", tipo))

    def pytest_runtest_logreport(self, report):
        self.registrar("fase", teste=report.nodeid, fase=report.when, resultado=report.outcome,
                       tipo=dict(report.user_properties).get("homologacao_falha", "INDETERMINADA"),
                       duracao=report.duration, mensagem=str(report.longrepr or ""),
                       xfail=hasattr(report, "wasxfail"))

    def pytest_runtest_logfinish(self, nodeid, location):
        self.registrar("fim", teste=nodeid)
        self.atual = None


def pytest_configure(config):
    from homologar import trava
    jornal = Jornal(config)
    lock = trava(jornal.pasta / "worker.lock")
    lock.__enter__()
    config.add_cleanup(lambda: lock.__exit__(None, None, None))
    if not config.option.collectonly and os.environ.get("RUN_EXCEL_INTEGRATION") == "1":
        office = trava(Path(tempfile.gettempdir()) / "Cl8us-homologacao-office-worker.lock")
        office.__enter__()
        config.add_cleanup(lambda: office.__exit__(None, None, None))
    config.pluginmanager.register(jornal)
    # A coleta só importa os módulos. A interceptação ocorre antes de importar testes.
    ativo = True
    def desativar():
        nonlocal ativo
        ativo = False
    config.add_cleanup(desativar)
    def calculo(evento, dados):
        if not ativo:
            return
        if evento == "cl8us.homologacao.antes_cenario":
            jornal._verificar_recursos()
        elif evento == "cl8us.homologacao.tempo":
            cenario, fase, duracao = dados
            jornal.registrar("tempo_excel", teste=jornal.atual, cenario=cenario, fase=fase, duracao=duracao)
        elif evento == "cl8us.homologacao.planilha_salva":
            caminho = Path(dados[0])
            with caminho.open("rb") as arq:
                assinatura = hashlib.file_digest(arq, "sha256").hexdigest()
            jornal.registrar("calculo_salvo", teste=jornal.atual, caminho=str(caminho), sha256=assinatura)
    sys.addaudithook(calculo)
    try:
        import win32com.client as cliente
        import win32process
    except ImportError:
        return
    _proteger_com(cliente, win32process, config, jornal)


def _proteger_com(cliente, win32process, config, jornal):
    def instalar(objeto, nome, substituto):
        anterior = getattr(objeto, nome)
        setattr(objeto, nome, substituto)
        config.add_cleanup(lambda: setattr(objeto, nome, anterior))

    original = cliente.DispatchEx
    def excel(nome):
        return isinstance(nome, str) and (nome.lower().startswith("excel.") or
            nome.strip("{}").lower() == "00024500-0000-0000-c000-000000000046")

    def registrado(dispatch, *args, **kwargs):
        if excel(dispatch) and (config.option.collectonly or os.environ.get("RUN_EXCEL_INTEGRATION") != "1"):
            raise RuntimeError("Instância Excel solicitada durante coleta ou no perfil Python")
        app = original(dispatch, *args, **kwargs)
        if excel(dispatch):
            try:
                pid = win32process.GetWindowThreadProcessId(int(app.Hwnd))[1]
                if not pid:
                    raise RuntimeError("Excel privado sem PID")
                jornal.registrar("excel", teste=jornal.atual, pid=pid)
            except BaseException:
                # O chamador ainda não recebeu este objeto criado com DispatchEx.
                try:
                    app.Quit()
                except Exception:
                    pass
                raise
        return app

    def proteger(funcao):
        def chamada(*args, **kwargs):
            dispatch = args[0] if args else kwargs.get("dispatch", kwargs.get("prog_id"))
            if excel(dispatch):
                raise RuntimeError("Homologação requer instância Excel privada (DispatchEx).")
            return funcao(*args, **kwargs)
        return chamada

    def anexacao_proibida(*args, **kwargs):
        raise RuntimeError("A homologação não pode se anexar a uma sessão COM ou documento existente.")

    instalar(cliente, "Dispatch", proteger(cliente.Dispatch))
    instalar(cliente.gencache, "EnsureDispatch", proteger(cliente.gencache.EnsureDispatch))
    instalar(cliente, "GetObject", anexacao_proibida)
    instalar(cliente, "GetActiveObject", anexacao_proibida)
    instalar(cliente, "DispatchEx", registrado)
