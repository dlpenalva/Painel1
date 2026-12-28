"""Infraestrutura única dos casos nativos do Excel (Windows + pywin32).

Nada aqui é importado pelo produto: o Cl8us gera e lê XLSX com openpyxl e
nunca automatiza o Excel. Este módulo existe só para os testes opt-in
(RUN_EXCEL_INTEGRATION=1) e não importa nada de COM no import.

Por que existe (diagnóstico 12.34, avisos 0x80010001 e 0x80010108):

* 0x80010001 RPC_E_CALL_REJECTED — o Excel é um servidor COM de apartamento
  único. Enquanto abre, calcula ou salva, o filtro de mensagens DELE responde
  "tente mais tarde" (SERVERCALL_RETRYLATER). Sem um IMessageFilter registrado
  no cliente, o COM converte isso imediatamente em 0x80010001. A chamada
  rejeitada NÃO chegou a ser executada no Excel, então repeti-la é seguro.
  O tratamento correto, documentado pela Microsoft, é o cliente registrar um
  IMessageFilter cujo RetryRejectedCall peça nova tentativa. O pywin32 não
  expõe IMessageFilter nem CoRegisterMessageFilter, por isso o filtro abaixo é
  montado com ctypes puro (sem dependência nova). Ele vale para TODAS as
  chamadas do thread, inclusive as diretas (``ws.Range("A1").Value = 1``),
  que antes não tinham proteção alguma.
* 0x80010108 RPC_E_DISCONNECTED — só é aceitável como resposta do próprio
  ``Quit``: o Excel encerra e derruba o canal antes de a resposta voltar. A
  sessão só aceita esse código ali, e somente se nenhum livro estiver aberto e
  o processo privado terminar de fato. Em qualquer outro ponto é falha.
  Na rodada Windows de 11/12/2026 o Quit respondeu OK em todas as sessões; as
  linhas "Windows fatal exception: code 0x80010108" vinham do faulthandler do
  pytest registrando uma exceção estruturada já tratada pelo Windows na
  liberação final do proxy (ver _soltar_proxy_apos_quit).

Regras: o Excel pertence só à sessão (DispatchEx privado); nunca encerra Excel
do usuário; nenhuma exceção é engolida — erros de limpeza durante uma falha
anterior viram nota anexada à exceção original.
"""
from __future__ import annotations

import ctypes
import gc
import sys
import threading
from contextlib import contextmanager
from pathlib import Path

RPC_E_CALL_REJECTED = -2147418111          # 0x80010001
RPC_E_SERVERCALL_RETRYLATER = -2147417846  # 0x8001010A
RPC_E_DISCONNECTED = -2147417848           # 0x80010108

# Compatibilidade com quem importava os nomes antigos.
_REJEITADAS = {RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER}
_DESCONECTADO = RPC_E_DISCONNECTED

SERVERCALL_ISHANDLED = 0
SERVERCALL_REJECTED = 1
SERVERCALL_RETRYLATER = 2
PENDINGMSG_WAITDEFPROCESS = 2
CANCELAR = 0xFFFFFFFF  # (DWORD)-1: desiste e devolve o erro ao chamador

ESPERA_ENTRE_TENTATIVAS_MS = 100
PRAZO_REJEICAO_MS = 120_000
PRAZO_ENCERRAMENTO_S = 30

S_OK = 0
E_NOINTERFACE = -2147467262  # 0x80004002


def _codigo(exc):
    v = getattr(exc, "hresult", None)
    return v if v is not None else exc.args[0] if exc.args else None


def _hex(codigo) -> str:
    return f"0x{codigo & 0xFFFFFFFF:08X}" if isinstance(codigo, int) else str(codigo)


# ---------------------------------------------------------------------------
# IMessageFilter em ctypes
# ---------------------------------------------------------------------------

def politica_rejeicao(tipo: int, decorrido_ms: int, prazo_ms: int = PRAZO_REJEICAO_MS) -> int:
    """Valor de retorno de IMessageFilter::RetryRejectedCall.

    Repete só "tente mais tarde" (o Excel ocupado) e só até o prazo. Rejeição
    definitiva (SERVERCALL_REJECTED) ou prazo vencido devolvem o erro ao teste.
    """
    if tipo == SERVERCALL_RETRYLATER and decorrido_ms < prazo_ms:
        return ESPERA_ENTRE_TENTATIVAS_MS
    return CANCELAR


class _GUID(ctypes.Structure):
    _fields_ = [("Data1", ctypes.c_uint32), ("Data2", ctypes.c_uint16),
                ("Data3", ctypes.c_uint16), ("Data4", ctypes.c_ubyte * 8)]

    @classmethod
    def de_texto(cls, texto: str) -> "_GUID":
        h = texto.strip("{}").replace("-", "")
        return cls(int(h[0:8], 16), int(h[8:12], 16), int(h[12:16], 16),
                   (ctypes.c_ubyte * 8)(*bytes.fromhex(h[16:32])))

    def chave(self) -> bytes:
        return bytes(self)


IID_IUNKNOWN = _GUID.de_texto("00000000-0000-0000-C000-000000000046")
IID_IMESSAGEFILTER = _GUID.de_texto("00000016-0000-0000-C000-000000000046")

_FUNCTYPE = getattr(ctypes, "WINFUNCTYPE", ctypes.CFUNCTYPE)  # x64: mesma ABI
_DWORD = ctypes.c_uint32
_QI = _FUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.POINTER(_GUID),
                ctypes.POINTER(ctypes.c_void_p))
_REF = _FUNCTYPE(ctypes.c_ulong, ctypes.c_void_p)
_HANDLE_IN = _FUNCTYPE(_DWORD, ctypes.c_void_p, _DWORD, ctypes.c_void_p, _DWORD, ctypes.c_void_p)
_RETRY = _FUNCTYPE(_DWORD, ctypes.c_void_p, ctypes.c_void_p, _DWORD, _DWORD)
_PENDING = _FUNCTYPE(_DWORD, ctypes.c_void_p, ctypes.c_void_p, _DWORD, _DWORD)


class _VTabela(ctypes.Structure):
    _fields_ = [("QueryInterface", _QI), ("AddRef", _REF), ("Release", _REF),
                ("HandleInComingCall", _HANDLE_IN), ("RetryRejectedCall", _RETRY),
                ("MessagePending", _PENDING)]


class _ObjetoCOM(ctypes.Structure):
    _fields_ = [("lpVtbl", ctypes.POINTER(_VTabela))]


class FiltroMensagens:
    """IMessageFilter do cliente, registrado só durante a sessão do Excel."""

    def __init__(self, ole32=None, prazo_ms: int = PRAZO_REJEICAO_MS):
        self._ole32 = ole32
        self.prazo_ms = prazo_ms
        self.refs = 0
        self.repeticoes = 0          # pedidos de nova tentativa concedidos
        self.cancelamentos = 0       # rejeições devolvidas ao chamador
        self.maior_espera_ms = 0
        self.erros_callback: list[BaseException] = []
        self._anterior = ctypes.c_void_p()
        self._registrado = False
        self._vtabela = _VTabela(_QI(self._query_interface), _REF(self._add_ref),
                                 _REF(self._release), _HANDLE_IN(self._handle_incoming),
                                 _RETRY(self._retry_rejected), _PENDING(self._message_pending))
        self._objeto = _ObjetoCOM(ctypes.pointer(self._vtabela))

    @property
    def endereco(self) -> int:
        return ctypes.addressof(self._objeto)

    # -- IUnknown ---------------------------------------------------------
    def _query_interface(self, this, riid, ppv):
        try:
            if riid[0].chave() in (IID_IUNKNOWN.chave(), IID_IMESSAGEFILTER.chave()):
                ppv[0] = self.endereco
                self.refs += 1
                return S_OK
            ppv[0] = None
            return E_NOINTERFACE
        except BaseException as exc:  # nunca deixa exceção atravessar o COM
            self.erros_callback.append(exc)
            return E_NOINTERFACE

    def _add_ref(self, this):
        self.refs += 1
        return self.refs

    def _release(self, this):
        self.refs -= 1
        return max(self.refs, 0)

    # -- IMessageFilter ---------------------------------------------------
    def _handle_incoming(self, this, tipo, tarefa, ticks, info):
        return SERVERCALL_ISHANDLED  # o teste não é servidor de ninguém

    def _retry_rejected(self, this, tarefa, ticks, tipo):
        try:
            resposta = politica_rejeicao(int(tipo), int(ticks), self.prazo_ms)
            if resposta == CANCELAR:
                self.cancelamentos += 1
            else:
                self.repeticoes += 1
                self.maior_espera_ms = max(self.maior_espera_ms, int(ticks))
            return resposta
        except BaseException as exc:
            self.erros_callback.append(exc)
            return CANCELAR  # na dúvida, devolve o erro; nunca repete às cegas

    def _message_pending(self, this, tarefa, ticks, tipo):
        return PENDINGMSG_WAITDEFPROCESS

    # -- registro ---------------------------------------------------------
    def _api(self):
        if self._ole32 is None:
            self._ole32 = ctypes.OleDLL("ole32")  # OleDLL levanta OSError em HRESULT de falha
            fn = self._ole32.CoRegisterMessageFilter
            fn.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p)]
            fn.restype = ctypes.c_long
        return self._ole32

    def registrar(self) -> None:
        self._api().CoRegisterMessageFilter(self.endereco, ctypes.byref(self._anterior))
        self._registrado = True

    def revogar(self) -> None:
        if not self._registrado:
            return
        devolvido = ctypes.c_void_p()
        self._api().CoRegisterMessageFilter(self._anterior.value, ctypes.byref(devolvido))
        self._registrado = False
        if devolvido.value != self.endereco:
            raise RuntimeError("Outro filtro COM foi registrado durante a sessão do Excel.")
        self._release(None)  # referência do parâmetro de saída
        _liberar(self._anterior.value)  # referência que o COM nos devolveu ao registrar
        self._anterior = ctypes.c_void_p()


def _liberar(ponteiro) -> None:
    if not ponteiro:
        return
    vtabela = ctypes.cast(ponteiro, ctypes.POINTER(ctypes.POINTER(_VTabela)))[0]
    vtabela[0].Release(ponteiro)


# ---------------------------------------------------------------------------
# Chamadas IDispatch explícitas (corrige DISP_E_MEMBERNOTFOUND da V6)
# ---------------------------------------------------------------------------

_ESTADO_THREAD = threading.local()  # sessões e filtro COM são por thread (apartamento STA)


def _sessoes_nesta_thread() -> int:
    return getattr(_ESTADO_THREAD, "sessoes", 0)


def _entrar_sessao() -> None:
    _ESTADO_THREAD.sessoes = _sessoes_nesta_thread() + 1


def _sair_sessao() -> None:
    _ESTADO_THREAD.sessoes = max(_sessoes_nesta_thread() - 1, 0)


def _exigir_sessao() -> None:
    if _sessoes_nesta_thread() <= 0:
        raise RuntimeError(
            "Chamada COM fora de excel_privado() nesta thread: sem o filtro de mensagens "
            "(que é por thread) o Excel ocupado devolveria 0x80010001.")


def _invoke_method(obj, name, *args, result=False):
    """Chamada explicita IDispatch; evita inferencia incorreta de propriedade."""
    import pythoncom
    raw = obj._oleobj_
    dispid = raw.GetIDsOfNames(0, name)
    return raw.Invoke(dispid, 0, pythoncom.DISPATCH_METHOD, result, *args)


def com_metodo(obj, nome, *args):
    _exigir_sessao()
    return _invoke_method(obj, nome, *args)


def com_abrir(excel, caminho):
    import win32com.client
    _exigir_sessao()
    return win32com.client.Dispatch(
        _invoke_method(excel.Workbooks, "Open", str(caminho), 0, False, result=True))


def com_range(aba, endereco):
    import pythoncom
    import win32com.client
    _exigir_sessao()
    raw = aba._oleobj_
    return win32com.client.Dispatch(raw.Invoke(
        raw.GetIDsOfNames(0, "Range"), 0, pythoncom.DISPATCH_PROPERTYGET, True, endereco))


# ---------------------------------------------------------------------------
# Sessão única: abertura, encerramento e prova de saída do processo
# ---------------------------------------------------------------------------

class SessaoExcel:
    """Estado de uma instância privada. ``app`` só vale dentro do ``with``."""

    def __init__(self):
        self.app = None
        self.pid = None
        self.filtro: FiltroMensagens | None = None
        self.eventos: list[str] = []

    def resumo(self) -> str:
        f = self.filtro
        return (f"pid={self.pid} repeticoes_filtro={f.repeticoes if f else 0} "
                f"cancelamentos={f.cancelamentos if f else 0} "
                f"maior_espera_ms={f.maior_espera_ms if f else 0} "
                f"eventos={';'.join(self.eventos) or '-'}")


def _anotar(exc: BaseException, texto: str) -> None:
    if hasattr(exc, "add_note"):
        exc.add_note(texto)


def _limpar(pendentes: list, acao) -> None:
    """Executa um passo de limpeza sem deixar uma falha interromper os seguintes."""
    try:
        acao()
    except BaseException as exc:  # inclusive KeyboardInterrupt: relatado no fim
        pendentes.append(exc)


@contextmanager
def excel_privado(*, automation_security=None, prazo_encerramento_s=PRAZO_ENCERRAMENTO_S,
                  filtro: FiltroMensagens | None = None):
    """Abre um Excel privado com filtro de mensagens e garante seu encerramento.

    Mantenha Workbooks/Worksheets/Range dentro de uma função chamada no bloco
    ``with`` (ou zere-os): referências vivas impedem o Excel de terminar.

    Garantias: (1) todos os passos de limpeza rodam, mesmo se um falhar;
    (2) a exceção original do teste nunca é substituída (falhas de limpeza viram
    notas nela); (3) sem exceção original, a primeira falha de limpeza sobe com
    as demais em notas; (4) o processo privado sempre termina: se não sair após
    o Quit, é encerrado por TerminateProcess (só ele, pelo handle da sessão).
    """
    import pythoncom
    import win32api
    import win32com.client
    import win32event
    import win32process

    sessao = SessaoExcel()
    sessao.filtro = filtro or FiltroMensagens()
    estado = {"handle": None, "original": None}
    pendentes: list[BaseException] = []
    pythoncom.CoInitialize()
    try:
        sessao.filtro.registrar()
        _entrar_sessao()
        try:
            app = win32com.client.DispatchEx("Excel.Application")
            sessao.app = app
            _, sessao.pid = win32process.GetWindowThreadProcessId(app.Hwnd)
            estado["handle"] = win32api.OpenProcess(0x00100000 | 0x0001, False, sessao.pid)  # SYNCHRONIZE|TERMINATE
            app.Visible = False
            app.DisplayAlerts = False
            if automation_security is not None:
                app.AutomationSecurity = automation_security
            app = None
            yield sessao
        except BaseException as exc:
            estado["original"] = exc
            raise
        finally:
            _sair_sessao()
            _limpar(pendentes, lambda: _encerrar(
                sessao, estado["handle"], prazo_encerramento_s, win32event, win32api,
                falha_original=estado["original"] is not None))
    except BaseException as exc:
        if estado["original"] is None:
            estado["original"] = exc
        raise
    finally:
        if estado["handle"] is not None:
            _limpar(pendentes, lambda: win32api.CloseHandle(estado["handle"]))
        _limpar(pendentes, sessao.filtro.revogar)
        _limpar(pendentes, gc.collect)
        _limpar(pendentes, pythoncom.CoUninitialize)
        erros_filtro = sessao.filtro.erros_callback
        if erros_filtro:
            pendentes.append(RuntimeError(
                f"Falha dentro do filtro de mensagens COM: {erros_filtro[0]!r}"))
        original = estado["original"]
        if original is not None:
            for falha in pendentes:
                _anotar(original, f"Limpeza COM também falhou: {falha!r}")
            _anotar(original, f"Sessão Excel: {sessao.resumo()}")
        else:
            imprimir_resumo(sessao)
            if pendentes:
                principal = pendentes[0]
                for falha in pendentes[1:]:
                    _anotar(principal, f"Outra falha de limpeza COM: {falha!r}")
                _anotar(principal, f"Sessão Excel: {sessao.resumo()}")
                principal.cl8us_encerramento_excel = True
                raise principal


def _encerrar(sessao, handle, prazo_s, win32event, win32api, *, falha_original):
    """Fecha livros, Quit, solta o proxy e prova (ou força) o fim do processo.

    Cada etapa é isolada: uma falha não impede as seguintes, sobretudo a espera
    e o TerminateProcess do processo privado. A primeira falha sobe no fim.
    """
    erros: list[BaseException] = []
    app, sessao.app = sessao.app, None
    abertos = 0
    if app is not None:
        try:
            abertos = int(app.Workbooks.Count)
            while int(app.Workbooks.Count):
                _invoke_method(app.Workbooks.Item(1), "Close", False)
            if abertos:
                sessao.eventos.append(f"livros_fechados_sem_salvar={abertos}")
        except BaseException as exc:
            erros.append(exc)
            sessao.eventos.append("falha_ao_fechar_livros")
        try:
            gc.collect()  # solta proxies já abandonados antes do Quit
            _invoke_method(app, "Quit")
            sessao.eventos.append("quit_ok")
        except BaseException as exc:
            if _codigo(exc) == RPC_E_DISCONNECTED and handle is not None:
                # Resposta perdida porque o Excel já saiu: só vale com a saída provada abaixo.
                sessao.eventos.append("quit_respondeu_0x80010108")
            else:
                erros.append(exc)
                sessao.eventos.append("falha_no_quit")
        caixa = [app]
        app = None
        try:
            _soltar_proxy_apos_quit(caixa)
        except BaseException as exc:
            erros.append(exc)
    if handle is None:
        if sessao.pid is not None or erros:
            erros.append(RuntimeError(
                f"Sem handle do processo privado do Excel (pid {sessao.pid}); "
                "não é possível provar nem forçar o encerramento."))
    else:
        problema = falha_original or bool(erros)
        espera_s = min(prazo_s, 10) if problema else prazo_s
        if win32event.WaitForSingleObject(handle, int(espera_s * 1000)) == 0:
            sessao.eventos.append("processo_encerrado")
        else:
            win32api.TerminateProcess(handle, 1)
            sessao.eventos.append("processo_privado_terminado")
            if win32event.WaitForSingleObject(handle, 10_000) != 0:
                erros.append(RuntimeError(
                    f"Excel privado (pid {sessao.pid}) não terminou nem após TerminateProcess."))
            elif not problema:
                erros.append(RuntimeError(
                    f"Excel privado (pid {sessao.pid}) não encerrou em {prazo_s}s após Quit "
                    "e foi terminado: há referências COM vivas fora da função de trabalho."))
    if abertos and not falha_original and not erros:
        erros.append(RuntimeError(f"{abertos} livro(s) ficaram abertos ao fim do teste; "
                                  "foram fechados sem salvar."))
    if erros:
        principal = erros[0]
        for outro in erros[1:]:
            _anotar(principal, f"Outra falha no encerramento: {outro!r}")
        raise principal


def _soltar_proxy_apos_quit(caixa: list) -> None:
    """Solta a última referência ao Excel depois do Quit.

    Diagnóstico da rodada Windows (11/12/2026): depois do Quit o Excel já
    desconectou seus objetos. A liberação final do proxy faz o runtime RPC do
    Windows levantar internamente uma exceção estruturada 0x80010108 e tratá-la
    ali mesmo (nada chega ao Python; o teste segue e o processo encerra). O
    faulthandler, que o pytest liga por padrão, imprime TODA exceção estruturada
    com o bit de erro, mesmo as tratadas, como "Windows fatal exception".
    O faulthandler fica desligado só durante esta liberação e é religado em
    seguida; exceções Python continuam subindo normalmente e uma queda real do
    processo continua visível pelo código de saída.
    """
    import faulthandler

    ativo = faulthandler.is_enabled()
    if ativo:
        faulthandler.disable()
    try:
        caixa.clear()  # única referência restante ao proxy do Excel
        gc.collect()
    finally:
        if ativo:
            faulthandler.enable(file=sys.__stderr__ or sys.stderr, all_threads=True)


def recalcular(caminho: Path) -> None:
    """Abre, recalcula integralmente, salva com confirmação e fecha."""
    caminho = Path(caminho).resolve()
    with excel_privado() as sessao:
        _recalcular_e_salvar(sessao.app, caminho)


def _recalcular_e_salvar(excel, caminho: Path) -> None:
    pasta = com_abrir(excel, caminho)
    com_metodo(excel, "CalculateFullRebuild")
    com_metodo(pasta, "Save")
    if not pasta.Saved or not caminho.is_file():
        raise RuntimeError("Excel não confirmou o salvamento.")
    sys.audit("cl8us.homologacao.planilha_salva", str(caminho))
    com_metodo(pasta, "Close", False)


def imprimir_resumo(sessao: SessaoExcel) -> None:
    """Linha de evidência para o log da homologação Windows."""
    print(f"[excel_com] {sessao.resumo()}", file=sys.stderr)


__all__ = [
    "FiltroMensagens", "SessaoExcel", "excel_privado", "com_metodo", "com_abrir",
    "com_range", "recalcular", "politica_rejeicao", "imprimir_resumo",
    "RPC_E_CALL_REJECTED", "RPC_E_DISCONNECTED", "RPC_E_SERVERCALL_RETRYLATER",
]
