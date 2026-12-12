"""Prova, sem Excel, da infraestrutura COM de tests/_excel_com.py.

Roda em qualquer sistema (CI Linux incluso). Cobre:
* a política do IMessageFilter (só repete "tente mais tarde", com prazo);
* a vtable ctypes do filtro chamada como o COM chamaria (ponteiro cru);
* o ciclo de vida de excel_privado() com módulos pywin32 falsos: aceita
  0x80010108 só no Quit e só com o processo encerrado; nunca engole erro.
"""
from __future__ import annotations

import ctypes
import re
import sys
import threading
import types
from pathlib import Path

import pytest

from tests import _excel_com as xc

RAIZ = Path(__file__).resolve().parent


# --------------------------------------------------------------------------
# COM falso: ole32 + pywin32
# --------------------------------------------------------------------------

def _vt(ptr):
    return ctypes.cast(ptr, ctypes.POINTER(ctypes.POINTER(xc._VTabela)))[0][0]


class Ole32Falso:
    """Simula CoRegisterMessageFilter chamando o filtro pelo ponteiro cru."""

    def __init__(self):
        self.atual = None

    def CoRegisterMessageFilter(self, novo, saida):
        saida._obj.value = self.atual  # devolve o anterior (referência transferida)
        if novo:
            ppv = ctypes.c_void_p()
            hr = _vt(novo).QueryInterface(novo, ctypes.byref(xc.IID_IMESSAGEFILTER), ctypes.byref(ppv))
            assert hr == xc.S_OK and ppv.value == novo
        self.atual = novo or None
        return 0

    def rejeitar(self, tipo, ticks):
        return _vt(self.atual).RetryRejectedCall(self.atual, None, ticks, tipo)


class ErroCOM(Exception):
    def __init__(self, hresult):
        super().__init__(hresult, "erro COM simulado", None, None)
        self.hresult = hresult


class _OleObj:
    def __init__(self, dono):
        self.dono = dono

    def GetIDsOfNames(self, lcid, nome):
        return nome

    def Invoke(self, dispid, lcid, flags, result, *args):
        return getattr(self.dono, "com_" + dispid)(*args)


class Processo:
    def __init__(self):
        self.vivo = True
        self.terminado = False
        self.prende_apos_quit = False
        self.count_falha = False


class LivroFalso:
    def __init__(self, app, caminho):
        self.app, self.caminho, self.Saved = app, Path(caminho), False
        self._oleobj_ = _OleObj(self)

    def com_Save(self):
        self.caminho.write_bytes(b"salvo")
        self.Saved = True

    def com_Close(self, salvar):
        self.app.livros.remove(self)


class LivrosFalsos:
    def __init__(self, app):
        self.app = app
        self._oleobj_ = _OleObj(self)

    @property
    def Count(self):
        if self.app.processo.count_falha:
            raise ErroCOM(-2147023174)  # RPC_S_SERVER_UNAVAILABLE
        return len(self.app.livros)

    def Item(self, i):
        return self.app.livros[i - 1]

    def com_Open(self, caminho, links, somente_leitura):
        livro = LivroFalso(self.app, caminho)
        self.app.livros.append(livro)
        return livro


class ExcelFalso:
    Hwnd = 4242

    def __init__(self, processo, erro_quit=None):
        self.processo, self.erro_quit = processo, erro_quit
        self.livros = []
        self.quits = 0
        self.Workbooks = LivrosFalsos(self)
        self._oleobj_ = _OleObj(self)

    def com_CalculateFullRebuild(self):
        return None

    def com_Quit(self):
        self.quits += 1
        if not self.processo.prende_apos_quit:
            self.processo.vivo = False
        if self.erro_quit is not None:
            raise ErroCOM(self.erro_quit)


@pytest.fixture
def com_falso(monkeypatch):
    estado = types.SimpleNamespace(processo=Processo(), erro_quit=None, app=None,
                                   co_init=0, co_uninit=0, ole32=Ole32Falso())

    def dispatch_ex(progid):
        assert progid == "Excel.Application"
        estado.app = ExcelFalso(estado.processo, estado.erro_quit)
        return estado.app

    pythoncom = types.ModuleType("pythoncom")
    pythoncom.DISPATCH_METHOD, pythoncom.DISPATCH_PROPERTYGET = 1, 2
    pythoncom.CoInitialize = lambda: setattr(estado, "co_init", estado.co_init + 1)
    pythoncom.CoUninitialize = lambda: setattr(estado, "co_uninit", estado.co_uninit + 1)
    win32com = types.ModuleType("win32com")
    client = types.ModuleType("win32com.client")
    client.DispatchEx = dispatch_ex
    client.Dispatch = lambda obj: obj
    win32com.client = client
    win32api = types.ModuleType("win32api")
    win32api.OpenProcess = lambda acesso, herda, pid: ("handle", pid)
    win32api.CloseHandle = lambda h: None

    def terminar(handle, codigo):
        estado.processo.vivo = False
        estado.processo.terminado = True
    win32api.TerminateProcess = terminar
    win32event = types.ModuleType("win32event")
    win32event.WaitForSingleObject = lambda h, ms: 258 if estado.processo.vivo else 0
    win32process = types.ModuleType("win32process")
    win32process.GetWindowThreadProcessId = lambda hwnd: (1, 777)
    for nome, mod in {"pythoncom": pythoncom, "win32com": win32com, "win32com.client": client,
                      "win32api": win32api, "win32event": win32event,
                      "win32process": win32process}.items():
        monkeypatch.setitem(sys.modules, nome, mod)
    classe = xc.FiltroMensagens
    estado.filtro = lambda: classe(ole32=estado.ole32)
    return estado


def _sessao(estado, **kw):
    return xc.excel_privado(filtro=estado.filtro(), prazo_encerramento_s=0.01, **kw)


# --------------------------------------------------------------------------
# Política e vtable do IMessageFilter
# --------------------------------------------------------------------------

def test_politica_repete_so_retrylater_dentro_do_prazo():
    assert xc.politica_rejeicao(xc.SERVERCALL_RETRYLATER, 0) == xc.ESPERA_ENTRE_TENTATIVAS_MS
    assert xc.politica_rejeicao(xc.SERVERCALL_RETRYLATER, xc.PRAZO_REJEICAO_MS - 1) >= 100
    assert xc.politica_rejeicao(xc.SERVERCALL_RETRYLATER, xc.PRAZO_REJEICAO_MS) == xc.CANCELAR
    assert xc.politica_rejeicao(xc.SERVERCALL_REJECTED, 0) == xc.CANCELAR


def test_vtable_responde_como_imessagefilter_pelo_ponteiro_cru():
    ole32 = Ole32Falso()
    filtro = xc.FiltroMensagens(ole32=ole32)
    filtro.registrar()
    ptr = ole32.atual
    assert ptr == filtro.endereco

    outro = xc._GUID.de_texto("00020400-0000-0000-C000-000000000046")  # IDispatch
    ppv = ctypes.c_void_p(123)
    assert _vt(ptr).QueryInterface(ptr, ctypes.byref(outro), ctypes.byref(ppv)) == xc.E_NOINTERFACE
    assert ppv.value is None
    assert _vt(ptr).QueryInterface(ptr, ctypes.byref(xc.IID_IUNKNOWN), ctypes.byref(ppv)) == xc.S_OK

    assert ole32.rejeitar(xc.SERVERCALL_RETRYLATER, 50) == 100
    assert ole32.rejeitar(xc.SERVERCALL_RETRYLATER, xc.PRAZO_REJEICAO_MS + 1) == xc.CANCELAR
    assert ole32.rejeitar(xc.SERVERCALL_REJECTED, 0) == xc.CANCELAR
    assert (filtro.repeticoes, filtro.cancelamentos, filtro.maior_espera_ms) == (1, 2, 50)
    assert _vt(ptr).MessagePending(ptr, None, 0, 0) == xc.PENDINGMSG_WAITDEFPROCESS
    assert _vt(ptr).HandleInComingCall(ptr, 0, None, 0, None) == xc.SERVERCALL_ISHANDLED

    filtro.revogar()
    assert ole32.atual is None


def test_erro_dentro_do_callback_cancela_e_nao_repete(monkeypatch):
    ole32 = Ole32Falso()
    filtro = xc.FiltroMensagens(ole32=ole32)
    filtro.registrar()
    monkeypatch.setattr(xc, "politica_rejeicao", lambda *a: 1 / 0)
    assert ole32.rejeitar(xc.SERVERCALL_RETRYLATER, 0) == xc.CANCELAR
    assert isinstance(filtro.erros_callback[0], ZeroDivisionError)
    filtro.revogar()


# --------------------------------------------------------------------------
# Ciclo de vida de excel_privado()
# --------------------------------------------------------------------------

def test_sessao_normal_fecha_quit_espera_processo_e_desfaz_tudo(com_falso, tmp_path):
    caminho = tmp_path / "a.xlsx"
    with _sessao(com_falso) as sessao:
        livro = xc.com_abrir(sessao.app, caminho)
        xc.com_metodo(sessao.app, "CalculateFullRebuild")
        xc.com_metodo(livro, "Save")
        xc.com_metodo(livro, "Close", False)
        livro = None
    assert sessao.app is None
    assert sessao.eventos == ["quit_ok", "processo_encerrado"]
    assert com_falso.app.quits == 1
    assert com_falso.co_init == com_falso.co_uninit == 1
    assert com_falso.ole32.atual is None
    assert xc._sessoes_nesta_thread() == 0


def test_disconnected_no_quit_so_vale_com_processo_encerrado(com_falso):
    com_falso.erro_quit = xc.RPC_E_DISCONNECTED
    with _sessao(com_falso) as sessao:
        pass
    assert sessao.eventos == ["quit_respondeu_0x80010108", "processo_encerrado"]


def test_disconnected_no_quit_com_processo_vivo_falha(com_falso):
    com_falso.erro_quit = xc.RPC_E_DISCONNECTED
    com_falso.processo.prende_apos_quit = True
    with pytest.raises(RuntimeError, match="não encerrou"):
        with _sessao(com_falso):
            pass
    assert com_falso.processo.terminado  # não fica Excel órfão, e ainda assim acusa
    assert com_falso.ole32.atual is None and com_falso.co_uninit == 1


@pytest.mark.parametrize("hresult", [xc.RPC_E_CALL_REJECTED, -2147023174])
def test_outro_erro_no_quit_nunca_e_engolido(com_falso, hresult):
    com_falso.erro_quit = hresult
    with pytest.raises(ErroCOM) as erro:
        with _sessao(com_falso):
            pass
    assert erro.value.hresult == hresult


def test_disconnected_fora_do_quit_propaga(com_falso):
    with pytest.raises(ErroCOM) as erro:
        with _sessao(com_falso):
            raise ErroCOM(xc.RPC_E_DISCONNECTED)
    assert erro.value.hresult == xc.RPC_E_DISCONNECTED
    assert any("Sessão Excel" in n for n in getattr(erro.value, "__notes__", []))


def test_falha_do_teste_prevalece_e_limpeza_vira_nota(com_falso):
    com_falso.processo.prende_apos_quit = True  # traceback segurando proxies
    with pytest.raises(AssertionError) as erro:
        with _sessao(com_falso) as sessao:
            xc.com_abrir(sessao.app, "x.xlsx")
            assert 1 == 2
    assert com_falso.processo.terminado  # só o processo privado da sessão
    notas = " ".join(getattr(erro.value, "__notes__", []))
    assert "livros_fechados_sem_salvar=1" in notas
    assert "processo_privado_terminado" in notas


def test_erro_de_limpeza_durante_falha_nao_substitui_a_original(com_falso):
    com_falso.erro_quit = -2147023174
    with pytest.raises(AssertionError) as erro:
        with _sessao(com_falso):
            raise AssertionError("asserção original")
    assert "Limpeza COM também falhou" in " ".join(erro.value.__notes__)


def test_livro_esquecido_aberto_falha_no_caminho_feliz(com_falso, tmp_path):
    with pytest.raises(RuntimeError, match="ficaram abertos"):
        with _sessao(com_falso) as sessao:
            xc.com_abrir(sessao.app, tmp_path / "b.xlsx")
    assert com_falso.app.livros == []


def test_chamada_fora_da_sessao_e_recusada(com_falso):
    with pytest.raises(RuntimeError, match="fora de excel_privado"):
        xc.com_metodo(ExcelFalso(Processo()), "CalculateFullRebuild")


def test_recalcular_confirma_salvamento(com_falso, tmp_path, monkeypatch):
    caminho = tmp_path / "c.xlsx"
    caminho.write_bytes(b"orig")
    monkeypatch.setattr(xc, "FiltroMensagens", lambda: com_falso.filtro())
    xc.recalcular(caminho)
    assert caminho.read_bytes() == b"salvo"
    assert com_falso.processo.vivo is False


# --------------------------------------------------------------------------
# Trava estrutural: os casos nativos usam só a sessão única
# --------------------------------------------------------------------------

NATIVOS = (
    "test_coleta_116_excel_real.py", "test_coleta_117_excel_real.py",
    "test_coleta_118_excel_real.py", "test_coleta_120_excel_real.py",
    "test_coleta_oficial_runtime_excel.py", "test_solucao2_excel_real.py",
    # Migrados após a rodada Windows ampliada (COM próprio dava 0x80010001):
    "test_coleta_121_orientacao_abas_metodo.py", "test_coleta_122_acabamento_visual.py",
    "test_resultados_retro_reconhecido_potencial.py",
    "../tools/validar_visual_resultados_v3.py",
)


@pytest.mark.parametrize("arquivo", NATIVOS)
def test_casos_nativos_usam_somente_excel_privado(arquivo):
    fonte = (RAIZ / arquivo).read_text(encoding="utf-8")
    assert "excel_privado(" in fonte
    for proibido in ("DispatchEx(", "CoInitialize(", "CoUninitialize(", '"Quit"'):
        assert proibido not in fonte, f"{arquivo}: {proibido}"
    # Repetição manual que reexecuta blocos inteiros: substituída pelo filtro.
    assert not re.search(r"(?<!def )_tentar\(", fonte), arquivo
    # Registro "se existir" do filtro pywin32: no 312 vira no-op silencioso.
    assert "CoRegisterMessageFilter" not in fonte, arquivo


@pytest.mark.skipif(sys.platform != "win32", reason="ole32 real só existe no Windows")
def test_filtro_registra_e_revoga_no_ole32_real():
    """Sem Excel: prova que o ole32 de verdade aceita a vtable ctypes."""
    import pythoncom

    pythoncom.CoInitialize()
    try:
        filtro = xc.FiltroMensagens()
        filtro.registrar()
        api = filtro._api()
        tirado, devolvido = ctypes.c_void_p(), ctypes.c_void_p()
        api.CoRegisterMessageFilter(None, ctypes.byref(tirado))
        assert tirado.value == filtro.endereco  # o COM guardava exatamente o nosso
        api.CoRegisterMessageFilter(tirado.value, ctypes.byref(devolvido))
        assert devolvido.value is None
        filtro._release(None)
        filtro.revogar()
        assert filtro.erros_callback == []
    finally:
        pythoncom.CoUninitialize()


def test_liberacao_pos_quit_religa_o_faulthandler(com_falso):
    """A janela sem faulthandler cobre só a liberação do proxy após o Quit."""
    import faulthandler

    vistos = []

    class Sentinela:
        def __del__(self):
            vistos.append(faulthandler.is_enabled())

    faulthandler.enable()
    with _sessao(com_falso) as sessao:
        sessao.app.sentinela = Sentinela()  # morre junto com o proxy do Excel
        com_falso.app = None  # o falso não pode segurar uma referência extra
    assert vistos == [False]  # liberado dentro da janela
    assert faulthandler.is_enabled()  # e religado logo depois


def test_liberacao_pos_quit_nao_esconde_excecao_python(monkeypatch):
    import faulthandler

    faulthandler.enable()
    monkeypatch.setattr(xc.gc, "collect", lambda: 1 / 0)
    with pytest.raises(ZeroDivisionError):
        xc._soltar_proxy_apos_quit([object()])
    assert faulthandler.is_enabled()


# --------------------------------------------------------------------------
# Ressalvas da revisão do PR #220: caminhos excepcionais e threads
# --------------------------------------------------------------------------

def test_falha_ao_fechar_livros_ainda_faz_quit_e_garante_fim_do_processo(com_falso):
    com_falso.processo.count_falha = True
    com_falso.processo.prende_apos_quit = True
    with pytest.raises(ErroCOM) as erro:
        with _sessao(com_falso):
            pass
    assert erro.value.hresult == -2147023174  # a primeira falha real sobe
    assert com_falso.app.quits == 1           # o Quit não foi pulado
    assert com_falso.processo.terminado       # e o processo privado não ficou órfão
    assert com_falso.ole32.atual is None and com_falso.co_uninit == 1


def test_interrupcao_do_usuario_limpa_tudo_e_propaga(com_falso):
    com_falso.processo.prende_apos_quit = True
    with pytest.raises(KeyboardInterrupt):
        with _sessao(com_falso):
            raise KeyboardInterrupt
    assert com_falso.processo.terminado
    assert com_falso.ole32.atual is None and com_falso.co_uninit == 1
    assert xc._sessoes_nesta_thread() == 0


@pytest.mark.parametrize("etapa", ["revogar", "CoUninitialize"])
def test_falha_nas_etapas_finais_nao_substitui_a_original(com_falso, monkeypatch, etapa):
    filtro = com_falso.filtro()
    pythoncom = sys.modules["pythoncom"]
    def quebra(*a):
        raise OSError(f"{etapa} falhou")
    if etapa == "revogar":
        monkeypatch.setattr(filtro, "revogar", quebra)
    else:
        monkeypatch.setattr(pythoncom, "CoUninitialize", quebra)
    with pytest.raises(AssertionError) as erro:
        with xc.excel_privado(filtro=filtro, prazo_encerramento_s=0.01):
            raise AssertionError("asserção original")
    assert f"{etapa} falhou" in " ".join(erro.value.__notes__)
    assert com_falso.processo.vivo is False


def test_falha_na_limpeza_sem_original_sobe_e_demais_etapas_rodam(com_falso, monkeypatch):
    filtro = com_falso.filtro()
    monkeypatch.setattr(filtro, "revogar", lambda: (_ for _ in ()).throw(OSError("revogar falhou")))
    with pytest.raises(OSError, match="revogar falhou"):
        with xc.excel_privado(filtro=filtro, prazo_encerramento_s=0.01):
            pass
    assert com_falso.co_uninit == 1  # CoUninitialize rodou mesmo assim


def test_sessao_vale_so_na_propria_thread(com_falso):
    resultado = {}

    def outra_thread():
        try:
            xc.com_metodo(ExcelFalso(Processo()), "CalculateFullRebuild")
        except RuntimeError as exc:
            resultado["erro"] = str(exc)
        resultado["sessoes"] = xc._sessoes_nesta_thread()

    with _sessao(com_falso) as sessao:
        assert xc._sessoes_nesta_thread() == 1
        t = threading.Thread(target=outra_thread)
        t.start()
        t.join()
        xc.com_metodo(sessao.app, "CalculateFullRebuild")  # na própria thread vale
    assert "nesta thread" in resultado["erro"]
    assert resultado["sessoes"] == 0
    assert xc._sessoes_nesta_thread() == 0


def test_sessoes_aninhadas_na_mesma_thread(com_falso):
    with _sessao(com_falso):
        with _sessao(com_falso):
            assert xc._sessoes_nesta_thread() == 2
        assert xc._sessoes_nesta_thread() == 1
    assert xc._sessoes_nesta_thread() == 0


def test_falha_ao_obter_pid_ainda_faz_quit(com_falso, monkeypatch):
    def sem_pid(hwnd):
        raise ErroCOM(-2147023174)
    monkeypatch.setattr(sys.modules["win32process"], "GetWindowThreadProcessId", sem_pid)
    with pytest.raises(ErroCOM):
        with _sessao(com_falso):
            pass
    assert com_falso.app.quits == 1
    assert com_falso.ole32.atual is None and com_falso.co_uninit == 1
