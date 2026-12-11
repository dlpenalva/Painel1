"""Infraestrutura dos casos nativos críticos, sem dependências COM no import.

O Excel pertence exclusivamente ao processo de teste (DispatchEx).
Falhas de cálculo/salvamento nunca são ignoradas. Não encerra Excel do usuário.
"""
import gc
import sys
import time
from pathlib import Path

_REJEITADAS = {-2147418111, -2147417846}
_DESCONECTADO = -2147417848


def _codigo(exc):
    v = getattr(exc, "hresult", None)
    return v if v is not None else exc.args[0] if exc.args else None


def _invoke_method(obj, name, *args, result=False):
    """Chamada explicita IDispatch; evita inferencia incorreta de propriedade."""
    import pythoncom
    raw = obj._oleobj_
    dispid = raw.GetIDsOfNames(0, name)
    return raw.Invoke(dispid, 0, pythoncom.DISPATCH_METHOD, result, *args)



def _com_retry(acao):
    """Repete somente rejeicao temporaria do servidor COM."""
    import pythoncom
    for tentativa in range(30):
        try:
            return acao()
        except Exception as exc:
            if _codigo(exc) not in _REJEITADAS or tentativa == 29:
                raise
            pythoncom.PumpWaitingMessages()
            time.sleep(.25)


def com_metodo(obj, nome, *args):
    return _com_retry(lambda: _invoke_method(obj, nome, *args))


def com_abrir(excel, caminho):
    import win32com.client
    return _com_retry(lambda: win32com.client.Dispatch(
        _invoke_method(excel.Workbooks, "Open", str(caminho), 0, False, result=True)))


def com_range(aba, endereco):
    import pythoncom
    import win32com.client
    def obter():
        raw = aba._oleobj_
        return win32com.client.Dispatch(raw.Invoke(
            raw.GetIDsOfNames(0, "Range"), 0, pythoncom.DISPATCH_PROPERTYGET, True, endereco))
    return _com_retry(obter)


def recalcular(caminho: Path):
    import pythoncom
    import win32api
    import win32com.client
    import win32event
    import win32process

    def tentar(acao):
        for tentativa in range(20):
            try:
                return acao()
            except Exception as exc:
                if _codigo(exc) not in _REJEITADAS or tentativa == 19:
                    raise
                pythoncom.PumpWaitingMessages()
                time.sleep(.25)

    caminho = Path(caminho).resolve()
    pythoncom.CoInitialize()
    excel = livros = pasta = handle = None
    salvo = False
    try:
        excel = tentar(lambda: win32com.client.DispatchEx("Excel.Application"))
        hwnd = tentar(lambda: excel.Hwnd)
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        handle = win32api.OpenProcess(0x00100000, False, pid)  # SYNCHRONIZE
        tentar(lambda: setattr(excel, "Visible", False))
        tentar(lambda: setattr(excel, "DisplayAlerts", False))
        livros = tentar(lambda: excel.Workbooks)
        pasta = tentar(lambda: win32com.client.Dispatch(_invoke_method(livros, "Open", str(caminho), 0, False, result=True)))
        tentar(lambda: _invoke_method(excel, "CalculateFullRebuild"))
        tentar(lambda: _invoke_method(pasta, "Save"))
        if not tentar(lambda: pasta.Saved) or not caminho.is_file():
            raise RuntimeError("Excel não confirmou o salvamento.")
        salvo = True
        tentar(lambda: _invoke_method(pasta, "Close", False))
        pasta = None
    finally:
        falha_original = sys.exc_info()[0] is not None
        try:
            if pasta is not None:
                tentar(lambda: _invoke_method(pasta, "Close", False))
            pasta = livros = None
            # Desconexão após Quit é aceitável somente se o processo privado
            # realmente encerrou e o Save já foi confirmado.
            if excel is not None:
                try:
                    tentar(lambda: _invoke_method(excel, "Quit"))
                except Exception as exc:
                    if not (salvo and _codigo(exc) == _DESCONECTADO and handle is not None
                            and win32event.WaitForSingleObject(handle, 10000) == 0):
                        raise
            excel = None
            gc.collect()
            if handle is not None and win32event.WaitForSingleObject(handle, 10000) != 0:
                raise RuntimeError("Excel privado não encerrou após Quit.")
        except Exception:
            if not falha_original:
                raise
        finally:
            pasta = livros = excel = None
            if handle is not None:
                win32api.CloseHandle(handle)
            gc.collect()
            pythoncom.CoUninitialize()
