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
        excel._FlagAsMethod("CalculateFullRebuild", "Quit")
        hwnd = tentar(lambda: excel.Hwnd)
        _, pid = win32process.GetWindowThreadProcessId(hwnd)
        handle = win32api.OpenProcess(0x00100000, False, pid)  # SYNCHRONIZE
        tentar(lambda: setattr(excel, "Visible", False))
        tentar(lambda: setattr(excel, "DisplayAlerts", False))
        livros = tentar(lambda: excel.Workbooks)
        livros._FlagAsMethod("Open")
        pasta = tentar(lambda: livros.Open(str(caminho), UpdateLinks=0, ReadOnly=False, CorruptLoad=0))
        pasta._FlagAsMethod("Save", "Close")
        tentar(lambda: excel.CalculateFullRebuild())
        tentar(lambda: pasta.Save())
        if not tentar(lambda: pasta.Saved) or not caminho.is_file():
            raise RuntimeError("Excel não confirmou o salvamento.")
        salvo = True
        tentar(lambda: pasta.Close(False))
        pasta = None
    finally:
        falha_original = sys.exc_info()[0] is not None
        try:
            if pasta is not None:
                tentar(lambda: pasta.Close(False))
            pasta = livros = None
            # Desconexão após Quit é aceitável somente se o processo privado
            # realmente encerrou e o Save já foi confirmado.
            if excel is not None:
                try:
                    tentar(lambda: excel.Quit())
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
