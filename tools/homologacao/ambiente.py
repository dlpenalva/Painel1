"""Telemetria somente de leitura. As decisões do executor ocorrem entre casos."""
from __future__ import annotations

import ctypes
import hashlib
import math
import os
import re
import shutil
import time
from collections import Counter
from datetime import datetime, timedelta
from pathlib import Path
from statistics import median

MIB = 1024**2


def configuracao_memoria():
    """Margem para o SO e para o pico de abertura/recálculo do próximo livro."""
    limites = {}
    for nome, padrao in (("MIN_MIB", 1024), ("LIVRE_PCT", 15), ("RSS_PCT", 60), ("ESPERA_S", 30)):
        chave = f"CL8US_HOMOLOG_{nome}"
        valor = int(os.environ.get(chave, padrao))
        if valor < (0 if nome == "ESPERA_S" else 1) or (nome.endswith("PCT") and valor > 100):
            raise ValueError(f"Valor inválido para {chave}: {valor}")
        limites[nome] = valor
    return limites


def _win_memoria(pids):
    # APIs de consulta; nenhum handle tem direito de terminar processos.
    from ctypes import wintypes

    class Estado(ctypes.Structure):
        _fields_ = [("tamanho", wintypes.DWORD), ("carga", wintypes.DWORD)] + [
            (nome, ctypes.c_ulonglong) for nome in
            ("total", "disponivel", "commit_total", "commit_livre", "virtual", "virtual_livre", "estendida")
        ]

    class Contadores(ctypes.Structure):
        _fields_ = [("tamanho", wintypes.DWORD), ("faltas", wintypes.DWORD)] + [
            (nome, ctypes.c_size_t) for nome in
            ("pico", "rss", "pp_pico", "pp", "np_pico", "np", "pagefile", "pagefile_pico")
        ]

    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    psapi = ctypes.WinDLL("psapi", use_last_error=True)
    kernel.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    kernel.OpenProcess.restype = wintypes.HANDLE
    kernel.CloseHandle.argtypes = [wintypes.HANDLE]
    psapi.GetProcessMemoryInfo.argtypes = [wintypes.HANDLE, ctypes.POINTER(Contadores), wintypes.DWORD]
    estado = Estado()
    estado.tamanho = ctypes.sizeof(estado)
    if not kernel.GlobalMemoryStatusEx(ctypes.byref(estado)):
        raise ctypes.WinError(ctypes.get_last_error())
    rss = 0
    for pid in pids:
        handle = kernel.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
        if not handle:
            if ctypes.get_last_error() == 87:  # o processo saiu entre a coleta do PID e a amostra
                continue
            raise ctypes.WinError(ctypes.get_last_error())
        try:
            c = Contadores()
            c.tamanho = ctypes.sizeof(c)
            if not psapi.GetProcessMemoryInfo(handle, ctypes.byref(c), c.tamanho):
                raise ctypes.WinError(ctypes.get_last_error())
            rss += c.rss
        finally:
            kernel.CloseHandle(handle)
    return {"total": estado.total, "disponivel": estado.disponivel, "rss": rss}


def memoria(pid=None):
    """Bytes físicos e soma dos working sets dos PIDs próprios explicitamente identificados."""
    pids = {os.getpid()}
    if pid is not None:
        pids.update([pid] if isinstance(pid, int) else pid)
    try:
        if os.name == "nt":
            return _win_memoria(pids)
        info = dict(linha.split(":", 1) for linha in Path("/proc/meminfo").read_text().splitlines())
        rss = 0
        for alvo in pids:
            try:
                residente = Path(f"/proc/{alvo}/statm").read_text().split()[1]
            except FileNotFoundError:
                continue
            rss += int(residente) * os.sysconf("SC_PAGE_SIZE")
        return {"total": int(info["MemTotal"].split()[0]) * 1024,
                "disponivel": int(info["MemAvailable"].split()[0]) * 1024, "rss": rss}
    except (OSError, KeyError, ValueError, IndexError) as erro:
        return {"total": None, "disponivel": None, "rss": None, "erro": str(erro)}


def motivo_memoria(amostra):
    cfg = configuracao_memoria()
    total = amostra["total"]
    if not total or amostra["disponivel"] is None or amostra["rss"] is None:
        return "Telemetria de memória indisponível: " + amostra.get("erro", "amostra incompleta")
    reserva = max(cfg["MIN_MIB"] * MIB, total * cfg["LIVRE_PCT"] / 100)
    if amostra["disponivel"] < reserva:
        return f"Memória disponível abaixo da reserva de {reserva / MIB:.0f} MiB"
    if amostra["rss"] >= total * cfg["RSS_PCT"] / 100:
        return f"Automação alcançou {cfg['RSS_PCT']}% da RAM física"
    return ""


def aguardar_memoria(pid=None):
    """Pressão transitória: duas amostras saudáveis antes de liberar o próximo caso."""
    fim = time.monotonic() + configuracao_memoria()["ESPERA_S"]
    pressao = False
    saudaveis = 0
    while True:
        if motivo_memoria(memoria(pid)):
            pressao = True
            saudaveis = 0
        else:
            saudaveis += 1
            if not pressao or saudaveis >= 2:
                return True
        restante = fim - time.monotonic()
        if restante <= 0:
            return False
        time.sleep(min(2, restante))


def previsao(pendentes, historico):
    """Estimativa para execução serial, exigindo três durações válidas por grupo restante."""
    segundos = 0.
    faltam = []
    for grupo, quantidade in Counter(pendentes).items():
        amostras = [v for v in historico.get(grupo, ()) if math.isfinite(v) and v > 0]
        if len(amostras) < 3:
            faltam.append(grupo)
        else:
            segundos += quantidade * median(amostras)
    if faltam:
        return {"segundos": None, "conclusao": None,
                "mensagem": f"Amostra insuficiente em {len(faltam)} grupo(s); mínimo de 3 durações por grupo."}
    conclusao = datetime.now().astimezone() + timedelta(seconds=segundos)
    return {"segundos": segundos, "conclusao": conclusao.isoformat(timespec="seconds"),
            "mensagem": f"Restante estimado {timedelta(seconds=round(segundos))}, conclusão {conclusao:%d/%m %H:%M:%S}"}


def progresso(total, aprovados, reprovados, interrompidos, inicio, atual, grupos_pendentes, historico, pid=None):
    amostra = memoria(pid)
    disponivel = amostra["disponivel"]
    ram = f"{disponivel / MIB:.0f} MiB" if disponivel is not None else "indisponível"
    rss = f"{amostra['rss'] / MIB:.0f} MiB" if amostra["rss"] is not None else "indisponível"
    restante = previsao(grupos_pendentes, historico)["mensagem"]
    decorrido = timedelta(seconds=max(0, round(time.monotonic() - inicio)))
    return (f"Total {total} | aprovados {aprovados} | reprovados {reprovados} | "
            f"pendentes {total-aprovados-reprovados-interrompidos} | interrompidos {interrompidos} | "
            f"decorrido {decorrido} | RAM livre {ram} | RAM da automação {rss} | teste {atual or '—'} | {restante}")


def _executaveis_office():
    caminhos = {}
    for nome in ("soffice", "excel"):
        caminho = shutil.which(nome)
        if caminho:
            caminhos[nome + "_path"] = Path(caminho)
    if os.name == "nt":
        import winreg
        for app in ("excel.exe", "soffice.exe"):
            chave = rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{app}"
            for fonte in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
                for vista in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
                    try:
                        with winreg.OpenKey(fonte, chave, access=winreg.KEY_READ | vista) as reg:
                            valor = winreg.QueryValueEx(reg, "")[0]
                    except FileNotFoundError:
                        continue
                    caminhos[f"{app}-{fonte}-{vista}"] = Path(os.path.expandvars(valor.strip('"')))
        # DispatchEx usa o servidor COM registrado, que pode diferir do Excel no PATH.
        for vista in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID",
                                    access=winreg.KEY_READ | vista) as reg:
                    clsid = winreg.QueryValueEx(reg, "")[0]
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{clsid}\LocalServer32",
                                    access=winreg.KEY_READ | vista) as reg:
                    comando = os.path.expandvars(winreg.QueryValueEx(reg, "")[0])
            except FileNotFoundError:
                continue
            exe = re.match(r'^\s*"?(.+?\.exe)"?(?:\s|$)', comando, flags=re.I)
            if exe:
                caminhos[f"excel-com-{vista}"] = Path(exe[1])
        for variavel in ("ProgramFiles", "ProgramFiles(x86)"):
            if variavel in os.environ:
                base = Path(os.environ[variavel])
                caminhos[f"lo-{variavel}"] = base / "LibreOffice/program/soffice.exe"
                caminhos[f"excel-{variavel}"] = base / "Microsoft Office/root/Office16/EXCEL.EXE"
    for chave, executavel in list(caminhos.items()):
        if executavel.stem.lower() == "soffice":
            caminhos[chave + "-bin"] = executavel.with_name("soffice.bin")
    return caminhos


def dependencias_externas():
    """Identifica os binários sem ativar Excel COM ou iniciar LibreOffice."""
    saida, digests = {}, {}
    for chave, caminho in _executaveis_office().items():
        if caminho.is_file():
            caminho = caminho.resolve()
            if caminho not in digests:
                with caminho.open("rb") as arquivo:
                    digests[caminho] = hashlib.file_digest(arquivo, "sha256").hexdigest()
            saida[chave] = {"caminho": str(caminho), "sha256": digests[caminho]}
    return saida
