"""Harness da auditoria (opt-in; requer LibreOffice + python3-uno): gera Coleta oficial (gerador do Cl8us), aplica entradas
sintéticas, recalcula no LibreOffice (proxy do Excel) e lê VTA/retroativos do
cache e do runtime Python do upload. NÃO calcula resultados esperados."""
import hashlib, json, os, subprocess, sys, warnings
from io import BytesIO
from pathlib import Path
warnings.filterwarnings("ignore")
REPO = Path(os.environ.get("CL8US_REPO", Path(__file__).resolve().parents[2]))
sys.path.insert(0, str(REPO))
from openpyxl import load_workbook

import tempfile
AUD = Path(__file__).resolve().parent
_TMP = Path(os.environ.get("AUD_TMP", Path(tempfile.gettempdir()) / "cl8us_auditoria"))
CACHE = _TMP / "cache"; CACHE.mkdir(parents=True, exist_ok=True)
RUNS = _TMP / os.environ.get("AUD_RUNS", "runs"); RUNS.mkdir(parents=True, exist_ok=True)

def coleta_base(dados):
    chave = hashlib.sha1((str(REPO) + json.dumps(dados, sort_keys=True, default=str)).encode()).hexdigest()[:16]
    arq = CACHE / f"{chave}.xlsx"
    if not arq.exists():
        from _coleta_oficial import gerar_coleta_oficial_preenchida
        arq.write_bytes(gerar_coleta_oficial_preenchida(dados))
    return load_workbook(BytesIO(arq.read_bytes()))

def recalcular(caminhos):
    py = os.environ.get("UNO_PYTHON", "/usr/bin/python3")
    subprocess.run([py, str(AUD / "lo_recalc.py"), *map(str, caminhos)], check=True, timeout=1800)

CELULAS = {
    "MEMORIA_RESULTADOS": ["BF2", "BF3", "BF4", "BF5", "B26", "B23", "B20", "B21", "B22", "C35", "D35", "T25", "T49", "AT2", "AT3", "AT4", "AT5",
                           "B15", "B16", "C15", "D15", "D20", "F20", "D33", "BB2", "AL2", "AL9"],
    "RESULTADOS": ["B9", "C9", "D9", "E9", "F9", "C17", "C18", "C19", "C20", "C23", "C27", "C12"],
    "CICLO_EM_EXECUCAO": ["A9", "A11"],
}

def ler(caminho):
    c = load_workbook(caminho, data_only=True)
    out = {f"{s}!{k}": c[s][k].value for s, ks in CELULAS.items() for k in ks}
    c.close()
    try:
        from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
        r, diag = processar_coleta_oficial_runtime(Path(caminho).read_bytes())
        out["py.vta"] = r.get("valor_atualizado_contrato")
        out["py.retro"] = r.get("valor_represado_a_pagar")
        out["py.saldo"] = r.get("remanescente_reajustado")
        out["py.bloq"] = r.get("formalizacao_bloqueada")
        out["py.status"] = (r.get("reconciliacao_xls_python") or {}).get("status_geral")
    except Exception as e:  # bloqueio do upload é resultado válido (fail-closed)
        out["py.erro"] = f"{type(e).__name__}: {str(e)[:200]}"
    return out
