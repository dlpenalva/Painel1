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
_TMP = Path(os.environ["AUD_TMP"]) if "AUD_TMP" in os.environ else Path(tempfile.mkdtemp(prefix="cl8us_auditoria_"))
_TMP.mkdir(parents=True, exist_ok=True)
# Não reutilizar planilhas geradas por outra execução/commit.
CACHE = Path(tempfile.mkdtemp(prefix="cache_", dir=_TMP))
RUNS = _TMP / os.environ.get("AUD_RUNS", "runs"); RUNS.mkdir(parents=True, exist_ok=True)

def coleta_base(dados):
    chave = hashlib.sha1((str(REPO) + json.dumps(dados, sort_keys=True, default=str)).encode()).hexdigest()[:16]
    arq = CACHE / f"{chave}.xlsx"
    if not arq.exists():
        from _coleta_oficial import gerar_coleta_oficial_preenchida
        arq.write_bytes(gerar_coleta_oficial_preenchida(dados))
    return load_workbook(BytesIO(arq.read_bytes()))

def recalcular(caminhos):
    if os.environ.get("RUN_AUDITORIA_EXCEL") == "1":
        if sys.platform != "win32":
            raise RuntimeError("A auditoria Excel nativo requer Windows e Microsoft Excel.")
        # Cada arquivo em processo próprio: isola a instabilidade COM já observada.
        codigo = ("import sys; from pathlib import Path; "
                  "sys.path.insert(0, sys.argv[1]); "
                  "from test_coleta_oficial_runtime_excel import _recalcular_excel; "
                  "_recalcular_excel(Path(sys.argv[2]))")
        for caminho in caminhos:
            subprocess.run([sys.executable, "-c", codigo, str(REPO / "tests"),
                            str(caminho)], check=True, timeout=180)
        return
    py = os.environ.get("UNO_PYTHON", "/usr/bin/python3")
    subprocess.run([py, str(AUD / "lo_recalc.py"), *map(str, caminhos)], check=True, timeout=1800)

CELULAS = {
    "MEMORIA_RESULTADOS": ["BF2", "BF3", "BF4", "BF5", "BF9", "BF10", "BF11", "B26", "B23", "B20", "B21", "B22", "B35", "C35", "D35", "T25", "T49", "AT2", "AT3", "AT4", "AT5",
                           "B15", "B16", "C15", "D15", "D20", "F20", "D33", "BB2", "AL2", "AL9", "AL11", "BA2", "BA3",
                           "BI2", "BI3", "BI4", "BI5", "BG2", "BG3", "C33",
                           "E26", "W51", "B45", "BQ16", "CH5", "CH14", "CH19"],  # selo e conferência econômica
    "RESULTADOS_DETALHE": ["B3", "H8"],
    "RESULTADOS": ["B8", "B9", "C9", "D9", "E9", "F9", "C17", "C18", "C19", "C20", "C23", "C27", "C12"],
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
        mem = (r.get("objeto_processo") or {}).get("memoria_por_ciclo") or {}
        out["py.a3n"] = bool(mem.get("a3n_bloqueado"))
        out["py.fonte_saldo"] = (mem.get("saldo_consumidos_oficial") or {}).get("fonte")
        out["py.composicao"] = (r.get("composicao_vta") or {}).get("vta_composicao")
        out["py.composicao_preliminar"] = (r.get("composicao_vta") or {}).get("vta_preliminar")
        out["py.status"] = (r.get("reconciliacao_xls_python") or {}).get("status_geral")
        out["py.selo"] = (r.get("status_resultados") or {}).get("vta")
        out["py.fotografias"] = r.get("fotografias_economicas") or {}  # R2 (12.37)
        # Fechamento 12.37 (R11): estado do saldo na matriz de suficiência, teto da
        # Adequação e habilitação do documento — leitura do motor, sem cálculo.
        from _adequacao_ui import saldo_elegivel_da_apuracao
        suf = ((r.get("suficiencia_resultados") or {}).get("resultados") or {}).get("saldo") or {}
        out["py.saldo_r11"] = suf.get("estado")
        out["py.saldo_elegivel"] = saldo_elegivel_da_apuracao(r).get("valor")
        # RP-13 (12.43): valor preliminar em campo próprio, classificação e segurança documental.
        from _seguranca_documental import (DOCUMENTOS_FORMALIZACAO, VtaNaoOficialError,
                                           exigir_vta_oficial, rotulo_situacao_vta, situacao_vta)
        situacao = situacao_vta(r)
        out["py.vta_preliminar"] = r.get("vta_preliminar")
        out["py.situacao"], out["py.formaliza"] = situacao["situacao"], situacao["formaliza"]
        out["py.motivo"], out["py.rotulo"] = situacao["motivo"], rotulo_situacao_vta(r)
        try:
            exigir_vta_oficial(r)
            out["py.gerador_recusa"] = False
        except VtaNaoOficialError:
            out["py.gerador_recusa"] = True
        docs = (r.get("capacidades") or {}).get("documentos") or {}
        out["py.adequacao_habilitada"] = bool((docs.get("adequacao_orcamentaria") or {}).get("habilitado"))
        out["py.formalizacao_habilitada"] = [d for d in DOCUMENTOS_FORMALIZACAO
                                             if (docs.get(d) or {}).get("habilitado")]
    except Exception as e:  # bloqueio do upload é resultado válido (fail-closed)
        out["py.erro"] = f"{type(e).__name__}: {str(e)[:200]}"
    return out
