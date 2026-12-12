"""Matriz individual das 19 falhas fora do escopo do PR #220 (revisão final).

Roda os MESMOS nodeids em dois commits (base e candidata), na mesma máquina e
no mesmo momento, cada um num git worktree descartável, e compara resultado e
assinatura da falha (primeira linha da mensagem do JUnit).

Classificação (não aprova nada, só classifica):
- PREEXISTENTE: falha nos dois commits com a mesma assinatura.
- INCONCLUSIVA: falha nos dois, mas com assinaturas diferentes (ex.: na base
  a chamada COM é rejeitada antes de chegar à asserção), ou não executou.
- REGRESSAO_POTENCIAL: passa na base e falha na candidata.
- CORRIGIDA_NA_CANDIDATA: falha na base e passa na candidata.

Uso:
  python tools/matriz_falhas_pr220.py --modo excel  --saida <pasta>   (Windows + Excel)
  python tools/matriz_falhas_pr220.py --modo libreoffice --saida <pasta> --so preclusao
Código de saída: 0 só se todas as linhas forem PREEXISTENTE.
"""
from __future__ import annotations

import argparse
import json
import os
import platform
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
BASE = "4c5c2a16a8814d2b63b02244c5159c2d4358b3b4"

GRUPOS = {
    "preclusao": [
        "tests/test_preclusao_fator_anterior_1214.py::test_nativo_financeiro_preserva_fator_anterior[consecutivos]",
        "tests/test_preclusao_fator_anterior_1214.py::test_nativo_financeiro_preserva_fator_anterior[intercalados]",
        "tests/test_preclusao_fator_anterior_1214.py::test_nativo_financeiro_preserva_fator_anterior[negativo]",
        "tests/test_preclusao_fator_anterior_1214.py::test_nativo_financeiro_preserva_fator_anterior[primeiro_precluso]",
        "tests/test_preclusao_fator_anterior_1214.py::test_nativo_financeiro_preserva_fator_anterior[efeito_parcial]",
        "tests/test_preclusao_fator_anterior_1214.py::test_nativo_pc_preserva_fator_anterior[consecutivos]",
        "tests/test_preclusao_fator_anterior_1214.py::test_nativo_pc_preserva_fator_anterior[intercalados]",
        "tests/test_preclusao_fator_anterior_1214.py::test_nativo_pc_preserva_fator_anterior[efeito_parcial]",
        "tests/test_preclusao_fator_anterior_1214.py::test_nativo_itens_posicao_oficial_sem_dupla_contagem[930-False]",
        "tests/test_preclusao_fator_anterior_1214.py::test_nativo_documentos_usam_os_valores_do_motor_corrigido",
    ],
    "conteudo_legado": [
        "tests/test_coleta_121_orientacao_abas_metodo.py::test_I_resultados_financeiros_identicos_ao_pacote_1",
        "tests/test_resultados_retro_reconhecido_potencial.py::test_3_reconhecido_zero_e_potencial_positivo",
        "tests/test_resultados_retro_reconhecido_potencial.py::test_4_reconhecido_e_potencial_zero",
        "tests/test_resultados_retro_reconhecido_potencial.py::test_5_e_8_bloqueio_revise_nao_inventa_valor",
        "tests/test_resultados_retro_reconhecido_potencial.py::test_6_e_7_situacao_concluida_sem_e_com_potencial",
        "tests/test_resultados_retro_reconhecido_potencial.py::test_9_10_11_vta_reconhecido_e_potencial_identicos_a_coleta_120",
    ],
    "overflow_validador": [
        "tests/test_coleta_121_orientacao_abas_metodo.py::test_K_abre_recalcula_salva_e_reabre_sem_reparo",
        "tests/test_resultados_retro_reconhecido_potencial.py::test_12_abre_salva_e_reabre_no_excel_sem_reparo",
        "tests/test_resultados_executivo_v3.py::test_excel_real_sem_hashes_sem_reparo",
    ],
}

PLUGIN_LO = '''import subprocess
from pathlib import Path
def _lo(caminho):
    raiz = Path.cwd()
    subprocess.run(["/usr/bin/python3", str(raiz / "tools/auditoria_economica/lo_recalc.py"),
                    str(caminho)], check=True, timeout=600)
def pytest_configure(config):
    import tests.test_coleta_oficial_runtime_excel as m
    m._recalcular_excel = _lo
'''


def _git(*args, cwd=None) -> str:
    cwd = cwd or RAIZ
    return subprocess.run(["git", *args], cwd=cwd, check=True, capture_output=True,
                          text=True).stdout.strip()


def _versoes() -> dict:
    v = {"python": sys.version.split()[0], "plataforma": platform.platform()}
    try:
        from importlib.metadata import version
        for pacote in ("pytest", "openpyxl", "pywin32"):
            try:
                v[pacote] = version(pacote)
            except Exception:
                v[pacote] = "ausente"
    except Exception:
        pass
    return v


def _tasklist() -> str:
    if sys.platform != "win32":
        return ""
    return subprocess.run(["tasklist", "/FO", "CSV", "/NH", "/FI", "IMAGENAME eq EXCEL.EXE"],
                          capture_output=True, text=True, errors="replace").stdout


def _ler_junit(caminho: Path) -> dict[str, dict]:
    casos = {}
    if not caminho.is_file():
        return casos
    for tc in ET.parse(caminho).getroot().iter("testcase"):
        arquivo = tc.get("classname", "").replace(".", "/") + ".py"
        nodeid = f"{arquivo}::{tc.get('name')}"
        resultado, assinatura = "passed", ""
        for tag in ("failure", "error"):
            el = tc.find(tag)
            if el is not None:
                resultado = "failed" if tag == "failure" else "error"
                texto = (el.get("message") or el.text or "").strip()
                assinatura = texto.splitlines()[0][:300] if texto else tag
        if tc.find("skipped") is not None:
            resultado = "skipped"
        casos[nodeid] = {"resultado": resultado, "assinatura": assinatura}
    return casos


def _rodar_commit(rotulo: str, commit: str, nodeids: list[str], saida: Path, modo: str) -> dict:
    pasta = Path(tempfile.mkdtemp(prefix=f"cl8us_matriz_{rotulo}_"))
    shutil.rmtree(pasta)
    _git("worktree", "add", "--detach", str(pasta), commit)
    try:
        sha = _git("rev-parse", "HEAD", cwd=pasta)
        env = dict(os.environ, RUN_EXCEL_INTEGRATION="1", PYTHONDONTWRITEBYTECODE="1")
        extra = []
        if modo == "libreoffice":
            plug = Path(tempfile.mkdtemp(prefix="cl8us_plug_"))
            (plug / "lo_no_lugar_do_excel.py").write_text(PLUGIN_LO, encoding="utf-8")
            env["PYTHONPATH"] = str(plug)
            extra = ["-p", "lo_no_lugar_do_excel"]
        xml = saida / f"{rotulo}.xml"
        with open(saida / f"{rotulo}.log", "w", encoding="utf-8", errors="replace") as log:
            log.write(f"commit {sha}\n")
            log.flush()
            rc = subprocess.run([sys.executable, "-m", "pytest", "-q", "-rA", "-p", "no:cacheprovider",
                                 *extra, f"--junitxml={xml}", *nodeids],
                                cwd=pasta, env=env, stdout=log, stderr=subprocess.STDOUT).returncode
        texto = (saida / f"{rotulo}.log").read_text(encoding="utf-8", errors="replace")
        avisos = {"fatal": texto.count("Windows fatal exception"),
                  "0x800706ba": texto.lower().count("0x800706ba"),
                  "0x80010001": texto.count("0x80010001") + texto.count("-2147418111"),
                  "processo_privado_terminado": texto.count("processo_privado_terminado")}
        return {"sha": sha, "rc": rc, "casos": _ler_junit(xml), "avisos": avisos}
    finally:
        subprocess.run(["git", "worktree", "remove", "--force", str(pasta)], cwd=RAIZ,
                       capture_output=True)


def _classificar(b: dict | None, c: dict | None) -> str:
    rb = b["resultado"] if b else "nao_executou"
    rc = c["resultado"] if c else "nao_executou"
    falhou = {"failed", "error"}
    if rb in falhou and rc in falhou:
        return "PREEXISTENTE" if b["assinatura"] == c["assinatura"] else "INCONCLUSIVA"
    if rb == "passed" and rc in falhou:
        return "REGRESSAO_POTENCIAL"
    if rb in falhou and rc == "passed":
        return "CORRIGIDA_NA_CANDIDATA"
    if rb == rc == "passed":
        return "PASSA_NOS_DOIS"
    return "INCONCLUSIVA"


def main() -> int:
    global RAIZ
    p = argparse.ArgumentParser()
    p.add_argument("--modo", choices=("excel", "libreoffice"), required=True)
    p.add_argument("--saida", type=Path, required=True)
    p.add_argument("--base", default=BASE)
    p.add_argument("--candidata", default="HEAD")
    p.add_argument("--repo", type=Path, default=RAIZ,
                   help="repositório (permite rodar uma cópia do script sem trocar a branch)")
    p.add_argument("--so", nargs="*", choices=sorted(GRUPOS), default=sorted(GRUPOS))
    a = p.parse_args()
    RAIZ = a.repo.resolve()
    a.saida.mkdir(parents=True, exist_ok=True)
    grupo_de = {n: g for g in a.so for n in GRUPOS[g]}
    nodeids = list(grupo_de)
    antes = _tasklist()
    base = _rodar_commit("base", a.base, nodeids, a.saida, a.modo)
    cand = _rodar_commit("candidata", a.candidata, nodeids, a.saida, a.modo)
    depois = _tasklist()
    linhas, contagem = [], {}
    for n in nodeids:
        b, c = base["casos"].get(n), cand["casos"].get(n)
        classe = _classificar(b, c)
        contagem[classe] = contagem.get(classe, 0) + 1
        linhas.append({"nodeid": n, "grupo": grupo_de[n], "classe": classe, "base": b, "candidata": c})
    residual = "EXCEL.EXE" in depois.upper() and depois != antes
    ambiente = {"modo": a.modo, "base": base["sha"], "candidata": cand["sha"],
                "rc_base": base["rc"], "rc_candidata": cand["rc"],
                "avisos_base": base["avisos"], "avisos_candidata": cand["avisos"],
                "excel_antes": antes, "excel_depois": depois, **_versoes()}
    (a.saida / "matriz.json").write_text(json.dumps({"ambiente": ambiente, "linhas": linhas},
                                                    ensure_ascii=False, indent=1), encoding="utf-8")
    md = [f"# Matriz das falhas fora do escopo do PR #220 ({a.modo})", "",
          f"- base `{base['sha']}` (rc {base['rc']}) × candidata `{cand['sha']}` (rc {cand['rc']})",
          f"- ambiente: {json.dumps(_versoes(), ensure_ascii=False)}",
          f"- EXCEL.EXE residual: {'SIM' if residual else 'nenhum'}",
          f"- avisos no log da base: {json.dumps(base['avisos'])}",
          f"- avisos no log da candidata: {json.dumps(cand['avisos'])}",
          f"- contagem: {json.dumps(contagem, ensure_ascii=False)}", "",
          "| # | grupo | nodeid | base | assinatura base | candidata | assinatura candidata | classificação |",
          "|---|---|---|---|---|---|---|---|"]
    for i, l in enumerate(linhas, 1):
        b, c = l["base"] or {}, l["candidata"] or {}
        def cel(t):
            return (t or "").replace("|", "\\|")
        md.append(f"| {i} | {l['grupo']} | `{l['nodeid']}` | {b.get('resultado', '-')} | "
                  f"{cel(b.get('assinatura'))} | {c.get('resultado', '-')} | {cel(c.get('assinatura'))} | "
                  f"**{l['classe']}** |")
    (a.saida / "MATRIZ.md").write_text("\n".join(md) + "\n", encoding="utf-8")
    print("\n".join(md[:6]))
    ok = all(l["classe"] == "PREEXISTENTE" for l in linhas) and not residual
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
