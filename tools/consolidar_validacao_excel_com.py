"""Consolida a pasta gerada por tools/validar_excel_com_1234.cmd.

Lê os JUnit XML e os logs brutos de cada etapa e gera RELACAO_TESTES.md com:
cada teste executado (etapa, categoria de uso do helper COM, resultado, tempo),
totais, ocorrências de códigos COM por etapa, sessões do helper e Excel residual.

Uso: python tools/consolidar_validacao_excel_com.py <pasta>
Código de saída 1 se: alguma etapa saiu ≠ 0, algum teste falhou/deu erro,
alguma etapa que usa o helper registrou 0x80010001 ou "Windows fatal exception",
alguma sessão do helper não terminou com processo_encerrado, ou sobrou EXCEL.EXE novo.
"""
from __future__ import annotations

import csv
import io
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

# Categoria de cada etapa (ver tools/validar_excel_com_1234.cmd).
CATEGORIAS = {
    "direto": "usa excel_privado()/com_* diretamente (121/122/retro/executivo_v3 via validador visual desde a migração)",
    "indireto": "usa tests._excel_com.recalcular via _recalcular_excel",
    "oraculo": "harness do oráculo com RUN_AUDITORIA_EXCEL=1 -> _recalcular_excel",
    "importa": "só importa test_coleta_118_excel_real (constantes/_tentar); COM próprio, sem o helper",
    "infra": "infraestrutura do helper (sem Excel + ole32 real)",
}
USA_HELPER = {"direto", "indireto", "oraculo", "infra"}
RE_CODIGO_NOME_TESTE = re.compile(r"(PASSED|FAILED|ERROR|SKIPPED) .*\[-2147418111\]")


def _ler_etapas(pasta: Path) -> list[dict]:
    etapas = []
    for linha in (pasta / "etapas.txt").read_text(encoding="utf-8", errors="replace").splitlines():
        partes = linha.strip().split("|")
        if len(partes) >= 4:
            etapas.append(dict(id=partes[0], categoria=partes[1], alvo=partes[2], rc=int(partes[3])))
    return etapas


def _casos(xml: Path) -> list[dict]:
    if not xml.is_file():
        return []
    casos = []
    for caso in ET.parse(xml).getroot().iter("testcase"):
        resultado = "passed"
        for tag in ("failure", "error", "skipped"):
            if caso.find(tag) is not None:
                resultado = {"failure": "failed", "error": "error", "skipped": "skipped"}[tag]
        casos.append(dict(nome=f"{caso.get('classname')}::{caso.get('name')}",
                          resultado=resultado, tempo=float(caso.get("time") or 0)))
    return casos


def _pids_excel(arquivo: Path) -> set[str]:
    if not arquivo.is_file():
        return set()
    texto = arquivo.read_text(encoding="utf-8", errors="replace")
    pids = set()
    for linha in csv.reader(io.StringIO(texto)):
        if len(linha) > 1 and linha[0].upper() == "EXCEL.EXE":
            pids.add(linha[1])
    return pids


def consolidar(pasta: Path) -> tuple[int, str]:
    etapas = _ler_etapas(pasta)
    problemas: list[str] = []
    linhas_testes, linhas_etapas = [], []
    totais = dict(passed=0, failed=0, error=0, skipped=0)
    for et in etapas:
        log = pasta / f"{et['id']}.log"
        texto = log.read_text(encoding="utf-8", errors="replace") if log.is_file() else ""
        casos = _casos(pasta / f"{et['id']}.xml")
        cont = dict(passed=0, failed=0, error=0, skipped=0)
        for c in casos:
            cont[c["resultado"]] += 1
            linhas_testes.append(f"| {et['id']} | {et['categoria']} | `{c['nome']}` | {c['resultado']} | {c['tempo']:.1f} |")
        for k in totais:
            totais[k] += cont[k]
        fatal = texto.count("Windows fatal exception")
        rej = sum(1 for l in texto.splitlines()
                  if ("0x80010001" in l or "-2147418111" in l) and not RE_CODIGO_NOME_TESTE.search(l))
        desc = sum(1 for l in texto.splitlines() if "0x80010108" in l)
        sessoes = [l for l in texto.splitlines() if "[excel_com]" in l]
        nao_encerradas = [l for l in sessoes if "processo_encerrado" not in l]
        linhas_etapas.append(
            f"| {et['id']} | {et['categoria']} | `{et['alvo']}` | {et['rc']} | {cont['passed']} | "
            f"{cont['failed']} | {cont['error']} | {cont['skipped']} | {len(sessoes)} | {rej} | {desc} | {fatal} |")
        if et["rc"] != 0:
            problemas.append(f"{et['id']}: código de saída {et['rc']}")
        if cont["failed"] or cont["error"]:
            problemas.append(f"{et['id']}: {cont['failed']} falha(s), {cont['error']} erro(s)")
        if et["categoria"] in USA_HELPER and (fatal or rej):
            problemas.append(f"{et['id']}: {rej}× 0x80010001 e {fatal}× 'Windows fatal exception'")
        # Na etapa infra as sessões são simuladas (ole32/pywin32 falsos, pid 777) e
        # alguns testes provam justamente o caminho TerminateProcess: não são Excel real.
        if nao_encerradas and et["categoria"] != "infra":
            problemas.append(f"{et['id']}: {len(nao_encerradas)} sessão(ões) sem processo_encerrado")
    novos = _pids_excel(pasta / "excel_depois.csv") - _pids_excel(pasta / "excel_antes.csv")
    if novos:
        problemas.append(f"EXCEL.EXE residual: pids {sorted(novos)}")
    cab = (pasta / "ambiente.txt").read_text(encoding="utf-8", errors="replace") if (pasta / "ambiente.txt").is_file() else ""
    md = ["# Relação consolidada da validação Excel COM 12.34", "", "```", cab.strip(), "```", "",
          "## Categorias", ""] + [f"- **{k}**: {v}" for k, v in CATEGORIAS.items()] + [
          "", "## Totais", "",
          f"- aprovados {totais['passed']}, falhas {totais['failed']}, erros {totais['error']}, pulados {totais['skipped']}",
          f"- EXCEL.EXE residual: {'nenhum' if not novos else sorted(novos)}",
          f"- veredito: **{'APROVADO' if not problemas else 'REPROVADO'}**", ""]
    if problemas:
        md += ["### Problemas", ""] + [f"- {p}" for p in problemas] + [""]
    md += ["## Etapas", "",
           "| etapa | categoria | alvo | saída | ok | falhas | erros | pulados | sessões helper | 0x80010001 | 0x80010108 | fatal |",
           "|---|---|---|---|---|---|---|---|---|---|---|---|"] + linhas_etapas + [
           "", "## Testes executados", "", "| etapa | categoria | teste | resultado | s |", "|---|---|---|---|---|"] + linhas_testes
    (pasta / "RELACAO_TESTES.md").write_text("\n".join(md) + "\n", encoding="utf-8")
    resumo = (f"aprovados={totais['passed']} falhas={totais['failed']} erros={totais['error']} "
              f"pulados={totais['skipped']} problemas={len(problemas)}")
    return (1 if problemas else 0), resumo


if __name__ == "__main__":
    codigo, resumo = consolidar(Path(sys.argv[1]))
    print(resumo)
    print("VEREDITO:", "APROVADO" if codigo == 0 else "REPROVADO")
    raise SystemExit(codigo)
