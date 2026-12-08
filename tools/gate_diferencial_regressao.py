"""Gate diferencial da regressão integral: candidata × base de produção.

Compara relatórios JUnit das duas árvores, teste a teste. Não transforma
falhas em aprovação: a regressão integral continua vermelha enquanto houver
falha. Este gate responde a outra pergunta — se a candidata introduz algo
que a produção não tem:

* BLOQUEANTE: falha/erro da candidata ausente na base (regressão nova);
  falha compartilhada cujo corpo normalizado difere da base sem
  classificação explícita; teste da base removido ou novamente pulado na
  candidata sem classificação; quantidade de fatias diferente da esperada.
* INFORMATIVO: falha compartilhada idêntica (preexistente, ainda pendente de
  decisão do usuário); falha da base aprovada na candidata.

Uso:
    python tools/gate_diferencial_regressao.py --candidata DIR --base DIR \
        --versao-candidata _versao.py --versao-base base_versao.py \
        --classificadas docs/regressao_pr217_classificacao.json --fatias 4
"""
from __future__ import annotations

import argparse
import json
import re
import runpy
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

BLOQUEANTES = ("nova_falha", "divergente_nao_classificada", "removido", "novo_skip")
GRUPOS = (
    "nova_falha", "divergente_nao_classificada", "removido", "novo_skip",
    "divergente_classificada", "preexistente_identica", "corrigida_na_candidata",
)


def carregar_junit(diretorio: Path) -> tuple[dict[str, tuple[str, str]], int]:
    arquivos = sorted(diretorio.rglob("*.xml"))
    resultado: dict[str, tuple[str, str]] = {}
    for arquivo in arquivos:
        for caso in ET.parse(arquivo).getroot().iter("testcase"):
            chave = f"{caso.get('classname', '')}::{caso.get('name', '')}"
            estado, corpo = "aprovado", ""
            for filho in caso:
                if filho.tag in ("failure", "error"):
                    estado = "falha"
                    corpo = (filho.get("message") or "") + "\n" + (filho.text or "")
                elif filho.tag == "skipped" and estado == "aprovado":
                    estado = "pulado"
            if chave in resultado:
                raise SystemExit(f"Teste duplicado entre fatias: {chave}")
            resultado[chave] = (estado, corpo)
    return resultado, len(arquivos)


def _versoes(caminho: Path) -> list[str]:
    ns = runpy.run_path(str(caminho))
    return [str(ns["CL8US_VERSION"]), str(ns["COLETA_VERSION"])]


def normalizador(versoes_candidata: list[str], versoes_base: list[str]):
    """Neutraliza endereços, caminhos, linhas, tempos e o número de versão."""
    pares = sorted(zip(versoes_candidata, versoes_base), key=lambda p: -len(p[0]))

    def normalizar(texto: str) -> str:
        texto = re.sub(r"0x[0-9a-fA-F]+", "0x", texto)
        texto = re.sub(r"/home/runner/work/[^/\s]+/[^/\s]+/", "", texto)
        texto = re.sub(r"(\.py):\d+", r"\1", texto)
        texto = re.sub(r"\b\d+\.\d+s\b", "Ns", texto)
        for cand, base in pares:
            if cand != base:
                texto = re.sub(rf"(?<![\d.]){re.escape(cand)}(?!\d)", base, texto)
        return texto

    return normalizar


def avaliar(cand, base, normalizar, classificadas: dict[str, dict]) -> dict[str, list]:
    grupos: dict[str, list] = {g: [] for g in GRUPOS}
    for chave, (estado, corpo) in sorted(cand.items()):
        estado_base, corpo_base = base.get(chave, ("ausente", ""))
        if estado == "falha":
            if estado_base != "falha":
                grupos["nova_falha"].append((chave, f"base: {estado_base}"))
            elif normalizar(corpo) == normalizar(corpo_base):
                grupos["preexistente_identica"].append((chave, ""))
            elif chave in classificadas:
                grupos["divergente_classificada"].append((chave, classificadas[chave]["classe"]))
            else:
                grupos["divergente_nao_classificada"].append((chave, ""))
        elif estado == "pulado" and estado_base == "aprovado" and chave not in classificadas:
            grupos["novo_skip"].append((chave, ""))
        elif estado == "aprovado" and estado_base == "falha":
            grupos["corrigida_na_candidata"].append((chave, ""))
    for chave, (estado_base, _) in sorted(base.items()):
        if chave not in cand and estado_base != "pulado" and chave not in classificadas:
            grupos["removido"].append((chave, f"base: {estado_base}"))
    return grupos


def contagem(resultados) -> dict[str, int]:
    saida = {"aprovado": 0, "falha": 0, "pulado": 0}
    for estado, _ in resultados.values():
        saida[estado] += 1
    return saida


def main(argv=None) -> int:
    p = argparse.ArgumentParser()
    p.add_argument("--candidata", type=Path, required=True)
    p.add_argument("--base", type=Path, required=True)
    p.add_argument("--versao-candidata", type=Path, required=True)
    p.add_argument("--versao-base", type=Path, required=True)
    p.add_argument("--classificadas", type=Path, required=True)
    p.add_argument("--fatias", type=int, required=True)
    p.add_argument("--resumo", type=Path)
    a = p.parse_args(argv)

    cand, n_cand = carregar_junit(a.candidata)
    base, n_base = carregar_junit(a.base)
    classificadas = json.loads(a.classificadas.read_text(encoding="utf-8"))["classificadas"]
    for chave, item in classificadas.items():
        if not item.get("classe") or not item.get("justificativa"):
            raise SystemExit(f"Classificação incompleta: {chave}")
    grupos = avaliar(
        cand, base,
        normalizador(_versoes(a.versao_candidata), _versoes(a.versao_base)),
        classificadas,
    )
    linhas = [
        "## Gate diferencial PR 217 — candidata × base de produção",
        f"Fatias: candidata {n_cand}, base {n_base} (esperadas {a.fatias}).",
        f"Candidata: {contagem(cand)}. Base: {contagem(base)}.",
        "",
    ]
    for grupo in GRUPOS:
        itens = grupos[grupo]
        marca = "BLOQUEANTE" if grupo in BLOQUEANTES else "informativo"
        linhas.append(f"### {grupo} ({marca}): {len(itens)}")
        linhas += [f"- {k}" + (f" — {d}" if d else "") for k, d in itens]
        linhas.append("")
    falhou = n_cand != a.fatias or n_base != a.fatias or any(grupos[g] for g in BLOQUEANTES)
    linhas.append("RESULTADO: " + (
        "REPROVADO" if falhou
        else "SEM REGRESSÃO NOVA (falhas preexistentes permanecem pendentes de decisão)"
    ))
    texto = "\n".join(linhas)
    print(texto)
    if a.resumo:
        with a.resumo.open("a", encoding="utf-8") as f:
            f.write(texto + "\n")
    return 1 if falhou else 0


if __name__ == "__main__":
    sys.exit(main())
