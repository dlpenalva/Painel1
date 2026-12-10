"""Gate diferencial da regressão integral: candidata × base de produção.

Compara relatórios JUnit das duas árvores, teste a teste. Não transforma
falhas em aprovação: a regressão integral continua vermelha enquanto houver
falha. Este gate responde a outra pergunta — se a candidata introduz algo
que a produção não tem.

BLOQUEANTE:
* nova_falha: falha/erro da candidata que não falha na base;
* divergente_nao_classificada: falha compartilhada cujo corpo normalizado
  difere da base sem classificação;
* classificacao_desatualizada: falha classificada cuja evidência mudou — as
  assinaturas (SHA-256 do corpo normalizado da candidata e da base) não
  conferem com as registradas na auditoria. Uma classificação vale para a
  evidência auditada, não para o identificador do teste;
* classificacao_orfa: classificação de teste que não é mais falha
  divergente (deve ser removida do registro);
* removido: teste da base ausente na candidata;
* novo_skip: teste aprovado OU reprovado na base e pulado na candidata
  (uma falha não pode "sumir" virando skip).
INFORMATIVO: falha compartilhada idêntica (preexistente, ainda pendente de
decisão do usuário); divergência classificada com assinatura conferida;
falha da base aprovada na candidata.

Normalização: neutraliza apenas ruído não econômico — endereços de memória,
caminhos do runner, números de linha de arquivos .py, durações "in N.NNs" e
o número de versão somente em contexto de versão (entre aspas exatas ou após
"Cl8us"/"Coleta"). Números soltos nunca são alterados, de modo que uma
diferença monetária continua a diferenciar os corpos.

Uso:
    python tools/gate_diferencial_regressao.py --candidata DIR --base DIR \
        --versao-candidata _versao.py --versao-base base_versao.py \
        --classificadas docs/regressao_pr217_classificacao.json --fatias 4
    (--assinaturas imprime as assinaturas das falhas divergentes, para
    registrar uma classificação depois de auditada)
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import runpy
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

BLOQUEANTES = (
    "nova_falha", "divergente_nao_classificada", "classificacao_desatualizada",
    "classificacao_orfa", "removido", "novo_skip",
)
GRUPOS = BLOQUEANTES + (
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
    """Neutraliza ruído não econômico; nunca altera números soltos."""
    pares = [(c, b) for c, b in zip(versoes_candidata, versoes_base) if c != b]

    def normalizar(texto: str) -> str:
        texto = re.sub(r"0x[0-9a-fA-F]+", "0x", texto)
        texto = re.sub(r"/home/runner/work/[^/\s]+/[^/\s]+/", "", texto)
        texto = re.sub(r"(\.py):\d+", r"\1", texto)
        texto = re.sub(r"\bin \d+\.\d+s\b", "in Ns", texto)
        for cand, base in pares:
            v = re.escape(cand)
            texto = re.sub(rf"(['\"]){v}\1", rf"\g<1>{base}\g<1>", texto)
            texto = re.sub(rf"\b(Cl8us|Coleta)( v?){v}(?![\d.])", rf"\g<1>\g<2>{base}", texto)
        return texto

    return normalizar


def assinatura(texto_normalizado: str) -> str:
    return hashlib.sha256(texto_normalizado.encode("utf-8")).hexdigest()


def avaliar(cand, base, normalizar, classificadas: dict[str, dict]) -> dict[str, list]:
    grupos: dict[str, list] = {g: [] for g in GRUPOS}
    usadas: set[str] = set()
    for chave, (estado, corpo) in sorted(cand.items()):
        estado_base, corpo_base = base.get(chave, ("ausente", ""))
        if estado == "falha":
            if estado_base != "falha":
                grupos["nova_falha"].append((chave, f"base: {estado_base}"))
                continue
            nc, nb = normalizar(corpo), normalizar(corpo_base)
            if nc == nb:
                grupos["preexistente_identica"].append((chave, ""))
            elif chave in classificadas:
                usadas.add(chave)
                item = classificadas[chave]
                if (item.get("assinatura_candidata") == assinatura(nc)
                        and item.get("assinatura_base") == assinatura(nb)):
                    grupos["divergente_classificada"].append((chave, item["classe"]))
                else:
                    grupos["classificacao_desatualizada"].append(
                        (chave, "evidência difere da auditada"))
            else:
                grupos["divergente_nao_classificada"].append((chave, ""))
        elif estado == "pulado" and estado_base in ("aprovado", "falha"):
            grupos["novo_skip"].append((chave, f"base: {estado_base}"))
        elif estado == "aprovado" and estado_base == "falha":
            grupos["corrigida_na_candidata"].append((chave, ""))
    for chave, (estado_base, _) in sorted(base.items()):
        if chave not in cand:
            grupos["removido"].append((chave, f"base: {estado_base}"))
    for chave in sorted(set(classificadas) - usadas):
        grupos["classificacao_orfa"].append((chave, "não é falha divergente nesta execução"))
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
    p.add_argument("--assinaturas", action="store_true")
    a = p.parse_args(argv)

    cand, n_cand = carregar_junit(a.candidata)
    base, n_base = carregar_junit(a.base)
    normalizar = normalizador(_versoes(a.versao_candidata), _versoes(a.versao_base))
    if a.assinaturas:
        for chave, (estado, corpo) in sorted(cand.items()):
            eb, cb = base.get(chave, ("ausente", ""))
            if estado == "falha" and eb == "falha" and normalizar(corpo) != normalizar(cb):
                print(json.dumps({chave: {
                    "assinatura_candidata": assinatura(normalizar(corpo)),
                    "assinatura_base": assinatura(normalizar(cb))}}, ensure_ascii=False))
        return 0
    classificadas = json.loads(a.classificadas.read_text(encoding="utf-8"))["classificadas"]
    for chave, item in classificadas.items():
        faltam = [k for k in ("classe", "justificativa", "assinatura_candidata", "assinatura_base")
                  if not item.get(k)]
        if faltam:
            raise SystemExit(f"Classificação incompleta ({', '.join(faltam)}): {chave}")
    grupos = avaliar(cand, base, normalizar, classificadas)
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
