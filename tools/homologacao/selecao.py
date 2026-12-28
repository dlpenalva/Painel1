"""Priorização local de IDs pytest. Só a recomendação dirigida aplica filtros."""
from __future__ import annotations

from collections import defaultdict, deque
from functools import lru_cache
from pathlib import Path
import re
import subprocess

RAIZ = Path(__file__).resolve().parents[2]
ETAPAS = ("estrutura", "economia", "criticos", "integracao", "compatibilidade", "regressao")
IMPEDITIVAS = ("estrutura", "economia", "criticos")
# Dependências semânticas complementam imports: páginas Streamlit, arquivos lidos por
# Path e planilhas geradas não formam um grafo Python completo. O catálogo recebido
# sempre vem da coleta do executor, inclusive IDs parametrizados e suítes externas.
TEMAS = {
    "motor": ("econom", "motor", "vta", "apuracao", "objeto_processo", "consolidacao", "trava"),
    "retroativos": ("retro", "consum", "represad", "pagamento"),
    "precos": ("preco", "precos", "precisao", "unitari", "percentual", "historico_vu", "fator"),
    "temporalidade": ("temporal", "data_", "efeito", "ciclo", "preclus", "corte", "periodo"),
    "aditivos": ("aditivo", "supress", "remanesc", "quantidade"),
    "documentos": ("document", "termo", "minuta", "apostila", "saneador", "contratada", "dossie"),
    "web": ("pages/", "_ui", "painel", "streamlit", "pagina", "interface", "web"),
    "template": ("templates/", "coleta", "xlsx", "masterfile", "formulas", "geometria"),
    "infraestrutura": ("tools/homologacao/", ".github/", "conftest", "gate_diferencial", "homologar.cmd"),
}


def categorias(arquivo):
    caminho = arquivo.replace("\\", "/").lower()
    return {nome for nome, termos in TEMAS.items() if any(t in caminho for t in termos)}


def _git(raiz, *args):
    return subprocess.check_output(["git", "-C", str(raiz), *args])


def _nomes_git(raiz, *args):
    return [s.decode("utf-8", "surrogateescape") for s in _git(raiz, *args).split(b"\0") if s]


def alterados(repo, base):
    """Inclui os dois lados de renomeações e mudanças locais desde a bifurcação."""
    commit = _git(repo, "rev-parse", "--verify", "--end-of-options", f"{base}^{{commit}}").strip().decode()
    comum = _git(repo, "merge-base", commit, "HEAD").strip().decode()
    # Separar os diffs preserva inclusive arquivos editados no índice e revertidos no disco.
    arquivos = set(_nomes_git(repo, "diff", "--no-renames", "--name-only", "-z", comum, "HEAD", "--"))
    arquivos.update(_nomes_git(repo, "diff", "--cached", "--no-renames", "--name-only", "-z", "HEAD", "--"))
    arquivos.update(_nomes_git(repo, "diff", "--no-renames", "--name-only", "-z", "--"))
    arquivos.update(_nomes_git(repo, "ls-files", "-z", "--others", "--exclude-standard"))
    return sorted(arquivos)


@lru_cache(maxsize=16)
def _prioridades(raiz):
    # Reutiliza os próprios alvos do gate econômico Python antes das provas mais caras.
    workflow = (raiz / ".github/workflows/gate-economico-cl8us.yml").read_text(encoding="utf-8")
    versoes = (raiz / "_versao.py").read_text(encoding="utf-8")
    versoes = {v.replace(".", "") for v in re.findall(r'^(?:CL8US|COLETA)_VERSION\s*=\s*["\']([\d.]+)', versoes, re.M)}
    job_python = workflow.partition("  gate-economico-python:")[2].partition("\n  gate-economico-oraculo-")[0]
    nucleo = set(re.findall(r'tests/(test_\w+\.py)', job_python))
    return nucleo, versoes


def etapa(nodeid, raiz=RAIZ):
    arquivo, _, teste = nodeid.replace("\\", "/").partition("::")
    nome = Path(arquivo).name.lower()
    nucleo, versoes = _prioridades(Path(raiz))
    if any(t in nome for t in ("seguranca_xlsx", "verificar_versionamento", "geometria_workbook")):
        return "estrutura"
    if nome in nucleo and not any(m in teste.lower() for m in ("nativo", "test_lo_")):
        return "economia"
    if any(re.search(rf"(?<!\d){v}(?!\d)", nome) for v in versoes) or "complementar_pcs_zero" in nome:
        return "criticos"
    if "compat" in nome or "legad" in nome:
        return "compatibilidade"
    if any(t in nome for t in ("integracao", "retroativo", "convergencia", "libreoffice", "excel_real")):
        return "integracao"
    return "regressao"


def ordenar(nodeids, raiz=RAIZ):
    """Ordenação estável: todos os IDs e parâmetros da coleta permanecem presentes."""
    return sorted(nodeids, key=lambda node: ETAPAS.index(etapa(node, raiz)))


def intermediaria(nodeids, afetados, raiz=RAIZ):
    """Etapas impeditivas completas e, das demais, as integrações alcançadas pela alteração."""
    afetados = set(afetados)
    return [n for n in ordenar(nodeids, raiz) if etapa(n, raiz) in IMPEDITIVAS
            or (n in afetados and etapa(n, raiz) == "integracao")]


def _dependentes(raiz, alteracoes):
    fontes = _nomes_git(raiz, "ls-files", "--cached", "--others", "--exclude-standard", "-z", "--", "*.py")
    modulos = defaultdict(set)
    for nome in fontes:
        modulos[Path(nome).stem].add(nome)
    consumidores = defaultdict(set)
    for nome in fontes:
        fonte = raiz / nome
        if not fonte.exists():
            continue
        texto = fonte.read_text(encoding="utf-8-sig")
        # Inclui imports, imports locais e referências literais em testes que leem código.
        for token in set(re.findall(r"[\w]+", texto)) & modulos.keys():
            for origem in modulos[token]:
                consumidores[origem].add(nome)
    visitados = set(alteracoes)
    fila = deque(alteracoes)
    while fila:
        for consumidor in consumidores[fila.popleft()] - visitados:
            visitados.add(consumidor)
            fila.append(consumidor)
    return visitados


def selecionar(nodeids, arquivos, raiz=RAIZ):
    """Recomendação para desenvolvimento. Incerteza ou falha de leitura amplia ao catálogo."""
    raiz = Path(raiz)
    ids = ordenar(nodeids, raiz)
    arquivos = [a.replace("\\", "/") for a in arquivos]
    if not arquivos:
        return ids
    temas = set()
    for arquivo in arquivos:
        classificados = categorias(arquivo)
        if ("infraestrutura" in classificados or not arquivo.endswith(".py")
                or not (raiz / arquivo).is_file()):
            return ids
        if Path(arquivo).name.startswith("test_"):
            continue
        if not classificados:
            return ids
        temas.update(classificados)
    try:
        relacionados = _dependentes(raiz, arquivos)
    except (OSError, UnicodeError, subprocess.CalledProcessError):
        return ids
    # Mudanças de produto preservam as sentinelas do gate, além dos testes com
    # dependência transitiva ou ligação temática. IDs externos ficam no plano.
    escolhidos = []
    for node in ids:
        caminho = node.replace("\\", "/").partition("::")[0]
        nomes = {caminho, f"tests/{caminho}"}
        if (nomes & relacionados or (temas and etapa(node, raiz) in ("estrutura", "economia", "criticos"))
                or temas & categorias(node) or not any((raiz / n).is_file() for n in nomes)):
            escolhidos.append(node)
    return escolhidos or ids
