"""Executor serial do Cl8us. A coleta, as fases e os relatórios pertencem a uma execução."""
import argparse
import ast
from collections import Counter, defaultdict
from contextlib import contextmanager
import csv
import hashlib
import importlib.metadata
import io
import json
import os
from pathlib import Path
import platform
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import time
import uuid

import ambiente
import selecao
from plugin_homologacao import banco, digest, eventos, gravar, iniciar_banco, serializar


AQUI = Path(__file__).resolve().parent
RAIZ = AQUI.parents[1]
COMPLEMENTAR = AQUI / ".complementar/test_complementar_pcs_zero_1243.py"
MAX_TENTATIVAS = 3


def atomico(path, texto):
    tmp = path.with_name(path.name + "." + uuid.uuid4().hex + ".tmp")
    with tmp.open("w", encoding="utf-8", newline="") as arq:
        arq.write(texto)
        arq.flush()
        os.fsync(arq.fileno())
    os.replace(tmp, path)


@contextmanager
def trava(path):
    """Trava do SO é liberada mesmo após terminação abrupta do seu dono."""
    arq = path.open("a+b")
    try:
        if path.stat().st_size == 0:
            arq.write(b"0")
            arq.flush()
        arq.seek(0)
        if os.name == "nt":
            import msvcrt
            msvcrt.locking(arq.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(arq, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError as exc:
        arq.close()
        raise ValueError(f"Homologação em andamento: {path}") from exc
    try:
        yield
    finally:
        arq.close()


def arquivo_hash(path):
    with path.open("rb") as arq:
        return hashlib.file_digest(arq, "sha256").hexdigest()


def git(repo, *args):
    return subprocess.check_output(["git", "-C", str(repo), *args])


def arvore(repo):
    sha = git(repo, "rev-parse", "HEAD").decode().strip()
    estado = git(repo, "status", "--porcelain=v1", "-z", "--untracked-files=all")
    alterados = git(repo, "diff", "--name-only", "--no-renames", "-z", "HEAD")
    novos = git(repo, "ls-files", "-z", "--others", "--exclude-standard")
    conteudo = {}
    for nome in set((alterados + novos).split(b"\0")) - {b""}:
        path = repo / os.fsdecode(nome)
        conteudo[os.fsdecode(nome)] = arquivo_hash(path) if path.is_file() else None
    return {"sha": sha, "limpa": not estado, "estado": digest([estado.hex(), conteudo])}


def identidade(repo, config, exigir_limpa=True):
    estado = arvore(repo)
    if exigir_limpa and config["modo"] == "integral" and not estado["limpa"]:
        raise ValueError("A homologação integral exige worktree limpa.")
    versoes = {}
    for st in ast.parse((repo / "_versao.py").read_text(encoding="utf-8")).body:
        if isinstance(st, ast.Assign) and isinstance(st.targets[0], ast.Name):
            chave = st.targets[0].id
            if chave in ("CL8US_VERSION", "COLETA_VERSION"):
                versoes[chave] = ast.literal_eval(st.value)
    if set(versoes) != {"CL8US_VERSION", "COLETA_VERSION"}:
        raise ValueError("Versões do produto incompletas.")
    scripts = list(AQUI.glob("*.py"))
    if config["complementar"]:
        scripts.append(Path(config["complementar"]))
    py = sorted((dist.metadata.get("Name", ""), dist.version) for dist in importlib.metadata.distributions())
    return dict(arvore=estado, versoes=versoes, configuracao=config, repo=str(repo),
                template=arquivo_hash(repo / "templates/Coleta_Reajuste.xlsx"),
                scripts={str(p): arquivo_hash(p) for p in scripts},
                python=[sys.executable, sys.version, platform.platform(), platform.node()],
                pacotes=py, office=ambiente.dependencias_externas(), memoria=ambiente.configuracao_memoria(),
                ambiente=digest({k: v for k, v in os.environ.items() if k.startswith(("PYTEST", "RUN_", "CL8US_", "AUD_"))
                                 or k in ("PATH", "VIRTUAL_ENV", "PYTHONPATH")
                                 # PID do Excel do usuário muda a cada abertura e não afeta o que é testado.
                                 if k != "CL8US_HOMOLOG_EXCEL_DO_USUARIO"}))


def contexto(meta, tentativa):
    return {**{k: meta[k] for k in ("execucao", "identidade", "sha", "cl8us", "coleta")}, "tentativa": tentativa}


def salvar_meta(pasta, dados):
    atomico(pasta / "meta.json", serializar({"dados": dados, "hash": digest(dados)}))


def carregar_meta(pasta):
    envelope = json.loads((pasta / "meta.json").read_text(encoding="utf-8"))
    dados = envelope["dados"]
    if (digest(dados) != envelope["hash"] or dados["execucao"] != pasta.name
            or digest(dados["entrada"]) != dados["identidade"]):
        raise ValueError("Metadados de execução incompletos ou alterados.")
    return dados


def ambiente_pytest(meta, pasta, tentativa, selecao_path):
    repo = meta["entrada"]["repo"]
    local = pasta / tentativa
    local.mkdir()
    env = dict(os.environ, HOMOLOGACAO_PASTA=str(pasta), HOMOLOGACAO_RAIZ=repo,
               HOMOLOGACAO_CONTEXTO=serializar(contexto(meta, tentativa)),
               HOMOLOGACAO_SELECAO=str(selecao_path), PYTHONUNBUFFERED="1", PYTHONDONTWRITEBYTECODE="1",
               PYTHONIOENCODING="utf-8", PYTHONHASHSEED="0", AUD_TMP=str(local / "auditoria"),
               PYTHONPATH=os.pathsep.join((str(AQUI), repo, str(Path(repo) / "tests"))),
               RUN_EXCEL_INTEGRATION="0" if meta["config"]["python"] else "1",
               # Sem LibreOffice, RUN_AUDITORIA_EXCEL=1 recalcula os mesmos casos no Excel nativo (consta da identidade).
               RUN_AUDITORIA_EXCEL="1" if os.environ.get("RUN_AUDITORIA_EXCEL") == "1" and not meta["config"]["python"] else "0",
               RUN_AUDITORIA_LO="0" if meta["config"]["python"] else "1")
    for chave in ("RESULTADOS_BASELINE_REGRAVAR", "PYTEST_ADDOPTS", "PYTEST_PLUGINS"):
        env.pop(chave, None)
    Path(env["AUD_TMP"]).mkdir()
    return env


def comando(repo, alvos, pasta_temp, coleta=False):
    return [sys.executable, "-m", "pytest", "-q", "-p", "no:cacheprovider", "-p", "plugin_homologacao",
            "--rootdir", str(repo), "--basetemp", str(pasta_temp), *(["--collect-only"] if coleta else []), *alvos]


def catalogar(meta, pasta):
    config = meta["config"]
    repo = Path(meta["entrada"]["repo"])
    alvos = list(config["alvos"] or [str(repo / "tests")])
    if config["complementar"] and not config["alvos"]:
        alvos.append(config["complementar"])
    arquivo = pasta / "coleta.json"
    atomico(arquivo, "[]")
    env = ambiente_pytest(meta, pasta, "coleta", arquivo)
    with (pasta / "coleta.log").open("wb") as log:
        res = subprocess.run(comando(repo, alvos, pasta / "coleta/tmp", True), env=env, cwd=repo,
                             stdout=log, stderr=subprocess.STDOUT)
    cat = [(e["itens"], e["perfis"]) for _, e in eventos(pasta, meta) if e["evento"] == "catalogo"]
    if res.returncode or len(cat) != 1:
        raise ValueError(f"Coleta incompleta. Consulte {pasta / 'coleta.log'}")
    itens, meta["perfis"] = cat[0]
    ordem = selecao.ordenar(list(itens), raiz=repo)
    if config["base"]:
        afetados = selecao.selecionar(ordem, selecao.alterados(repo, config["base"]), raiz=repo)
        ordem = selecao.intermediaria(ordem, afetados, raiz=repo) if config["modo"] == "intermediaria" else afetados
    if not ordem:
        raise ValueError("Seleção sem testes.")
    if config["modo"] == "integral" and (
            set(ordem) != set(itens) or not any(Path(p) == Path(config["complementar"]) for p in itens.values())):
        raise ValueError("A coleta integral perdeu testes do catálogo ou da suíte complementar.")
    return {node: itens[node] for node in ordem}


def resultados(meta, registros):
    """Uma aprovação exige as três fases aprovadas, sem xfail, e o fim da mesma tentativa."""
    estados = {n: dict(estado="PENDENTE", tentativas=0, duracao=0, tipo="", mensagem="", fases=[],
                       tentativa="") for n in meta["catalogo"]}
    for _, e in registros:
        node = e.get("teste")
        if node not in estados:
            continue
        r = estados[node]
        if e["evento"] == "inicio":
            r.update(estado="INTERROMPIDO", tentativas=r["tentativas"] + 1, duracao=0, fases=[],
                     tipo="", mensagem="", tentativa=e["tentativa"])
        elif r["tentativa"] == e["tentativa"]:
            if e["evento"] == "fase":
                r["duracao"] += e["duracao"]
                r["fases"].append((e["fase"], e["resultado"]))
                if e["resultado"] == "failed":
                    if r["estado"] != "REPROVADO" or r["tipo"] == "INFRAESTRUTURA":
                        r["tipo"] = e["tipo"]
                    r["estado"] = "REPROVADO"
                    r["mensagem"] += e["mensagem"] + "\n"
                elif (e["resultado"] == "skipped" or e["xfail"]) and r["estado"] != "REPROVADO":
                    r.update(estado="SEM_APROVACAO", mensagem=e["mensagem"])
            elif e["evento"] == "fim" and r["estado"] == "INTERROMPIDO" and r["fases"] == [
                    ("setup", "passed"), ("call", "passed"), ("teardown", "passed")]:
                r["estado"] = "APROVADO"
    return estados


def historico(pasta):
    grupos = defaultdict(list)
    for meta_path in pasta.parent.glob("*/meta.json"):
        if meta_path.parent == pasta:
            continue
        try:
            anterior = carregar_meta(meta_path.parent)
            res = resultados(anterior, eventos(meta_path.parent, anterior))
            for n, r in res.items():
                if r["estado"] == "APROVADO":
                    grupos[anterior["grupos"][n]].append(r["duracao"])
        except (OSError, ValueError, KeyError, sqlite3.DatabaseError):
            continue  # Histórico inválido só afeta a previsão. Nunca fornece aprovações.
    return grupos


def mostrar(meta, res, amostras, atual="", pid=None):
    grupos = {k: list(v) for k, v in amostras.items()}
    pendentes = []
    for node, r in res.items():
        grupo = meta["grupos"][node]
        if r["estado"] == "APROVADO":
            grupos.setdefault(grupo, []).append(r["duracao"])
        else:
            pendentes.append(grupo)
    totais = Counter(r["estado"] for r in res.values())
    inicio = time.monotonic() - (time.time() - meta["inicio"])
    print(ambiente.progresso(len(res), totais["APROVADO"], totais["REPROVADO"],
                             totais["INTERROMPIDO"] - int(bool(atual) and res[atual]["estado"] == "INTERROMPIDO"),
                             inicio, atual, pendentes, grupos, pid), flush=True)


def relatorio(meta, pasta, res):
    dados = io.StringIO()
    w = csv.writer(dados, delimiter=";")
    w.writerow(["execucao","sha","cl8us","coleta","grupo","teste","resultado","duracao_s","classe","mensagem","log"])
    for node, r in res.items():
        w.writerow([meta["execucao"], meta["sha"], meta["cl8us"], meta["coleta"], meta["grupos"][node],
                    node, r["estado"], r["duracao"], r["tipo"], r["mensagem"], r["tentativa"] + "/pytest.log"])
    atomico(pasta / "RESULTADOS.csv", "\ufeff" + dados.getvalue())
    contagem = Counter(r["estado"] for r in res.values())
    resumo = (f"Execução {meta['execucao']} | {meta['config']['modo']} | SHA {meta['sha']}\n"
              f"Cl8us {meta['cl8us']} / Coleta {meta['coleta']}\nTotal {len(res)} | {dict(contagem)}\n"
              f"Evidência transacional e resultados individuais em {pasta}\n")
    atomico(pasta / "RELATORIO_FINAL.txt", resumo)
    print(resumo, end="")
    return 0 if res and contagem["APROVADO"] == len(res) else 1


def excel_em_uso():
    """Excel aberto pausa a execução, salvo os PIDs que o usuário declarou serem seus.

    A automação só usa instância privada (DispatchEx) e nunca se anexa a outra, nem a encerra.
    """
    if os.name != "nt":
        return False
    saida = subprocess.check_output(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"])
    abertos = {int(linha[1]) for linha in csv.reader(io.StringIO(saida.decode("ascii", "replace")))
               if len(linha) > 1 and linha[0].lower() == "excel.exe"}
    permitidos = {int(p) for p in os.environ.get("CL8US_HOMOLOG_EXCEL_DO_USUARIO", "").replace(",", " ").split()}
    return bool(abertos - permitidos)


def executar_lote(meta, pasta, nodes, registros, amostras):
    repo = Path(meta["entrada"]["repo"])
    tentativa = uuid.uuid4().hex
    selecao_path = pasta / (tentativa + ".json")
    atomico(selecao_path, serializar(nodes))
    env = ambiente_pytest(meta, pasta, tentativa, selecao_path)
    local = pasta / tentativa
    cmd = comando(repo, list(dict.fromkeys(meta["catalogo"][n] for n in nodes)), local / "tmp")
    ctx = contexto(meta, tentativa)
    gravar(pasta, ctx, "grupo_inicio", testes=nodes)
    ultimo = registros[-1][0] if registros else 0
    pids = []
    motivo = ""
    prazo = time.monotonic() + 60 * (20 + 4 * len(nodes))
    ultima_tela = 0
    with (local / "pytest.log").open("wb") as log:
        worker = subprocess.Popen(cmd, cwd=repo, env=env, stdout=log, stderr=subprocess.STDOUT,
                                  stdin=subprocess.DEVNULL)
        try:
            while worker.poll() is None:
                novos = eventos(pasta, meta, ultimo)
                if novos:
                    registros.extend(novos)
                    ultimo = novos[-1][0]
                    pids.extend(e["pid"] for _, e in novos if e["evento"] == "excel")
                processos = [worker.pid, *pids]
                pressao = ambiente.motivo_memoria(ambiente.memoria(processos))
                if pressao and not motivo:
                    motivo = pressao
                    (pasta / "MEMORIA").touch()
                    print(f"Suspensa a abertura de casos: {motivo}", flush=True)
                if time.monotonic() > prazo:
                    motivo = "Tempo limite do grupo"
                    break
                if time.monotonic() >= ultima_tela + 5:
                    res = resultados(meta, registros)
                    atual = next((n for n in nodes if res[n]["tentativa"] == tentativa
                                  and res[n]["estado"] == "INTERROMPIDO"), "")
                    mostrar(meta, res, amostras, atual, processos)
                    ultima_tela = time.monotonic()
                try:
                    worker.wait(timeout=1)
                except subprocess.TimeoutExpired:
                    pass
        except KeyboardInterrupt:
            motivo = "Interrupção solicitada"
        finally:
            if worker.poll() is None:
                (pasta / "PARAR").touch()
                try:
                    worker.wait(timeout=60)
                except (subprocess.TimeoutExpired, KeyboardInterrupt):
                    worker.terminate()  # handle de Popen do nosso próprio pytest
                    worker.wait(timeout=15)
    registros.extend(eventos(pasta, meta, ultimo))
    gravar(pasta, ctx, "grupo_fim", codigo=worker.returncode, motivo=motivo, log=str(local / "pytest.log"))
    if motivo or (pasta / "PARAR").exists():
        print(motivo or "Parada solicitada", flush=True)
        return "memoria" if (pasta / "MEMORIA").exists() and not (pasta / "PARAR").exists() else False
    if any(e["evento"] == "pausa_memoria" for _, e in registros if e["tentativa"] == tentativa):
        return "memoria"
    if worker.returncode not in (0, 1):
        print(f"Pytest encerrou com código {worker.returncode}. Consulte {local / 'pytest.log'}", flush=True)
        return False
    abertos = {e["teste"] for _, e in registros if e["tentativa"] == tentativa and e["evento"] == "inicio"} - {
        e["teste"] for _, e in registros if e["tentativa"] == tentativa and e["evento"] == "fim"}
    if worker.returncode == 1 and abertos:
        # Processo encerrado de fora no meio de um teste: ele fica interrompido e os concluídos são preservados.
        print(f"Pytest encerrado durante {sorted(abertos)}. Use continuar.", flush=True)
        return False
    # Código 1 sem reprovação individual pode ter origem em erro global do pytest.
    if worker.returncode == 1 and not any(
            e["evento"] == "fase" and e["resultado"] == "failed"
            for _, e in registros if e["tentativa"] == tentativa):
        gravar(pasta, ctx, "invalidada", motivo=f"Erro de sessão pytest. Consulte {local / 'pytest.log'}")
        return False
    return True


def validar_entrada(meta, repo, pasta):
    if digest(identidade(repo, meta["config"])) != meta["identidade"]:
        raise ValueError("SHA, árvore, template, testes, configuração ou dependências mudaram. Inicie nova execução.")
    with banco(pasta) as db:
        if db.execute("PRAGMA integrity_check").fetchone() != ("ok",):
            raise ValueError("Banco de evidências corrompido.")
    for caminho, esperado in meta["fontes"].items():
        if arquivo_hash(Path(caminho)) != esperado:
            raise ValueError(f"Arquivo de teste mudou: {caminho}")
    if any(e["evento"] == "invalidada" for _, e in eventos(pasta, meta)):
        raise ValueError("A execução foi invalidada. Preserve a evidência e inicie uma nova.")


def isolar(fonte, perfis, so_python):
    """Processo próprio só para o teste que usa Office e não compartilha preparo com os demais do arquivo.

    Preparo de módulo ou sessão (o oráculo recalcula todas as Coletas uma vez) seria refeito a cada teste.
    """
    compartilhado = re.search(r'scope\s*=\s*["\'](?:module|session|package|class)["\']', fonte)
    return not so_python and not compartilhado and bool({"excel", "libreoffice"} & set(perfis))


def executar(meta, pasta, acao):
    repo = Path(meta["entrada"]["repo"])
    validar_entrada(meta, repo, pasta)
    registros = eventos(pasta, meta)
    res = resultados(meta, registros)
    amostras = historico(pasta)
    (pasta / "PARAR").unlink(missing_ok=True)
    (pasta / "MEMORIA").unlink(missing_ok=True)
    textos = {path: Path(path).read_text(encoding="utf-8-sig") for path in set(meta["catalogo"].values())}
    for etapa in selecao.ETAPAS:
        nodes_etapa = [n for n in meta["ordem"] if meta["grupos"][n] == etapa]
        if not nodes_etapa:
            continue
        lotes = {}
        for n in nodes_etapa:
            r = res[n]
            elegivel = r["estado"] == "REPROVADO" and r["tipo"] == "INFRAESTRUTURA"
            if (r["estado"] in ("PENDENTE", "INTERROMPIDO") and acao != "repetir") or elegivel:
                if r["tentativas"] < MAX_TENTATIVAS:
                    fonte = meta["catalogo"][n]
                    chave = n if isolar(textos[fonte], meta["perfis"][n], meta["config"]["python"]) else fonte
                    lotes.setdefault(chave, []).append(n)
        for nodes in lotes.values():
            pausas = 0
            while nodes:
                if arvore(repo) != meta["entrada"]["arvore"]:
                    gravar(pasta, contexto(meta, "executor"), "invalidada", motivo="Worktree mudou durante a execução")
                    raise ValueError("Worktree mudou. Execução invalidada.")
                if not ambiente.aguardar_memoria():
                    print("Pausa por pressão de memória. Use continuar após a recuperação.")
                    return 2
                if not meta["config"]["python"] and excel_em_uso():
                    print("Excel já está em uso. Execução pausada antes de abrir o grupo.")
                    return 2
                concluido = executar_lote(meta, pasta, nodes, registros, amostras)
                res = resultados(meta, registros)
                if concluido == "memoria":
                    pausas += 1
                    if pausas >= MAX_TENTATIVAS or not ambiente.aguardar_memoria():
                        relatorio(meta, pasta, res)
                        return 2
                    (pasta / "MEMORIA").unlink(missing_ok=True)
                    nodes = [n for n in nodes if res[n]["tentativas"] < MAX_TENTATIVAS
                             and (res[n]["estado"] in ("PENDENTE", "INTERROMPIDO") or res[n]["tipo"] == "INFRAESTRUTURA")]
                    continue
                if not concluido:
                    relatorio(meta, pasta, res)
                    return 2
                nodes = [n for n in nodes if res[n]["tipo"] == "INFRAESTRUTURA"
                         and res[n]["estado"] == "REPROVADO" and res[n]["tentativas"] < MAX_TENTATIVAS]
        if etapa in selecao.IMPEDITIVAS and any(
                res[n]["estado"] not in ("APROVADO", "SEM_APROVACAO") for n in nodes_etapa):
            # Teste pulado não é aprovação e reprova o relatório final, mas não esconde o resultado das demais etapas.
            print(f"Etapa impeditiva {etapa} tem testes reprovados ou incompletos. Etapas seguintes permanecem pendentes.")
            break
    validar_entrada(meta, repo, pasta)
    return relatorio(meta, pasta, res)


def plano(meta, pasta, amostras):
    """Consulta prévia: o que seria executado e quanto tempo costuma levar. Não executa nem altera a execução atual."""
    catalogo, perfis, repo = meta["catalogo"], meta["perfis"], Path(meta["entrada"]["repo"])
    grupos = {n: selecao.etapa(n, raiz=repo) for n in catalogo}
    por = Counter(p for n in catalogo for p in perfis[n])
    nucleo, _ = selecao._prioridades(repo)
    estruturais = sum(g == "estrutura" for g in grupos.values())
    print(f"Modalidade {meta['config']['modo']} | SHA {meta['sha']} | {len(catalogo)} selecionados de {len(perfis)} no catálogo")
    print(f"Só Python {sum(not perfis[n] for n in catalogo)} | Excel {por['excel']} | LibreOffice {por['libreoffice']} | "
          f"dependência externa {por['externa']} | em mais de uma categoria {sum(len(perfis[n]) > 1 for n in catalogo)}")
    print(f"Estruturais {estruturais} (também contados acima) | "
          f"arquivos que também rodam no gate econômico Python remoto {sum(Path(p).name in nucleo for p in catalogo.values())}")
    quantos = Counter(grupos.values())
    print("Etapas: " + " | ".join(f"{e} {quantos[e]}{' (impeditiva)' if e in selecao.IMPEDITIVAS else ''}" for e in selecao.ETAPAS if quantos[e]))
    print("Independentes entre si: cada arquivo de teste. Os que usam Excel são sempre executados um por vez.")
    print(ambiente.previsao(list(grupos.values()), amostras)["mensagem"])
    atomico(pasta / "PLANO.txt", "\n".join(f"{grupos[n]};{','.join(perfis[n]) or 'python'};{n}" for n in catalogo) + "\n")
    print(f"Lista completa em {pasta / 'PLANO.txt'}")
    return 0


def parse(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("acao", nargs="?", default="iniciar", choices=("iniciar", "continuar", "situacao", "status", "dirigidos", "intermediaria", "plano", "repetir",
                                         "relatorio", "parar"))
    parser.add_argument("--raiz", type=Path, default=RAIZ)
    parser.add_argument("--complementar", type=Path)
    parser.add_argument("--alvo", action="append", default=[], help="Caminho ou nodeid pytest (repetível)")
    parser.add_argument("--base", help="Referência git para recomendar testes dirigidos por diff")
    parser.add_argument("--modalidade", choices=("dirigida", "intermediaria", "integral"), default="integral",
                        help="Modalidade consultada pelo comando plano")
    parser.add_argument("--python", action="store_true", help="Perfil dirigido sem Excel ou LibreOffice")
    return parser.parse_args(argv)


def principal(argv=None):
    args = parse(argv)
    repo = args.raiz.resolve()
    padrao = Path(os.environ.get("LOCALAPPDATA", tempfile.gettempdir())) / "Cl8us" / "homologacao" / digest(str(repo))[:16]
    estado = Path(os.environ.get("HOMOLOGACAO_ESTADO", padrao)).resolve()
    if estado.is_relative_to(repo):
        raise ValueError("A evidência deve ficar fora da worktree.")
    estado.mkdir(parents=True, exist_ok=True)
    atual = estado / "ATUAL"
    leitura = args.acao in ("situacao", "status", "relatorio", "parar")
    consulta = args.acao == "plano"
    if consulta:
        args.acao = {"dirigida": "dirigidos", "integral": "iniciar"}.get(args.modalidade, args.modalidade)
    if args.acao == "intermediaria":
        if args.alvo or args.python:
            raise ValueError("A intermediária define a própria seleção. Use dirigidos para --alvo e --python.")
        args.base = args.base or "origin/main"
    elif args.acao != "dirigidos" and (args.base or args.alvo or args.python):
        raise ValueError("Filtros e perfil Python são exclusivos do comando dirigidos.")
    if args.acao == "dirigidos" and not (args.alvo or args.base):
        args.base = "origin/main"
    if leitura:
        pasta = estado / atual.read_text().strip()
        meta = carregar_meta(pasta)
        if args.acao == "parar":
            (pasta / "PARAR").touch()
            return 0
        registros = eventos(pasta, meta)
        res = resultados(meta, registros)
        if args.acao == "relatorio":
            validar_entrada(meta, repo, pasta)
            return relatorio(meta, pasta, res)
        print(f"Execução {meta['execucao']} | {meta['config']['modo']} | SHA {meta['sha']} | {pasta}")
        em_andamento = ""
        try:
            with trava(pasta / "worker.lock"):
                pass
        except ValueError:
            em_andamento = next((n for n, r in res.items() if r["estado"] == "INTERROMPIDO"), "")
        mostrar(meta, res, historico(pasta), atual=em_andamento)
        return 0
    with trava(estado / "executor.lock"):
        if atual.exists():
            anterior = estado / atual.read_text().strip()
            with trava(anterior / "worker.lock"):
                pass  # Se o supervisor caiu, um filho ainda vivo impede uma nova execução.
        if args.acao in ("iniciar", "dirigidos", "intermediaria"):
            complementar = args.complementar or COMPLEMENTAR
            config = dict(modo={"iniciar": "integral", "dirigidos": "dirigida"}.get(args.acao, args.acao), python=args.python,
                          base=args.base, alvos=args.alvo,
                          complementar=str(complementar.resolve()) if not args.alvo else None)
            # A consulta prévia não exige árvore limpa: nada do que ela mostra vale como evidência.
            info = identidade(repo, config, exigir_limpa=not consulta)
            pasta = estado / uuid.uuid4().hex
            pasta.mkdir()
            iniciar_banco(pasta)
            meta = dict(execucao=pasta.name, sha=info["arvore"]["sha"], identidade=digest(info),
                        cl8us=info["versoes"]["CL8US_VERSION"], coleta=info["versoes"]["COLETA_VERSION"],
                        entrada=info, config=config, inicio=time.time())
            catalogo = catalogar(meta, pasta)
            if consulta:
                return plano({**meta, "catalogo": catalogo}, pasta, historico(pasta))
            meta.update(catalogo=catalogo, ordem=list(catalogo),
                        fontes={p: arquivo_hash(Path(p)) for p in set(catalogo.values())},
                        grupos={n: selecao.etapa(n, raiz=repo) for n in catalogo})
            salvar_meta(pasta, meta)
            atomico(atual, pasta.name)
        else:
            pasta = estado / atual.read_text().strip()
            meta = carregar_meta(pasta)
        if Path(meta["entrada"]["repo"]) != repo:
            raise ValueError("Execução pertence a outra worktree.")
        # Um segundo checkout também precisa aguardar a automação nativa desta máquina.
        if not meta["config"]["python"]:
            with trava(Path(tempfile.gettempdir()) / "Cl8us-homologacao-office.lock"):
                return executar(meta, pasta, args.acao)
        return executar(meta, pasta, args.acao)


if __name__ == "__main__":
    try:
        sys.exit(principal())
    except (OSError, ValueError, KeyError, subprocess.SubprocessError, sqlite3.DatabaseError) as exc:
        print(f"Homologação interrompida: {exc}", file=sys.stderr)
        sys.exit(2)
