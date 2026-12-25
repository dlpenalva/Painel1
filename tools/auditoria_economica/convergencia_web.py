"""Convergência WEB (página Valor Global) × Excel × Python para planilhas recalculadas.

Uso:
  python tools/auditoria_economica/convergencia_web.py <saida.json> <gate_*.xlsx ...>
  python tools/auditoria_economica/convergencia_web.py --comparar <base.json> <cand.json> <saida.json>
Os arquivos precisam estar recalculados (Excel nativo ou LibreOffice). CL8US_REPO (mesma
convenção do harness) aponta outra árvore do Cl8us, p.ex. a produção congelada.

Para cada arquivo, a sessão do Streamlit é semeada exatamente como o botão
"Processar" de pages/03_Valor_Global.py (processar_coleta_oficial_runtime) e a
página é executada no runtime real (streamlit.testing.v1.AppTest).

Verificação SEMÂNTICA (cada campo da página pelo seu rótulo, contra a célula do Excel
que o define; não basta o valor aparecer em algum lugar da página):
  - cartão "Valor Total Atualizado — <situação>" = RESULTADOS!B9 = MEMORIA_RESULTADOS!B26 =
    Python; VTA fechado: o cartão não exibe valor monetário e o Python não emite VTA.
    RP-13 (12.43): a situação esperada (oficial, preliminar ou indisponível) é a declarada
    em classificacao_esperada.py; há um só cartão, com o rótulo dela, e fora do oficial a
    página mostra a justificativa;
  - cartão e métrica "Retroativo reconhecido" = RESULTADOS!C9 ("—" quando não há);
  - "Percentual acumulado" = RESULTADOS!F6; "Índice" = RESULTADOS!E6; "Ciclos analisados"
    = ciclos com parametros!A = "Sim";
  - tabela de composição, PARCELA A PARCELA (não só o total):
      execução: fator de cada linha Ck = parametros!F (fator acumulado, já com
      admissibilidade/preclusão, na precisão exibida) do ciclo cujo preço vigora na
      data de corte — o próprio Ck, ou o anterior quando o início do efeito de Ck
      (parametros!H) é posterior a CONTROLE!B3 (RP-4) — e Σ = RESULTADOS!C17;
      ajustes ainda devidos (Financeiro) ou retroativo potencial adicional (PCs, RP-1)
      = RESULTADOS!C18;
      saldo ("Saldo remanescente…", "Ck quantitativo restante atual", "Ck remanescente na
      abertura", "Remanescente atualizado") = D35, com fator = valor/base (VU arredondado
      homologado) ou = parametros!F; execução + ajustes + saldo = B26;
  - saldo: com VTA emitido, RESULTADOS!F9 (= D35) na página. Exceção homologada (12.34,
    C4): na apresentação "VTA pela referência compatível", execução e saldo vêm
    consolidados e o saldo não é exibido em separado (no Financeiro as parcelas continuam
    separadas e são conferidas);
  - a página não pode lançar exceção.
Divergências ANTERIORES (idênticas na produção 12.35, comprovadas pelo --comparar) são
registradas em "divergencias_anteriores", de forma estrita, sem virar achado:
  - Itens: a página rotula como "Retroativo reconhecido" a decomposição (MEMORIA!B16)
    quando RESULTADOS!C9 = "—";
  - E6 bloqueado (MEMORIA!BF9): a página exibe o retroativo da fonte canônica e o Excel o
    suprime (C9 = "—").
Cada arquivo devolve também o MAPA da página (cartões, métricas, tabelas e alertas), base
do modo --comparar: produção × candidata campo a campo, cada diferença classificada como
identico, liberado_vta (produção fechada → candidata emitida; só campos ligados ao VTA),
so_formalizacao (mesmo VTA; exige justificativa no registro) ou divergencia_nao_classificada.
Achados são listados por arquivo; a ferramenta não corrige nada.
"""
from __future__ import annotations

import html
import json
import os
import re
import sys
import warnings
from pathlib import Path

REPO = Path(os.environ.get("CL8US_REPO", Path(__file__).resolve().parents[2]))
sys.path.insert(0, str(REPO))
warnings.filterwarnings("ignore")

_VALOR_TOTAL = re.compile(r"Valor Total Atualizado do Contrato[^\n]*?\d{1,3}(?:\.\d{3})*,\d{2}")
_CARTAO = re.compile(r'resultado-rotulo">(.*?)</div>\s*<div class="resultado-valor[^"]*">(.*?)</div>', re.S)
_MOEDA = re.compile(r"-?\d{1,3}(?:\.\d{3})*,\d{2}")
_VERSAO = re.compile(r"\b12\.(?:3[56]|1[67])\b")
_ALERTAS = ("info", "warning", "error", "success", "caption")
ROT_VTA = "Valor Total Atualizado — VTA"
ROT_RETRO = "Retroativo reconhecido"
# Linha de saldo da composição: "Saldo remanescente…" (Itens/Financeiro),
# "Ck quantitativo restante atual (por item)" (PCs pela posição) ou
# "Ck remanescente na abertura (por item)" (PCs pela abertura) ou
# "Remanescente atualizado" (Financeiro).
_SALDO = re.compile(r"^saldo|quantitativo restante atual|remanescente na abertura|^remanescente atualizado",
                    re.I)
# Parcela própria ao lado da execução e do saldo, conferida contra RESULTADOS!C18:
# Financeiro "Ajustes ainda devidos"; PCs "Retroativo potencial … (POTENCIAL)" (12.36,
# RP-1: só a parcela ADICIONAL; o potencial já contemplado não vira linha).
_AJUSTE = re.compile(r"^ajustes ainda devidos|^retroativo potencial", re.I)


def _moeda(v: float) -> str:
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _num(texto: str) -> float | None:
    t = str(texto).replace("R$", "").replace("%", "").strip()
    if not re.fullmatch(r"-?[\d.]*\d(,\d+)?", t):
        return None
    return float(t.replace(".", "").replace(",", "."))


def _limpo(t: str) -> str:
    return html.unescape(re.sub(r"<[^>]+>", "", t)).strip()


def _texto(at) -> str:
    partes = []
    for nome in ("markdown", "caption", "info", "warning", "error", "success", "text",
                 "header", "subheader", "title"):
        for e in getattr(at, nome, []):
            partes.append(str(getattr(e, "value", "") or getattr(e, "body", "") or ""))
    partes += [f"{m.label}: {m.value}" for m in at.metric]
    for d in list(at.dataframe) + list(getattr(at, "table", [])):
        try:
            partes.append(d.value.to_string())
        except Exception:  # noqa: BLE001 — elemento sem tabela legível
            pass
    return "\n".join(partes)


def mapa(at) -> dict[str, list]:
    """Campos exibidos, por rótulo: cartões, métricas, tabelas (por colunas) e alertas."""
    campos: dict[str, list] = {}

    def add(chave, valor):
        campos.setdefault(chave, []).append(valor)

    for e in at.markdown:
        for rot, val in _CARTAO.findall(str(e.value)):
            add(f"cartao|{_limpo(rot)}", _limpo(val))
    for m in at.metric:
        add(f"metrica|{m.label}", str(m.value))
    for d in list(at.dataframe) + list(getattr(at, "table", [])):
        try:
            df = d.value
            add("tabela|" + "|".join(map(str, df.columns)), df.astype(str).values.tolist())
        except Exception:  # noqa: BLE001
            pass
    for nome in _ALERTAS:
        for e in getattr(at, nome, []):
            add(f"alerta|{nome}", _VERSAO.sub("<versao>", str(getattr(e, "value", "") or "")))
    return campos


def _excel(caminho: Path) -> dict:
    from openpyxl import load_workbook
    wb = load_workbook(caminho, read_only=True, data_only=True)
    m, r, p = wb["MEMORIA_RESULTADOS"], wb["RESULTADOS"], wb["parametros"]
    x = {"B26": m["B26"].value, "D35": m["D35"].value, "B9": r["B9"].value, "C9": r["C9"].value,
         "B16": m["B16"].value, "metodo": m["B4"].value, "BF9": m["BF9"].value,
         "F9": r["F9"].value, "C17": r["C17"].value, "C18": r["C18"].value, "E6": r["E6"].value, "F6": r["F6"].value,
         "computa": [p.cell(k, 2).value for k in range(2, 7) if p.cell(k, 1).value == "Sim"],
         "fator": {p.cell(k, 2).value: p.cell(k, 6).value for k in range(2, 7)},
         "efeito": {p.cell(k, 2).value: p.cell(k, 8).value for k in range(2, 7)},
         "corte": wb["CONTROLE"]["B3"].value}
    wb.close()
    return x


def _dia(v):
    return v.date() if hasattr(v, "hour") else v


def _fator_no_corte(x: dict, ciclo):
    """parametros!F do ciclo cujo preço vigora na data de corte (RP-4).

    O rótulo Ck da linha é o período da execução/saldo. Se o início do efeito
    financeiro de Ck (parametros!H, dado de entrada) é posterior ao corte
    (CONTROLE!B3), o reajuste de Ck ainda não vigora e o preço é o do ciclo
    anterior — sem reajuste antecipado. Sem data de efeito, ou com efeito até o
    corte, é o próprio parametros!F de Ck (regra anterior, inalterada)."""
    rotulos = list(x["fator"])
    if ciclo not in rotulos:
        return x["fator"].get(ciclo)
    corte, i = _dia(x.get("corte")), rotulos.index(ciclo)
    while i > 0:
        h = _dia((x.get("efeito") or {}).get(rotulos[i]))  # sem a data: regra anterior
        if not (hasattr(corte, "year") and hasattr(h, "year") and h > corte):
            break
        i -= 1
    return x["fator"][rotulos[i]]


def _semantica(campos: dict, x: dict, emitido: bool, consolidado: bool, texto: str,
               anteriores: list[str], rotulo: str) -> list[str]:
    achados = []
    cartoes = [k for k in campos if k.startswith(f"cartao|{ROT_VTA}")]
    if cartoes != [f"cartao|{rotulo}"]:
        achados.append(f"cartões do VTA {cartoes} != {rotulo!r}")
    vta = campos.get(f"cartao|{rotulo}", [])
    if emitido:
        alvo = "R$ " + _moeda(float(x["B26"]))
        if not vta or any(v != alvo for v in vta):
            achados.append(f"cartão VTA {vta} != Excel {alvo}")
        if isinstance(x["B9"], (int, float)) and abs(float(x["B9"]) - float(x["B26"])) > 0.005:
            achados.append(f"RESULTADOS!B9 {x['B9']} != B26 {x['B26']}")
    elif any(_MOEDA.search(v) for v in vta):
        achados.append(f"cartão VTA com valor {vta} e VTA fechado")
    retro = campos.get(f"cartao|{ROT_RETRO}", []) + campos.get(f"metrica|{ROT_RETRO}", [])
    alvo_r = "R$ " + _moeda(float(x["C9"])) if isinstance(x["C9"], (int, float)) else None
    for v in retro:
        if alvo_r is None and _MOEDA.search(v) and x["metodo"] == "Itens" \
                and isinstance(x["B16"], (int, float)) and v == "R$ " + _moeda(float(x["B16"])):
            # Divergência ANTERIOR (página idêntica à produção 12.35): em Itens o Excel não
            # rotula a decomposição como reconhecida (C9 "—"), mas a página cai em
            # status_resultados.valores.retroativo_oficial (B16). Registrada, não corrigida.
            anteriores.append(f"Itens: página rotula como reconhecido {v} (B16); RESULTADOS!C9 —")
        elif alvo_r is None and _MOEDA.search(v) and not emitido and x["BF9"] == "BLOQUEADO":
            # Divergência ANTERIOR (idêntica na produção 12.35): com a trava E6 (item novo sem
            # base econômica identificável) o Excel suprime o retroativo (C9 "—"), mas a
            # página o exibe pela fonte canônica dos PCs/consolidado. Registrada, não corrigida.
            anteriores.append(f"E6 bloqueado: página exibe retroativo {v}; RESULTADOS!C9 —")
        elif (alvo_r is None and _MOEDA.search(v)) or (alvo_r is not None and v != alvo_r):
            achados.append(f"retroativo exibido {v} != RESULTADOS!C9 {x['C9']}")
    for v in campos.get("metrica|Percentual acumulado", []):
        if isinstance(x["F6"], (int, float)) and v != f"{x['F6'] * 100:.2f}%".replace(".", ","):
            achados.append(f"percentual acumulado {v} != RESULTADOS!F6 {x['F6']}")
    for v in campos.get("metrica|Índice", []):
        if x["E6"] not in (None, "") and v != str(x["E6"]):
            achados.append(f"índice {v} != RESULTADOS!E6 {x['E6']}")
    for v in campos.get("metrica|Ciclos analisados", []):
        if x["computa"] and v != ", ".join(x["computa"]):
            achados.append(f"ciclos analisados {v} != parametros!A {x['computa']}")
    for chave, tabelas in campos.items():
        if not chave.startswith("tabela|Parcela|Ciclo ou marco|Base|Fator|Valor atualizado"):
            continue
        for linhas in tabelas:
            execucao, saldo, ajustes = 0.0, [], []
            # Financeiro mostra as parcelas separadas mesmo na apresentação consolidada C4.
            financeiro = any(str(linha[0]) == "Executado apurado" for linha in linhas)
            for parcela, ciclo, base, fator, valor, *_ in linhas:
                f_xl, f_pg, v_pg, b_pg = _fator_no_corte(x, ciclo), _num(fator), _num(valor), _num(base)
                casas = len(str(fator).split(",")[1]) if "," in str(fator) else 0
                if _SALDO.search(str(parcela)):
                    # Saldo: em Itens/Financeiro o fator exibido é a razão efetiva valor/base
                    # (embute o VU arredondado homologado e a base econômica do item); em PCs a
                    # base já está atualizada e o fator é o índice (parametros!F). Uma das duas.
                    razao = f_pg is not None and bool(b_pg) and v_pg is not None \
                        and abs(round(v_pg / b_pg, casas) - f_pg) <= 1e-9
                    indice = f_pg is not None and isinstance(f_xl, (int, float)) \
                        and abs(round(f_xl, casas) - f_pg) <= 1e-9
                    if f_pg is not None and not (razao or indice):
                        achados.append(f"saldo {parcela}: fator {fator} sem relação com valor/base nem parametros!F")
                    saldo.append(v_pg or 0.0)
                    continue
                if isinstance(f_xl, (int, float)) and f_pg is not None and abs(round(f_xl, casas) - f_pg) > 1e-9:
                    achados.append(f"fator {ciclo} exibido {fator} != parametros!F {f_xl} ({parcela})")
                if _AJUSTE.search(str(parcela)):
                    ajustes.append(v_pg or 0.0)
                    continue
                execucao += v_pg or 0.0
            if ajustes and emitido and (not isinstance(x["C18"], (int, float))
                                        or abs(sum(ajustes) - float(x["C18"])) > 0.015):
                achados.append(f"ajustes na composição {ajustes} != RESULTADOS!C18 {x['C18']}")
            execucao_total = execucao + sum(ajustes)
            if emitido and (not consolidado or financeiro):
                # Parcelas, não só o total: execução = C17, saldo = D35, soma = B26.
                if isinstance(x["C17"], (int, float)) and abs(execucao - float(x["C17"])) > 0.015:
                    achados.append(f"execução na composição {execucao:.2f} != RESULTADOS!C17 {x['C17']}")
                if saldo and isinstance(x["D35"], (int, float)) and abs(sum(saldo) - float(x["D35"])) > 0.015:
                    achados.append(f"saldo na composição {saldo} != D35 {x['D35']}")
                if saldo and abs(execucao_total + sum(saldo) - float(x["B26"])) > 0.015:
                    achados.append(f"Σ composição {execucao_total + sum(saldo):.2f} != B26 {x['B26']}")
    if emitido and isinstance(x["D35"], (int, float)) and not consolidado \
            and _moeda(float(x["D35"])) not in texto:
        achados.append(f"saldo D35 {_moeda(float(x['D35']))} ausente da página")
    return achados


def avaliar(caminho: Path, esperada: tuple[str, str | None] | None = None) -> dict:
    from streamlit.testing.v1 import AppTest
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime

    # Árvore anterior à 12.43 (CL8US_REPO, modo --comparar): sem RP-13, vale a regra antiga.
    rp13 = (REPO / "_seguranca_documental.py").exists()
    if rp13:
        from openpyxl import load_workbook
        from classificacao_esperada import (
            OFICIAL, PRELIMINAR, ROTULO, classificacao_esperada, conferir_situacao, ler_situacao)
        esperada = esperada or classificacao_esperada(caminho.name)
        wb = load_workbook(caminho, read_only=True, data_only=True)
        declarada = ler_situacao(wb)
        wb.close()
    x = _excel(caminho)
    b26 = x["B26"]
    resultado, diagnostico = processar_coleta_oficial_runtime(caminho.read_bytes())
    resultado["assinatura_origem_xlsx"] = "convergencia-web"
    resultado["id_apuracao"] = "convergencia-web"
    at = AppTest.from_file(str(REPO / "pages" / "03_Valor_Global.py"), default_timeout=240)
    at.session_state["assinatura_processada_upload_docs"] = "convergencia-web"
    at.session_state["assinatura_upload_docs"] = "convergencia-web"
    at.session_state["resultado_valor_global"] = resultado
    at.session_state["diagnostico_coleta_v2"] = diagnostico
    at.run()
    texto = _texto(at)
    campos = mapa(at)
    consolidado = any(m.label == "VTA pela referência compatível" for m in at.metric)
    vta_py = resultado.get("valor_atualizado_contrato")
    emitido = isinstance(b26, (int, float))
    achados, rotulo = [], ROT_VTA
    if rp13:
        from _seguranca_documental import situacao_vta
        achados += conferir_situacao(declarada, resultado, esperada)
        rotulo = f"Valor Total Atualizado — {ROTULO[esperada[0]]}"
        if esperada[0] == PRELIMINAR:  # campo próprio; conferir_situacao já exige o oficial vazio
            vta_py = resultado.get("vta_preliminar")
        if esperada[0] != OFICIAL and _limpo(situacao_vta(resultado)["motivo"]) not in _limpo(texto):
            achados.append("página sem a justificativa da situação do VTA")
    if at.exception:
        achados.append(f"exceção na página: {str(at.exception)[:200]}")
    if emitido:
        if vta_py is None or abs(float(vta_py) - float(b26)) > 0.005:
            achados.append(f"VTA Excel {b26} != Python {vta_py}")
    else:
        if vta_py is not None:
            achados.append(f"Excel fechado, Python emite {vta_py}")
        if _VALOR_TOTAL.search(texto):
            achados.append("página exibe Valor Total Atualizado com VTA fechado")
    anteriores: list[str] = []
    achados += _semantica(campos, x, emitido, consolidado, texto, anteriores, rotulo)
    d35 = x["D35"]
    return {"arquivo": caminho.name, "esperada": esperada[0] if rp13 else None, "b26": b26, "py_vta": vta_py, "d35": d35,
            "saldo_exibido": (True if isinstance(d35, (int, float)) and _moeda(float(d35)) in texto
                              else "consolidado na referência compatível" if consolidado else False),
            "achados": achados, "divergencias_anteriores": anteriores, "mapa": campos}


# Campos que só podem mudar quando o VTA muda de estado (produção fechada → candidata emitida).
_LIGADOS_AO_VTA = ("cartao|" + ROT_VTA, "cartao|Formalização", "tabela|Parcela|Ciclo ou marco",
                   "metrica|VTA pela referência compatível", "tabela|referencia|valor", "alerta|")


def comparar(base: list[dict], cand: list[dict]) -> list[dict]:
    """Produção × candidata, campo a campo, por arquivo (mesmo cenário)."""
    por_nome = {r["arquivo"]: r for r in base}
    saida = []
    for c in cand:
        b = por_nome.get(c["arquivo"])
        if b is None:
            saida.append({"arquivo": c["arquivo"], "classe": "sem_base", "diferencas": []})
            continue
        dif = sorted(k for k in set(b["mapa"]) | set(c["mapa"]) if b["mapa"].get(k) != c["mapa"].get(k))
        liberado = b["b26"] in (None, "") and isinstance(c["b26"], (int, float))
        if not dif:
            classe = "identico"
        elif liberado and all(k.startswith(_LIGADOS_AO_VTA) for k in dif):
            classe = "liberado_vta"
        elif b["b26"] == c["b26"] and dif == ["cartao|Formalização"]:
            classe = "so_formalizacao"  # mesmo VTA; exige justificativa caso a caso no registro
        else:
            classe = "divergencia_nao_classificada"
        saida.append({"arquivo": c["arquivo"], "classe": classe, "diferencas": dif,
                      "vta": [b["b26"], c["b26"]],
                      "detalhe": {k: [b["mapa"].get(k), c["mapa"].get(k)] for k in dif}})
    return saida


if __name__ == "__main__":
    if sys.argv[1] == "--comparar":
        base = json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))
        cand = json.loads(Path(sys.argv[3]).read_text(encoding="utf-8"))
        res = comparar(base, cand)
        Path(sys.argv[4]).write_text(json.dumps(res, ensure_ascii=False, default=str, indent=1),
                                     encoding="utf-8")
        from collections import Counter
        print("CLASSES", dict(Counter(r["classe"] for r in res)))
        sys.exit(0)
    saida = Path(sys.argv[1])
    resultados = []
    for a in sys.argv[2:]:
        r = avaliar(Path(a))
        resultados.append(r)
        print(json.dumps({k: v for k, v in r.items() if k != "mapa"}, ensure_ascii=False, default=str),
              flush=True)
    saida.write_text(json.dumps(resultados, ensure_ascii=False, default=str, indent=1), encoding="utf-8")
    print("TOTAL", len(resultados), "COM_ACHADOS", sum(1 for r in resultados if r["achados"]))
