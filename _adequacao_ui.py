"""View-model / adaptadores de UX da Adequacao Orcamentaria (UX V3).

Camada SEM Streamlit: formatacao, normalizacao e preparacao de dados para a
"planilha guiada" (abas Base / Historico / Projecao / Resultado). TODA a
matematica continua vivendo no motor de dominio (_adequacao_orcamentaria); este
modulo apenas estrutura entradas e apresenta saidas, delegando os calculos
(_round2, media_financeiro, media_pedidos_compra, janela_financeira_competencias,
valor_original_foi_informado, ...). Nao ha formula duplicada aqui.

Extraido de pages/12_Adequacao_Orcamentaria.py na Etapa UX V3 para reduzir a
complexidade da pagina (Secao 39). Os helpers sao os MESMOS ja homologados: as
assinaturas e o comportamento numerico permanecem identicos, preservando o
golden Financeiro/PC, projecao, programacao e XLSX.
"""
from __future__ import annotations

from datetime import datetime, date
from io import BytesIO
import re

import pandas as pd

from _seguranca_xlsx import opcoes_excel_writer_seguro
from _reajuste_utils import fator_oficial, fechar_percentual_oficial

# A matematica vive no motor. A UI (esta camada) apenas delega.
from _adequacao_orcamentaria import (
    _round2,
    media_financeiro,
    valor_original_foi_informado,
    janela_financeira_competencias,
    limitar_projecao_ao_saldo,
    CicloCadencia,
    SITUACAO_LIMITADO_SALDO,
)


# ---------------------------------------------------------------- formatacao

def moeda(valor, com_prefixo=True):
    try:
        valor = round(float(valor or 0), 2)
    except Exception:
        valor = 0.0
    texto = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {texto}" if com_prefixo else texto


def parse_moeda_br(valor):
    if valor is None:
        return 0.0
    if isinstance(valor, (int, float)):
        try:
            if pd.isna(valor):
                return 0.0
        except Exception:
            pass
        return float(valor)
    texto = str(valor).strip()
    if not texto:
        return 0.0
    texto = texto.replace("R$", "").replace(" ", "").replace("\xa0", "").replace("%", "")
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    try:
        return float(texto)
    except Exception:
        return 0.0


def pct(valor):
    try:
        n = float(valor or 0)
    except Exception:
        n = 0.0
    if abs(n) < 1:
        n *= 100
    return f"{n:.2f}%".replace(".", ",")


def texto_seguro(valor, padrao="[campo a preencher]"):
    if valor is None:
        return padrao
    try:
        if pd.isna(valor):
            return padrao
    except Exception:
        pass
    texto = str(valor).strip()
    if not texto or texto.lower() in ["nan", "none", "null", "nat", "<na>"]:
        return padrao
    return texto


def normalizar_texto(valor):
    if valor is None:
        return ""
    texto = str(valor).strip().lower()
    mapa = str.maketrans("áàâãäéèêëíìîïóòôõöúùûüç", "aaaaaeeeeiiiiooooouuuuc")
    texto = texto.translate(mapa)
    texto = re.sub(r"[^a-z0-9]+", "_", texto)
    return texto.strip("_")


def validar_vigencia_para_adequacao(valor, data_corte=None):
    """Valida entrada HUMANA dd/mm/aaaa; impede projecao por data ambigua.

    Nao substitui a data de corte canonica. O mes final da vigencia deve
    suceder ao mes da data de corte, caso a apuracao forneca o corte.
    Retorna (data normalizada, mensagem de erro). Vazio nao e data valida.
    """
    bruto = str(valor or "").strip()
    if not bruto:
        return "", "Informe a data final da vigência para calcular o futuro."
    if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", bruto):
        return "", "Use o formato dd/mm/aaaa, incluindo dia, mês e ano com quatro dígitos."
    try:
        d = datetime.strptime(bruto, "%d/%m/%Y").date()
    except ValueError:
        return "", "Essa data não existe no calendário. Confira o dia, mês e ano."
    if data_corte is not None:
        corte = data_corte.date() if isinstance(data_corte, datetime) else data_corte
        if (d.year, d.month) <= (corte.year, corte.month):
            return "", "A vigência deve terminar depois do mês de corte da apuração."
    return d.strftime("%d/%m/%Y"), ""


def localizar_coluna(df, opcoes):
    if not isinstance(df, pd.DataFrame) or df.empty:
        return None
    mapa = {normalizar_texto(c): c for c in df.columns}
    for opcao in opcoes:
        alvo = normalizar_texto(opcao)
        if alvo in mapa:
            return mapa[alvo]
    for col_norm, col_original in mapa.items():
        for opcao in opcoes:
            alvo = normalizar_texto(opcao)
            if alvo and alvo in col_norm:
                return col_original
    return None


MESES_PT = {
    "jan": 1, "janeiro": 1, "fev": 2, "fevereiro": 2, "mar": 3, "marco": 3, "março": 3,
    "abr": 4, "abril": 4, "mai": 5, "maio": 5, "jun": 6, "junho": 6,
    "jul": 7, "julho": 7, "ago": 8, "agosto": 8, "set": 9, "setembro": 9,
    "out": 10, "outubro": 10, "nov": 11, "novembro": 11, "dez": 12, "dezembro": 12,
}


def periodo_para_label(periodo):
    if periodo is None or pd.isna(periodo):
        return ""
    p = pd.Period(periodo, freq="M")
    nomes = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"]
    return f"{nomes[p.month - 1]}/{str(p.year)[-2:]}"


def normalizar_competencia(valor):
    if valor is None:
        return None
    try:
        if pd.isna(valor):
            return None
    except Exception:
        pass
    if isinstance(valor, pd.Period):
        return valor.asfreq("M")
    if isinstance(valor, (datetime, date, pd.Timestamp)):
        data = pd.to_datetime(valor, errors="coerce")
        if pd.notna(data):
            return data.to_period("M")
    texto = str(valor).strip().lower()
    if not texto or texto in ["nan", "none", "nat", "total"]:
        return None
    texto = texto.replace(".", "/").replace("-", "/")
    m = re.search(r"([a-zçãéíóú]+)\s*/\s*(\d{2,4})", texto, flags=re.IGNORECASE)
    if m:
        mes_txt = normalizar_texto(m.group(1))
        ano = int(m.group(2))
        if ano < 100:
            ano += 2000
        mes = MESES_PT.get(mes_txt)
        if mes:
            return pd.Period(f"{ano}-{mes:02d}", freq="M")
    m = re.search(r"(\d{1,2})\s*/\s*(\d{2,4})", texto)
    if m:
        mes = int(m.group(1))
        ano = int(m.group(2))
        if 1 <= mes <= 12:
            if ano < 100:
                ano += 2000
            return pd.Period(f"{ano}-{mes:02d}", freq="M")
    data = pd.to_datetime(valor, dayfirst=True, errors="coerce")
    if pd.notna(data):
        return data.to_period("M")
    return None


def periodo_de_data_final(valor):
    data = pd.to_datetime(valor, dayfirst=True, errors="coerce")
    if pd.isna(data):
        return None
    return data.to_period("M")


# ---------------------------------------------------------------- contexto/sessao

def extrair_contexto_valores(res):
    """Le o resultado_valor_global (dict) e devolve os valores importados da
    apuracao. Nunca inventa: so marca disponivel o que existe."""
    res = res or {}
    if not isinstance(res, dict):
        res = {}
    modo = res.get("modo_apuracao", "Completo")
    consolidado = res.get("resultado_consolidado")
    if isinstance(consolidado, dict) and "retroativo_reconhecido" in consolidado:
        # Fonte canonica ja consolidada pela apuracao (_resultado_consolidado):
        # o reconhecido nao e recalculado nem trocado por campo de semantica
        # diferente aqui (mesma regra ja aplicada ao potencial).
        valor_represado = parse_moeda_br(consolidado.get("retroativo_reconhecido"))
    elif modo == "Reduzido por Itens/Estoque":
        valor_represado = parse_moeda_br(res.get("valor_retroativo_estimado_itens_estoque", 0))
    else:
        valor_represado = parse_moeda_br(res.get("valor_represado_a_pagar", res.get("delta_total", 0)))
    incompleto=bool(isinstance(consolidado,dict) and consolidado.get("retroativo_reconhecido_incompleto"))
    if incompleto:
        valor_represado=parse_moeda_br(consolidado.get("retroativo_reconhecido_subtotal_comprovado"))
    if isinstance(consolidado, dict) and (consolidado.get("metodo") or {}).get("codigo") == "consumidos":
        # Itens: só o retroativo validado (ou zero comprovado) entra; o resto é "não determinado".
        from _retroativo_itens import PUBLICAVEIS
        avaliacao = res.get("retroativo_itens") or {}
        incompleto = avaliacao.get("situacao") not in PUBLICAVEIS
        valor_represado = 0.0 if incompleto else parse_moeda_br(avaliacao.get("valor"))
    variacao = parse_moeda_br(res.get("variacao_acumulada", res.get("fator_acumulado", 1) - 1 if res.get("fator_acumulado") else 0))
    indice = texto_seguro(res.get("indice", ""), "não informado")
    quantidade_ciclos = texto_seguro(res.get("quantidade_ciclos", ""), "[campo a preencher]")
    return {
        "disponivel": bool(res),
        "resultado": res,
        "valor_represado": valor_represado,
        "retroativo_incompleto":incompleto,
        "nota_precisao": (res.get("retroativo_itens") or {}).get("nota_precisao") or "",
        "valor_retroativo_estimado_itens_estoque": parse_moeda_br(res.get("valor_retroativo_estimado_itens_estoque", 0)),
        "variacao": variacao,
        "indice": indice,
        "quantidade_ciclos": quantidade_ciclos,
    }


def carregar_itens_pc_da_sessao(resultado, diagnostico=None):
    """Reutiliza os Pedidos de Compra ja estruturados (itens_PC) lidos da Coleta,
    sem redigitacao de NUMERO_PC/DATA_PC/VALOR_PC. Procura os registros no
    resultado e no diagnostico da Coleta ja disponivel em sessao."""
    fontes = []
    if isinstance(resultado, dict):
        fontes.append(resultado)
    if isinstance(diagnostico, dict):
        fontes.append(diagnostico)
    for fonte in fontes:
        ipc = fonte.get("itens_pc_v10")
        if isinstance(ipc, dict) and isinstance(ipc.get("itens"), list) and ipc["itens"]:
            return ipc["itens"]
        if isinstance(fonte.get("itens_pc"), list) and fonte["itens_pc"]:
            return fonte["itens_pc"]
    return []


def _numero_ou_none(valor):
    if not valor_original_foi_informado(valor):
        return None
    return parse_moeda_br(valor)


def saldo_elegivel_da_apuracao(res):
    """Saldo contratual elegivel para limitar a projecao futura (Cl8us 12.20).

    Mesma base economica da projecao (valor SEM o reajuste em analise):
      1. saldo FISICO remanescente valorizado pelos precos originais
         (``remanescente_original``), confiavel somente quando a apuracao traz
         a posicao remanescente (df_remanescentes ou saldo informado no corte)
         e o saldo atualizado e coerente (nao menor que o original);
      2. na falta dele, saldo FINANCEIRO reconciliado na mesma base:
         valor original do contrato - execucao original;
      3. caso contrario, indisponivel (None). O VTA nunca e usado como saldo:
         ele so aparece como referencia de conciliacao.
    Ausencia de dado nunca vira saldo zero.
    """
    res = res if isinstance(res, dict) else {}
    # Fechamento 12.37 (R11): a Adequacao depende do saldo elegivel COMPROVADO.
    # Com a matriz de suficiencia presente e o saldo nao comprovado (ausente,
    # contraditorio ou indeterminavel), nenhum valor serve de teto da projecao:
    # a abertura do ciclo ou um saldo com preco ainda sem efeito superestimariam
    # o saldo (E6N_AD_novo_itens_sem_posicao: 9.959,12 x 7.891,40 no corte).
    # Sem a matriz (chamador anterior), o comportamento e o da 12.36.
    saldo_r11 = ((res.get("suficiencia_resultados") or {}).get("resultados") or {}).get("saldo")
    if isinstance(saldo_r11, dict) and not saldo_r11.get("valido"):
        return {"valor": None, "atualizado": None,
                "vta": _numero_ou_none(res.get("valor_atualizado_contrato")),
                "origem": "Saldo não comprovado na apuração ("
                          + str(saldo_r11.get("estado_rotulo") or "não determinável") + ")"}
    if res.get("teto_pc_corte") is not None:
        return {**res["teto_pc_corte"], "vta": _numero_ou_none(res.get("valor_atualizado_contrato"))}
    df_rem = res.get("df_remanescentes")
    tem_posicao = ((isinstance(df_rem, pd.DataFrame) and not df_rem.empty)
                   or bool(res.get("remanescente_recalculado_por_corte_operacional")))
    fin=res.get("financeiro_pendente") or {}
    if fin.get("ativo"):
        base=_numero_ou_none(fin.get("saldo_base")) if fin.get("disponivel") else None
        return {"valor":base,"atualizado":fin.get("saldo_remanescente") if base is not None else None,
                "vta":_numero_ou_none(res.get("valor_atualizado_contrato")),
                "origem":"Saldo demonstrado no corte (Financeiro)" if base is not None else "Saldo não comprovado",
                "principal_pendente":fin.get("principal_pendente") if base is not None else None,
                "saldo_comprometido":fin.get("saldo_comprometido") if base is not None else None}
    original = _numero_ou_none(res.get("remanescente_original"))
    atualizado = _numero_ou_none(res.get("remanescente_reajustado"))
    vta = _numero_ou_none(res.get("valor_atualizado_contrato"))
    if (tem_posicao and original is not None and original >= 0
            and (atualizado is None or atualizado >= original - 0.01)):
        return {"valor": _round2(original), "atualizado": atualizado, "vta": vta,
                "origem": "Saldo físico remanescente valorizado sem o reajuste (apuração)"}
    contrato = _numero_ou_none(res.get("valor_original_contrato"))
    executado = _numero_ou_none(res.get("valor_executado_original"))
    if contrato is not None and contrato > 0 and executado is not None and executado >= 0:
        # Execucao superior ao valor contratual indica bases inconciliaveis
        # (ex.: aditivos nao refletidos). Nao mascarar o excesso como saldo zero.
        if executado > contrato + 0.01:
            return {"valor": None, "atualizado": None, "vta": vta,
                    "origem": "Saldo financeiro não comparável: execução original superior ao valor original do contrato"}
        return {"valor": _round2(max(0.0, contrato - executado)), "atualizado": None, "vta": vta,
                "origem": "Saldo financeiro conferido (valor original do contrato − execução original)"}
    return {"valor": None, "atualizado": None, "vta": vta,
            "origem": "Não disponível na apuração"}


# ---------------------------------------------------------------- base financeira

_COLS_JANELA_FIN = ["_periodo", "Competência", "Valor pago/medido", "Situação", "valor"]


def financeiro_por_competencia(resultado):
    """Consolida o historico financeiro por competencia preservando ZERO x VAZIO.

    Cada competencia vira uma linha com:
      - valor: soma dos registros EFETIVAMENTE informados (None se nenhum foi);
      - Situação: "Informado", "Zero informado" ou "Sem informação".
    Multiplos registros na mesma competencia sao somados (apenas os informados).
    Nao elimina zeros e nao inventa meses ausentes.
    """
    cols = ["_periodo", "valor", "Situação"]
    if not isinstance(resultado, dict):
        return pd.DataFrame(columns=cols), "resultado_valor_global.df_financeiro_mensal indisponível"
    df = resultado.get("df_financeiro_mensal")
    origem = "resultado_valor_global.df_financeiro_mensal"
    if not isinstance(df, pd.DataFrame) or df.empty:
        return pd.DataFrame(columns=cols), origem + " indisponível"
    col_comp = localizar_coluna(df, ["Competência", "Competencia", "Mês/Ano", "Mes/Ano", "Mês", "Mes"])
    col_valor = localizar_coluna(df, ["Valor bruto medido/aprovado por competência", "Valor bruto medido", "Valor medido/aprovado", "Valor pago/faturado", "Valor bruto faturado", "Valor faturado", "Valor pago", "Valor medido", "Valor"])
    if col_comp is None or col_valor is None:
        return pd.DataFrame(columns=cols), origem + " sem colunas reconhecidas"
    reg = {}
    for _, row in df.iterrows():
        periodo = normalizar_competencia(row.get(col_comp))
        if periodo is None:
            continue
        bruto = row.get(col_valor)
        d = reg.setdefault(periodo, {"soma": 0.0, "tem_informado": False})
        if valor_original_foi_informado(bruto):
            d["tem_informado"] = True
            d["soma"] += parse_moeda_br(bruto)
    linhas = []
    for periodo in sorted(reg):
        d = reg[periodo]
        if d["tem_informado"]:
            valor = round(d["soma"], 2)
            situacao = "Zero informado" if abs(valor) < 0.005 else "Informado"
        else:
            valor = None
            situacao = "Sem informação"
        linhas.append({"_periodo": periodo, "valor": valor, "Situação": situacao})
    return pd.DataFrame(linhas), origem


def janela_6_competencias(por_comp, n=6):
    """Adaptador de apresentacao: delega a janela ao motor
    (janela_financeira_competencias) e devolve um DataFrame pronto para a UI.

    A logica normativa (n competencias-calendario terminando na ultima informada,
    ZERO x VAZIO, sem puxar competencia anterior) vive e e testada no motor.
    """
    if not isinstance(por_comp, pd.DataFrame) or por_comp.empty:
        return pd.DataFrame(columns=_COLS_JANELA_FIN)
    pares = [
        (p.year, p.month, (None if pd.isna(v) else float(v)))
        for p, v in zip(por_comp["_periodo"], por_comp["valor"])
    ]
    janela = janela_financeira_competencias(pares, n)
    linhas = []
    for c in janela["competencias"]:
        periodo = pd.Period(year=c["ano"], month=c["mes"], freq="M")
        linhas.append({
            "_periodo": periodo,
            "Competência": periodo_para_label(periodo),
            "Valor pago/medido": c["valor"],
            "Situação": c["situacao"],
            "valor": c["valor"],
        })
    df = pd.DataFrame(linhas, columns=_COLS_JANELA_FIN)
    # Mantem "Sem informação" como None (nao NaN): evita que o mes vazio vire
    # NaN no float64 e contamine media/exports.
    for col in ("Valor pago/medido", "valor"):
        df[col] = df[col].astype(object).where(df[col].notna(), None)
    return df


def valores_informados_da_janela(ultimos):
    """Lista de valores INFORMADOS (inclui zero) da janela financeira, para a
    media (media_financeiro). Espelha o que a WEB usava inline: preserva
    ZERO x VAZIO (None fica fora do denominador)."""
    if not isinstance(ultimos, pd.DataFrame) or ultimos.empty:
        return []
    return [float(v) for v in ultimos["valor"].tolist() if pd.notna(v)]


def situacao_financeira_considerada(valor):
    """Situacao do valor EFETIVAMENTE considerado na adequacao (coerencia visual
    ZERO x VAZIO): vazio -> "Sem informação"; 0 -> "Zero informado";
    valor != 0 -> "Informado". Delega a distincao ao motor
    (valor_original_foi_informado); nunca converte vazio em zero."""
    if not valor_original_foi_informado(valor):
        return "Sem informação"
    return "Zero informado" if abs(parse_moeda_br(valor)) < 0.005 else "Informado"


def atualizar_exclusoes_manuais_pc(linhas, exclusoes_anteriores):
    """Estado V3 dos PCs: separa ELEGIBILIDADE TEMPORAL de EXCLUSAO MANUAL.

    `linhas`: iteravel de dict {"pc": str, "eligivel": bool, "usar": bool}.
      - eligivel = PC dentro da janela historica ATUAL (situacao "Considerado");
      - usar = estado do checkbox USAR na linha.
    Retorna o conjunto de exclusoes MANUAIS (voluntarias) atualizado:
      - PC elegivel e usar=False -> exclusao manual (add);
      - PC elegivel e usar=True  -> remove exclusao manual (discard);
      - PC fora da janela        -> PRESERVA o estado manual anterior. Um PC nao
        vira exclusao so por estar fora da janela, nem volta so por entrar nela.
    A janela permanece soberana; a media e calculada pelo motor com estas
    exclusoes voluntarias (pedidos_de_itens_pc(exclusoes=...)).
    """
    manual = set(str(e) for e in (exclusoes_anteriores or []))
    for linha in linhas:
        pc = str(linha.get("pc", ""))
        if not pc:
            continue
        if linha.get("eligivel"):
            if linha.get("usar"):
                manual.discard(pc)
            else:
                manual.add(pc)
        # fora da janela: preserva o estado anterior (nao mexe em `manual`)
    return manual


# ------------------------------------------------- cadencia (Etapa 51B)

def ciclos_para_cadencia(df_ciclos):
    """Converte resultado["df_ciclos"] no calendario de ciclos do motor.

    Usa a "Data-base" de cada ciclo como inicio; o fim e o mes anterior ao
    inicio do ciclo seguinte (ultimo ciclo: inicio + 11 meses). Ciclos
    preclusos ENTRAM (evidencia historica de execucao); a flag e apenas
    informativa. Linhas sem data aproveitam o ciclo anterior + 12 meses.
    """
    if not isinstance(df_ciclos, pd.DataFrame) or df_ciclos.empty:
        return []
    col_ciclo = localizar_coluna(df_ciclos, ["Ciclo"])
    col_base = localizar_coluna(df_ciclos, ["Data-base", "Data base"])
    col_sit = localizar_coluna(df_ciclos, ["Situação automática", "Situação"])
    if col_ciclo is None or col_base is None:
        return []
    inicios = []
    for _, row in df_ciclos.iterrows():
        nome = texto_seguro(row.get(col_ciclo), "")
        if not nome:
            continue
        data = pd.to_datetime(row.get(col_base), dayfirst=True, errors="coerce")
        situacao = normalizar_texto(row.get(col_sit)) if col_sit else ""
        inicios.append({
            "nome": nome,
            "inicio": (None if pd.isna(data) else data.to_period("M")),
            "precluso": "preclus" in situacao,
        })
    for i, item in enumerate(inicios):
        if item["inicio"] is None and i > 0 and inicios[i - 1]["inicio"] is not None:
            item["inicio"] = inicios[i - 1]["inicio"] + 12
    inicios = [i for i in inicios if i["inicio"] is not None]
    ciclos = []
    for i, item in enumerate(inicios):
        if i + 1 < len(inicios):
            fim = inicios[i + 1]["inicio"] - 1
        else:
            fim = item["inicio"] + 11
        ciclos.append(CicloCadencia(
            nome=item["nome"],
            inicio=item["inicio"].to_timestamp().date(),
            fim=fim.to_timestamp().date(),
            precluso=item["precluso"],
        ))
    return ciclos


def pares_de_financeiro(fin_por_comp):
    """Historico financeiro consolidado -> pares (ano, mes, valor) do motor."""
    if not isinstance(fin_por_comp, pd.DataFrame) or fin_por_comp.empty:
        return []
    pares = []
    for periodo, valor in zip(fin_por_comp["_periodo"], fin_por_comp["valor"]):
        if periodo is None or pd.isna(valor) or valor is None:
            continue
        pares.append((int(periodo.year), int(periodo.month), float(valor)))
    return pares


def pares_de_pedidos(pedidos):
    """Pedidos considerados -> pares (ano, mes, valor) do motor."""
    pares = []
    for p in (pedidos or []):
        if not getattr(p, "considerar", True) or getattr(p, "data", None) is None:
            continue
        pares.append((p.data.year, p.data.month, float(p.valor or 0.0)))
    return pares


def _mapa_base_por_periodo(base_por_competencia):
    """Normaliza {date/Period -> valor} em {(ano, mes) -> valor}."""
    mapa = {}
    for chave, valor in (base_por_competencia or {}).items():
        periodo = normalizar_competencia(chave)
        if periodo is not None:
            mapa[(int(periodo.year), int(periodo.month))] = float(valor or 0.0)
    return mapa


# ---------------------------------------------------------------- projecao

def gerar_periodos_projecao(ultima_competencia, data_final_vigencia):
    if ultima_competencia is None:
        return []
    fim = periodo_de_data_final(data_final_vigencia)
    if fim is None:
        return []
    inicio = pd.Period(ultima_competencia, freq="M") + 1
    if fim < inicio:
        return []
    return list(pd.period_range(inicio, fim, freq="M"))


def montar_base_editor(periodos, media_mensal, base_por_competencia=None, rotulo_base=None,
                       preencher_valor_a_usar=False):
    """Editor da projecao. Sem `base_por_competencia` (legado): a media e a
    base sugerida de todos os meses. Com o mapa (cadencia/manual): cada mes
    exibe a SUA base (0 = sem ocorrencia prevista).

    `preencher_valor_a_usar` (somente media de historico irregular): a coluna
    "Valor a usar" ja nasce com o valor sugerido; o usuario edita livremente.
    """
    if preencher_valor_a_usar:
        mapa = _mapa_base_por_periodo(base_por_competencia)
        linhas = []
        for p in periodos:
            sugerido = moeda(mapa.get((int(p.year), int(p.month)), 0.0), com_prefixo=False)
            linhas.append({
                "Competência": periodo_para_label(p),
                "Base automática pela média": sugerido,
                "Valor informado pelo fiscal": sugerido,
                "Premissa do valor informado": "Valor sem reajuste",
                "Observação": "",
            })
        return pd.DataFrame(linhas)
    if base_por_competencia is None:
        return pd.DataFrame([{
            "Competência": periodo_para_label(p),
            "Base automática pela média": moeda(media_mensal, com_prefixo=False),
            "Valor informado pelo fiscal": "",
            "Premissa do valor informado": "Valor sem reajuste",
            "Observação": "",
        } for p in periodos])
    mapa = _mapa_base_por_periodo(base_por_competencia)
    return pd.DataFrame([{
        "Competência": periodo_para_label(p),
        "Base automática pela média": moeda(
            mapa.get((int(p.year), int(p.month)), 0.0), com_prefixo=False),
        "Valor informado pelo fiscal": "",
        "Premissa do valor informado": "Valor sem reajuste",
        "Observação": "",
    } for p in periodos])


def calcular_projecao(df_editor, media_mensal, fator_reajuste,
                      base_por_competencia=None, origem_automatica=None,
                      vazio_igual_zero=False, saldo_elegivel=None):
    """Projecao mes a mes.

    Caminho legado (sem `base_por_competencia`): base automatica = media em
    todos os meses (comportamento historico, usado quando a premissa e
    MENSAL). Caminho por cadencia/manual: a base automatica de cada mes vem
    do mapa {competencia -> valor}; meses sem ocorrencia prevista tem base 0
    — a projecao deixa de presumir mensalidade (Etapa 51B). Overrides do
    fiscal (ZERO != VAZIO) prevalecem em ambos os caminhos.

    `vazio_igual_zero` (somente media de historico irregular, em que "Valor a
    usar" ja vem preenchido com a sugestao): campo vazio = R$ 0,00, sem
    recuperar a media; valor igual a sugestao segue como projecao automatica;
    qualquer outro valor informado prevalece.

    `saldo_elegivel` (base sem reajuste; None = indisponivel): a projecao nao
    supera o saldo. Valores automaticos sao limitados cumulativamente; valores
    informados pelo fiscal nunca sao reduzidos — o excesso fica sinalizado na
    coluna "Limite do saldo" para correcao (motor: limitar_projecao_ao_saldo).
    """
    linhas = []
    bases_brutas = []
    if not isinstance(df_editor, pd.DataFrame) or df_editor.empty:
        return pd.DataFrame(columns=["Competência", "Origem", "Premissa usada", "Valor base considerado", "Valor reajustado estimado", "Diferença futura a adequar", "Observação"])
    mapa = None if base_por_competencia is None else _mapa_base_por_periodo(base_por_competencia)
    for _, row in df_editor.iterrows():
        competencia = texto_seguro(row.get("Competência"), "")
        informado_raw = row.get("Valor informado pelo fiscal", "")
        informado = parse_moeda_br(informado_raw)
        premissa = texto_seguro(row.get("Premissa do valor informado"), "Valor sem reajuste")
        observacao = texto_seguro(row.get("Observação"), "")
        # Base G, valor reajustado H = ROUND(G*fator,2) e diferenca I = ROUND(H-G,2)
        # seguem o golden; o arredondamento e o do motor (_round2, paridade Excel).
        # ZERO != VAZIO: existencia do override e decidida pelo valor ORIGINAL
        # (0 informado significa execucao zero; vazio => projecao automatica).
        if vazio_igual_zero and mapa is not None:
            periodo = normalizar_competencia(competencia)
            chave = (int(periodo.year), int(periodo.month)) if periodo is not None else None
            sugerido = mapa.get(chave, 0.0)
            if not valor_original_foi_informado(informado_raw):
                base_considerada = 0.0
                origem = "Valor a usar vazio"
                premissa_usada = "Campo vazio = R$ 0,00"
            elif (premissa != "Valor já reajustado"
                  and abs(informado - _round2(sugerido)) < 0.005):
                base_considerada = sugerido
                origem = origem_automatica or "Projeção automática por média histórica"
                premissa_usada = "Média histórica (baixa confiabilidade)"
            elif premissa == "Valor já reajustado":
                base_considerada = informado / fator_reajuste if fator_reajuste else informado
                origem = "Valor informado pelo fiscal"
                premissa_usada = "Valor já reajustado"
            else:
                base_considerada = informado
                origem = "Valor informado pelo fiscal"
                premissa_usada = "Valor sem reajuste"
        elif valor_original_foi_informado(informado_raw):
            origem = "Valor informado pelo fiscal"
            if premissa == "Valor já reajustado":
                base_considerada = informado / fator_reajuste if fator_reajuste else informado
                premissa_usada = "Valor já reajustado"
            else:
                base_considerada = informado
                premissa_usada = "Valor sem reajuste"
        elif mapa is None:
            origem = "Média dos últimos 6 meses"
            base_considerada = media_mensal
            premissa_usada = "Média sem reajuste"
        else:
            periodo = normalizar_competencia(competencia)
            chave = (int(periodo.year), int(periodo.month)) if periodo is not None else None
            base_considerada = mapa.get(chave, 0.0)
            origem = origem_automatica or "Projeção pela cadência histórica"
            if origem_automatica == ROTULO_MEDIA_IRREGULAR:
                premissa_usada = ("Rateio ilustrativo da média histórica; "
                                  "não indica compra mensal")
            else:
                premissa_usada = ("Ocorrência prevista pela cadência"
                                 if base_considerada > 0 else "Sem ocorrência prevista")
        bases_brutas.append(base_considerada)
        valor_reajustado = _round2(base_considerada * fator_reajuste)
        diferenca = _round2(valor_reajustado - base_considerada)
        linhas.append({
            "Competência": competencia, "Origem": origem, "Premissa usada": premissa_usada,
            "Valor base considerado": _round2(base_considerada),
            "Valor reajustado estimado": valor_reajustado,
            "Diferença futura a adequar": diferenca,
            "Observação": observacao,
        })
    if saldo_elegivel is not None and linhas:
        limite = limitar_projecao_ao_saldo(
            [(b, l["Origem"] == "Valor informado pelo fiscal")
             for b, l in zip(bases_brutas, linhas)], saldo_elegivel)
        for linha, g, situacao, saldo_apos in zip(
                linhas, limite["bases"], limite["situacoes"], limite["saldo_apos"]):
            if situacao == SITUACAO_LIMITADO_SALDO:
                linha["Valor reajustado estimado"] = _round2(g * fator_reajuste)
                linha["Diferença futura a adequar"] = _round2(linha["Valor reajustado estimado"] - g)
                linha["Valor base considerado"] = _round2(g)
            linha["Limite do saldo"] = situacao
            linha["Saldo elegível após a competência"] = _round2(saldo_apos)
    return pd.DataFrame(linhas)


def cronograma_por_exercicio(df_projecao, retroativo, futuro_determinado=True):
    # Programacao por exercicio (golden): diferencas futuras de cada ano + o
    # retroativo somente no PRIMEIRO exercicio da projecao (nao no ano corrente).
    # Cl8us 12.20: retroativo e diferenca futura em colunas proprias ("Valor"
    # segue sendo o total do exercicio). Futuro nao determinado: a coluna da
    # diferenca fica vazia (nunca R$ 0,00) e o total traz so o retroativo.
    linhas = {}
    anos = []
    if isinstance(df_projecao, pd.DataFrame) and not df_projecao.empty:
        for _, row in df_projecao.iterrows():
            periodo = normalizar_competencia(row.get("Competência"))
            if periodo is None:
                continue
            ano = int(periodo.year)
            anos.append(ano)
            linhas[ano] = linhas.get(ano, 0.0) + parse_moeda_br(row.get("Diferença futura a adequar", 0))
    saida = []
    if anos:
        primeiro_exercicio = min(anos)
        for ano in sorted(linhas):
            retro_ano = float(retroativo or 0) if ano == primeiro_exercicio else 0.0
            dif_ano = linhas[ano] if futuro_determinado else 0.0
            valor = dif_ano + retro_ano
            if abs(valor) <= 0.004:
                continue
            saida.append({
                "Exercício": str(ano),
                "Retroativo reconhecido": _round2(retro_ano),
                "Diferença futura projetada": (_round2(dif_ano) if futuro_determinado else None),
                "Valor": _round2(valor),
            })
    return pd.DataFrame(saida)


# ------------------------------------------- resultado consolidado (12.20)

ROTULO_COMPLEMENTACAO_ESTIMADA = "Complementação orçamentária estimada"
ROTULO_COMPLEMENTACAO_PARCIAL = ("Complementação orçamentária parcial "
                                 "(somente retroativo — diferença futura não determinada)")
NAO_DETERMINADA = "Não determinada"


def explicar_meses_de_movimento_por_ciclo(cadencia, origem_pc=False):
    """Traduz a contagem de MESES com movimentacao por ciclo, sem sugerir PCs."""
    dados = cadencia.get("meses_com_movimento_por_ciclo") or []
    if not dados:
        return ("O histórico não mostrou frequência suficiente para identificar "
                "uma periodicidade confiável entre os ciclos completos.")
    partes = [
        f"{item['ciclo']}: {int(item['meses'])} "
        f"{'mês' if int(item['meses']) == 1 else 'meses'}"
        for item in dados
    ]
    complemento = ("com pelo menos um Pedido de Compra de valor positivo"
                   if origem_pc else "com movimentação financeira positiva")
    return (
        f"Nos ciclos completos analisados, encontramos {'; '.join(partes)} "
        f"{complemento}. São meses diferentes com movimentação, não a "
        "quantidade de Pedidos de Compra ou lançamentos. "
        "Essa variação impede inferir uma frequência regular entre ciclos."
    )


def explicar_resultado_adequacao(cons, premissa, media_historica,
                                referencia_mensal_reajustada, percentual,
                                origem_pc=False, houve_valor_informado=False):
    """Narrativa da tela: apenas valores oficiais ja consolidados, sem novo calculo.

    Distingue a base de consumo (media historica) da diferenca de reajuste que
    efetivamente integra a complementacao. Nao inventa futuro indeterminado.
    """
    retro = moeda(cons["retroativo"])
    total = moeda(cons["complementacao"])
    meses = int(cons["meses_restantes"])
    horizonte = (f"Restam {meses} meses na vigência." if meses
                 else "O horizonte futuro ainda não está definido.")
    origem = "Pedidos de Compra" if origem_pc else "registros financeiros"
    abertura = f"Já identificamos {retro} de retroativo reconhecido. {horizonte}"

    if not cons["futuro_determinado"]:
        detalhe = (
            f" A média histórica dos {origem} é de {moeda(media_historica)} por mês, "
            "mas ela não foi aplicada automaticamente aos meses seguintes, porque "
            "a frequência dos gastos não é confiável entre os ciclos."
            if premissa.startswith("Automática") and media_historica > 0 else ""
        )
        proximo = (
            " Para simular uma execução futura baseada nessa média, selecione "
            "Mensal (média). Se houver previsão específica de compras, use Manual."
            if premissa.startswith("Automática") and media_historica > 0 else
            " Para completar a estimativa, informe ou valide a programação futura."
        )
        return (
            f"{abertura}{detalhe} A diferença futura permanece não determinada. "
            f"Por isso, os {total} apresentados são um total parcial, que inclui "
            f"somente o retroativo reconhecido.{proximo}"
        )

    diferenca = moeda(cons["diferenca_futura"])
    resultado = (
        f"A diferença futura estimada é de {diferenca}. "
        f"Somando essa diferença ao retroativo reconhecido de {retro}, "
        f"a complementação orçamentária estimada chega a {total}. "
    )
    if cons["baixa_confiabilidade"] and premissa.startswith("Automática"):
        return (
            f"{abertura} O histórico de {origem} não mostrou compras em intervalos "
            f"regulares. Como a amostra tem abrangência suficiente, usamos "
            f"a média de {moeda(media_historica)} por mês apenas para simular "
            "o consumo agregado do período, sem prever compras mensais. "
            f"{resultado}A projeção está sujeita ao saldo elegível e "
            "precisa de validação pelo fiscal antes de fundamentar o orçamento."
        )
    if (premissa == "Mensal (média)" and media_historica > 0 and meses
            and not houve_valor_informado and not cons["limitado_saldo"]):
        return (
            f"{abertura} Você escolheu projetar o consumo pela média histórica "
            f"dos {origem}: {moeda(media_historica)} por mês. "
            f"Com o reajuste de {pct(percentual)}, a referência passa a "
            f"{moeda(referencia_mensal_reajustada)} por mês. "
            f"Isso equivale a uma diferença média de "
            f"{moeda(cons['diferenca_media_mensal'])} por mês, para fins "
            f"de planejamento. {resultado}"
            "A média integral representa a base de consumo; somente a "
            "diferença atribuída ao reajuste é somada ao retroativo."
        )
    return (
        f"{abertura} Pela premissa escolhida ({premissa}), "
        f"estimamos {diferenca} de diferença futura. Somando esse valor "
        f"ao retroativo de {retro}, chegamos a {total} de complementação "
        "orçamentária estimada. Os valores futuros servem ao planejamento "
        "e não representam obrigações de pagamento comprovadas."
    )


def consolidar_resultado_adequacao(*, retroativo, df_projecao, meses_restantes,
                                   saldo_info=None, retroativo_potencial=None,
                                   motivo_indeterminado="", baixa_confiabilidade=False,
                                   limitado_por_saldo=False, retroativo_incompleto=False,
                                   classificacao=None):
    """Fonte UNICA dos indicadores do Resultado: a WEB e o XLSX leem daqui.

    `limitado_por_saldo`: a base ja nasceu reduzida pelo saldo (projecao
    prudencial do historico irregular), sem passar pelo cap mes a mes.

    PASSADO  = retroativo reconhecido (nunca limitado pelo saldo).
    FUTURO   = meses restantes, diferenca media mensal (= total / meses, media
               equivalente para planejamento) e diferenca futura total.
    TOTAL    = complementacao estimada = retroativo + diferenca futura.
    POTENCIAL= retroativo potencial e cenario com potencial, a parte.
    Futuro nao determinado (motivo informado ou excesso de valores informados
    sobre o saldo): diferencas ficam None — nunca R$ 0,00 — e a
    complementacao e PARCIAL (somente o retroativo).
    """
    saldo_info = saldo_info or {}
    classificacao=classificacao or {}
    saldo = saldo_info.get("valor")
    retro = _round2(float(retroativo or 0))
    meses = int(meses_restantes or 0)
    tem_proj = isinstance(df_projecao, pd.DataFrame) and not df_projecao.empty
    dif_calc = base_total = 0.0
    limitado = bool(limitado_por_saldo) and saldo is not None
    excesso = 0.0
    if tem_proj:
        dif_calc = float(pd.to_numeric(df_projecao["Diferença futura a adequar"], errors="coerce").fillna(0).sum())
        base_total = float(pd.to_numeric(df_projecao["Valor base considerado"], errors="coerce").fillna(0).sum())
        if saldo is not None and "Limite do saldo" in df_projecao.columns:
            limitado = limitado or bool((df_projecao["Limite do saldo"] == SITUACAO_LIMITADO_SALDO).any())
            informados = df_projecao["Origem"] == "Valor informado pelo fiscal"
            total_inf = float(pd.to_numeric(df_projecao.loc[informados, "Valor base considerado"],
                                            errors="coerce").fillna(0).sum())
            excesso = _round2(max(0.0, total_inf - float(saldo)))
    motivo = str(motivo_indeterminado or "")
    if not motivo and excesso > 0.004:
        motivo = (f"os valores informados excedem o saldo contratual elegível em {moeda(excesso)}; "
                  "corrija a projeção na aba 3")
    determinado = not motivo
    dif_total = _round2(dif_calc) if determinado else None
    dif_media = (_round2(dif_total / meses) if meses else 0.0) if determinado else None
    fatura_media = None
    if (determinado and meses and saldo is not None and not limitado
            and not baixa_confiabilidade and base_total > 0):
        fatura_media = _round2(_round2(base_total / meses) + dif_media)
    complementacao = _round2(retro + (dif_total or 0.0))
    potencial = None if retroativo_potencial is None else _round2(float(retroativo_potencial or 0))
    cenario = None if potencial is None else _round2(complementacao + potencial)
    ressalvas = []
    if retroativo_incompleto:
        ressalvas.append("Retroativo reconhecido não integralmente comprovado: a estimativa considera somente o subtotal demonstrado, se houver, e não é uma complementação integral.")
    if not determinado:
        ressalvas.append(f"Diferença futura não determinada: {motivo}. A complementação "
                         "apresentada é parcial e contém somente o retroativo reconhecido.")
    if determinado and baixa_confiabilidade:
        ressalvas.append("Histórico irregular: projeção prudencial limitada ao saldo contratual "
                         "elegível, de baixa confiabilidade; a distribuição mensal serve apenas "
                         "para planejamento.")
    if limitado:
        ressalvas.append(f"A projeção automática foi limitada ao saldo contratual elegível "
                         f"({moeda(saldo)}).")
    if determinado and saldo is None and meses:
        ressalvas.append("Saldo contratual elegível não disponível na apuração: a projeção "
                         "não pôde ser confrontada com o saldo.")
    return {
        "retroativo": retro,
        "retroativo_incompleto":bool(retroativo_incompleto),
        "principal_pendente":classificacao.get("principal_pendente") if classificacao.get("disponivel") else None,
        "saldo_comprometido":classificacao.get("saldo_comprometido") if classificacao.get("disponivel") else None,
        "retroativo_potencial": potencial,
        "cenario_potencial": cenario,
        "meses_restantes": meses,
        "saldo_elegivel": saldo,
        "saldo_origem": saldo_info.get("origem", "Não disponível na apuração"),
        "saldo_atualizado": saldo_info.get("atualizado"),
        "futuro_determinado": determinado,
        "motivo_indeterminado": motivo,
        "diferenca_futura": dif_total,
        "diferenca_media_mensal": dif_media,
        "fatura_media_reajustada": fatura_media,
        "complementacao": complementacao,
        "rotulo_complementacao": (ROTULO_COMPLEMENTACAO_ESTIMADA if determinado and not retroativo_incompleto
                                  else ROTULO_COMPLEMENTACAO_PARCIAL),
        "limitado_saldo": limitado,
        "excesso_saldo": excesso,
        "baixa_confiabilidade": bool(baixa_confiabilidade),
        "ressalvas": ressalvas,
    }


def linhas_resumo_resultado(cons, mostrar_potencial=False):
    """Linhas do RESUMO do XLSX com os MESMOS valores do Resultado na WEB."""
    def _v(valor, vazio=NAO_DETERMINADA):
        return vazio if valor is None else valor
    linhas = [("Retroativo reconhecido — subtotal comprovado" if cons.get("retroativo_incompleto") else "Retroativo reconhecido", cons["retroativo"] if not cons.get("retroativo_incompleto") or cons["retroativo"] else "Não determinado")]
    for k,label in (("principal_pendente","Principal executado não pago (informativo)"),
                    ("saldo_comprometido","Saldo comprometido (parte do saldo)")):
        if cons.get(k) is not None:
            linhas.append((label,cons[k]))
    if mostrar_potencial:
        linhas.append(("Retroativo potencial (não reconhecido)",
                       _v(cons["retroativo_potencial"], "Não localizado")))
    linhas += [
        ("Meses restantes da vigência", str(cons["meses_restantes"])),
        ("Saldo contratual elegível (sem reajuste)", _v(cons["saldo_elegivel"], "Não disponível")),
        ("Origem do saldo elegível", cons["saldo_origem"]),
    ]
    if cons.get("saldo_atualizado") is not None:
        linhas.append(("Saldo remanescente atualizado (conferência)", cons["saldo_atualizado"]))
    linhas.append(("Diferença média mensal projetada", _v(cons["diferenca_media_mensal"])))
    if cons["fatura_media_reajustada"] is not None:
        linhas.append(("Fatura média reajustada", cons["fatura_media_reajustada"]))
    linhas += [
        ("Diferença futura total projetada", _v(cons["diferenca_futura"])),
        (cons["rotulo_complementacao"], cons["complementacao"]),
    ]
    if mostrar_potencial and cons["cenario_potencial"] is not None:
        linhas.append(("Cenário de planejamento com potencial", cons["cenario_potencial"]))
    return linhas


# ---------------------------------------------------------------- XLSX

ROTULO_MEDIA_IRREGULAR = "Projeção automática por média histórica — baixa confiabilidade"
NOTA_RESUMO_CONFIRMADA = (
    "Complementação confirmada = retroativo reconhecido considerado + "
    "diferença futura projetada. O retroativo potencial, quando existente, "
    "é informado à parte e não integra a complementação.")
NOTA_RESUMO_SALDO = (
    "Complementação orçamentária estimada = retroativo reconhecido + diferença futura "
    "projetada, limitada ao saldo contratual elegível. Estimativa orçamentária, não "
    "obrigação de pagamento. O retroativo potencial é informado à parte e não integra "
    "a complementação.")
NOTA_RESUMO_PARCIAL = (
    "Complementação orçamentária parcial = somente retroativo reconhecido. "
    "Diferença futura não determinada: não há valor projetado para incluir no total. "
    "A referência mensal histórica não constitui previsão automática sem "
    "cadência confiável. O retroativo potencial é informado à parte e não "
    "integra a complementação.")
NOTA_RESUMO_ESTIMADA = (
    "Complementação orçamentária estimada = retroativo calculado + diferença futura "
    "projetada por média histórica (baixa confiabilidade). Estimativa orçamentária, "
    "não obrigação de pagamento comprovada. O retroativo potencial, quando existente, "
    "é informado à parte e não integra a complementação.")


def gerar_xlsx_projecao(df_ultimos, df_projecao, resumo, nota_resumo=None,
                        programacao=None, ressalvas=None):
    output = BytesIO()
    with pd.ExcelWriter(
        output,
        engine="xlsxwriter",
        engine_kwargs=opcoes_excel_writer_seguro(),
    ) as writer:
        workbook = writer.book
        fmt_title = workbook.add_format({"bold": True, "font_size": 14, "font_color": "#0B1F3A"})
        fmt_header = workbook.add_format({"bold": True, "font_color": "white", "bg_color": "#1F4E78", "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True})
        fmt_money = workbook.add_format({"num_format": 'R$ #,##0.00', "border": 1})
        fmt_text = workbook.add_format({"border": 1})
        fmt_note = workbook.add_format({"italic": True, "font_color": "#64748B"})
        fmt_total = workbook.add_format({"num_format": 'R$ #,##0.00', "border": 1, "bold": True, "bg_color": "#EAF2F8"})
        ws = workbook.add_worksheet("RESUMO")
        writer.sheets["RESUMO"] = ws
        ws.write(0, 0, "Adequação Orçamentária — Delta do Reajuste", fmt_title)
        ws.write(1, 0, nota_resumo or NOTA_RESUMO_CONFIRMADA, fmt_note)
        ws.write(3, 0, "Indicador", fmt_header)
        ws.write(3, 1, "Valor", fmt_header)
        for r, (label, valor) in enumerate(resumo, start=4):
            ws.write(r, 0, label, fmt_text)
            if isinstance(valor, (int, float)):
                fmt = fmt_total if "Complementação" in label else fmt_money
                ws.write_number(r, 1, float(valor), fmt)
            else:
                ws.write(r, 1, valor, fmt_text)
        if ressalvas:
            r_ress = 4 + len(resumo) + 1
            ws.write(r_ress, 0, "Ressalvas", fmt_header)
            for i, texto in enumerate(ressalvas, start=1):
                ws.write(r_ress + i, 0, str(texto), fmt_note)
        ws.set_column("A:A", 42)
        ws.set_column("B:B", 26)
        # MEDIA: as competencias de referencia com a mesma transparencia da WEB
        # (valor informado / zero informado / sem informacao) — WEB e XLSX contam
        # a mesma historia. "Sem informação" fica em branco (nao vira zero).
        _tem_situacao = isinstance(df_ultimos, pd.DataFrame) and "Situação" in getattr(df_ultimos, "columns", [])
        _cols_media = ["Competência", "Valor pago/medido"] + (["Situação"] if _tem_situacao else [])
        df_ult = df_ultimos[_cols_media].copy() if isinstance(df_ultimos, pd.DataFrame) and not df_ultimos.empty else pd.DataFrame(columns=_cols_media)
        # "Sem informação" => celula em branco (nunca zero); evita NaN no xlsxwriter.
        df_ult = df_ult.astype(object).where(pd.notna(df_ult), None)
        df_ult.to_excel(writer, sheet_name="MEDIA", index=False)
        ws_m = writer.sheets["MEDIA"]
        for c, col in enumerate(df_ult.columns):
            ws_m.write(0, c, col, fmt_header)
        ws_m.set_column("A:A", 18)
        ws_m.set_column("B:B", 22, fmt_money)
        if _tem_situacao:
            ws_m.set_column("C:C", 18)
        df_proj = df_projecao.copy() if isinstance(df_projecao, pd.DataFrame) else pd.DataFrame()
        df_proj.to_excel(writer, sheet_name="PROJECAO", index=False)
        ws_p = writer.sheets["PROJECAO"]
        for c, col in enumerate(df_proj.columns):
            ws_p.write(0, c, col, fmt_header)
        for c, col in enumerate(df_proj.columns):
            if col in ["Valor base considerado", "Valor reajustado estimado", "Diferença futura a adequar",
                       "Saldo elegível após a competência"]:
                ws_p.set_column(c, c, max(18, min(32, len(str(col)) + 4)), fmt_money)
                for r_idx, valor in enumerate(df_proj[col], start=1):
                    if valor is None or pd.isna(valor):
                        ws_p.write(r_idx, c, NAO_DETERMINADA, fmt_text)
                    else:
                        ws_p.write_number(r_idx, c, parse_moeda_br(valor), fmt_money)
            else:
                ws_p.set_column(c, c, max(16, min(32, len(str(col)) + 4)))
        # PROGRAMACAO por exercicio (12.20): mesmo DataFrame da WEB, com o
        # retroativo separado da diferenca futura; vazio = "Não determinada".
        if isinstance(programacao, pd.DataFrame):
            ws_g = workbook.add_worksheet("PROGRAMACAO")
            writer.sheets["PROGRAMACAO"] = ws_g
            cols_g = ["Exercício", "Retroativo reconhecido", "Diferença futura projetada", "Valor"]
            for c, col in enumerate(cols_g):
                ws_g.write(0, c, "Total do exercício" if col == "Valor" else col, fmt_header)
            totais = {"Retroativo reconhecido": 0.0, "Diferença futura projetada": 0.0, "Valor": 0.0}
            futuro_vazio = False
            r_g = 0
            for r_g, (_, row) in enumerate(programacao.iterrows(), start=1):
                ws_g.write(r_g, 0, str(row.get("Exercício", "")), fmt_text)
                for c, col in enumerate(cols_g[1:], start=1):
                    valor = row.get(col)
                    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
                        futuro_vazio = True
                        ws_g.write(r_g, c, NAO_DETERMINADA, fmt_text)
                    else:
                        ws_g.write_number(r_g, c, float(valor), fmt_money)
                        totais[col] += float(valor)
            if r_g:
                ws_g.write(r_g + 1, 0, "TOTAL", fmt_text)
                for c, col in enumerate(cols_g[1:], start=1):
                    if col == "Diferença futura projetada" and futuro_vazio:
                        ws_g.write(r_g + 1, c, NAO_DETERMINADA, fmt_text)
                    else:
                        ws_g.write_number(r_g + 1, c, _round2(totais[col]), fmt_total)
            ws_g.set_column("A:A", 14)
            ws_g.set_column("B:D", 26)
    output.seek(0)
    return output.getvalue()


def percentual_e_fator_da_adequacao(variacao_apuracao, tem_apuracao, percentual_txt):
    """Percentual e fator de reajuste usados na Adequacao.

    * Campo intacto com apuracao: vale o percentual canonico importado da
      apuracao (ja composto pelos fatores OFICIAIS de cada ciclo), exato —
      regra da Etapa 51B preservada.
    * Ajuste manual: o percentual digitado entra na cadeia financeira somente
      fechado em 2 casas pela fonte canonica (4,052187...% -> 4,05% ->
      1,0405); nenhum fator local ``1 + percentual`` bruto.
    """
    if tem_apuracao and percentual_txt == pct(variacao_apuracao):
        percentual = float(variacao_apuracao)
        return percentual, 1 + percentual
    percentual = fechar_percentual_oficial(parse_moeda_br(percentual_txt) / 100)
    return percentual, fator_oficial(percentual)
