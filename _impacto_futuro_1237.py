"""R10 (Cl8us 12.37): natureza dos valores da adequação orçamentária.

Distingue, sem misturar parcelas:

1. obrigação retroativa reconhecida;
2. estimativa de impacto futuro com base no histórico (os quatro critérios
   de amostra de 12.23 — 12 meses de histórico conhecido, 6 meses com
   execução, 12 registros e 2 ciclos completos — aplicados também ao
   Financeiro, com a mesma régua);
3. simulação indicativa com histórico limitado (nunca recomendação, nunca
   somada ao total a readequar);
4. limite máximo de impacto futuro (saldo elegível comprovado × variação);
5. cenário com potencial adicional sujeito a confirmação.

O saldo elegível só limita a projeção: não comprova representatividade nem
recorrência, e nunca é derivado do VTA. Mês com zero declarado é ausência
de execução comprovada; mês sem registro é ausência de informação — não
entra como zero. Ocorrência isolada não sustenta execução recorrente.
"""
from __future__ import annotations

from typing import Any, Iterable

from _adequacao_orcamentaria import avaliar_evidencia_media_irregular_pc

NATUREZA_RETROATIVO = "obrigacao_retroativa_reconhecida"
NATUREZA_ESTIMATIVA = "estimativa_impacto_futuro_historico"
NATUREZA_SIMULACAO = "simulacao_indicativa_historico_limitado"
NATUREZA_LIMITE = "limite_maximo_impacto_futuro"
NATUREZA_POTENCIAL = "cenario_potencial_adicional_a_confirmar"

ROTULOS = {
    NATUREZA_RETROATIVO: "Obrigação retroativa reconhecida",
    NATUREZA_ESTIMATIVA: "Estimativa de impacto futuro com base no histórico",
    NATUREZA_SIMULACAO: "Simulação indicativa com histórico limitado",
    NATUREZA_LIMITE: "Limite máximo do impacto futuro",
    # Rótulo distinto do card "Cenário com potencial" da Adequação (só exibido com potencial).
    NATUREZA_POTENCIAL: "Potencial adicional sujeito a confirmação (cenário)",
}

_TRADUCAO_FINANCEIRO = (
    ("PCs considerados", "competências com pagamento"),
    ("meses com compras", "meses com pagamento"),
)


def _num(v: Any) -> float | None:
    if isinstance(v, bool) or v is None:
        return None
    try:
        x = float(v)
    except (TypeError, ValueError):
        return None
    return None if x != x else x


def _mes(p: Any) -> tuple[int, int] | None:
    if hasattr(p, "to_timestamp"):
        p = p.to_timestamp()
    if hasattr(p, "year") and hasattr(p, "month"):
        return int(p.year), int(p.month)
    return None


def cobertura_financeiro(linhas: Iterable[tuple]) -> dict:
    """(competência, valor ou None). Zero declarado ≠ sem informação."""
    meses: dict[tuple[int, int], float | None] = {}
    for periodo, valor in linhas:
        m = _mes(periodo)
        if m is None:
            continue
        v = _num(valor)
        if v is None:
            meses.setdefault(m, None)
        else:
            meses[m] = (meses.get(m) or 0.0) + v
    if not meses:
        return {"meses_historico": 0, "meses_com_execucao": 0, "zeros_declarados": 0,
                "meses_sem_informacao": 0, "registros": 0, "total": 0.0,
                "concentracao_maior_mes": None, "media_mensal": 0.0}
    ordenados = sorted(meses)
    (a0, m0), (a1, m1) = ordenados[0], ordenados[-1]
    vao = (a1 - a0) * 12 + (m1 - m0) + 1
    informados = {k: v for k, v in meses.items() if v is not None}
    positivos = [v for v in informados.values() if v > 0]
    total = sum(positivos)
    return {
        # Cobertura conhecida: somente competências com informação.
        "meses_historico": len(informados),
        "meses_com_execucao": len(positivos),
        "zeros_declarados": sum(1 for v in informados.values() if v == 0),
        "meses_sem_informacao": vao - len(informados),
        "registros": len(positivos),
        "total": round(total, 2),
        "concentracao_maior_mes": round(max(positivos) / total, 4) if total > 0 else None,
        "media_mensal": round(sum(informados.values()) / len(informados), 2) if informados else 0.0,
    }


def cobertura_pcs(base_pc: dict | None, valores_mensais: Iterable[float] | None = None) -> dict:
    """Janela canônica dos PCs: meses sem PC dentro dela são sem compra registrada."""
    h = base_pc or {}
    valores = [float(v) for v in (valores_mensais or []) if _num(v) and float(v) > 0]
    total = float(h.get("total_historico") or sum(valores) or 0.0)
    return {
        "meses_historico": int(h.get("meses_historico") or 0),
        "meses_com_execucao": int(h.get("meses_com_pedido") or 0),
        "zeros_declarados": int(h.get("meses_sem_pedido") or 0),
        "meses_sem_informacao": 0,
        "registros": int(h.get("pedidos_considerados") or 0),
        "total": round(total, 2),
        "concentracao_maior_mes": (round(max(valores) / total, 4) if valores and total > 0 else None),
        "media_mensal": round(float(h.get("media_mensal") or 0.0), 2),
    }


def avaliar_evidencia(origem: str, cobertura: dict, cadencia: dict,
                      saldo_elegivel: float | None, qtd_meses_futuros: int) -> dict:
    """Mesmos quatro critérios para PCs e Financeiro (sem novos limites)."""
    base = {
        "pedidos_considerados": cobertura.get("registros"),
        "meses_com_pedido": cobertura.get("meses_com_execucao"),
        "meses_historico": cobertura.get("meses_historico"),
        "media_mensal": cobertura.get("media_mensal"),
    }
    ev = avaliar_evidencia_media_irregular_pc(base, cadencia, saldo_elegivel, qtd_meses_futuros)
    if origem != "PCs":
        motivos = []
        for m in ev["motivos"]:
            for antigo, novo in _TRADUCAO_FINANCEIRO:
                m = m.replace(antigo, novo)
            motivos.append(m)
        ev = {**ev, "motivos": motivos}
    ev["origem"] = origem
    return ev


def classificar_impacto_futuro(*, origem: str, evidencia: dict, cobertura: dict,
                               saldo_elegivel: float | None, qtd_meses_futuros: int,
                               fator_reajuste: float | None, retroativo_reconhecido: float | None,
                               potencial_positivo: float | None, futuro_determinado: bool,
                               diferenca_futura: float | None, base_futuro: str,
                               vigencia_valida: bool = True) -> dict:
    """Cinco naturezas, cada uma com valor próprio ou motivo de indisponibilidade."""
    variacao = (_num(fator_reajuste) - 1) if _num(fator_reajuste) is not None else None
    saldo = _num(saldo_elegivel)
    saldo_ok = saldo is not None and saldo >= 0
    meses_mov = int(cobertura.get("meses_com_execucao") or 0)
    media = _num(cobertura.get("media_mensal")) or 0.0
    isolada = meses_mov == 1
    itens = [{"natureza": NATUREZA_RETROATIVO, "valor": _num(retroativo_reconhecido),
              "disponivel": _num(retroativo_reconhecido) is not None,
              "observacao": "Obrigação já reconhecida; não depende de projeção."}]

    if futuro_determinado and _num(diferenca_futura) is not None:
        itens.append({"natureza": NATUREZA_ESTIMATIVA, "valor": _num(diferenca_futura),
                      "disponivel": True,
                      "observacao": f"Projeção pela {base_futuro}, limitada ao saldo elegível e à vigência."})
    else:
        motivos = "; ".join(evidencia.get("motivos") or []) or "projeção não determinada"
        itens.append({"natureza": NATUREZA_ESTIMATIVA, "valor": None, "disponivel": False,
                      "observacao": f"Não determinada: {motivos}."})

    simulacao = None
    if (not futuro_determinado and vigencia_valida and saldo_ok and variacao is not None
            and meses_mov >= 2 and media > 0 and int(qtd_meses_futuros or 0) >= 1):
        base = min(media * int(qtd_meses_futuros), saldo)
        simulacao = round(base * variacao, 2)
        obs = ("Somente indicativa: histórico limitado ("
               + ("; ".join(evidencia.get("motivos") or []) or "amostra restrita")
               + "). Não é estimativa nem recomendação, não integra o total a readequar e "
               "não indica execução recorrente.")
    elif isolada:
        obs = ("Ocorrência isolada no histórico: não indica execução recorrente; "
               "nenhuma simulação é apresentada como recomendação.")
    elif futuro_determinado:
        obs = "Não aplicável: há estimativa com base no histórico."
    elif not saldo_ok:
        obs = "Sem saldo elegível comprovado: nenhuma projeção automática."
    else:
        obs = "Sem histórico com execução suficiente para simulação indicativa."
    itens.append({"natureza": NATUREZA_SIMULACAO, "valor": simulacao,
                  "disponivel": simulacao is not None, "observacao": obs})

    limite = round(saldo * variacao, 2) if saldo_ok and variacao is not None else None
    itens.append({"natureza": NATUREZA_LIMITE, "valor": limite, "disponivel": limite is not None,
                  "observacao": ("Teto: todo o saldo elegível comprovado executado com o reajuste; "
                                 "não é previsão de consumo." if limite is not None else
                                 "Indisponível: saldo elegível não comprovado (nunca derivado do VTA).")})

    pot = _num(potencial_positivo)
    itens.append({"natureza": NATUREZA_POTENCIAL, "valor": pot, "disponivel": pot is not None and pot > 0,
                  "observacao": "Sujeito a confirmação; não integra o total a readequar."})

    for it in itens:
        it["rotulo"] = ROTULOS[it["natureza"]]
    return {
        "origem": origem, "itens": itens, "ocorrencia_isolada": isolada,
        "cobertura": cobertura, "evidencia_apta": bool(evidencia.get("apta")),
        "simulacao_indicativa": simulacao, "limite_maximo": limite,
    }


def texto_cobertura(cobertura: dict, origem: str) -> str:
    unidade = "PCs" if origem == "PCs" else "competências com pagamento"
    partes = [f"Cobertura conhecida: {cobertura.get('meses_historico', 0)} meses; "
              f"execução em {cobertura.get('meses_com_execucao', 0)} meses "
              f"({cobertura.get('registros', 0)} {unidade})"]
    if origem == "PCs":
        partes.append(f"meses sem compra registrada na janela: {cobertura.get('zeros_declarados', 0)}")
    else:
        partes.append("meses com zero declarado (sem execução comprovada): "
                      f"{cobertura.get('zeros_declarados', 0)}")
        partes.append("meses sem informação (não tratados como zero): "
                      f"{cobertura.get('meses_sem_informacao', 0)}")
    conc = cobertura.get("concentracao_maior_mes")
    if conc is not None:
        partes.append(f"o mês de maior execução concentra {round(conc * 100)}% do total observado")
    return "; ".join(partes) + "."


def linhas_texto(classificacao: dict, moeda) -> list[str]:
    """Linhas para o texto SIGA, uma por natureza, com valor ou motivo."""
    linhas = []
    for it in classificacao.get("itens") or []:
        valor = (moeda(it["valor"]) if it.get("disponivel") and it.get("valor") is not None
                 else "não apresentado")
        linhas.append(f"{it['rotulo']}: {valor} — {it['observacao']}")
    return linhas
