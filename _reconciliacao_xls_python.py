"""Reconciliacao entre a aba RESULTADOS do XLS e o motor Python.

Os intervalos nomeados de RESULTADOS sao referencia de AUDITORIA — nunca
substituem silenciosamente o calculo do motor. Cada campo comparavel e
classificado; divergencia relevante bloqueia documentos formais (via
politica de entrega segura), exibindo os dois valores sem escolher um.
"""
from __future__ import annotations

from typing import Any

TOLERANCIA_MONETARIA = 0.01  # R$ — maxima; regra mais restritiva prevalece

STATUS_CONCILIADO = "CONCILIADO"
STATUS_DENTRO_TOLERANCIA = "DIVERGENCIA_DENTRO_DA_TOLERANCIA"
STATUS_RELEVANTE = "DIVERGENCIA_RELEVANTE"
STATUS_SEM_CACHE = "RESULTADO_XLS_INDISPONIVEL_POR_CACHE"


def _num(valor: Any) -> float | None:
    try:
        if valor in (None, ""):
            return None
        return float(valor)
    except (TypeError, ValueError):
        return None


def _classificar(xls: float | None, py: float | None, tolerancia: float) -> str | None:
    if xls is None and py is None:
        return None  # campo não aplicável: nenhuma das fontes produziu valor
    if xls is None:
        return STATUS_SEM_CACHE
    if py is None:
        return None  # sem contraparte Python — comparacao nao aplicavel
    delta = abs(round(xls - py, 4))
    if delta == 0:
        return STATUS_CONCILIADO
    if delta <= tolerancia:
        return STATUS_DENTRO_TOLERANCIA
    return STATUS_RELEVANTE


# Etapa 5b: mapa de dependencia direta entre campos oficiais. Uma divergencia
# relevante em um campo torna nao-confiaveis o proprio campo e os que dependem
# diretamente dele. Retroativo e VTA/remanescente sao dimensoes independentes:
# uma divergencia so de retroativo nao contamina VTA, e vice-versa.
_DEPENDENTES_DIRETOS: dict[str, tuple[str, ...]] = {
    "QTD_REM_OFICIAL": ("REM_BASE_OFICIAL", "REM_ATUALIZADO_OFICIAL", "VTA_FINAL"),
    "REM_BASE_OFICIAL": ("REM_ATUALIZADO_OFICIAL", "VTA_FINAL"),
    "REM_ATUALIZADO_OFICIAL": ("VTA_FINAL",),
    "VTA_FINAL": (),
    "RETRO_FIN": ("RETRO_OFICIAL",),
    "RETRO_PC": ("RETRO_OFICIAL",),
    "RETRO_ITENS": ("RETRO_OFICIAL",),
    "RETRO_OFICIAL": (),
}


def campos_nao_confiaveis_para_documentos(reconciliacao: dict[str, Any] | None) -> set[str]:
    """Campos oficiais que NAO devem ser preenchidos nos documentos liberados.

    Recebe o dicionario de reconciliacao_xls_python e retorna o conjunto de
    campos canonicos (o proprio divergente + dependentes diretos) que precisam
    ficar vazios nos 3 documentos liberados apesar da divergencia (Etapa 5b).
    Nunca adota XLS nem Python; apenas marca o que deixar em branco.
    """
    nao_confiaveis: set[str] = set()
    for div in (reconciliacao or {}).get("divergencias_relevantes") or []:
        campo = str(div.get("campo") or "")
        if not campo:
            continue
        nao_confiaveis.add(campo)
        nao_confiaveis.update(_DEPENDENTES_DIRETOS.get(campo, ()))
    return nao_confiaveis


def _retro_itens_homologado(leitura, memoria, ciclos) -> dict[str, float] | None:
    """Contraparte de MEMORIA_RESULTADOS!D11:D14, para conferir a planilha recebida.

    Coleta 12.26: é o próprio valor de _retroativo_itens. Nas anteriores, repete a fórmula com que a
    Coleta foi gerada: prova só que o arquivo está íntegro e nunca é publicado como retroativo.
    """
    # Financeiro e PCs não têm avaliação de Itens: neles a planilha mantém a fórmula anterior.
    if (leitura.get("consolidacao_1245") or {}).get("aceita_regra") and memoria.get("retroativo_itens"):
        return dict(memoria["retroativo_itens"].get("por_ciclo") or {}) or None
    # 12.25: com dedução ou valor pago ("ciclos_ajustados"), vale o retroativo da memória, que já normaliza
    # os demais ciclos. Coletas anteriores mantêm a regra com que foram geradas.
    resumo = memoria.get("ajustes_execucao_resumo") or {}
    if (leitura.get("continuidade_1244") and resumo.get("ciclos_ajustados")) or resumo.get("aplicados"):
        return None
    try:
        from _objeto_processo_reajuste import _fator_da_apuracao, _fator_novo_do_ciclo
    except ImportError:
        return None
    por_ciclo = (leitura.get("parametros_v10") or {}).get("por_ciclo") or {}
    from _continuidade_1244 import antes_do_efeito, retroativo_ao_vu_formalizado
    continuidade = leitura.get("continuidade_1244")
    saida: dict[str, float] = {}
    for c in ciclos:
        bloco = (c.get("retroativo") or {}).get("consumidos") or {}
        if not int(bloco.get("evidencias") or 0):
            continue
        nome = c.get("ciclo")
        fator = _num(c.get("fator_acumulado"))
        novo = _fator_novo_do_ciclo(nome, por_ciclo) if nome else None
        if novo and continuidade:
            # 12.44: base no último preço formalizado, como itens_Consumidos!AD.
            novo = _fator_da_apuracao(nome, por_ciclo) or novo
        base = _num(bloco.get("base_original"))
        if base is None or fator is None:
            return None
        base -= antes_do_efeito(leitura, nome).get("base", 0.0)  # zero nas Coletas anteriores à 12.25
        if not novo:
            continue  # ciclo fora da apuração: o XLS também deixa vazio
        comprovado = retroativo_ao_vu_formalizado(leitura, nome, novo) if continuidade else None
        saida[nome] = round(base * (fator - fator / novo), 2) if comprovado is None else comprovado
    return saida or None


def reconciliar_xls_python(leitura: dict[str, Any]) -> dict[str, Any]:
    """Compara os valores nomeados de RESULTADOS com o motor Python."""
    resultado: dict[str, Any] = {
        "disponivel": False,
        "tolerancia": TOLERANCIA_MONETARIA,
        "campos": [],
        "divergencias_relevantes": [],
        "sem_cache": False,
        "status_geral": None,
    }
    rx = leitura.get("resultados_xls") or {}
    if not rx.get("disponivel"):
        return resultado
    resultado["disponivel"] = True
    valores = rx.get("valores") or {}
    resultado["sem_cache"] = bool(rx.get("cache_ausente"))

    tol_xls = _num(valores.get("TOLERANCIA_DIVERGENCIA"))
    tolerancia = TOLERANCIA_MONETARIA
    if tol_xls is not None and 0 < tol_xls < TOLERANCIA_MONETARIA:
        tolerancia = tol_xls  # regra existente mais restritiva prevalece
    resultado["tolerancia"] = tolerancia

    memoria = (leitura.get("objeto_processo") or {}).get("memoria_por_ciclo") or {}
    ciclos = memoria.get("ciclos") or []

    def _soma(metodo: str, campo: str) -> float | None:
        # Ciclo com execução e valor pendente: não há total, e um total parcial pareceria divergência.
        if any(int(b.get("evidencias") or 0) and b.get(campo) is None
               for b in ((c.get("retroativo") or {}).get(metodo) or {} for c in ciclos)):
            return None
        return round(sum(
            _num(((c.get("retroativo") or {}).get(metodo) or {}).get(campo)) or 0.0
            for c in ciclos
        ), 2)

    def _evid(metodo: str) -> int:
        return sum(
            int(((c.get("retroativo") or {}).get(metodo) or {}).get("evidencias") or 0)
            for c in ciclos
        )

    retro_fin_py = _soma("financeiro", "retroativo") if _evid("financeiro") else None
    retro_pc_py = _soma("pc", "retroativo") if _evid("pc") else None
    retro_itens_py = _soma("consumidos", "retroativo") if _evid("consumidos") else None
    # 12.33 (A3): o XLS publica o retroativo por itens pela regra homologada
    # base x (F - F/D) por ciclo (impacto do reajuste PRÓPRIO do ciclo sobre o
    # que foi pago na base vigente anterior; ver _objeto_processo_reajuste).
    # A soma (atualizado - base) mede outra grandeza (F - 1) e não é
    # contraparte. Recalcula-se a mesma regra no Python, de forma independente
    # do cache; com ajuste de execução (glosa) aplicado, mantém-se a
    # comparação anterior (fail-closed).
    itens_homologado = _retro_itens_homologado(leitura, memoria, ciclos)
    # A pendência da avaliação não impede repetir a fórmula antiga: é ela que explica o cache de Coletas anteriores.
    if _evid("consumidos") and itens_homologado is not None:
        # Ciclo pendente (None): sem total nos dois lados, e não um total parcial.
        retro_itens_py = (None if None in itens_homologado.values() else round(sum(itens_homologado.values()), 2))

    # Retroativo oficial Python: por ciclo, primeiro metodo com evidencia
    # (hierarquia financeiro > pc > consumidos) — espelha a politica.
    retro_oficial_py: float | None = None
    parcelas_oficial = []
    for c in ciclos:
        retro = c.get("retroativo") or {}
        for metodo in ("financeiro", "pc", "consumidos"):
            reg = retro.get(metodo) or {}
            if int(reg.get("evidencias") or 0) > 0:
                if metodo == "consumidos" and itens_homologado is not None:
                    parcelas_oficial.append(itens_homologado.get(c.get("ciclo"), 0.0) or 0.0)
                else:
                    parcelas_oficial.append(_num(reg.get("retroativo")) or 0.0)
                break
    if parcelas_oficial:
        retro_oficial_py = round(sum(parcelas_oficial), 2)
    if itens_homologado and None in itens_homologado.values() and not (_evid("financeiro") or _evid("pc")):
        retro_oficial_py = None

    qtd_rem_py: float | None = None
    rem_base_py: float | None = None
    rem_atualizado_py: float | None = None
    residuais = [c.get("residuais") or {} for c in ciclos]
    if any(int(r.get("itens") or 0) for r in residuais):
        qtd_rem_py = round(sum(_num(r.get("quantidade")) or 0.0 for r in residuais), 10)
        rem_base_py = round(sum(_num(r.get("valor_original")) or 0.0 for r in residuais), 2)
        rem_atualizado_py = round(
            sum(_num(r.get("valor_atualizado")) or 0.0 for r in residuais), 2
        )

    vta_py = _num((memoria.get("vta") or {}).get("valor_total_atualizado"))

    modo = str((leitura.get("controle") or {}).get("modo") or "").lower()
    compara_remanescente = modo != "pc"
    # As novas modalidades usam saldo pós-consumo, não fotografia de abertura.
    # A contraparte Python vem do MESMO cálculo canônico que compõe o VTA,
    # independentemente dos resultados gravados no Excel.
    pendente = bool(modo == "d" and
        (memoria.get("ajustes_execucao_resumo") or {}).get("pagamento_pendente"))
    campos_saldo = {"QTD_REM_OFICIAL", "REM_BASE_OFICIAL", "REM_ATUALIZADO_OFICIAL"}
    if pendente:
        saldo = memoria.get("saldo_consumidos_pendente") or {}
        qtd_rem_py = _num(saldo.get("quantidade"))
        rem_base_py = _num(saldo.get("valor_original"))
        rem_atualizado_py = _num(saldo.get("valor_atualizado"))
    # 12.33 (A3): Itens com posição oficial no corte (BB2=1) — o Excel adota o
    # saldo medido (AL11). A contraparte Python é a reconstrução INDEPENDENTE
    # da mesma posição (prova_posicao_itens_1214, conferida item a item), não
    # a fotografia de abertura, que é outra referência temporal.
    prova_itens = leitura.get("prova_posicao_itens_1214") or {}
    if prova_itens.get("ativo") and prova_itens.get("oficial") and not pendente:
        qtd_rem_py = _num(prova_itens.get("quantidade"))
        rem_base_py = _num(prova_itens.get("saldo_base"))
        rem_atualizado_py = _num(prova_itens.get("saldo"))
    saldo_itens = memoria.get("saldo_consumidos_oficial") or {}
    if modo == "d" and saldo_itens and not pendente:
        qtd_rem_py = _num(saldo_itens.get("quantidade"))
        rem_base_py = _num(saldo_itens.get("valor_original"))
        rem_atualizado_py = _num(saldo_itens.get("valor_atualizado"))
    saldo_incremental = (leitura.get("previa_vta_formalizado") or {}).get("saldo_itens")
    if modo == "d" and saldo_incremental and not pendente:
        qtd_rem_py = _num(saldo_incremental["quantidade"])
        rem_base_py = _num(saldo_incremental["base"])
        rem_atualizado_py = _num(saldo_incremental["atualizado"])
    if (leitura.get("previa_vta_formalizado") or {}).get("ciclo_consumo_zero"):
        # Zero comprovado vale zero; os demais ciclos continuam com o que foi apurado.
        retro_oficial_py = retro_oficial_py or 0.0
        if modo == "d":
            retro_itens_py = retro_itens_py or 0.0
    if modo == "d" and memoria.get("a3n_bloqueado"):
        qtd_rem_py = rem_base_py = rem_atualizado_py = None
    fin_pendente=leitura.get("financeiro_pendente") or {}
    if fin_pendente.get("ativo"):
        qtd_rem_py=_num(fin_pendente.get("quantidade")) if fin_pendente.get("disponivel") else None
        rem_base_py=_num(fin_pendente.get("saldo_base")) if fin_pendente.get("disponivel") else None
        rem_atualizado_py=_num(fin_pendente.get("saldo_remanescente")) if fin_pendente.get("disponivel") else None
        if fin_pendente.get("disponivel"):
            retro_fin_py=retro_oficial_py=_num(fin_pendente.get("retroativo_reconhecido"))
    comparacoes = [
        ("RETRO_FIN", "Retroativo financeiro", retro_fin_py),
        ("RETRO_PC", "Retroativo por PCs", retro_pc_py),
        ("RETRO_ITENS", "Retroativo por itens", retro_itens_py),
        ("RETRO_OFICIAL", "Retroativo oficial", retro_oficial_py),
        ("QTD_REM_OFICIAL", "Quantidade remanescente oficial", qtd_rem_py if compara_remanescente else None),
        ("REM_BASE_OFICIAL", "Valor remanescente base", rem_base_py if compara_remanescente else None),
        ("REM_ATUALIZADO_OFICIAL", "Valor remanescente atualizado", rem_atualizado_py if compara_remanescente else None),
        ("VTA_FINAL", "VTA final", vta_py),
    ]

    for nome, rotulo, py in comparacoes:
        obrigatorio = (pendente and nome in campos_saldo) or (bool(fin_pendente.get("ativo")) and nome in campos_saldo | {"VTA_FINAL"})
        presente = nome in (rx.get("nomes_presentes") or [])
        if not presente and not obrigatorio:
            continue
        xls = _num(valores.get(nome)) if presente else None
        status = (STATUS_RELEVANTE if obrigatorio and (xls is None or py is None)
                  else _classificar(xls, py, tolerancia))
        # VTA vazio numa Coleta recalculada é decisão do Excel (ex.: "CALCULO
        # MANUAL REQUERIDO"), não ausência de cache: Python com valor diverge.
        if (nome == "VTA_FINAL" and presente and xls is None and py is not None
                and rx.get("calculo_manual_requerido")):
            status = STATUS_RELEVANTE
        campo = {
            "campo": nome, "rotulo": rotulo, "xls": xls, "python": py,
            "status": status,
            "nota": (
                "Sem contraparte Python disponivel — comparacao nao aplicavel."
                if status is None else ""
            ),
        }
        resultado["campos"].append(campo)
        if status == STATUS_RELEVANTE:
            resultado["divergencias_relevantes"].append(campo)

    status_efetivos = [c["status"] for c in resultado["campos"] if c["status"]]
    if resultado["divergencias_relevantes"]:
        resultado["status_geral"] = STATUS_RELEVANTE
    elif resultado["sem_cache"]:
        resultado["status_geral"] = STATUS_SEM_CACHE
    elif status_efetivos and all(s == STATUS_SEM_CACHE for s in status_efetivos):
        resultado["status_geral"] = STATUS_SEM_CACHE
    elif any(s == STATUS_DENTRO_TOLERANCIA for s in status_efetivos):
        resultado["status_geral"] = STATUS_DENTRO_TOLERANCIA
    elif any(s == STATUS_CONCILIADO for s in status_efetivos):
        resultado["status_geral"] = STATUS_CONCILIADO
    return resultado
