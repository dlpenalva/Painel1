"""Validação independente das modalidades de pagamento pendente.

Fonte dos números: memória canônica homologada (12.29). Cache do XLS:
evidência de conferência, nunca fonte substituta do cálculo Python.
Este módulo não decide reconhecimento administrativo nem libera emissão.
"""
from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from numbers import Real

_CENT = Decimal("0.01")


def _decimal(valor):
    if not isinstance(valor, Real) or isinstance(valor, bool):
        return None
    try:
        d = Decimal(str(valor))
        return d if d.is_finite() else None
    except (InvalidOperation, ValueError):
        return None


def _centavos(valor):
    d = _decimal(valor)
    try:
        return d.quantize(_CENT, rounding=ROUND_HALF_UP) if d is not None else None
    except InvalidOperation:
        return None


def _iguais(a, b):
    x, y = _centavos(a), _centavos(b)
    return x is not None and y is not None and x == y


def _soma(*valores):
    numeros = [_centavos(v) for v in valores]
    if any(v is None for v in numeros):
        return None
    return float(sum(numeros, Decimal(0)))


def projetar_composicao_pendente(memoria: dict) -> dict | None:
    """Desdobra o VTA já apurado, sem recalcular reajuste ou escolher método.

    A parcela pendente está incluída na execução canônica; separá-la no
    quadro é uma identidade contábil, não uma nova fórmula de VTA.
    """
    resumo = (memoria.get("ajustes_execucao_resumo") or {}).get("pagamento_pendente")
    if not resumo:
        return None
    saida = {"disponivel": False, "metodo": "consumidos", "componentes": [],
             "total": None, "motivo": ""}
    vta = memoria.get("vta") or {}
    if (not resumo.get("disponivel") or resumo.get("potencial_negativo_pendente_decisao")
            or vta.get("metodo") != "consumidos" or not vta.get("disponivel")):
        saida["motivo"] = "Base incompleta, modalidade inválida ou potencial negativo."
        return saida
    total = _centavos(vta.get("valor_total_atualizado"))
    execucao = _centavos(vta.get("executado_atualizado"))
    saldo = _centavos(vta.get("potencial_restante_atualizado"))
    principal = _centavos(resumo.get("principal_pendente"))
    potencial = _centavos(resumo.get("retroativo_potencial_apurado"))
    atualizado = _centavos(resumo.get("pendente_atualizado"))
    if (any(x is None for x in (total, execucao, saldo, principal, potencial, atualizado))
            or min(total, execucao, saldo, principal, potencial, atualizado) < 0
            or principal + potencial != atualizado
            or execucao < atualizado
            or execucao + saldo != total):
        saida["motivo"] = "A decomposição das parcelas não fecha com a memória canônica."
        return saida
    registros = memoria.get("ajustes_execucao_por_ciclo") or {}
    linhas = []
    for ciclo in resumo.get("ciclos") or []:
        r = registros.get(ciclo) or {}
        if r.get("status") != "AJUSTE APLICADO":
            saida["motivo"] = f"{ciclo}: ajuste não demonstrado."
            return saida
        campos = ("valor_calculado_execucao", "valor_pago_considerado", "glosa",
                  "valor_pago_atualizado", "retroativo", "principal_pendente",
                  "pendente_atualizado", "retroativo_potencial_apurado")
        if any(_centavos(r.get(c)) is None for c in campos):
            saida["motivo"] = f"{ciclo}: parcela ausente."
            return saida
        if not (_iguais(_soma(r["valor_pago_considerado"], r["glosa"], r["principal_pendente"]), r["valor_calculado_execucao"])
                and _iguais(_soma(r["valor_pago_considerado"], r["retroativo"]), r["valor_pago_atualizado"])
                and _iguais(_soma(r["principal_pendente"], r["retroativo_potencial_apurado"]), r["pendente_atualizado"])):
            saida["motivo"] = f"{ciclo}: identidade das parcelas inválida."
            return saida
        linhas.append({"ciclo": ciclo, **{c: float(_centavos(r[c])) for c in campos}})
    if not linhas or not all(
        _iguais(_soma(*(r[c] for r in linhas)), resumo[k])
        for c, k in (("principal_pendente", "principal_pendente"),
                     ("pendente_atualizado", "pendente_atualizado"),
                     ("retroativo_potencial_apurado", "retroativo_potencial_apurado"))
    ):
        saida["motivo"] = "O detalhamento por ciclo não corresponde ao total pendente."
        return saida
    componentes = [
        {"descricao": "Execução atualizada, exceto parcelas pendentes",
         "valor": float(execucao - atualizado), "potencial": False},
        {"descricao": "Principal pendente do consumo realizado",
         "valor": float(principal), "potencial": True},
        {"descricao": "Retroativo potencial sobre principal pendente",
         "valor": float(potencial), "potencial": True},
        {"descricao": "Saldo remanescente atualizado",
         "valor": float(saldo), "potencial": False},
    ]
    return {"disponivel": True, "metodo": "consumidos", "motivo": "",
            "componentes": componentes, "total": float(total),
            "execucao_atualizada": float(execucao), "saldo_remanescente": float(saldo),
            "principal_pendente": float(principal), "retroativo_potencial": float(potencial),
            "retroativo_sobre_pago_novas_modalidades": _soma(*(r["retroativo"] for r in linhas)),
            "linhas": linhas}


def auditar_pagamento_pendente(wb, memoria: dict, resultados_xls: dict | None = None) -> dict | None:
    """Compara as células calculadas do arquivo enviado com a memória.

    Recusa ausência de cache, divergência, ciclos trocados e modalidade
    inválida. O resultado não confirma ateste, liquidação ou pagamento.
    """
    comp = projetar_composicao_pendente(memoria)
    if comp is None:
        return None
    saida = {"valido": False, "composicao": comp, "verificacoes": [], "motivos": []}
    if not comp.get("disponivel"):
        saida["motivos"].append(comp["motivo"])
        return saida
    if not {"itens_Consumidos", "MEMORIA_RESULTADOS"}.issubset(wb.sheetnames):
        saida["motivos"].append("Abas obrigatórias ausentes.")
        return saida
    ws, mem = wb["itens_Consumidos"], wb["MEMORIA_RESULTADOS"]
    def conferir(campo, xls, python, igual=None):
        ok = (igual or _iguais)(xls, python)
        saida["verificacoes"].append({"campo": campo, "xls": xls, "python": python, "ok": ok})
        if not ok:
            saida["motivos"].append(f"{campo}: valor ausente ou divergente.")
    for reg in comp["linhas"]:
        ciclo = reg["ciclo"]
        r = 2 + int(ciclo[1:])
        conferir(f"itens_Consumidos!X{r}", ws[f"X{r}"].value, ciclo, lambda x,y: x == y)
        conferir(f"itens_Consumidos!AG{r}", ws[f"AG{r}"].value, "AJUSTE APLICADO", lambda x,y: x == y)
        for col, chave in (
            ("Y","valor_calculado_execucao"), ("AB","valor_pago_considerado"),
            ("AC","glosa"), ("AE","valor_pago_atualizado"), ("AF","retroativo"),
            ("AN","principal_pendente"), ("AO","retroativo_potencial_apurado"),
            ("AP","pendente_atualizado"),
        ):
            conferir(f"itens_Consumidos!{col}{r}", ws[f"{col}{r}"].value, reg[chave])
        fator = (memoria.get("ajustes_execucao_por_ciclo") or {}).get(ciclo, {}).get("fator")
        def fator_igual(x, y):
            dx, dy = _decimal(x), _decimal(y)
            return dx is not None and dy is not None and abs(dx-dy) <= Decimal("0.0000000001")
        conferir(f"itens_Consumidos!AD{r}", ws[f"AD{r}"].value, fator, fator_igual)
    conferir("MEMORIA_RESULTADOS!F20", mem["F20"].value, comp["execucao_atualizada"])
    conferir("MEMORIA_RESULTADOS!B26", mem["B26"].value, comp["total"])
    conferir("VTA_FINAL", ((resultados_xls or {}).get("valores") or {}).get("VTA_FINAL"), comp["total"])
    saida["valido"] = not saida["motivos"]
    return saida


def composicao_vta_pendente_para_runtime(prova: dict) -> dict:
    """Projeção da composição comprovada, em contrato consumido pelos painéis."""
    comp = prova.get("composicao") or {}
    ok = bool(prova.get("valido")) and bool(comp.get("disponivel"))
    linhas = [
        {"descricao": r["descricao"], "valor_atualizado": r["valor"],
         "natureza": "POTENCIAL" if r["potencial"] else "EXECUCAO",
         "ref": chr(65+i)}
        for i,r in enumerate(comp.get("componentes") or [])
    ] if ok else []
    return {"metodo": "consumidos", "disponivel": ok, "linhas": linhas,
            "vta_composicao": comp.get("total") if ok else None,
            "total_execucao_atualizada": comp.get("execucao_atualizada") if ok else None,
            "saldo_remanescente": {"valor_atualizado": comp.get("saldo_remanescente")} if ok else None,
            "bloqueia_formalizacao": not ok, "alertas": list(prova.get("motivos") or []),
            "motivo": "" if ok else "Parcelas do pagamento pendente não comprovadas."}


def avaliar_liberacao_documental_pendente(prova: dict | None, politica: dict | None,
                                           status_xls: str | None) -> dict:
    """Gate único: prova por parcela + política preexistente + conclusão XLS.

    Libera geração de MINUTAS, não assinatura ou autorização de pagamento.
    O estado REVISE da Coleta 12.12 não é convertido em aprovação.
    """
    prova = prova or {}
    politica = politica or {}
    motivos = list(prova.get("motivos") or [])
    if not prova.get("valido") or not (prova.get("composicao") or {}).get("disponivel"):
        motivos.append("Valores do consumo pendente não comprovados no Excel e no Python.")
    motivos.extend(politica.get("bloqueios") or [])
    if not politica.get("pode_confirmar"):
        motivos.append("A política de apuração não permite confirmação.")
    if (politica.get("retroativo") or {}).get("ciclos_sem_evidencia"):
        motivos.append("Há ciclos de apuração sem evidência suficiente de execução.")
    # CONFERIR e BASE INSUFICIENTE são classificações informativas do
    # XLS vigente. Só são elegíveis sem lacunas materiais e com prova por parcela.
    if str(status_xls or "").strip().upper() not in (
        "VALIDADO", "VALIDADO COM RESSALVAS", "CONFERIR", "BASE INSUFICIENTE"
    ):
        motivos.append("Conclusão do XLS pendente de revisão ou ausente.")
    return {"liberada": not motivos, "motivos": list(dict.fromkeys(motivos)),
            "status_xls": status_xls,
            "composicao": prova.get("composicao") if not motivos else None}


def obter_composicao_documental_pendente(objeto: dict, campos_nc=()) -> dict | None:
    """Consumidores só leem a decisão materializada pelo leitor."""
    gate = objeto.get("liberacao_documental_pagamento_pendente") or {}
    if campos_nc or not gate.get("liberada"):
        return None
    comp = projetar_composicao_pendente(objeto.get("memoria_por_ciclo") or {})
    # Não usar decisão antiga para outra memória.
    return comp if comp and comp.get("disponivel") and comp == gate.get("composicao") else None
