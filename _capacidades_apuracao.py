"""Motor unico de capacidades para o processamento progressivo do XLS.

O modulo nao recalcula o workbook. Ele decide, a partir das evidencias
preenchidas e dos valores em cache gravados pelo Excel, quais blocos e
documentos podem ser usados com seguranca.
"""

from __future__ import annotations

import hashlib
import json
from typing import Any, Iterable


ESTADO_COMPLETO = "completo"
ESTADO_PARCIAL = "parcial"
ESTADO_NAO_INFORMADO = "nao_informado"
ESTADO_BLOQUEADO = "bloqueado"

SEIS_DOCUMENTOS_CANONICOS: tuple[tuple[str, str], ...] = (
    ("sumario_executivo",      "Sumário Executivo"),
    ("adequacao_orcamentaria", "Adequação Orçamentária"),
    ("despacho_saneador",      "Despacho Saneador"),
    ("termo_apostila",         "Termo de Apostila"),
    ("garantia_contratual",    "Garantia Contratual"),
    ("dou",                    "DOU"),
)


def _numero_disponivel(valor: Any) -> bool:
    return valor not in (None, "") and not isinstance(valor, bool)


def _texto(valor: Any) -> str:
    return str(valor or "").strip().upper()


def _registro(
    nome: str,
    estado: str,
    rotulo: str,
    detalhe: str,
    *,
    disponivel: bool = False,
    valor: Any = None,
    origem: str = "",
) -> dict[str, Any]:
    return {
        "nome": nome,
        "estado": estado,
        "rotulo": rotulo,
        "detalhe": detalhe,
        "disponivel": bool(disponivel),
        "valor": valor,
        "origem": origem,
    }


def _documento(
    nome: str,
    estado: str,
    rotulo: str,
    motivo: str,
    *,
    habilitado: bool,
) -> dict[str, Any]:
    return {
        "nome": nome,
        "estado": estado,
        "rotulo": rotulo,
        "classificacao": rotulo.upper(),
        "motivo": motivo,
        "habilitado": bool(habilitado),
    }


def _primeiro_valor(candidatos: Iterable[tuple[Any, str]]) -> tuple[Any, str]:
    for valor, origem in candidatos:
        if _numero_disponivel(valor):
            return valor, origem
    return None, ""


def _assinatura_auditoria(conteudo: dict[str, Any]) -> str:
    serializado = json.dumps(conteudo, ensure_ascii=False, sort_keys=True, default=str)
    return hashlib.sha256(serializado.encode("utf-8")).hexdigest()


def _rastreabilidade_resultados(
    contagens: dict[str, Any],
    metadados: dict[str, Any],
    calculos: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    """Descreve decisões já tomadas, sem participar dos cálculos ou estados."""

    status = metadados.get("status_resultados") or {}
    valores = status.get("valores") or {}
    fontes_presentes = {
        "Financeiro": int(contagens.get("competencias_com_valor") or 0) > 0,
        "PCs": int(contagens.get("pedidos_de_compra") or 0) > 0,
        "Itens consumidos": int(contagens.get("itens_consumidos") or 0) > 0,
        "Itens remanescentes": int(contagens.get("itens_remanescentes") or 0) > 0,
        "Posição contratual": int(contagens.get("posicao_contratual_itens") or 0) > 0,
        "Histórico de VU": int(contagens.get("historico_vu_itens") or 0) > 0,
    }
    presentes = [fonte for fonte, presente in fontes_presentes.items() if presente]
    ausentes = [
        {
            "fonte": fonte,
            "motivo": "Não há registros dessa fonte no arquivo.",
            "impacto": "Nenhum valor foi presumido ou criado para substituir a fonte ausente.",
        }
        for fonte, presente in fontes_presentes.items()
        if not presente
    ]

    origem_retro = str(
        status.get("origem_retroativo_oficial")
        or status.get("metodo_retroativo")
        or calculos["retroativo"].get("origem")
        or ""
    ).strip()
    mapa_origens = {
        "FINANCEIRO": "Financeiro",
        "PCS": "PCs",
        "ITENS": "Itens consumidos",
        "MANUAL": "Entrada manual oficial",
    }
    fonte_retro = mapa_origens.get(origem_retro.upper(), origem_retro or "Não determinada")
    fontes_retro_presentes = [fonte for fonte in ("Financeiro", "PCs", "Itens consumidos") if fontes_presentes[fonte]]
    fontes_retro_excluidas = [
        {
            "fonte": fonte,
            "motivo": "Fonte disponível apenas para conferência; não é o método oficial selecionado.",
            "impacto": "Não foi somada ao retroativo, evitando dupla contagem.",
        }
        for fonte in fontes_retro_presentes
        if fonte != fonte_retro
    ]
    retro = calculos["retroativo"]
    trilha_retro = {
        "resultado": "Retroativo",
        "valor": retro.get("valor"),
        "estado": retro.get("estado"),
        "metodologia": f"Método oficial selecionado no XLS: {fonte_retro}.",
        "fontes_consideradas": [
            {"fonte": fonte_retro, "papel": "Método oficial do retroativo"},
            {"fonte": "RETRO_OFICIAL", "papel": "Nome definido do valor oficial preservado pelo XLS"},
        ] if retro.get("disponivel") else [],
        "fontes_ausentes": [item for item in ausentes if item["fonte"] in ("Financeiro", "PCs", "Itens consumidos")],
        "fontes_excluidas": fontes_retro_excluidas,
        "impacto": (
            f"Somente o método {fonte_retro} compõe o retroativo oficial; métodos paralelos não são acumulados."
            if retro.get("disponivel")
            else "Sem valor oficial disponível; nenhum retroativo foi inventado."
        ),
        "nivel_confianca": 2 if retro.get("estado") == ESTADO_COMPLETO else 1 if retro.get("disponivel") else 0,
    }

    vta = calculos["vta"]
    vta_manual = valores.get("vta_manual_oficial")
    ajuste_manual = valores.get("vta_ajuste_manual")
    metodo_apuracao = _texto(status.get("metodo_retroativo"))
    componentes_pc = {
        "execucao_anterior_ao_corte": valores.get("vta_pc_execucao_anterior"),
        "parcelas_intermediarias": valores.get("vta_pc_parcelas_intermediarias"),
        "remanescente_no_corte": valores.get("vta_pc_remanescente_corte"),
    }
    metodo_pc_disponivel = metodo_apuracao == "PCS" and all(
        _numero_disponivel(valor) for valor in componentes_pc.values()
    )
    componentes_legado = {
        "base_contratual": valores.get("vta_base_contratual"),
        "retroativo_oficial": valores.get("vta_retroativo"),
        "ajuste_remanescente": valores.get("vta_ajuste_remanescente"),
        "ajuste_manual": ajuste_manual,
    }
    if _numero_disponivel(vta_manual):
        componentes = componentes_legado
        metodologia_vta = "VTA manual oficial informado no XLS; substitui a composição automática."
        valor_reproduzido = vta_manual
        fontes_vta = [{"fonte": "VTA_MANUAL_OFICIAL", "papel": "Nome definido do VTA manual oficial"}]
    elif metodo_pc_disponivel:
        # Metodo PC: o VTA FINAL (B26) vem de T25 = execucao anterior ao corte
        # + parcelas intermediarias + remanescente atualizado no mesmo corte.
        # A composicao legada (B23) permanece apenas como registro diagnostico,
        # sob nome proprio, nunca como VTA.
        componentes = componentes_pc
        metodologia_vta = (
            "Composição pelo método PC: execução anterior ao corte + "
            "remanescente atualizado no mesmo corte temporal."
        )
        valor_reproduzido = round(
            sum(float(valor) for valor in componentes_pc.values()), 2
        )
        fontes_vta = [
            {"fonte": "MEMORIA_RESULTADOS - execução anterior ao corte", "papel": "Execução anterior ao corte", "valor": componentes_pc.get("execucao_anterior_ao_corte")},
            {"fonte": "MEMORIA_RESULTADOS - parcelas intermediárias", "papel": "Parcelas intermediárias do método PC", "valor": componentes_pc.get("parcelas_intermediarias")},
            {"fonte": "MEMORIA_RESULTADOS - remanescente no corte", "papel": "Remanescente atualizado no corte", "valor": componentes_pc.get("remanescente_no_corte")},
        ]
    else:
        componentes = componentes_legado
        componentes_numericos = {
            chave: valor for chave, valor in componentes_legado.items() if _numero_disponivel(valor)
        }
        metodologia_vta = (
            "Composição automática do XLS: base contratual + retroativo oficial + "
            "ajuste do remanescente + eventual ajuste manual."
        )
        obrigatorios = ("base_contratual", "retroativo_oficial", "ajuste_remanescente")
        valor_reproduzido = (
            sum(float(componentes_numericos.get(chave, 0)) for chave in componentes_numericos)
            if all(_numero_disponivel(componentes_legado.get(chave)) for chave in obrigatorios)
            else None
        )
        fontes_vta = [
            {"fonte": "MEMORIA_RESULTADOS - base contratual", "papel": "Base contratual", "valor": componentes_legado.get("base_contratual")},
            {"fonte": "RETRO_OFICIAL", "papel": "Nome definido do retroativo oficial", "valor": componentes_legado.get("retroativo_oficial")},
            {"fonte": "MEMORIA_RESULTADOS - ajuste do remanescente", "papel": "Ajuste do remanescente", "valor": componentes_legado.get("ajuste_remanescente")},
        ]
        if _numero_disponivel(ajuste_manual):
            fontes_vta.append({"fonte": "AJUSTE_MANUAL_VTA", "papel": "Nome definido do ajuste manual justificado", "valor": ajuste_manual})
    reproduzivel = (
        _numero_disponivel(vta.get("valor"))
        and _numero_disponivel(valor_reproduzido)
        and abs(float(vta["valor"]) - float(valor_reproduzido)) <= 0.01
    )
    trilha_vta = {
        "resultado": "VTA",
        "valor": vta.get("valor"),
        "estado": vta.get("estado"),
        "metodologia": metodologia_vta,
        "fontes_consideradas": fontes_vta if vta.get("disponivel") else [],
        "fontes_ausentes": ausentes,
        "fontes_excluidas": fontes_retro_excluidas,
        "componentes": componentes,
        "composicao_legada_remanescentes": {
            "valor": valores.get("vta_calculado"),
            "significado": (
                "Soma legada B20+B21+B22 (base contratual + retroativo oficial "
                "+ ajuste do remanescente). Grandeza do método por "
                "remanescentes, registrada apenas como diagnóstico; não é o "
                "VTA quando o método oficial é PC."
            ),
        },
        "valor_reproduzido": valor_reproduzido,
        "reproduzivel": bool(reproduzivel),
        "impacto": (
            "O VTA varia somente quando muda ao menos um componente oficial ou quando há substituição manual justificada."
            if vta.get("disponivel")
            else "A composição está incompleta; o sistema mantém o VTA sem valor em vez de preencher lacunas."
        ),
        "nivel_confianca": 2 if vta.get("estado") == ESTADO_COMPLETO else 1 if vta.get("disponivel") else 0,
    }

    trilhas = {
        "retroativo": trilha_retro,
        "vta": trilha_vta,
        "valor_remanescente": {
            "resultado": "Valor remanescente",
            "valor": calculos["valor_remanescente"].get("valor"),
            "estado": calculos["valor_remanescente"].get("estado"),
            "metodologia": "Saldo oficial preservado em RESULTADOS, derivado da base remanescente selecionada pelo XLS.",
            "fontes_consideradas": [
                {"fonte": "Itens remanescentes", "papel": "Base quantitativa e financeira"},
                {"fonte": "REM_ATUALIZADO_OFICIAL", "papel": "Nome definido do saldo atualizado oficial"},
            ] if calculos["valor_remanescente"].get("disponivel") else [],
            "fontes_ausentes": [item for item in ausentes if item["fonte"] == "Itens remanescentes"],
            "fontes_excluidas": [],
            "impacto": calculos["valor_remanescente"].get("detalhe"),
        },
        "posicao_contratual": {
            "resultado": "Posição contratual",
            "valor": calculos["posicao_contratual"].get("valor"),
            "estado": calculos["posicao_contratual"].get("estado"),
            "metodologia": "Leitura da posição contratual calculada e gravada no XLS por ciclo.",
            "fontes_consideradas": [
                {"fonte": "Posição contratual", "papel": "Evolução quantitativa por ciclo"}
            ] if calculos["posicao_contratual"].get("disponivel") else [],
            "fontes_ausentes": [item for item in ausentes if item["fonte"] == "Posição contratual"],
            "fontes_excluidas": [],
            "impacto": calculos["posicao_contratual"].get("detalhe"),
        },
        "valores_unitarios": {
            "resultado": "Valores unitários",
            "valor": calculos["valores_unitarios"].get("valor"),
            "estado": calculos["valores_unitarios"].get("estado"),
            "metodologia": "Leitura do histórico de valores unitários calculado e gravado no XLS.",
            "fontes_consideradas": [
                {"fonte": "Histórico de VU", "papel": "Evolução do valor unitário por ciclo"}
            ] if calculos["valores_unitarios"].get("disponivel") else [],
            "fontes_ausentes": [item for item in ausentes if item["fonte"] == "Histórico de VU"],
            "fontes_excluidas": [],
            "impacto": calculos["valores_unitarios"].get("detalhe"),
        },
    }
    assinatura_base = {
        "fontes_presentes": presentes,
        "metodo_retroativo": fonte_retro,
        "componentes_vta": componentes,
        "vta_manual": vta_manual,
    }
    return {
        "versao": 1,
        "somente_auditoria": True,
        "fontes_presentes": presentes,
        "fontes_ausentes": ausentes,
        "resultados": trilhas,
        "assinatura_evidencias": _assinatura_auditoria(assinatura_base),
    }


def avaliar_capacidades_apuracao(
    contagens: dict[str, Any] | None,
    metadados: dict[str, Any] | None,
    bloqueios_estruturais: Iterable[str] | None = None,
    lacunas_apuracao: Iterable[str] | None = None,
) -> dict[str, Any]:
    """Avalia cada bloco sem transformar ausencia de dados em bloqueio global."""

    contagens = contagens or {}
    metadados = metadados or {}
    bloqueios = list(bloqueios_estruturais or [])
    lacunas = list(lacunas_apuracao or [])
    estruturalmente_valido = not bloqueios

    qtd_financeiro = int(contagens.get("competencias_com_valor") or 0)
    qtd_remanescentes = int(contagens.get("itens_remanescentes") or 0)
    qtd_consumidos = int(contagens.get("itens_consumidos") or 0)
    qtd_pcs = int(contagens.get("pedidos_de_compra") or 0)
    qtd_aditivos = int(contagens.get("aditivos") or 0)
    qtd_posicao = int(contagens.get("posicao_contratual_itens") or 0)
    qtd_posicao_calculada = int(contagens.get("posicao_contratual_calculada") or 0)
    qtd_vu = int(contagens.get("historico_vu_itens") or 0)
    qtd_vu_calculado = int(contagens.get("historico_vu_calculado") or 0)
    ciclos = list(metadados.get("ciclos_em_analise") or [])

    tem_financeiro = qtd_financeiro > 0
    tem_remanescentes = qtd_remanescentes > 0
    tem_consumidos = qtd_consumidos > 0
    tem_pcs = qtd_pcs > 0
    tem_itens = tem_remanescentes or tem_consumidos or qtd_posicao > 0 or qtd_vu > 0
    tem_aditivos = qtd_aditivos > 0
    tem_ciclos = bool(ciclos)
    tem_alguma_evidencia = any(
        (tem_financeiro, tem_itens, tem_pcs, tem_remanescentes, tem_consumidos, tem_aditivos)
    )

    if not estruturalmente_valido:
        detalhe_bloqueio = "A estrutura do XLS precisa ser corrigida antes da leitura dos blocos."
        blocos = {
            chave: _registro(nome, ESTADO_BLOQUEADO, "Estrutura inválida", detalhe_bloqueio)
            for chave, nome in (
                ("financeiro", "Financeiro"),
                ("itens", "Itens"),
                ("pcs", "PCs"),
                ("consumidos", "Consumidos"),
                ("remanescentes", "Remanescentes"),
            )
        }
    else:
        blocos = {
            "financeiro": _registro(
                "Financeiro",
                ESTADO_COMPLETO if tem_financeiro else ESTADO_NAO_INFORMADO,
                "Completo" if tem_financeiro else "Não informado",
                f"{qtd_financeiro} competência(s) com valor." if tem_financeiro else "Nenhuma competência financeira preenchida.",
                disponivel=tem_financeiro,
            ),
            "itens": _registro(
                "Itens",
                ESTADO_COMPLETO if tem_itens else ESTADO_NAO_INFORMADO,
                "Completo" if tem_itens else "Não informado",
                (
                    f"{qtd_remanescentes} remanescente(s), {qtd_consumidos} consumido(s) e "
                    f"{qtd_posicao or qtd_vu} item(ns) na evolução contratual."
                    if tem_itens
                    else "Nenhum item contratual identificado."
                ),
                disponivel=tem_itens,
            ),
            "pcs": _registro(
                "PCs",
                ESTADO_COMPLETO if tem_pcs else ESTADO_NAO_INFORMADO,
                "Completo" if tem_pcs else "Não informado",
                f"{qtd_pcs} pedido(s) de compra informado(s)." if tem_pcs else "Nenhum pedido de compra informado.",
                disponivel=tem_pcs,
            ),
            "consumidos": _registro(
                "Consumidos",
                ESTADO_COMPLETO if tem_consumidos else ESTADO_NAO_INFORMADO,
                "Completo" if tem_consumidos else "Não informado",
                f"{qtd_consumidos} item(ns) consumido(s)." if tem_consumidos else "Nenhum item consumido informado.",
                disponivel=tem_consumidos,
            ),
            "remanescentes": _registro(
                "Remanescentes",
                ESTADO_COMPLETO if tem_remanescentes else ESTADO_NAO_INFORMADO,
                "Completo" if tem_remanescentes else "Não informado",
                f"{qtd_remanescentes} item(ns) remanescente(s)." if tem_remanescentes else "Nenhum saldo remanescente informado.",
                disponivel=tem_remanescentes,
            ),
        }

    status = metadados.get("status_resultados") or {}
    valores = status.get("valores") or {}
    status_retro = _texto(status.get("retroativo"))
    status_vta = _texto(status.get("vta"))
    status_remanescente = _texto(status.get("remanescente"))

    retro_metodo, origem_retro = _primeiro_valor(
        (
            (valores.get("retroativo_financeiro"), "Financeiro") if tem_financeiro else (None, ""),
            (valores.get("retroativo_pc"), "PCs") if tem_pcs else (None, ""),
            (valores.get("retroativo_itens"), "Itens") if tem_itens else (None, ""),
        )
    )
    retro_oficial = valores.get("retroativo_oficial")
    retro_oficial_seguro = _numero_disponivel(retro_oficial) and any(
        termo in status_retro for termo in ("VALIDADO", "CONFERIR", "CALCULADO")
    )
    if retro_oficial_seguro:
        retroativo = _registro(
            "Retroativo", ESTADO_COMPLETO, "Calculado", "Valor oficial preservado no XLS.",
            disponivel=True, valor=retro_oficial, origem="RESULTADOS",
        )
    elif _numero_disponivel(retro_metodo):
        retroativo = _registro(
            "Retroativo", ESTADO_PARCIAL, "Parcial",
            f"Metodologia {origem_retro} calculada; a seleção do valor oficial ainda requer conclusão.",
            disponivel=True, valor=retro_metodo, origem=origem_retro,
        )
    elif tem_financeiro or tem_pcs or tem_itens:
        retroativo = _registro(
            "Retroativo", ESTADO_PARCIAL, "Aguardando cálculo do XLS",
            "Há base para apuração, mas o arquivo ainda não contém valor calculado em cache.",
        )
    else:
        retroativo = _registro(
            "Retroativo", ESTADO_NAO_INFORMADO, "Não informado",
            "Depende de Financeiro, PCs ou Itens.",
        )

    vta_oficial = valores.get("vta_oficial")
    vta_oficial_seguro = _numero_disponivel(vta_oficial) and any(
        termo in status_vta for termo in ("VALIDADO", "CONFERIR", "CALCULADO")
    )
    if vta_oficial_seguro:
        vta = _registro(
            "VTA", ESTADO_COMPLETO, "Calculado", "Valor Total Atualizado oficial preservado no XLS.",
            disponivel=True, valor=vta_oficial, origem="RESULTADOS",
        )
    elif _numero_disponivel(vta_oficial) and (tem_financeiro or tem_remanescentes or tem_itens):
        # Fonte canonica unica: mesmo com status pendente de validacao, o VTA
        # exposto e sempre o VTA FINAL (B26); a composicao legada B23 nunca e
        # apresentada como VTA (grandeza distinta no metodo PC).
        vta = _registro(
            "VTA", ESTADO_PARCIAL, "Calculado com ressalva",
            "O VTA FINAL oficial está preservado no XLS; a validação do status permanece pendente.",
            disponivel=True, valor=vta_oficial, origem="RESULTADOS",
        )
    elif tem_financeiro or tem_remanescentes or tem_itens:
        vta = _registro(
            "VTA", ESTADO_PARCIAL, "Aguardando cálculo do XLS",
            "Há dados relacionados ao contrato, mas o VTA ainda não foi gravado em cache.",
        )
    else:
        vta = _registro("VTA", ESTADO_NAO_INFORMADO, "Não informado", "Depende da composição contratual.")

    rem_valor = valores.get("remanescente_atualizado")
    rem_status_seguro = _numero_disponivel(rem_valor) and any(
        termo in status_remanescente for termo in ("VALIDADO", "CONFERIR", "CALCULADO")
    )
    if rem_status_seguro:
        valor_remanescente = _registro(
            "Valor remanescente", ESTADO_COMPLETO, "Calculado",
            "Saldo remanescente atualizado preservado no XLS.",
            disponivel=True, valor=rem_valor, origem="RESULTADOS",
        )
    elif tem_remanescentes and _numero_disponivel(rem_valor):
        valor_remanescente = _registro(
            "Valor remanescente", ESTADO_PARCIAL, "Calculado com ressalva",
            "O valor foi calculado, mas o status oficial do saldo ainda requer conferência.",
            disponivel=True, valor=rem_valor, origem="RESULTADOS",
        )
    elif tem_remanescentes:
        valor_remanescente = _registro(
            "Valor remanescente", ESTADO_PARCIAL, "Aguardando cálculo do XLS",
            "Os itens estão informados, mas o saldo atualizado ainda não foi gravado em cache.",
        )
    else:
        valor_remanescente = _registro(
            "Valor remanescente", ESTADO_NAO_INFORMADO, "Não informado",
            "Depende de itens remanescentes.",
        )

    if qtd_posicao > 0 and qtd_posicao_calculada > 0:
        posicao = _registro(
            "Posição contratual", ESTADO_COMPLETO, "Calculada",
            f"{qtd_posicao_calculada} item(ns) com posição vigente por ciclo.", disponivel=True,
        )
    elif tem_itens:
        posicao = _registro(
            "Posição contratual", ESTADO_PARCIAL, "Aguardando cálculo do XLS",
            "Há itens, mas a evolução quantitativa ainda não foi gravada em cache.",
        )
    else:
        posicao = _registro(
            "Posição contratual", ESTADO_NAO_INFORMADO, "Não informada", "Depende dos itens contratuais."
        )

    if qtd_vu > 0 and qtd_vu_calculado > 0:
        valores_unitarios = _registro(
            "Valores unitários", ESTADO_COMPLETO, "Calculados",
            f"{qtd_vu_calculado} item(ns) com evolução de VU.", disponivel=True,
        )
    elif tem_itens or tem_pcs:
        valores_unitarios = _registro(
            "Valores unitários", ESTADO_PARCIAL, "Aguardando cálculo do XLS",
            "Há base de itens, mas a evolução dos valores ainda não foi gravada em cache.",
        )
    else:
        valores_unitarios = _registro(
            "Valores unitários", ESTADO_NAO_INFORMADO, "Não informados", "Depende de Itens ou PCs."
        )

    calculos = {
        "retroativo": retroativo,
        "vta": vta,
        "posicao_contratual": posicao,
        "valor_remanescente": valor_remanescente,
        "valores_unitarios": valores_unitarios,
    }

    algum_calculo = any(item["disponivel"] for item in calculos.values())
    base_documental = tem_alguma_evidencia or tem_ciclos
    memoria_disponivel = posicao["disponivel"] or valores_unitarios["disponivel"] or retroativo["disponivel"]
    formalizacao_pronta = retroativo["estado"] == ESTADO_COMPLETO and vta["estado"] == ESTADO_COMPLETO

    documentos = {
        "planilha_executiva": _documento(
            "Planilha Executiva",
            ESTADO_COMPLETO if algum_calculo else ESTADO_PARCIAL if base_documental else ESTADO_NAO_INFORMADO,
            "Disponível" if algum_calculo else "Disponível com ressalvas" if base_documental else "Pendente de dados",
            "Reúne somente os blocos já apurados." if base_documental else "Envie uma coleta com ao menos um bloco preenchido.",
            habilitado=base_documental,
        ),
        "valores_unitarios": _documento(
            "Itens por Ciclo",
            ESTADO_COMPLETO if valores_unitarios["disponivel"] else ESTADO_PARCIAL if (tem_itens or tem_pcs) else ESTADO_NAO_INFORMADO,
            "Disponível" if valores_unitarios["disponivel"] else "Pendente de dados",
            valores_unitarios["detalhe"], habilitado=valores_unitarios["disponivel"],
        ),
        "relatorio_executivo": _documento(
            "Relatório Executivo",
            ESTADO_COMPLETO if formalizacao_pronta else ESTADO_PARCIAL if base_documental else ESTADO_NAO_INFORMADO,
            "Disponível" if formalizacao_pronta else "Disponível com ressalvas" if base_documental else "Pendente de dados",
            "Os blocos pendentes serão identificados no relatório." if base_documental else "Depende de evidências da apuração.",
            habilitado=base_documental,
        ),
        "minuta_apostilamento": _documento(
            "Termo de Apostila",
            ESTADO_COMPLETO if formalizacao_pronta else ESTADO_BLOQUEADO,
            "Disponível" if formalizacao_pronta else "Pendente de dados",
            "Retroativo e VTA oficiais estão concluídos." if formalizacao_pronta else "Depende da conclusão do retroativo e do VTA oficial.",
            habilitado=formalizacao_pronta,
        ),
        "mapa_marcos": _documento(
            "Memória de Cálculo e Marcos",
            ESTADO_COMPLETO if memoria_disponivel else ESTADO_PARCIAL if tem_ciclos else ESTADO_NAO_INFORMADO,
            "Disponível" if memoria_disponivel else "Disponível com ressalvas" if tem_ciclos else "Pendente de dados",
            "Registra os marcos e apenas os cálculos disponíveis." if tem_ciclos else "Depende da identificação dos ciclos.",
            habilitado=tem_ciclos,
        ),
        "checklist_processual": _documento(
            "Checklist Processual", ESTADO_COMPLETO, "Disponível",
            "Independe da conclusão dos cálculos e sinaliza as pendências.", habilitado=True,
        ),
        "garantia_contratual": _documento(
            "Garantia Contratual",
            ESTADO_COMPLETO if vta["estado"] == ESTADO_COMPLETO else ESTADO_PARCIAL if vta["disponivel"] else ESTADO_BLOQUEADO,
            "Disponível" if vta["estado"] == ESTADO_COMPLETO else "Disponível com ressalvas" if vta["disponivel"] else "Pendente de dados",
            "Utiliza o VTA disponível e explicita eventual ressalva." if vta["disponivel"] else "Depende de um Valor Total Atualizado calculado.",
            habilitado=vta["disponivel"],
        ),
        "dou": _documento(
            "DOU",
            ESTADO_COMPLETO if formalizacao_pronta else ESTADO_PARCIAL if base_documental else ESTADO_NAO_INFORMADO,
            "Disponível" if formalizacao_pronta else "Disponível com ressalvas" if base_documental else "Pendente de dados",
            "A minuta pode ser preparada; valores pendentes permanecem sinalizados." if base_documental else "Depende de dados do processo.",
            habilitado=base_documental,
        ),
        "sumario_executivo": _documento(
            "Sumário Executivo",
            ESTADO_COMPLETO if base_documental else ESTADO_NAO_INFORMADO,
            "Disponível" if base_documental else "Pendente de XLS",
            "Gerado a partir dos dados disponíveis; campos ausentes permanecem sinalizados." if base_documental else "Envie e processe o Arquivo Coleta Oficial.",
            habilitado=base_documental,
        ),
        "adequacao_orcamentaria": _documento(
            "Adequação Orçamentária",
            ESTADO_COMPLETO,
            "Disponível",
            "Acesso direto ao módulo de adequação orçamentária.",
            habilitado=True,
        ),
        "despacho_saneador": _documento(
            "Despacho Saneador",
            ESTADO_COMPLETO if base_documental else ESTADO_NAO_INFORMADO,
            "Disponível" if base_documental else "Pendente de XLS",
            "Campos manuais permanecem destacados em amarelo." if base_documental else "Envie e processe o Arquivo Coleta Oficial.",
            habilitado=base_documental,
        ),
        "termo_apostila": _documento(
            "Termo de Apostila",
            ESTADO_COMPLETO if base_documental else ESTADO_NAO_INFORMADO,
            "Disponível" if base_documental else "Pendente de XLS",
            "Campos manuais permanecem destacados em amarelo." if base_documental else "Envie e processe o Arquivo Coleta Oficial.",
            habilitado=base_documental,
        ),
        "avaliacao_aditivos": _documento(
            "Avaliação de Aditivos", ESTADO_COMPLETO, "Disponível",
            "Módulo independente para registrar e avaliar alterações contratuais.", habilitado=True,
        ),
        "infos_previas": _documento(
            "Infos Prévias", ESTADO_COMPLETO, "Disponível",
            "Módulo independente para organizar as informações de instrução.", habilitado=True,
        ),
        "saneador": _documento(
            "Saneador", ESTADO_COMPLETO if formalizacao_pronta else ESTADO_PARCIAL,
            "Disponível" if formalizacao_pronta else "Disponível com ressalvas",
            "Integra os dados existentes e mantém as lacunas explicitamente marcadas.", habilitado=True,
        ),
    }

    if not estruturalmente_valido:
        motivo_bloqueio = "Corrija as inconsistências críticas da coleta antes de gerar documentos."
        for chave in (
            "planilha_executiva",
            "valores_unitarios",
            "relatorio_executivo",
            "mapa_marcos",
            "minuta_apostilamento",
            "garantia_contratual",
            "dou",
            "checklist_processual",
            "sumario_executivo",
            "despacho_saneador",
            "termo_apostila",
        ):
            documentos[chave] = _documento(
                documentos[chave]["nome"],
                ESTADO_BLOQUEADO,
                "Bloqueado",
                motivo_bloqueio,
                habilitado=False,
            )

    completos = sum(item["estado"] == ESTADO_COMPLETO for item in {**blocos, **calculos}.values())
    pendentes = sum(item["estado"] in (ESTADO_PARCIAL, ESTADO_NAO_INFORMADO) for item in {**blocos, **calculos}.values())
    rastreabilidade = _rastreabilidade_resultados(contagens, metadados, calculos)
    return {
        "estruturalmente_valido": estruturalmente_valido,
        "processamento_progressivo": True,
        "blocos": blocos,
        "calculos": calculos,
        "documentos": documentos,
        "resumo": {
            "completos": completos,
            "pendentes": pendentes,
            "documentos_habilitados": sum(item["habilitado"] for item in documentos.values()),
            "documentos_total": len(documentos),
            "tem_alguma_evidencia": tem_alguma_evidencia,
            "tem_algum_calculo": algum_calculo,
            "apuracao_integral": formalizacao_pronta,
        },
        "bloqueios_estruturais": bloqueios,
        "lacunas_apuracao": lacunas,
        "rastreabilidade": rastreabilidade,
    }


# ---------------------------------------------------------------------------
# R9/R11 (12.37) — matriz de suficiencia por resultado economico.
#
# Cada resultado e validado pela PROPRIA evidencia: um bloqueio so atinge os
# resultados que ele declara afetar (`afeta`, em _politica_entrega_segura). A
# matriz nao calcula nenhuma grandeza: classifica valores ja publicados pela
# cadeia canonica (resultado consolidado, politica de entrega, leitor).
#
# Estados (distintos, nunca confundidos):
#   disponivel      -> valor comprovado (inclui zero apurado);
#   zero_declarado  -> zero comprovado pela fonte do metodo (informacao valida);
#   ausente         -> falta informacao obrigatoria;
#   contraditorio   -> informacoes incompativeis entre si;
#   indeterminavel  -> o modelo nao demonstra o valor com as provas existentes;
#   nao_aplicavel   -> o resultado nao existe no metodo/caso.
# ---------------------------------------------------------------------------
SUFICIENCIA_DISPONIVEL = "disponivel"
SUFICIENCIA_ZERO_DECLARADO = "zero_declarado"
SUFICIENCIA_AUSENTE = "ausente"
SUFICIENCIA_CONTRADITORIO = "contraditorio"
SUFICIENCIA_INDETERMINAVEL = "indeterminavel"
SUFICIENCIA_NAO_APLICAVEL = "nao_aplicavel"
# 12.38: valor calculado e disponível só para análise; a conferência econômica
# (consumo físico x PCs/Financeiro) apontou diferença não esclarecida.
SUFICIENCIA_PENDENTE = "pendente_confirmacao"

ESTADOS_SUFICIENCIA_VALIDOS = (SUFICIENCIA_DISPONIVEL, SUFICIENCIA_ZERO_DECLARADO)

# Fechamento 12.37 (R11): campos de saldo da conciliacao XLS x Python existente
# (`_reconciliacao_xls_python`). Divergencia relevante em qualquer um deles
# significa que Excel e Python apuraram saldos diferentes: nenhum e comprovado.
CAMPOS_SALDO_CONCILIACAO = frozenset({"QTD_REM_OFICIAL", "REM_BASE_OFICIAL", "REM_ATUALIZADO_OFICIAL"})
MENSAGEM_SALDO_DIVERGENTE_XLS_PYTHON = (
    "Saldo remanescente não emitido: a conferência XLS × Python registra divergência "
    "relevante no saldo remanescente (quantidade, valor original ou valor atualizado); "
    "nenhum dos dois valores é publicado nem serve de base à Adequação."
)

ROTULOS_SUFICIENCIA = {
    SUFICIENCIA_DISPONIVEL: "Disponível",
    SUFICIENCIA_ZERO_DECLARADO: "Zero comprovado",
    SUFICIENCIA_AUSENTE: "Informação ausente",
    SUFICIENCIA_CONTRADITORIO: "Informações contraditórias",
    SUFICIENCIA_INDETERMINAVEL: "Não determinável com as provas existentes",
    SUFICIENCIA_NAO_APLICAVEL: "Não aplicável",
    SUFICIENCIA_PENDENTE: "Pendente de confirmação",
}

RESULTADOS_SUFICIENCIA: tuple[tuple[str, str], ...] = (
    ("percentual", "Percentual de reajuste"),
    ("precos_atualizados", "Preços unitários atualizados"),
    ("retroativo", "Retroativo reconhecido"),
    ("potencial", "Retroativo potencial"),
    ("saldo", "Saldo remanescente atualizado"),
    ("vta", "Valor Total Atualizado (VTA)"),
    ("adequacao", "Adequação orçamentária"),
)

# Resultados sem os quais o documento formalizador nao conclui (Termo, Minuta,
# DOU, Garantia): aprovacao, formalizacao ou pagamento dependem deles.
RESULTADOS_INDISPENSAVEIS_FORMALIZACAO = ("percentual", "retroativo", "vta")

_CATEGORIA_PARA_ESTADO = {
    "ausente": SUFICIENCIA_AUSENTE,
    "contraditorio": SUFICIENCIA_CONTRADITORIO,
    "indeterminavel": SUFICIENCIA_INDETERMINAVEL,
    "compatibilidade": SUFICIENCIA_INDETERMINAVEL,
    "homologacao": SUFICIENCIA_INDETERMINAVEL,
    "pendente_confirmacao": SUFICIENCIA_PENDENTE,
}


def _real(valor: Any) -> float | None:
    if isinstance(valor, bool) or not isinstance(valor, (int, float)):
        return None
    return float(valor)


def avaliar_suficiencia_resultados(
    resultado: dict[str, Any] | None,
    bloqueios_classificados: Iterable[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Matriz de suficiencia por resultado (R9/R11, 12.37). Nao calcula valores."""
    resultado = resultado or {}
    consolidado = resultado.get("resultado_consolidado") or {}
    politica = resultado.get("politica_entrega_segura") or {}
    classificados = [b for b in (bloqueios_classificados or []) if isinstance(b, dict)]
    globais = [b for b in classificados if b.get("escopo") == "global"]
    metodo = str((consolidado.get("metodo") or {}).get("codigo") or "").lower()

    def _bloqueio_do(resultado_chave: str) -> dict[str, Any] | None:
        if globais:
            return globais[0]
        return next((b for b in classificados if resultado_chave in (b.get("afeta") or [])), None)

    def _entrada(chave: str, rotulo: str, estado: str, valor: Any = None,
                 motivos: list[str] | None = None) -> dict[str, Any]:
        return {
            "resultado": chave,
            "rotulo": rotulo,
            "estado": estado,
            "estado_rotulo": ROTULOS_SUFICIENCIA[estado],
            "valido": estado in ESTADOS_SUFICIENCIA_VALIDOS,
            "valor": valor,
            "motivos": list(motivos or []),
        }

    def _avaliar(chave: str, rotulo: str, valor: Any, *, aplicavel: bool = True,
                 zero_comprovado: bool = False, motivo_ausente: str = "") -> dict[str, Any]:
        if not aplicavel:
            return _entrada(chave, rotulo, SUFICIENCIA_NAO_APLICAVEL)
        bloqueio = _bloqueio_do(chave)
        if bloqueio is not None:
            estado = _CATEGORIA_PARA_ESTADO.get(str(bloqueio.get("categoria")), SUFICIENCIA_INDETERMINAVEL)
            valor_analise = _real(valor) if estado == SUFICIENCIA_PENDENTE else None
            if estado == SUFICIENCIA_PENDENTE and valor_analise is None:
                estado = SUFICIENCIA_AUSENTE
            # Pendente: o valor segue visível para análise, nunca como validado.
            return _entrada(chave, rotulo, estado, valor_analise, [str(bloqueio.get("mensagem") or "")])
        numero = _real(valor)
        if numero is None:
            return _entrada(chave, rotulo, SUFICIENCIA_AUSENTE, None,
                            [motivo_ausente] if motivo_ausente else [])
        if round(numero, 2) == 0 and zero_comprovado:
            return _entrada(chave, rotulo, SUFICIENCIA_ZERO_DECLARADO, 0.0)
        return _entrada(chave, rotulo, SUFICIENCIA_DISPONIVEL, numero)

    matriz: dict[str, dict[str, Any]] = {}

    # Percentual: indices de todos os ciclos computados nesta apuracao.
    indices = list(politica.get("indices") or [])
    ciclos = list(politica.get("ciclos_apuracao") or [])
    incompletos = [i.get("ciclo") for i in indices if not i.get("completo")]
    if not ciclos:
        matriz["percentual"] = _entrada("percentual", "Percentual de reajuste", SUFICIENCIA_AUSENTE,
                                        motivos=["Nenhum ciclo foi marcado para esta apuração."])
    elif incompletos:
        matriz["percentual"] = _entrada(
            "percentual", "Percentual de reajuste", SUFICIENCIA_AUSENTE,
            motivos=["Índice ou fator acumulado ausente em: " + ", ".join(map(str, incompletos)) + "."])
    else:
        bloqueio = _bloqueio_do("percentual")
        if bloqueio is not None:
            matriz["percentual"] = _entrada(
                "percentual", "Percentual de reajuste",
                _CATEGORIA_PARA_ESTADO.get(str(bloqueio.get("categoria")), SUFICIENCIA_INDETERMINAVEL),
                motivos=[str(bloqueio.get("mensagem") or "")])
        else:
            ultimo = indices[-1] if indices else {}
            matriz["percentual"] = _entrada(
                "percentual", "Percentual de reajuste", SUFICIENCIA_DISPONIVEL,
                ultimo.get("indice_acumulado"))

    calculos = ((resultado.get("capacidades") or {}).get("calculos") or {})
    vu = calculos.get("valores_unitarios") or {}
    matriz["precos_atualizados"] = _avaliar(
        "precos_atualizados", "Preços unitários atualizados",
        1.0 if vu.get("disponivel") else None,
        motivo_ausente=str(vu.get("detalhe") or ""),
    )
    if matriz["precos_atualizados"]["valido"]:
        matriz["precos_atualizados"]["valor"] = None  # quadro de VUs, nao um numero

    retro_politica = politica.get("retroativo") or {}
    zero_integral = bool(ciclos) and bool(retro_politica.get("ciclos_execucao_zero")) and not (
        retro_politica.get("ciclos_sem_evidencia"))
    itens_sem_fonte = metodo == "consumidos"
    matriz["retroativo"] = _avaliar(
        "retroativo", "Retroativo reconhecido", consolidado.get("retroativo_reconhecido"),
        aplicavel=not itens_sem_fonte, zero_comprovado=zero_integral,
        motivo_ausente="Sem evidência de execução paga suficiente para o retroativo reconhecido.",
    )
    if resultado.get("retroativo_suprimido_e6") and matriz["retroativo"]["valido"]:
        matriz["retroativo"] = _entrada("retroativo", "Retroativo reconhecido",
                                        SUFICIENCIA_INDETERMINAVEL,
                                        motivos=["Novo item com VU original já reajustado (E6)."])

    potencial_aplicavel = bool(consolidado.get("medidas_potencial_aplicaveis"))
    matriz["potencial"] = _avaliar(
        "potencial", "Retroativo potencial",
        consolidado.get("retroativo_potencial_positivo"),
        aplicavel=potencial_aplicavel, zero_comprovado=True,
    )

    saldo_valor = resultado.get("remanescente_reajustado")
    matriz["saldo"] = _avaliar(
        "saldo", "Saldo remanescente atualizado", saldo_valor,
        zero_comprovado=True,
        motivo_ausente="Remanescentes não demonstrados na data de corte.",
    )
    # Fechamento 12.37: o saldo so e comprovado quando o Python reproduz o saldo
    # canonico da Coleta (MEMORIA_RESULTADOS!D35 e pares). Divergencia relevante na
    # conciliacao existente = fontes contraditorias (E6N_AD_novo_itens_sem_posicao:
    # Python 10.729,34 = abertura x D35 8.830,96; oraculo no corte 8.576,30).
    conciliacao = resultado.get("reconciliacao_xls_python") or {}
    saldo_divergente = any(
        isinstance(c, dict) and c.get("campo") in CAMPOS_SALDO_CONCILIACAO
        for c in conciliacao.get("divergencias_relevantes") or []
    )
    if saldo_divergente and matriz["saldo"]["valido"]:
        matriz["saldo"] = _entrada("saldo", "Saldo remanescente atualizado",
                                   SUFICIENCIA_CONTRADITORIO,
                                   motivos=[MENSAGEM_SALDO_DIVERGENTE_XLS_PYTHON])
    matriz["vta"] = _avaliar(
        "vta", "Valor Total Atualizado (VTA)", consolidado.get("vta"),
        motivo_ausente="Falta base para o cálculo do VTA pelo método selecionado.",
    )
    # Adequacao: depende do saldo elegivel comprovado (nunca do VTA).
    saldo_estado = matriz["saldo"]["estado"]
    matriz["adequacao"] = _entrada(
        "adequacao", "Adequação orçamentária",
        SUFICIENCIA_DISPONIVEL if matriz["saldo"]["valido"] else saldo_estado,
        motivos=([] if matriz["saldo"]["valido"] else
                 ["A estimativa automática depende do saldo elegível comprovado."]
                 + matriz["saldo"]["motivos"]),
    )

    teto_pc = resultado.get("teto_pc_corte")
    if teto_pc and teto_pc["valor"] is None and matriz["adequacao"]["valido"]:
        matriz["adequacao"] = _entrada("adequacao", "Adequação orçamentária",
                                        SUFICIENCIA_INDETERMINAVEL, motivos=[teto_pc["origem"]])
    validos = [c for c, _r in RESULTADOS_SUFICIENCIA if matriz[c]["valido"]]
    bloqueados = [
        c for c, _r in RESULTADOS_SUFICIENCIA
        if matriz[c]["estado"] in (SUFICIENCIA_AUSENTE, SUFICIENCIA_CONTRADITORIO,
                                   SUFICIENCIA_INDETERMINAVEL, SUFICIENCIA_PENDENTE)
    ]
    indispensaveis_bloqueados = [
        c for c in RESULTADOS_INDISPENSAVEIS_FORMALIZACAO
        if matriz[c]["estado"] not in (*ESTADOS_SUFICIENCIA_VALIDOS, SUFICIENCIA_NAO_APLICAVEL)
    ]
    return {
        "resultados": matriz,
        "ordem": [c for c, _r in RESULTADOS_SUFICIENCIA],
        "validos": validos,
        "bloqueados": bloqueados,
        "indispensaveis_bloqueados": indispensaveis_bloqueados,
        "bloqueio_global": bool(globais),
        "algum_resultado_valido": bool(validos) and not globais,
        "formalizacao_possivel": not indispensaveis_bloqueados and not globais,
    }
