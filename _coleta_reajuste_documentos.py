"""Integra o Arquivo Coleta Oficial ao contrato documental do runtime.

O leitor Python produz os resultados operacionais. Os valores gravados em
RESULTADOS são usados para auditoria e reconciliação, nunca como substituição
silenciosa do cálculo Python.
"""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
from typing import Any

import pandas as pd
from openpyxl import load_workbook

from _coleta_reajuste import ler_coleta_reajuste
from _contexto_coleta import ContextoColeta
from _layout_aditivos import colunas_aditivos
from _leitor_masterfile_v10 import ler_masterfile_v10
from _politica_entrega_segura import (
    ESCOPO_GLOBAL,
    MENSAGEM_COLETA_PRECISAO_ANTERIOR,
    avaliar_entrega_segura,
    classificar_bloqueios_documentais,
    mensagens_bloqueio_documental_duro,
)
from _reajuste_utils import cadeia_fatores_oficiais, fechar_percentual_na_unidade
from _reconciliacao_xls_python import campos_nao_confiaveis_para_documentos
from _resultado_consolidado import _normalizar_metodo, montar_resultado_consolidado
from _compatibilidade_valores import aviso_compatibilidade_coleta_125
from _seguranca_xlsx import (
    ErroSegurancaXlsx,
    XlsxInvalidoError,
    garantir_xlsx_validado,
)


def _numero(valor: Any, padrao: float = 0.0) -> float:
    if valor in (None, "") or isinstance(valor, bool):
        return padrao
    try:
        return float(valor)
    except (TypeError, ValueError):
        return padrao


def _numero_opcional(valor: Any) -> float | None:
    """Le um numero preservando a diferenca entre ausencia e zero.

    Campos economicos em que "nao ha valor apurado" e uma resposta legitima
    NAO podem cair no zero historico de ``_numero``: um zero fabricado fica
    indistinguivel de um zero real e chega a interface como "R$ 0,00", onde a
    ausencia deveria aparecer como "INDISPONIVEL" (fail-closed). Zero
    explicitamente apurado continua sendo 0.0.
    """
    return _numero(valor, None)  # type: ignore[arg-type]


def _variacao_oficial(valor: Any) -> float:
    """Percentual do ciclo lido de parametros!E, sempre OFICIAL (2 casas).

    Uma Coleta legada com E bruto (0,0405218...) chega ao runtime como 0,0405;
    ausencia segue o comportamento historico de ``_numero`` (0,0).
    """
    numero = _numero_opcional(valor)
    return fechar_percentual_na_unidade(numero) if numero is not None else _numero(valor)


def _data_br(valor: Any) -> str:
    if isinstance(valor, datetime):
        return valor.strftime("%d/%m/%Y")
    return str(valor or "")


def _cadeia_fator_acumulado(parametros) -> dict[int, float]:
    """Reproduz em Python a cadeia da coluna FATOR_ACUMULADO (parametros!F2:F6).

    A coluna F e formula: uma Coleta que nunca passou pelo Excel nao traz valor
    calculado nela e openpyxl(data_only=True) devolve None. O percentual do
    ciclo (coluna E) e entrada literal e permanece disponivel, de modo que o
    fator acumulado continua sendo um dado da Coleta — apenas nao lido.

    Espelha a formula do arquivo:
        F2 = 1
        F{r} = "" se E{r} nao for numero ou se F{r-1} nao for numero;
               senao F{r-1} * (1 + E{r})
    Linhas sem valor ficam ausentes do dicionario, como a formula deixa "".

    REGRA PETREA: cada E e fechado em 2 casas antes da composicao (fonte
    unica ``cadeia_fatores_oficiais``); uma Coleta legada com E bruto nao
    reintroduz o fator bruto no runtime.
    """
    percentuais: list[float | None] = [0.0]
    for row in range(3, 7):
        pct = parametros[f"E{row}"].value
        if isinstance(pct, bool) or not isinstance(pct, (int, float)):
            percentuais.append(None)
            continue
        percentuais.append(float(pct))
    return {
        indice + 2: fator
        for indice, fator in enumerate(cadeia_fatores_oficiais(percentuais))
        if fator is not None
    }


def _retroativo_python(memoria: dict[str, Any], metodo: str) -> float | None:
    total = 0.0
    evidencias = 0
    for ciclo in memoria.get("ciclos") or []:
        reg = ((ciclo.get("retroativo") or {}).get(metodo) or {})
        evidencias += int(reg.get("evidencias") or 0)
        total += _numero(reg.get("retroativo"))
    return round(total, 2) if evidencias else None


def _rotulo_origem_coleta(conteudo: bytes) -> str:
    """Identifica a origem real da Coleta para registro documental.

    Não altera cálculo nem processamento — apenas rotula a fonte de forma fiel.
    Reutiliza o detector canônico ``eh_layout_coleta_oficial`` para reconhecer o
    layout oficial (aba posicao_contratual); dentro dele, distingue o Arquivo
    Oficial (Modelo B) do legado (Modelo A) pelo marcador ``SEM_ADITIVO`` no
    cabeçalho de itens_Remanesc.
    """
    from _coleta_oficial import NOME_ARQUIVO_COLETA_OFICIAL, eh_layout_coleta_oficial

    wb_fmt = load_workbook(BytesIO(conteudo), data_only=False)
    try:
        if not eh_layout_coleta_oficial(wb_fmt):
            return "Coleta (layout legado, sem posicao_contratual)"
        cabecalho = str(wb_fmt["itens_Remanesc"]["E1"].value or "")
        if "SEM_ADITIVO" in cabecalho:
            return "Coleta_Reajuste.xlsx (layout legado - Modelo A)"
        return NOME_ARQUIVO_COLETA_OFICIAL
    finally:
        wb_fmt.close()


def adaptar_coleta_reajuste_para_documentos(
    conteudo: bytes,
    *,
    leitura: dict[str, Any] | None = None,
    diagnostico: dict[str, Any] | None = None,
    contexto=None,
) -> dict[str, Any]:
    """Monta o contrato documental, preferindo os cálculos do leitor Python."""

    conteudo = garantir_xlsx_validado(conteudo)
    diagnostico = diagnostico or ler_coleta_reajuste(conteudo, contexto=contexto)
    if not diagnostico.get("valido"):
        raise ValueError("A coleta possui pendências estruturais e não pode liberar documentos.")
    capacidades = diagnostico.get("capacidades") or {}

    # PERF-ARCH-1: este adaptador so LE celulas ja calculadas. No fluxo oficial
    # a mesma representacao data_only ja esta aberta e aprovada no contexto da
    # execucao; abrir de novo era o quarto parse dos mesmos bytes.
    wb = (
        contexto.workbook_valores
        if contexto is not None
        else load_workbook(BytesIO(conteudo), data_only=True, read_only=True)
    )
    controle = wb["CONTROLE"]
    parametros = wb["parametros"]
    financeiro = wb["financeiro"]
    remanescentes = wb["itens_Remanesc"]
    aditivos = wb["aditivos"]
    posicao = wb["posicao_contratual"] if "posicao_contratual" in wb.sheetnames else None
    itens_rc = wb["itens_RC"]
    resultados = (
        wb["MEMORIA_RESULTADOS"]
        if "MEMORIA_RESULTADOS" in wb.sheetnames
        else wb["RESULTADOS"]
    )
    # No runtime oficial, a leitura já comprovou o modelo antes da adaptação.
    # Evita reabrir os mesmos 2+ MB apenas para obter um rótulo que seria
    # substituído abaixo; consumidores legados sem leitura preservam o detector.
    origem_label = (
        "COLETA_REAJUSTE_OFICIAL.xlsx"
        if leitura
        else _rotulo_origem_coleta(conteudo)
    )

    ciclos_rows = []
    fatores: dict[str, float | None] = {}
    # REGRA PETREA: a cadeia recomposta com percentuais OFICIAIS tem
    # precedencia sobre o F gravado (que numa Coleta legada deriva do
    # percentual bruto). O F gravado so e usado quando a cadeia nao pode ser
    # recomposta (percentual ausente).
    cadeia_fator = _cadeia_fator_acumulado(parametros)
    for row in range(2, 7):
        ciclo = str(parametros[f"B{row}"].value or "").upper()
        if not ciclo:
            continue
        computar = str(parametros[f"A{row}"].value or "").strip().lower() == "sim"
        fator_gravado = parametros[f"F{row}"].value
        if row in cadeia_fator:
            fator = cadeia_fator[row]
        elif fator_gravado in (None, ""):
            fator = cadeia_fator.get(row)
            # C0 e ciclos fora da apuracao preservam o fallback historico de
            # apresentacao. Em ciclo efetivamente computado, ausencia da cadeia
            # significa fator nao calculavel, nunca reajuste neutro de 1,0.
            if fator is None and not computar:
                fator = 1.0
        else:
            fator = _numero(fator_gravado, None if computar else 1.0)
        fatores[ciclo] = fator
        ciclos_rows.append(
            {
                "Ciclo": ciclo,
                "Data-base": _data_br(parametros[f"C{row}"].value),
                "Intervalo do índice": "",
                "Janela de admissibilidade": "",
                "Data do pedido": "",
                "Situação": parametros[f"G{row}"].value or "",
                "Tratamento financeiro do ciclo": "Apurar" if str(parametros[f"A{row}"].value).lower() == "sim" else "Fora da apuração",
                "Variação": _variacao_oficial(parametros[f"E{row}"].value),
                "Fator": fator,
                "Fator acumulado": fator,
                "Fator acumulado efetivo": fator,
                "Fator ciclo efetivo": fator,
            }
        )
    df_ciclos = pd.DataFrame(ciclos_rows)

    financeiro_rows = []
    for row in range(2, 74):
        valor = financeiro[f"C{row}"].value
        if valor in (None, ""):
            continue
        financeiro_rows.append(
            {
                "Ciclo": str(financeiro[f"B{row}"].value or "").upper(),
                "Competência": financeiro[f"A{row}"].value,
                "Valor pago/faturado": _numero(valor),
                "Fator aplicado": _numero(financeiro[f"D{row}"].value, 1.0),
                "Valor atualizado": _numero(financeiro[f"E{row}"].value),
                "Delta": _numero(financeiro[f"F{row}"].value),
                "Efeito financeiro": financeiro[f"G{row}"].value or "",
            }
        )
    df_financeiro = pd.DataFrame(financeiro_rows)
    df_sem_efeito = (
        df_financeiro[df_financeiro["Efeito financeiro"] == "Nao"].copy()
        if not df_financeiro.empty else pd.DataFrame()
    )

    fin_ciclos = []
    for ciclo in [row["Ciclo"] for row in ciclos_rows]:
        linhas = df_financeiro[df_financeiro["Ciclo"] == ciclo] if not df_financeiro.empty else pd.DataFrame()
        pago = float(linhas["Valor pago/faturado"].sum()) if not linhas.empty else 0.0
        devido = float(linhas["Valor atualizado"].sum()) if not linhas.empty else 0.0
        delta = float(linhas["Delta"].sum()) if not linhas.empty else 0.0
        fin_ciclos.append(
            {
                "Ciclo": ciclo,
                "Situação": next((r["Situação"] for r in ciclos_rows if r["Ciclo"] == ciclo), ""),
                "Tratamento financeiro": "Apurar",
                "Fator aplicado ao retroativo": fatores.get(ciclo, 1.0),
                "Fator acumulado": fatores.get(ciclo, 1.0),
                "Valor pago efetivo": pago,
                "Valor teórico calculado": devido,
                "Delta do ciclo": delta,
            }
        )
    df_fin_por_ciclo = pd.DataFrame(fin_ciclos)

    valores_rows = []
    qtd_cols = {"C0": "B", "C1": "E", "C2": "G", "C3": "I", "C4": "K"}
    qtd_posicao_cols = {"C0": "G", "C1": "K", "C2": "O", "C3": "S", "C4": "W"}
    total_cols = {"C0": "D", "C1": "F", "C2": "H", "C3": "J", "C4": "L"}
    total_rc_cols = {"C0": "D", "C1": "G", "C2": "J", "C3": "M", "C4": "P"}
    for row in range(2, 201):
        item = remanescentes[f"A{row}"].value
        if item in (None, ""):
            continue
        for ciclo, qtd_col in qtd_cols.items():
            qtd = _numero(
                posicao[f"{qtd_posicao_cols[ciclo]}{row}"].value
                if posicao is not None
                else remanescentes[f"{qtd_col}{row}"].value
            )
            total = _numero(
                itens_rc[f"{total_rc_cols[ciclo]}{row + 1}"].value
                if posicao is not None
                else remanescentes[f"{total_cols[ciclo]}{row}"].value
            )
            valores_rows.append(
                {
                    "Item": item,
                    "Ciclo": ciclo,
                    "Valor unitário": (
                        total / qtd
                        if qtd
                        else (
                            _numero(remanescentes[f"C{row}"].value)
                            * fatores.get(ciclo, 1.0)
                            if fatores.get(ciclo, 1.0) is not None
                            else None
                        )
                    ),
                    "Quantidade": qtd,
                    "Total R$": total,
                    "Ciclo precluso": False,
                }
            )
    df_valores = pd.DataFrame(valores_rows)

    aditivos_rows = []
    # Letras do layout do proprio arquivo (Coleta 12.1 reorganizou aditivos).
    adt = colunas_aditivos(aditivos)
    for row in range(2, 201):
        item = aditivos[f"A{row}"].value
        if item in (None, ""):
            continue
        aditivos_rows.append(
            {
                "Item": item,
                "Data do aditivo": aditivos[f"B{row}"].value,
                "Ciclo/Marco": aditivos[f"C{row}"].value or "",
                "Tipo de alteração": aditivos[f"D{row}"].value or "",
                "Quantidade da alteração": _numero(aditivos[f"E{row}"].value),
                "Delta quantitativo contratual": _numero(aditivos[f"{adt['delta']}{row}"].value),
                "Status da posição": aditivos[f"{adt['check']}{row}"].value or "",
                "Valor do aditivo na assinatura": _numero(aditivos[f"{adt['valor_original']}{row}"].value),
                "Fator aplicado": _numero(aditivos[f"{adt['fator']}{row}"].value, 1.0),
                "Valor do aditivo reajustado": _numero(aditivos[f"{adt['valor_atualizado']}{row}"].value),
                "Computa no Valor Global": str(aditivos[f"{adt['considerado']}{row}"].value or "").lower() == "sim",
            }
        )
    df_aditivos = pd.DataFrame(aditivos_rows)

    posicao_rows = []
    if posicao is not None:
        contratada_cols = {"C0": "E", "C1": "I", "C2": "M", "C3": "Q", "C4": "U"}
        rem_cols = {"C0": "G", "C1": "K", "C2": "O", "C3": "S", "C4": "W"}
        for row in range(2, 201):
            item = posicao[f"A{row}"].value
            if item in (None, ""):
                continue
            for ciclo in ("C0", "C1", "C2", "C3", "C4"):
                posicao_rows.append(
                    {
                        "Item": item,
                        "Ciclo": ciclo,
                        "Quantidade contratada vigente": _numero(posicao[f"{contratada_cols[ciclo]}{row}"].value),
                        "Quantidade remanescente ajustada": _numero(posicao[f"{rem_cols[ciclo]}{row}"].value),
                        "Status": posicao[f"X{row}"].value or "",
                    }
                )
    df_posicao_contratual = pd.DataFrame(posicao_rows)

    calculos = capacidades.get("calculos") or {}
    retro_capacidade = calculos.get("retroativo") or {}
    vta_capacidade = calculos.get("vta") or {}
    rem_capacidade = calculos.get("valor_remanescente") or {}

    memoria = ((leitura or {}).get("objeto_processo") or {}).get("memoria_por_ciclo") or {}
    modo_python = str(((leitura or {}).get("controle") or {}).get("modo") or "")
    metodo_python = {"principal": "financeiro", "pc": "pc", "d": "consumidos"}.get(modo_python)
    retroativo_python = _retroativo_python(memoria, metodo_python) if metodo_python else None
    # Financeiro com competencia paga sem EFEITO_FINANCEIRO valido: retroativo
    # e VTA ficam ausentes, sem recorrer ao cache do XLS (zero nao comprovado).
    pendencia_efeito_financeiro = metodo_python == "financeiro" and bool(
        (leitura or {}).get("financeiro_efeito_pendente")
    )
    ciclo_vigente = str(((leitura or {}).get("controle") or {}).get("ciclo_vigente") or controle["B2"].value or "").upper()
    residual_vigente = next(
        (c.get("residuais") or {} for c in memoria.get("ciclos") or [] if str(c.get("ciclo") or "").upper() == ciclo_vigente),
        {},
    )
    vta_python = _numero((memoria.get("vta") or {}).get("valor_total_atualizado"), None)

    valor_original = _numero(resultados["B20"].value)
    # VTA-C2 (item 12): no metodo Consumido, o retroativo por ciclo e apenas a
    # decomposicao do reajuste ja contida na execucao atualizada — nao ha
    # fonte independente de pagamento que sustente chama-lo de "reconhecido"/
    # "a pagar". Nao propagar para valor_represado_a_pagar/delta_total (que
    # alimentam resultado_consolidado.retroativo_reconhecido). O valor
    # continua auditavel em memoria_por_ciclo.ciclos[].retroativo.consumidos.
    # 12.33 (E6): novo item com VU já reajustado — o método reajusta de novo o
    # que já estava no VU; retroativo reconhecido não é confiável.
    trava_e6 = bool((((leitura or {}).get("travas_economicas_1233") or {}).get("travas") or {}).get("E6")
                    or ((((leitura or {}).get("travas_economicas_1233") or {}).get("cache") or {}).get("BF9") == "BLOQUEADO"))
    if metodo_python == "consumidos" or pendencia_efeito_financeiro or trava_e6:
        retroativo = None
    else:
        # P0-ROBUSTEZ-VALORES-1: sem retroativo canonico e sem valor apurado nas
        # capacidades, o resultado e AUSENTE — nunca zero fabricado.
        retroativo = (
            retroativo_python if retroativo_python is not None
            else _numero_opcional(retro_capacidade.get("valor"))
        )
        if retroativo is None:
            # Ultimo discriminante antes de declarar ausencia: quando CONTROLE!B1
            # nao esta preenchido, `retroativo_python` nem chega a ser calculado,
            # mas a cadeia canonica ja apurou o retroativo pelo metodo que ela
            # propria selecionou. `_retroativo_python` devolve o total quando ha
            # evidencia (inclusive 0.0 legitimo — caso EF-G1 com toda competencia
            # em G="Nao") e None quando nao ha evidencia alguma. Consumido segue
            # fora por VTA-C2: la o retroativo nao e "reconhecido".
            metodo_canonico = str((memoria.get("vta") or {}).get("metodo") or "")
            if metodo_canonico and metodo_canonico != "consumidos":
                retroativo = _retroativo_python(memoria, metodo_canonico)
        if retroativo is None and (
                (leitura or {}).get("previa_vta_formalizado") or {}).get("ciclo_consumo_zero"):
            # Consumo zero comprovado (RP-13): zero apurado, não ausência de base.
            retroativo = 0.0
    rem_original = _numero(resultados["C35"].value)
    if int(residual_vigente.get("itens") or 0) > 0:
        rem_original = _numero(residual_vigente.get("valor_original"))
        rem_atualizado = _numero(residual_vigente.get("valor_atualizado"))
    else:
        rem_atualizado = _numero(rem_capacidade.get("valor"))
    # VTA-C2 (fail-closed): quando o metodo explicitamente configurado e
    # Consumido e a cadeia canonica (memoria_por_ciclo/vta_python) nao produz
    # evidencia suficiente, NAO cair para o valor cacheado de
    # MEMORIA_RESULTADOS!B26 como se fosse um calculo Python independente —
    # isso mascarava divergencias reais (Python=XLS so porque Python copiou
    # o XLS). Os demais metodos preservam o fallback existente.
    # 12.33 (A5): PCs com posição atual adotada no Excel (T49 = 1). O resíduo
    # da memória por ciclo vem da ABERTURA e, somado ao VTA, deslocava a
    # execução para o saldo (S1: saldo 7.675,84 x 6.704,80). Adota-se a posição
    # somente quando a leitura Python da CICLO_EM_EXECUCAO e o cache coincidem.
    if metodo_python == "pc" and resultados.title == "MEMORIA_RESULTADOS":
        pos = (leitura or {}).get("ciclo_em_execucao") or {}
        saldo_pos = _numero_opcional(pos.get("total_valor_remanescente"))
        if (pos.get("valido") and pos.get("completo") and saldo_pos is not None
                and str(pos.get("ciclo") or "").upper() == ciclo_vigente
                and _numero_opcional(resultados["T49"].value) == 1
                and _numero_opcional(resultados["D35"].value) is not None
                and abs(_numero(resultados["D35"].value) - saldo_pos) <= 0.005
                and _numero_opcional(resultados["C35"].value) is not None):
            rem_original = _numero(resultados["C35"].value)
            rem_atualizado = saldo_pos
    # 12.36 (E3 pela abertura, T49 <> 1): o consumo do ciclo vigente anterior
    # ao início do efeito fica ao VU do ciclo anterior. O resíduo da memória
    # por ciclo reajusta a abertura inteira e deslocava a diferença da execução
    # para o saldo (E3R_S3_pc_abertura: 44.596,52 x D35 44.573,12; VTA igual).
    # Adota-se o remanescente da resolução E3 somente quando Python e cache
    # coincidem; divergência deixa o saldo indisponível (fail-closed).
    t1236 = (leitura or {}).get("travas_temporais_1236") or {}
    e3_1236 = t1236.get("e3") or {}
    if (metodo_python == "pc" and resultados.title == "MEMORIA_RESULTADOS"
            and t1236.get("instalado") and not t1236.get("divergencias")
            and e3_1236.get("resolvido") and e3_1236.get("ramo") == "abertura"):
        saldo_e3 = _numero_opcional(e3_1236.get("abertura"))
        d35 = _numero_opcional(resultados["D35"].value)
        rem_atualizado = (saldo_e3 if saldo_e3 is not None and d35 is not None
                          and abs(d35 - saldo_e3) <= 0.005 else None)
    fin_pendente=(leitura or {}).get("financeiro_pendente") or {}
    if fin_pendente.get("ativo") and fin_pendente.get("disponivel"):
        rem_original=fin_pendente["saldo_base"]
        rem_atualizado=fin_pendente["saldo_remanescente"]
    prova_itens=(leitura or {}).get("prova_posicao_itens_1214") or {}
    if metodo_python == "consumidos" and prova_itens.get("oficial"):
        rem_original=prova_itens["saldo_base"]
        rem_atualizado=prova_itens["saldo"]
    temporal=(leitura or {}).get("saldo_temporal_comum") or {}
    pc_temporal=temporal.get("ativo") and temporal.get("metodo")=="pc"
    if pc_temporal and temporal.get("pc_aplicavel"):
        rem_original=temporal["saldo_base"]
        rem_atualizado=temporal["saldo"]
    previa=(leitura or {}).get("previa_vta_formalizado") or {}
    incremental=bool(previa.get("modo_integrado"))
    saldo_itens = memoria.get("saldo_consumidos_oficial") or {}
    if metodo_python == "consumidos" and saldo_itens and not incremental:
        rem_original = saldo_itens["valor_original"]
        rem_atualizado = saldo_itens["valor_atualizado"]
    if metodo_python == "consumidos" and previa.get("saldo_itens"):
        rem_original = previa["saldo_itens"]["base"]
        rem_atualizado = previa["saldo_itens"]["atualizado"]
    a3n_bloqueado = bool(memoria.get("a3n_bloqueado"))
    if a3n_bloqueado:
        rem_original = rem_atualizado = None
    if ((leitura or {}).get("auditoria_c4_referencia") or {}).get("bloqueado") or (metodo_python == "consumidos" and vta_python is None) or pendencia_efeito_financeiro or (fin_pendente.get("ativo") and not fin_pendente.get("disponivel")) or ((incremental or pc_temporal) and vta_python is None):
        valor_total = None
    else:
        # P0-ROBUSTEZ-VALORES-1: idem para o VTA — ausencia de calculo canonico
        # e de valor apurado mantem o VTA indisponivel (fail-closed VTA-U2).
        valor_total = (
            vta_python if vta_python is not None
            else _numero_opcional(vta_capacidade.get("valor"))
        )
    pago_total = float(df_financeiro["Valor pago/faturado"].sum()) if not df_financeiro.empty else 0.0
    devido_total = float(df_financeiro["Valor atualizado"].sum()) if not df_financeiro.empty else 0.0
    total_aditivos = float(df_aditivos["Valor do aditivo reajustado"].sum()) if not df_aditivos.empty else 0.0
    # A fonte canonica da vigencia ja e CONTROLE!B2/leitura.controle.
    # Fatores historicos permanecem no detalhamento, mas nao escolhem o valor
    # documental pelo maior numero.
    fator_final = fatores.get(ciclo_vigente)
    # VTA-C2: valor_total pode ser None (fail-closed do Consumido sem
    # evidencia) — nao fabricar numero subtraindo de None.
    execucao_atualizada = (
        valor_total - rem_atualizado
        if valor_total is not None and rem_atualizado is not None else None
    )
    if fin_pendente.get("ativo") and fin_pendente.get("disponivel") and execucao_atualizada is not None:
        execucao_atualizada=round(execucao_atualizada-fin_pendente.get("movimentos_liquidos",0),2)

    if incremental and not (memoria.get("vta") or {}).get("decomposicao_historica_comprovada"):
        execucao_atualizada=None
    df_rem = pd.DataFrame(
        [{
            "Ciclo": controle["B2"].value or "",
            "Remanescente original": rem_original,
            "Fator aplicado": (rem_atualizado / rem_original) if rem_original else fator_final,
            "Remanescente atualizado": rem_atualizado,
            "Observação": "Valores oficiais lidos da aba RESULTADOS.",
        }]
    )
    df_execucao = pd.DataFrame(
        [{
            "Ciclo": controle["B2"].value or "",
            "Valor executado original": max(valor_original - rem_original, 0.0)
                if rem_original is not None else None,
            "Valor executado atualizado": execucao_atualizada,
        }]
    )
    df_composicao = pd.DataFrame(
        [
            {"Componente": "Execução atualizada e retroativo", "Valor": execucao_atualizada},
            {"Componente": "Saldo remanescente atualizado", "Valor": rem_atualizado},
            *([{"Componente":"Ajustes monetários adicionais comprovados","Valor":fin_pendente["movimentos_liquidos"]}]
              if fin_pendente.get("ativo") and fin_pendente.get("disponivel") and fin_pendente.get("movimentos_liquidos") else []),
            {"Componente": "Valor Total Atualizado do Contrato", "Valor": valor_total},
        ]
    )
    if fin_pendente.get("ativo") and fin_pendente.get("disponivel") and valor_total is not None and not incremental:
        linhas_comp=(leitura.get("composicao_vta") or {}).get("linhas") or []
        df_composicao=pd.DataFrame([{"Componente":r["descricao"],"Valor":r["valor_atualizado"]} for r in linhas_comp]+
            [{"Componente":"Valor Total Atualizado do Contrato","Valor":valor_total}])
    if incremental and valor_total is not None:
        df_composicao=pd.DataFrame([
            {"Componente":"Último VTA formalizado","Valor":previa["base"]},
            # 12.44: só a redução adotada integra a composição, com sinal negativo.
            *([{"Componente":"Redução decorrente da adequação metodológica","Valor":-previa["ajuste"]}]
              if previa.get("ajuste") else []),
            {"Componente":"Impacto elegível do reajuste","Valor":previa["impacto"]},
            {"Componente":"Movimentos líquidos adicionais","Valor":previa["movimentos"]},
            {"Componente":"Valor Total Atualizado do Contrato","Valor":valor_total}])
    df_comparativo = pd.DataFrame(
        [
            {"Indicador": "Valor original do contrato", "Valor": valor_original},
            {"Indicador": "Valor pago efetivo", "Valor": pago_total},
            {"Indicador": "Valor teórico calculado", "Valor": devido_total},
            {"Indicador": "Valor represado a pagar", "Valor": retroativo},
            {"Indicador": "Saldo remanescente original", "Valor": rem_original},
            {"Indicador": "Saldo remanescente atualizado", "Valor": rem_atualizado},
            {"Indicador": "Valor Total Atualizado do Contrato", "Valor": valor_total},
        ]
    )

    # 12.44: variação contada do último valor formalizado, também na reconstrução histórica.
    historico_formal = ((leitura or {}).get("controle") or {}).get("historico_valor_contratual") or {}
    valor_formalizado = previa.get("base") if incremental else (
        historico_formal["valor_formalizado_anterior"] if historico_formal.get("origem") == "informado" else valor_original)
    variacao_liquida = (round(valor_total - valor_formalizado, 2)
                        if valor_total is not None and valor_formalizado is not None else None)

    resultado_documental = {
        "ok": True,
        "origem_coleta": origem_label,
        "data_processamento": datetime.now().strftime("%d/%m/%Y %H:%M"),
        "modo_apuracao": "Processamento progressivo pelo XLS",
        "base_execucao_mensal_disponivel": bool(financeiro_rows),
        "base_itens_disponivel": bool(valores_rows),
        "aviso_base_execucao": "" if financeiro_rows else "Financeiro não informado; os demais blocos permanecem utilizáveis.",
        "ressalva_modo_apuracao": "Somente resultados sustentados pelos blocos disponíveis são apresentados.",
        "config_ciclo_em_execucao": {},
        "corte_operacional_solicitado": False,
        "corte_operacional_aplicado": False,
        "origem_ciclos": origem_label,
        "indice": controle["B7"].value or "Não informado",
        "fator_acumulado": fator_final,
        "variacao_acumulada": fator_final - 1.0 if fator_final is not None else None,
        "quantidade_ciclos": len(ciclos_rows),
        "valor_original_contrato": valor_original,
        "contexto_contratual_anterior": {},
        "valor_formalizado_anterior": valor_formalizado,
        # Impacto do reajuste só existe separado na modalidade do último VTA; na
        # reconstrução histórica o que se conhece é a variação total.
        "impacto_analise_atual": (previa.get("impacto") if valor_total is not None else None) if incremental else variacao_liquida,
        "variacao_liquida_ultimo_formalizado": variacao_liquida,
        "ajuste_historico": previa.get("ajuste_historico") if incremental else None,
        "valor_pago_efetivo": pago_total,
        "total_pago_faturado": pago_total,
        "valor_teorico_calculado": devido_total,
        "total_devido_reajustado": devido_total,
        "delta_total": retroativo,
        "delta_acumulado": retroativo,
        "valor_represado_a_pagar": retroativo,
        "valor_retroativo_estimado_itens_estoque": retroativo,
        "retroativo_estimado_itens_estoque_disponivel": bool(retroativo is not None and abs(retroativo) > 0.004),
        "quantidade_meses_sem_efeito_financeiro": len(df_sem_efeito),
        "valor_total_sem_efeito_financeiro": (
            float(df_sem_efeito["Valor pago/faturado"].sum())
            if not df_sem_efeito.empty else 0.0
        ),
        "remanescente_original": rem_original,
        "remanescente_reajustado": rem_atualizado,
        "fator_remanescente": (rem_atualizado / rem_original) if rem_original else fator_final,
        "valor_executado_atualizado": execucao_atualizada,
        "valor_calculado_sem_aditivos": valor_total,
        "valor_atualizado_contrato": valor_total,
        "pendencia_efeito_financeiro": pendencia_efeito_financeiro,
        # 12.36: trava E6 — o Excel suprime o retroativo (RESULTADOS!C9 "—");
        # o consolidado não pode reexpô-lo por outra fonte (p.ex. PCs canônicos).
        "retroativo_suprimido_e6": trava_e6,
        "valor_global_financeiro": valor_total,
        "total_aditivos_atualizados": total_aditivos,
        "total_aditivos_informativos": 0.0,
        "aditivos_somados_ao_valor_total": False,
        "quantidade_aditivos_total": len(aditivos_rows),
        "quantidade_aditivos_marcados_computaveis": sum(bool(r["Computa no Valor Global"]) for r in aditivos_rows),
        "ciclo_ultimo_remanescente": controle["B2"].value or "",
        "df_ciclos": df_ciclos,
        "df_financeiro_mensal": df_financeiro,
        "df_financeiro_mensal_corte_operacional": df_financeiro,
        "df_financeiro_mensal_tratado": df_financeiro,
        "df_meses_sem_efeito_financeiro": df_sem_efeito,
        "df_financeiro_por_ciclo": df_fin_por_ciclo,
        "df_delta_por_ciclo": df_fin_por_ciclo.copy(),
        "df_execucao_atualizada": df_execucao,
        "df_retroativo_estimado_itens_estoque": pd.DataFrame(),
        "df_composicao_valor_total": df_composicao,
        "df_remanescentes": df_rem,
        "df_valores_unitarios_ciclo": df_valores,
        "df_aditivos": df_aditivos,
        "df_aditivos_executivo": df_aditivos,
        "df_aditivos_computaveis": df_aditivos[df_aditivos.get("Computa no Valor Global", pd.Series(dtype=bool)) == True] if not df_aditivos.empty else pd.DataFrame(),
        "df_aditivos_informativos": pd.DataFrame(),
        "df_posicao_contratual": df_posicao_contratual,
        "df_pedidos_compra": pd.DataFrame(((leitura or {}).get("itens_pc_v10") or {}).get("itens") or []),
        "df_itens_consumidos_runtime": pd.DataFrame(((leitura or {}).get("itens_consumidos_v10") or {}).get("itens") or []),
        "df_comparativo": df_comparativo,
        "df_auditoria_consistencia": pd.DataFrame(
            [
                {
                    "Validação": "Blocos independentes do XLS avaliados",
                    "Status": "OK",
                    "Diferença/Valor": "Processamento progressivo",
                }
            ]
        ),
        "status_resultados": diagnostico.get("metadados", {}).get("status_resultados", {}),
        "capacidades": capacidades,
        "diagnostico_coleta": diagnostico,
        "resultados_progressivos": {
            "retroativo": retro_capacidade,
            "vta": vta_capacidade,
            "valor_remanescente": rem_capacidade,
            "posicao_contratual": calculos.get("posicao_contratual") or {},
            "valores_unitarios": calculos.get("valores_unitarios") or {},
        },
        "_resultado_lido_do_excel": True,
    }
    if (metodo_python == "pc" and resultados.title == "MEMORIA_RESULTADOS"
            and not incremental and not pc_temporal):
        from _saldo_corte_pc import saldo_pc_no_corte
        teto_pc = saldo_pc_no_corte(wb, ciclo_vigente, rem_original)
        if teto_pc is not None:
            resultado_documental["teto_pc_corte"] = teto_pc
    if leitura:
        resultado_documental.update({
            "origem_coleta": "COLETA_REAJUSTE_OFICIAL.xlsx",
            "objeto_processo": leitura.get("objeto_processo") or {},
            "reconciliacao_xls_python": leitura.get("reconciliacao_xls_python") or {},
            "posicao_contratual_runtime": leitura.get("posicao_contratual") or {},
            "memoria_por_ciclo": memoria,
            # Etapa 26H: chaves canonicas da leitura exigidas pelos documentos
            # (montar_dados_sumario_executivo). Sem elas, o quadro de VUs do
            # Termo ficava vazio, o indice caia em "Nao informado" e a PREVIA
            # nao tinha o numero oficial do XLS.
            "controle": leitura.get("controle") or {},
            "historico_vu": leitura.get("historico_vu") or {},
            "memoria_calculo": leitura.get("memoria_calculo") or {},
            "resultados_xls": leitura.get("resultados_xls") or {},
            # Fonte canônica já exibida no Quadro 2/Tabela 1. A camada de
            # apresentação pode selecionar a última posição disponível sem
            # recalcular o VTA nem alterar sua composição.
            "referencias_vta": leitura.get("referencias_vta") or {},
            "previa_vta_formalizado": leitura.get("previa_vta_formalizado") or {},
            "conferencia_vta_financeiro": leitura.get("conferencia_vta_financeiro") or {},
            "fotografias_economicas": leitura.get("fotografias_economicas") or {},
            "financeiro_pendente": leitura.get("financeiro_pendente") or {},
            "saldo_temporal_comum": leitura.get("saldo_temporal_comum") or {},
            **({"prova_posicao_itens_1214": leitura.get("prova_posicao_itens_1214") or {}}
               if a3n_bloqueado else {}),
            "classificacao_economica": memoria.get("classificacao_economica") or {},
            # Payload canonico unico dos PCs: as sete medidas separadas por
            # significado (informado, ate o corte, enquadrado nos ciclos, com
            # efeito, sem efeito no ciclo, intervalo precluso, retroativo). Os
            # seis documentos e os boxes leem daqui — nenhum deles recalcula.
            "totais_canonicos_pc": (
                (leitura.get("itens_pc_v10") or {}).get("totais_canonicos") or {}
            ),
            "composicao_vta": leitura.get("composicao_vta") or {},
            # Os proprios registros canonicos de itens_PC (ja enquadrados no
            # ciclo, com efeito financeiro, valor considerado e marcador de
            # corte). A Adequacao Orcamentaria na origem "Pedidos de Compra" le
            # daqui, em vez de exigir redigitacao de NUMERO_PC/DATA_PC/VALOR_PC.
            "itens_pc_v10": leitura.get("itens_pc_v10") or {},
            "_resultado_calculado_python": True,
        })
    return resultado_documental


# Etapa 5: os tres documentos que permanecem disponiveis mesmo diante de uma
# divergencia relevante XLS x Python. Liberacao documental != validacao formal:
# pode_confirmar/pode_formalizar continuam False e o alerta permanece visivel.
DOCS_LIBERADOS_APESAR_DIVERGENCIA = (
    "sumario_executivo",
    "despacho_saneador",
    "termo_apostila",
)
_PREFIXO_BLOQUEIO_DIVERGENCIA = "Divergência relevante XLS × Python"

# R11 (12.37): documentos que apresentam resultados PARCIAIS quando o bloqueio
# duro atinge apenas alguns resultados (escopo "resultado"). Nao concluem
# aprovacao, formalizacao nem pagamento: o texto declara o que nao foi emitido.
DOCS_RESULTADOS_PARCIAIS = ("sumario_executivo", "despacho_saneador")


def aplicar_bloqueio_documental(
    capacidades: dict[str, Any],
    bloqueios: list[str],
    bloqueios_duros: list[str] | None = None,
    bloqueios_globais: list[str] | None = None,
    suficiencia: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Distingue bloqueio de formalizacao de disponibilidade documental.

    Regra da Etapa 5: uma divergencia relevante XLS x Python NAO pode tornar
    indisponiveis para download os tres documentos nominais liberados; ela
    apenas mantem a formalizacao condicionada e o alerta visivel. Qualquer
    outro bloqueio (inclusive coleta estruturalmente invalida, ja tratada a
    montante) continua bloqueando todos os documentos, como hoje.

    REGRA PETREA — Coleta com precisao de reajuste anterior a regra vigente:
    os valores financeiros gravados no arquivo (VTA, retroativo) foram
    calculados com o percentual/fator bruto. Nenhum documento formalizador
    pode ser gerado com eles — nem Sumario, Saneador ou Apostila — e o motivo
    exibido e a orientacao canonica de regenerar a Coleta.
    """
    if not bloqueios:
        return capacidades
    # Bloqueio DURO: o documento publicaria o valor do XLS legado ou um valor
    # incompleto. Alem da precisao anterior (Financeiro), vale para restricao de
    # modelo e bloco nao reproduzivel; o motivo exibido e o ESPECIFICO.
    duros = list(bloqueios_duros or [])
    if MENSAGEM_COLETA_PRECISAO_ANTERIOR in bloqueios and MENSAGEM_COLETA_PRECISAO_ANTERIOR not in duros:
        duros.append(MENSAGEM_COLETA_PRECISAO_ANTERIOR)
    duros = [b for b in bloqueios if b in duros]
    precisao_anterior = bool(duros)
    motivo = duros[0] if precisao_anterior else bloqueios[0]
    # R11 (12.37): sem a lista de globais (chamador anterior), todo bloqueio
    # duro continua global — comportamento identico ao da 12.36.
    if bloqueios_globais is None:
        globais = list(duros)
    else:
        globais = [b for b in duros if b in bloqueios_globais]
        if MENSAGEM_COLETA_PRECISAO_ANTERIOR in duros and MENSAGEM_COLETA_PRECISAO_ANTERIOR not in globais:
            globais.append(MENSAGEM_COLETA_PRECISAO_ANTERIOR)
    if duros and not globais:
        return _aplicar_bloqueio_por_resultado(capacidades, duros, suficiencia or {})
    for chave, documento in (capacidades.get("documentos") or {}).items():
        # Documentos diagnosticos (Sumario, Saneador, Apostila) permanecem
        # DISPONIVEIS diante de QUALQUER bloqueio de FORMALIZACAO — divergencia
        # XLS x Python, insuficiencia, inconsistencia ou campo nao confiavel.
        # Disponibilidade documental != aptidao para formalizar: a formalizacao
        # segue condicionada e o alerta permanece visivel. Coleta estruturalmente
        # invalida ja foi barrada a montante (nao chega aqui).
        if chave in DOCS_LIBERADOS_APESAR_DIVERGENCIA and not precisao_anterior:
            continue
        documento["habilitado"] = False
        documento["estado"] = "bloqueado"
        documento["rotulo"] = "Bloqueado para formalização"
        documento["classificacao"] = "BLOQUEADO PARA FORMALIZAÇÃO"
        documento["motivo"] = motivo
    return capacidades


def _aplicar_bloqueio_por_resultado(
    capacidades: dict[str, Any], duros: list[str], suficiencia: dict[str, Any]
) -> dict[str, Any]:
    """R11 (12.37): bloqueio duro que atinge so parte dos resultados.

    Sumario e Despacho seguem disponiveis quando ha ao menos um resultado
    economico valido, apresentando os demais como "não emitidos" com o motivo.
    Termo, Minuta, DOU, Garantia e demais documentos formalizadores continuam
    exigindo todos os resultados indispensaveis — ficam bloqueados. A
    Adequacao depende do saldo elegivel comprovado, nunca do VTA.
    """
    resultados = suficiencia.get("resultados") or {}
    parcial_ok = bool(suficiencia.get("algum_resultado_valido"))
    adequacao_ok = bool((resultados.get("adequacao") or {}).get("valido"))
    nao_emitidos = [
        (resultados.get(c) or {}).get("rotulo") or c
        for c in suficiencia.get("bloqueados") or []
        if c != "adequacao"
    ]
    for chave, documento in (capacidades.get("documentos") or {}).items():
        if chave in DOCS_RESULTADOS_PARCIAIS and parcial_ok:
            documento["habilitado"] = True
            documento["estado"] = "parcial"
            documento["rotulo"] = "Disponível com resultados parciais"
            documento["classificacao"] = "RESULTADOS PARCIAIS — SEM FORMALIZAÇÃO"
            documento["motivo"] = (
                "Resultados não emitidos: " + ", ".join(nao_emitidos) + ". " + duros[0]
                if nao_emitidos else duros[0]
            )
            documento["resultados_parciais"] = True
            continue
        if chave == "adequacao_orcamentaria" and adequacao_ok:
            continue
        documento["habilitado"] = False
        documento["estado"] = "bloqueado"
        documento["rotulo"] = "Bloqueado para formalização"
        documento["classificacao"] = "BLOQUEADO PARA FORMALIZAÇÃO"
        documento["motivo"] = duros[0]
        # Fechamento 12.37: a Adequacao fecha pelo saldo, nao pelo VTA; o motivo
        # exibido e o do saldo (p.ex. divergencia XLS x Python, fora de `duros`).
        motivos_adequacao = [m for m in (resultados.get("adequacao") or {}).get("motivos") or [] if m]
        if chave == "adequacao_orcamentaria" and motivos_adequacao:
            documento["motivo"] = " ".join(motivos_adequacao)
    return capacidades


def processar_coleta_oficial_runtime(conteudo: bytes) -> tuple[dict[str, Any], dict[str, Any]]:
    """Entry point único usado pelo upload real e pelos testes de integração."""
    conteudo = garantir_xlsx_validado(conteudo)
    # PERF-ARCH-1: um contexto por execucao. Os tres leitores abaixo recebem as
    # MESMAS representacoes ja abertas e ja aprovadas na fronteira de
    # geometria, em vez de repagar o parse XML do mesmo pacote a cada etapa. O
    # contexto e estritamente local: nao entra em cache, nao entra em
    # session_state e morre no `finally` desta chamada.
    contexto = ContextoColeta(conteudo)
    try:
        return _processar_com_contexto(conteudo, contexto)
    finally:
        contexto.fechar()


def _separar_fontes_vta(resultado, preliminar):
    """Retira totais dos atalhos documentais, conservando parcelas e provas de reconciliação."""
    # Os mesmos dicionários podem ser expostos pelo diagnóstico, objeto e painel.
    # Endereçar o significado do campo preserva parcelas de igual valor monetário.
    # VTA_FINAL fica: é o espelho do arquivo, usado só na auditoria XLS x Python.
    totais = {"vta_oficial", "valor_total_atualizado", "valor_recomendado",
              "vta_calculado", "vta_composicao"}
    grupos = {"vta", "vta_composicao", "conferencia_vta_financeiro"}
    visitados = set()

    def separar(no, grupo=""):
        if isinstance(no, list):
            for linha in no:
                separar(linha, grupo)
            return
        if not isinstance(no, dict) or id(no) in visitados:
            return
        visitados.add(id(no))
        for chave, valor in list(no.items()):
            total = (chave in totais or chave == "vta" and grupo == "classificacao_economica"
                     or chave == "valor" and grupo in grupos)
            if total and isinstance(valor, (int, float)) and not isinstance(valor, bool):
                no[chave] = None
                if preliminar is not None:
                    no["vta_preliminar"] = valor
                if "vta_disponivel" in no:
                    no["vta_disponivel"] = False
            else:
                separar(valor, chave)

    separar(resultado)


def _motivo_indisponivel_na_coleta(contexto) -> str | None:
    """A Coleta recalculada diz que não há VTA: a Web não mostra valor que o Excel não apurou."""
    from _metodo_apuracao import metodo_selecionado
    wb = contexto.workbook_valores
    if "MEMORIA_RESULTADOS" not in wb.sheetnames or wb["MEMORIA_RESULTADOS"]["CH5"].value != "INDISPONIVEL":
        return None
    if not metodo_selecionado(wb["CONTROLE"]["B1"].value):
        return "Selecione o método de apuração em CONTROLE!B1, recalcule e salve a Coleta no Excel."
    return "A Coleta não reúne as informações necessárias ao cálculo. Veja as pendências na aba RESULTADOS."


def _processar_com_contexto(
    conteudo: bytes, contexto: ContextoColeta, leitura=None, diagnostico=None
) -> tuple[dict[str, Any], dict[str, Any]]:
    leitura = leitura or ler_masterfile_v10(conteudo, exigir_modelo_oficial=True, contexto=contexto)
    if not leitura.get("ok"):
        raise ValueError(leitura.get("erro") or "O Arquivo Coleta Oficial não pôde ser lido.")

    diagnostico = diagnostico or ler_coleta_reajuste(conteudo, contexto=contexto)
    if not diagnostico.get("valido"):
        pendencias = diagnostico.get("pendencias") or diagnostico.get("bloqueios_estruturais") or []
        raise ValueError("; ".join(str(item) for item in pendencias) or "A estrutura do Arquivo Coleta Oficial é inválida.")

    try:
        resultado = adaptar_coleta_reajuste_para_documentos(
            conteudo,
            leitura=leitura,
            diagnostico=diagnostico,
            contexto=contexto,
        )
    except ErroSegurancaXlsx:
        raise
    except Exception as exc:
        raise XlsxInvalidoError(
            "O arquivo enviado não é um XLSX válido ou está corrompido."
        ) from exc
    reconciliacao = leitura.get("reconciliacao_xls_python") or {}
    # 12.38: conferência econômica obrigatória (consumo físico x execução
    # financeira), consumida pelo consolidado, pela WEB e pelos documentos.
    resultado["conferencia_economica"] = leitura.get("conferencia_economica") or {}
    # 12.26: a precisão do preço limita o VTA dos três métodos, também sem a avaliação própria de Itens.
    from _seguranca_documental import CHAVES_DAS_CASAS
    resultado["consolidacao_1245"] = {
        k: v for k, v in (leitura.get("consolidacao_1245") or {}).items() if k in CHAVES_DAS_CASAS}
    # Nos três métodos e também em Coletas anteriores, pela cópia de integridade que já guardam.
    if (leitura.get("parametros_v10") or {}).get("data_efeito_alterada"):
        resultado["consolidacao_1245"]["data_efeito_alterada"] = True
    resultado["alertas_economicos"] = list(leitura.get("alertas_economicos") or [])
    resultado["diagnostico_divergencias"] = leitura.get("diagnostico_divergencias") or {}
    if resultado["consolidacao_1245"].get("aditivo_repetido"):
        from _retroativo_itens import MOTIVO_VTA_ADITIVO_REPETIDO
        resultado["alertas_economicos"].append(MOTIVO_VTA_ADITIVO_REPETIDO)
    if resultado["consolidacao_1245"].get("data_efeito_alterada"):
        from _retroativo_itens import MOTIVO_VTA_DATA_ALTERADA
        resultado["alertas_economicos"].append(MOTIVO_VTA_DATA_ALTERADA)
    politica = avaliar_entrega_segura(leitura)
    bloqueios = list(politica.get("bloqueios") or [])

    # Etapa 5b: campos oficiais nao-confiaveis (divergentes + dependentes) que os
    # 3 documentos liberados devem deixar em branco, sem adotar XLS nem Python.
    campos_nao_confiaveis = sorted(campos_nao_confiaveis_para_documentos(reconciliacao))
    if ((leitura.get("auditoria_c4_referencia") or {}).get("bloqueado")
            or resultado["conferencia_economica"].get("impede_formalizacao")):
        campos_nao_confiaveis = sorted(set(campos_nao_confiaveis) | {"VTA_FINAL"})

    travas_a3n = leitura.get("travas_economicas_1233") or {}
    if (travas_a3n.get("travas") or {}).get("A3N") or (travas_a3n.get("cache") or {}).get("BF11") == "BLOQUEADO":
        from _itens_posicao_1214 import CAMPOS_A3N
        campos_nao_confiaveis = sorted(set(campos_nao_confiaveis) | CAMPOS_A3N)
    from _retroativo_itens import com_divergencia
    resultado["retroativo_itens"] = com_divergencia(
        ((leitura.get("objeto_processo") or {}).get("memoria_por_ciclo") or {}).get("retroativo_itens"),
        campos_nao_confiaveis)
    if (resultado["retroativo_itens"] or {}).get("mensagem") and _normalizar_metodo(
            ((leitura["objeto_processo"].get("memoria_por_ciclo") or {}).get("vta") or {}).get("metodo")
    ) not in ("financeiro", "pc"):
        # O VTA continua exibido; a pendência do retroativo aparece separada dele.
        resultado["alertas_economicos"].append(resultado["retroativo_itens"]["mensagem"])
    diagnostico["reconciliacao_xls_python"] = reconciliacao
    diagnostico["auditoria_c4_referencia"] = leitura.get("auditoria_c4_referencia") or {}
    resultado["auditoria_c4_referencia"] = diagnostico["auditoria_c4_referencia"]
    diagnostico["politica_entrega_segura"] = politica
    # Etapa 3/03: decisao canonica de compatibilidade formalizavel (motor), com
    # a auditoria da adaptacao. A UI apenas consome estes campos.
    compat_formalizacao = dict(leitura.get("compatibilidade_formalizacao") or {})
    if compat_formalizacao:
        # `elegivel` = a compatibilidade foi comprovada; a liberacao final exige
        # tambem que nenhum outro bloqueio do motor permaneca (ex.: PC sem inicio
        # de efeito financeiro).
        compat_formalizacao["formalizacao_liberada"] = bool(
            compat_formalizacao.get("elegivel")
        ) and not bloqueios
    diagnostico["compatibilidade_formalizacao"] = compat_formalizacao
    diagnostico["campos_nao_confiaveis_documentos"] = campos_nao_confiaveis
    diagnostico["avisos"] = list(diagnostico.get("avisos") or []) + list(leitura.get("avisos") or [])
    diagnostico["bloqueios_criticos"] = list(diagnostico.get("bloqueios_criticos") or []) + bloqueios
    if bloqueios:
        diagnostico["pronto_para_consolidar"] = False

    # Cobertura temporal (camada diagnostica/sombra). Fonte UNICA: o mesmo
    # payload do leitor (sem reler o Excel). Fail-safe: erro do motor temporal
    # NAO derruba o upload nem os demais resultados; vira indisponibilidade do
    # eixo temporal. Nao altera o VTA e nao bloqueia documentos.
    try:
        from _motor_cobertura_temporal import montar_cobertura_temporal
        diagnostico["cobertura_temporal"] = montar_cobertura_temporal(leitura).to_dict()
    except Exception as exc:  # diagnostico e sombra; nunca hard-reject estrutural
        diagnostico["cobertura_temporal"] = {"ok": False, "erro": str(exc)}

    capacidades = resultado.get("capacidades") or {}
    bloqueios_classificados = classificar_bloqueios_documentais(leitura)
    bloqueios_duros = [b["mensagem"] for b in bloqueios_classificados]
    bloqueios_globais = [b["mensagem"] for b in bloqueios_classificados
                         if b["escopo"] == ESCOPO_GLOBAL]
    # R9/R11 (12.37): a matriz de suficiencia precisa do consolidado; o
    # consolidado e montado agora (como antes, ao final) e reaproveitado.
    resultado.update({
        "politica_entrega_segura": politica,
        "bloqueios_formalizacao": bloqueios,
        "formalizacao_bloqueada": bool(bloqueios),
        "campos_nao_confiaveis_documentos": campos_nao_confiaveis,
        "capacidades": capacidades,
        # Fechamento 12.37: a matriz so valida o saldo sem divergencia XLS x Python.
        "reconciliacao_xls_python": reconciliacao,
    })
    from _capacidades_apuracao import avaliar_suficiencia_resultados
    suficiencia = avaliar_suficiencia_resultados(
        {**resultado, "resultado_consolidado": montar_resultado_consolidado(resultado, diagnostico)},
        bloqueios_classificados,
    )
    teto_pc = resultado.get("teto_pc_corte")
    if teto_pc and teto_pc["valor"] is None:
        doc = (capacidades.get("documentos") or {}).get("adequacao_orcamentaria")
        if doc:
            doc.update(habilitado=False, estado="bloqueado", motivo=teto_pc["origem"])
    aplicar_bloqueio_documental(capacidades, bloqueios, bloqueios_duros,
                                bloqueios_globais, suficiencia)
    from _apresentacao_pagamento_pendente import bloquear_saidas_experimentais
    bloquear_saidas_experimentais(capacidades, (leitura.get("objeto_processo") or {}).get("memoria_por_ciclo") or {},
                                  leitura.get("liberacao_documental_pagamento_pendente"))

    resultado.update({
        "capacidades": capacidades,
        "diagnostico_coleta": diagnostico,
        "reconciliacao_xls_python": reconciliacao,
        "politica_entrega_segura": politica,
        "compatibilidade_formalizacao": compat_formalizacao,
        "compatibilidade_auditoria": {
            "linhagem": (leitura.get("coleta_linhagem") or {}).get("codigo"),
            "compatibilidade_aplicada": bool(leitura.get("compatibilidade_aplicada")),
            "valores": leitura.get("compatibilidade_valores") or {},
            "restricoes": leitura.get("compatibilidade_restricoes") or [],
        },
        "aviso_compatibilidade_coleta_125": aviso_compatibilidade_coleta_125(
            leitura.get("compatibilidade_valores")
        ),
        "campos_nao_confiaveis_documentos": campos_nao_confiaveis,
        "formalizacao_bloqueada": bool(bloqueios),
        "bloqueios_formalizacao": bloqueios,
        "bloqueios_documentais_duros": [b for b in bloqueios if b in bloqueios_duros],
        # R9/R11 (12.37): escopo/categoria de cada bloqueio duro e a matriz de
        # suficiencia por resultado (consumida por WEB e documentos).
        "bloqueios_documentais_classificados": [
            b for b in bloqueios_classificados if b["mensagem"] in bloqueios
        ],
        "bloqueios_documentais_globais": [b for b in bloqueios if b in bloqueios_globais],
    })
    resultado["resultado_consolidado"] = montar_resultado_consolidado(
        resultado, diagnostico
    )
    resultado["suficiencia_resultados"] = avaliar_suficiencia_resultados(
        resultado, resultado["bloqueios_documentais_classificados"]
    )
    # RP-13: Termo, minuta e DOU exigem VTA oficial; a mesma regra roda nos geradores.
    from _seguranca_documental import aplicar_trava_documental, situacao_vta
    sem_preco = (leitura.get("travas_economicas_1233") or {}).get("itens_sem_preco") or []
    resultado["itens_sem_preco"] = sem_preco
    consolidado = resultado["resultado_consolidado"]
    # M:R divergente não chega ao VTA final, mas a composição serve à análise.
    preliminar = (leitura.get("financeiro_pendente") or {}).get("vta_preliminar")
    if consolidado.get("vta") is None and preliminar is not None:
        resultado["vta_preliminar"] = preliminar
    motivo_coleta = _motivo_indisponivel_na_coleta(contexto)
    resultado["vta_indisponivel_na_coleta"] = motivo_coleta
    aplicar_trava_documental(resultado)
    if situacao_vta(resultado)["oficial"]:
        resultado["vta_preliminar"] = None
    else:
        # O valor sai dos campos exclusivos do oficial e fica só no campo próprio.
        if resultado.get("vta_preliminar") is None:
            resultado["vta_preliminar"] = consolidado.get("vta")
        if motivo_coleta:
            resultado["vta_preliminar"] = None
        consolidado["vta"] = None
        for chave in ("valor_atualizado_contrato", "valor_global_financeiro", "valor_calculado_sem_aditivos"):
            resultado[chave] = None
        _separar_fontes_vta(resultado, resultado.get("vta_preliminar"))
        for chave, coluna in (("df_composicao_valor_total", "Componente"), ("df_comparativo", "Indicador")):
            tabela = resultado[chave]
            tabela.loc[tabela[coluna] == "Valor Total Atualizado do Contrato", "Valor"] = None
    return resultado, diagnostico
