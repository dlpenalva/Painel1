"""Sumario Executivo em PDF (Etapa 5).

Camada de APRESENTACAO somente leitura. Consome exclusivamente o Objeto
Processo de Reajuste (fonte unica canonica) e a memoria de calculo ja
persistida no XLS (Etapa 4). NAO recalcula VTA, retroativo, variacoes nem
efeitos financeiros: apenas exibe valores ja consolidados pelos motores
oficiais. Ausencia de dado vira "Nao informado"; regra inaplicavel vira
"Nao aplicavel"; ausencia nunca vira zero.

Interface tecnica (para conexao aos cards na Etapa 7):

    dados = montar_dados_sumario_executivo(leitura, identificacao=...)
    pdf_bytes = gerar_sumario_executivo_pdf(dados)

`leitura` e o dicionario devolvido por `ler_masterfile_v10` (ou o proprio
objeto do processo ja materializado). `identificacao` transporta metadados
da Calculadora nao presentes no XLS (empresa, contrato, processo, datas de
pedido por ciclo); quando ausentes, os campos saem como "Nao informado".
"""
from __future__ import annotations

import copy
from datetime import date, datetime
from io import BytesIO
from typing import Any

from _objeto_processo_reajuste import (
    montar_objeto_processo_reajuste,
    obter_objeto_processo_reajuste,
)
from _reajuste_utils import (
    fator_oficial,
    gerado_em_brasilia,
    tem_precisao_superior_a_oficial,
    tem_sem_pedido,
)
from _retroativo_itens import RETROATIVO_PENDENTE
from _reconciliacao_xls_python import campos_nao_confiaveis_para_documentos

NAO_INFORMADO = "Não informado"
NAO_APLICAVEL = "Não aplicável"
# Ciclo em que a CONTRATADA nao apresentou pedido: e um FATO apurado, distinto
# da ausencia de informacao. O rotulo abaixo nunca pode ser trocado por
# "Nao informado", por marcador de preenchimento manual ou por data alguma.
NAO_HOUVE_PEDIDO = "Não houve pedido"

# Etapa 5b: quando ha divergencia relevante XLS x Python, o campo divergente e
# seus dependentes diretos NAO sao exibidos (nem XLS nem Python sao adotados);
# ficam vazios, mas a divergencia permanece sinalizada no sistema.
MOTIVO_DIVERGENCIA_XLS_PYTHON = (
    "Valor não exibido: divergência relevante XLS × Python pendente de "
    "equalização antes da formalização."
)

ROTULO_METODO = {
    "financeiro": "Financeiro",
    "pc": "Pedido de Compras",
    "consumidos": "Consumidos",
}


# ---------------------------------------------------------------------------
# Normalizacao de dados (parte 1: sem PDF)
# ---------------------------------------------------------------------------

def montar_dados_sumario_executivo(
    leitura_ou_objeto: dict[str, Any] | None,
    identificacao: dict[str, Any] | None = None,
    memoria_calculo: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Consolida os dados canonicos do Sumario Executivo, sem renderizar.

    `memoria_calculo` permite injetar a memoria lida do XLS quando o chamador
    trabalha direto com o objeto do processo (que nao a transporta); com a
    leitura completa do leitor v10, ela e extraida automaticamente.
    """
    objeto = obter_objeto_processo_reajuste(leitura_ou_objeto)
    leitura = leitura_ou_objeto if isinstance(leitura_ou_objeto, dict) else {}
    if objeto is None and leitura.get("ok"):
        objeto = montar_objeto_processo_reajuste(leitura)
    if not isinstance(objeto, dict) or not objeto.get("disponivel"):
        return {
            "disponivel": False,
            "motivo": (objeto or {}).get("motivo")
            or "Leitura do MasterFile ausente ou invalida.",
        }

    if memoria_calculo is None:
        memoria_calculo = leitura.get("memoria_calculo")
    if not isinstance(memoria_calculo, dict):
        memoria_calculo = {}

    dados_op = objeto.get("dados_operacionais") or {}
    parametros = dados_op.get("parametros_v10") or {}
    resultados = objeto.get("resultados") or {}
    memoria_ciclo = objeto.get("memoria_por_ciclo") or {}
    metodologia = objeto.get("metodologia") or {}
    pendencias = objeto.get("pendencias") or {}

    # Etapa 5b: campos nao-confiaveis por divergencia relevante XLS x Python.
    # A secao financeira e montada uma unica vez e mascarada antes de alimentar
    # tanto a sintese quanto o topo, para que os 3 documentos herdem o mesmo
    # mascaramento (VTA e retroativo).
    campos_nc = campos_nao_confiaveis_para_documentos(
        leitura.get("reconciliacao_xls_python")
    )
    a3n_bloqueado = bool(memoria_ciclo.get("a3n_bloqueado"))
    if a3n_bloqueado:
        from _itens_posicao_1214 import CAMPOS_A3N
        campos_nc = set(campos_nc) | CAMPOS_A3N
    financeiro_sec = _montar_secao_financeira(resultados, memoria_ciclo)
    metodo_xls = _metodo_retroativo_xls(leitura)
    if financeiro_sec.get("retroativo_potencial_pc") is None and metodo_xls == "PCs":
        financeiro_sec["retroativo_potencial_pc"] = _potencial_positivo_pc_canonico(leitura)
    _mascarar_financeiro_por_divergencia(financeiro_sec, campos_nc)
    financeiro_sec["em_analise_nao_aplicavel"] = _em_analise_nao_aplicavel(
        financeiro_sec, metodo_xls
    )
    financeiro_sec["metodo_retroativo"] = metodo_xls
    sintese = _montar_sintese(
        objeto, resultados, memoria_ciclo, metodologia, financeiro_sec
    )
    _mascarar_sintese_por_divergencia(sintese, campos_nc)
    # Etapa 26H (politica documental da PREVIA): existindo numero XLS oficial
    # sem resultado definitivo, o VTA e exibido como "R$ x — PREVIA". Nunca
    # declara VALIDADO e nao resolve a divergencia XLS x Python (residual 26C).
    bloqueio_economico = memoria_ciclo.get("bloqueio_economico_vta") or []
    if a3n_bloqueado or bloqueio_economico:
        # A 26H continua aplicável à mera falta de selo/cache, nunca a
        # uma trava impeditiva. Nem um cache antigo autoriza uma prévia.
        motivo = " | ".join(bloqueio_economico) or sintese.get("vta_motivo")
        sintese.update(vta=None, vta_previa=None, vta_execucao_atualizada=None,
                       vta_saldo_remanescente_atualizado=None, vta_motivo=motivo)
    else:
        _aplicar_previa_vta(
            sintese,
            leitura.get("resultados_xls"),
            leitura.get("status_resultados"),
        )

    ciclos_sec = _montar_secao_ciclos(parametros, resultados, identificacao)
    pendencia_experimental = _dados_pagamento_pendente_experimental(memoria_ciclo, campos_nc)
    from _validacao_pagamento_pendente import obter_composicao_documental_pendente
    pendencia_documental = None if (a3n_bloqueado or bloqueio_economico) else obter_composicao_documental_pendente(objeto, campos_nc)
    from _retroativo_itens import com_divergencia, sem_retroativo_nao_validado
    avaliacao_itens = com_divergencia(memoria_ciclo.get("retroativo_itens"), campos_nc)
    if (avaliacao_itens or {}).get("mensagem"):
        sintese["retroativo_pendencia"] = avaliacao_itens["mensagem"]
    pendencia_experimental = sem_retroativo_nao_validado(pendencia_experimental, avaliacao_itens)
    pendencia_documental = sem_retroativo_nao_validado(pendencia_documental, avaliacao_itens)
    if pendencia_documental:
        pendencia_experimental = None
        # Não propagar totais Financeiro/PC de abas residuais para este método.
        sintese["vta"] = pendencia_documental["total"]
        sintese["vta_previa"] = None
        sintese["metodo_vta"] = "Itens Consumidos"
        sintese["retroativo_total"] = None

    from _parcelas_documentais_1214 import projetar_parcelas_documentais
    parcelas_candidatas=projetar_parcelas_documentais(objeto,leitura,campos_nc)
    composicao_sec = _montar_composicao_vta(dados_op, sintese)
    # RP-13: VTA em análise é apresentado como PRÉVIA, nunca como oficial. A
    # composição continua visível; só a natureza do total é declarada.
    from _seguranca_documental import vta_nao_validado
    nao_validado = vta_nao_validado(leitura)
    if nao_validado and sintese.get("vta") is not None:
        sintese["vta_previa"] = round(float(sintese["vta"]), 2)
        sintese["vta"] = None
    sem_oficial = (leitura.get("resultado_consolidado") or {}).get("vta") is None
    if nao_validado and "vta_preliminar" in leitura and (
            leitura["vta_preliminar"] is not None or sem_oficial):
        sintese["vta"] = None
        if "vta_previa" in sintese:
            sintese["vta_previa"] = None  # o espelho do arquivo não vira prévia
        if leitura["vta_preliminar"] is not None:
            sintese["vta_previa"] = leitura["vta_preliminar"]
        comp = dados_op.get("composicao_vta") or {}
        # A mesma conferência de parcelas também serve à composição identificada como prévia.
        composicao_sec = _montar_composicao_vta(
            {**dados_op, "composicao_vta": {**comp, "vta_composicao": comp.get("vta_preliminar")}},
            {**sintese, "vta": leitura["vta_preliminar"]},
        )
    return {
        "vta_nao_validado": nao_validado,
        **({"parcelas_candidatas":parcelas_candidatas} if parcelas_candidatas else {}),
        # Base formalizada + impacto + movimentos: a única composição que fecha nesta modalidade.
        **({"composicao_incremental": composicao_sec["componentes"]}
           if composicao_sec.get("exibivel")
           and (dados_op.get("composicao_vta") or {}).get("fonte_vta") == "ultimo_formalizado" else {}),
        **({"pagamento_pendente_experimental": pendencia_experimental}
           if pendencia_experimental else {}),
        **({"pagamento_pendente_documental": pendencia_documental} if pendencia_documental else {}),
        "disponivel": True,
        "id_apuracao": leitura.get("id_apuracao"),
        "identificacao": _montar_identificacao(
            objeto, metodologia, memoria_calculo, identificacao
        ),
        "sintese": sintese,
        # Composicao canonica do VTA (motor de composicao), ja pronta para
        # formatacao. O renderer nao conhece nenhuma formula do VTA.
        "composicao_vta": composicao_sec,
        "ciclos": ciclos_sec,
        "financeiro": financeiro_sec,
        "itens": _montar_secao_itens(memoria_ciclo, parametros),
        # Etapa 7: historico de VU por ciclo (C0 sempre). Etapa 51D: o limite
        # passa a ser o CICLO VIGENTE (CONTROLE!B2 via leitura["controle"]),
        # com fallback no ultimo analisado — a tabela e historia do item, nao
        # apenas os ciclos juridicamente apurados nesta analise.
        # Fonte canonica unica: leitura["historico_vu"] (aba historico_VU).
        "historico_vu": _montar_secao_historico_vu(
            leitura.get("historico_vu") or {}, ciclos_sec,
            (leitura.get("controle") or {}).get("ciclo_vigente"),
        ),
        "memoria_calculo": _montar_secao_memoria(memoria_calculo),
        "aditivos": _montar_secao_aditivos(dados_op, parametros),
        "observacoes": _montar_observacoes(objeto, pendencias, ciclos_sec),
        "campos_nao_confiaveis": sorted(campos_nc),
        # Tres referencias do VTA (auditoria): posicao atual / ultima abertura /
        # integral reajustado. Espelho de RESULTADOS!Tabela 1; nunca oficial.
        "referencias_vta": leitura.get("referencias_vta") or {},
        # R9/R11 (12.37): matriz de suficiencia por resultado — o Sumario
        # declara o que nao foi emitido e por que, sem concluir aprovacao.
        "suficiencia_resultados": leitura.get("suficiencia_resultados") or {},
        # R2 (12.37): fotografias por referencia — VTA demonstrativo, nunca oficial.
        "fotografias_economicas": leitura.get("fotografias_economicas") or {},
    }


def _dados_pagamento_pendente_experimental(memoria: dict, campos_nc) -> dict | None:
    from _apresentacao_pagamento_pendente import projetar_pagamento_pendente
    return projetar_pagamento_pendente(memoria, campos_nc)


def _ultimo_ciclo_analisado(ciclos: list[dict[str, Any]]) -> int:
    """Indice (0..4) do ultimo ciclo efetivamente analisado nesta apuracao.

    C0 e sempre a base (indice 0). Cada C1..C4 conta como analisado quando
    marcado para computar nesta apuracao (computar == "Sim"). Retorna o maior
    indice analisado; se nenhum reajuste foi computado, retorna 0 (so C0).
    """
    ultimo = 0
    for reg in ciclos or []:
        nome = str(reg.get("ciclo") or "").upper()
        if nome in ("C1", "C2", "C3", "C4") and str(reg.get("computar")) == "Sim":
            ultimo = max(ultimo, int(nome[1]))
    return ultimo


def _montar_secao_historico_vu(
    historico_vu: dict[str, Any], ciclos: list[dict[str, Any]],
    ciclo_vigente: Any = None,
) -> dict[str, Any]:
    """Historico de Valores Unitarios por ciclo (capitulo 5, Saneador, Apostila).

    Estrutura canonica unica (sem segundo parser): consome leitura["historico_vu"]
    (aba historico_VU, colunas VU_C0..VU_C4). Exibe C0 sempre e os ciclos ate o
    CICLO VIGENTE em execucao (Etapa 51D — preclusos continuam na historia;
    fallback: ultimo ciclo analisado). Ciclos FUTUROS nunca sao carregados.
    Nao inventa zeros para celulas sem valor.

    Observacao (Etapa 5): o VU por item e dimensao propria; nenhum campo de
    reconciliacao XLS x Python corresponde a um VU, portanto historico_VU nunca
    e mascarado pelo mapa de dependencia atual.
    """
    ultimo = _ultimo_ciclo_analisado(ciclos)
    vigente = str(ciclo_vigente or "").strip().upper()
    if vigente in ("C0", "C1", "C2", "C3", "C4"):
        ultimo = int(vigente[1])
    colunas = [f"C{i}" for i in range(ultimo + 1)]  # C0..C{ultimo}
    itens_saida: list[dict[str, Any]] = []
    for reg in historico_vu.get("itens") or []:
        vu_ciclos = reg.get("vu_ciclos") or {}
        vus: dict[str, float | None] = {}
        # Etapa 26H: item nascido apos C0 tem VU_C0 legitimamente vazio na aba
        # historico_VU; o fallback p/ vu_original vale apenas para planilhas
        # legadas sem NENHUM VU por ciclo (nunca inventa VU pre-nascimento).
        tem_vu_por_ciclo = any(v is not None for v in vu_ciclos.values())
        for i in range(ultimo + 1):
            valor = vu_ciclos.get(f"VU_C{i}")
            if i == 0 and valor is None and not tem_vu_por_ciclo:
                valor = reg.get("vu_original")  # C0 = VU original (legado)
            vus[f"C{i}"] = _num_ou_none(valor)
        itens_saida.append({
            "item": reg.get("item"),
            "descricao": reg.get("descricao"),
            "vus": vus,
        })
    return {
        "disponivel": bool(itens_saida),
        "ultimo_ciclo": f"C{ultimo}",
        "ciclos": colunas,
        "itens": itens_saida,
    }


def _mascarar_sintese_por_divergencia(sintese: dict[str, Any], campos_nc: set[str]) -> None:
    """Esvazia VTA e retroativo total quando o campo oficial e nao-confiavel.

    VTA_FINAL cobre a cadeia de remanescente (qtd/base/atualizado) via mapa de
    dependencia; RETRO_OFICIAL cobre os retroativos por metodo. Nenhum valor
    (XLS ou Python) e adotado: o campo fica vazio com motivo explicito.
    """
    if "VTA_FINAL" in campos_nc:
        sintese["vta"] = None
        sintese["vta_motivo"] = MOTIVO_DIVERGENCIA_XLS_PYTHON
    if "RETRO_OFICIAL" in campos_nc:
        sintese["retroativo_total"] = None
        sintese["retroativo_estado"] = MOTIVO_DIVERGENCIA_XLS_PYTHON


# RESULTADOS!D9 (retroativo potencial = "em analise") so existe no metodo PCs;
# nos demais a planilha mostra "—" (MEMORIA_RESULTADOS!AG2). Valores possiveis
# de METODO_RETROATIVO: "Financeiro", "PCs", "Itens" ou "SELECIONE O METODO...".
_METODOS_SEM_RETRO_EM_ANALISE = frozenset({"Financeiro", "Itens"})


ROTULO_RECONHECIDO_CALCULO = "Reconhecido no cálculo (execução paga)"
ROTULO_EM_ANALISE = "Em análise (potencial)"
ROTULO_DIFERENCA_PAGA = "Diferença de reajuste já paga"
ROTULO_RECONHECIMENTO_ADM = "Reconhecimento administrativo"
SEM_RECONHECIMENTO_ADM = "Não comprovado nesta apuração"


def _texto_em_analise(fin: dict[str, Any], por_estado: dict[str, Any]) -> str:
    """Linha "Em analise (potencial)" do quadro de situacao do retroativo.

    Fora do metodo PCs segue a regra de RESULTADOS!D9 ("Nao aplicavel").
    No metodo PCs exibe o retroativo potencial dos PCs nao pagos (mesmo valor
    de RESULTADOS!D9); sem ele, o valor em analise do assistente.
    """
    if fin.get("em_analise_nao_aplicavel"):
        return NAO_APLICAVEL
    potencial_pc = fin.get("retroativo_potencial_pc")
    if fin.get("metodo_retroativo") == "PCs" and isinstance(potencial_pc, (int, float)):
        return formatar_moeda(potencial_pc)
    return formatar_moeda(por_estado.get("em análise", fin.get("retroativo_em_analise")))


def _metodo_retroativo_xls(leitura: dict[str, Any]) -> str | None:
    """METODO_RETROATIVO lido do cache do Excel pelo leitor (None se ausente)."""
    valores = ((leitura or {}).get("resultados_xls") or {}).get("valores") or {}
    metodo = valores.get("METODO_RETROATIVO")
    return metodo.strip() if isinstance(metodo, str) and metodo.strip() else None


def _em_analise_nao_aplicavel(
    financeiro: dict[str, Any], metodo: str | None
) -> bool:
    """True so quando a linha "Em analise" do PDF nao se aplica.

    Somente apresentacao: o valor em analise vem apenas de PCs (assistente
    fiscal), e a planilha o exibe como "—" fora do metodo PCs. Exige as tres
    condicoes: metodo conhecido e diferente de PCs, nenhum PC com evidencia e
    valor em analise nulo. Metodo PCs, metodo desconhecido ou qualquer valor
    diferente de zero mantem o numero (um zero apurado continua R$ 0,00).
    """
    if metodo not in _METODOS_SEM_RETRO_EM_ANALISE:
        return False
    if financeiro.get("pc_por_ciclo"):
        return False
    por_estado = financeiro.get("retroativo_por_estado") or {}
    valor = por_estado.get("em análise", financeiro.get("retroativo_em_analise"))
    return _f(valor) == 0.0


def _mascarar_financeiro_por_divergencia(financeiro: dict[str, Any], campos_nc: set[str]) -> None:
    """Esvazia os totais de retroativo da secao financeira sob divergencia.

    RETRO_FIN -> delta_total_financeiro; RETRO_PC -> delta_total_pc;
    RETRO_OFICIAL -> retroativo consolidado (e ambos os deltas, pois os
    documentos derivam o retroativo do documento a partir deles). Os valores
    por ciclo (componentes) permanecem, pois nao sao dependentes do total.
    """
    if "RETRO_FIN" in campos_nc or "RETRO_OFICIAL" in campos_nc:
        financeiro["delta_total_financeiro"] = None
    if "RETRO_PC" in campos_nc or "RETRO_OFICIAL" in campos_nc:
        financeiro["delta_total_pc"] = None
    if "RETRO_OFICIAL" in campos_nc:
        financeiro["retroativo_total"] = None
        financeiro["retroativo_estado"] = MOTIVO_DIVERGENCIA_XLS_PYTHON


# VTA-M5: marcadores textuais que RESULTADOS!H8 (selo especifico do VTA_FINAL)
# procura em MEMORIA_RESULTADOS!E26 via SEARCH(...) para classificar o VTA
# como VALIDADO. status_resultados["vta"] (populado a partir de E26 em
# _coleta_reajuste.py) transporta esse mesmo texto ao Python — e o sinal
# especifico do VTA, distinto de status_resultados["geral"] (RESULTADOS!B3),
# que agrega eixos alheios ao VTA (ex.: H33, posicao fisica atual).
_MARCADORES_VTA_VALIDADO = ("CALCULADO", "MANUAL VALIDADO", "COM AJUSTE MANUAL")


def _selo_vta_validado(status_resultados: dict[str, Any] | None) -> bool:
    """Espelha RESULTADOS!H8: VALIDADO quando MEMORIA_RESULTADOS!E26 contem um
    dos marcadores de calculo reconhecido; caso contrario, REVISE. Nao usa
    status_resultados["geral"] (agregado de eixos alheios ao VTA)."""
    texto = str((status_resultados or {}).get("vta") or "").strip().upper()
    return any(marcador in texto for marcador in _MARCADORES_VTA_VALIDADO)


def _aplicar_previa_vta(
    sintese: dict[str, Any],
    resultados_xls: dict[str, Any] | None,
    status_resultados: dict[str, Any] | None = None,
) -> None:
    """Etapa 26H / VTA-M5: PREVIA documental do VTA a partir do numero XLS
    oficial, ou rebaixamento do VTA ja calculado quando o SELO ESPECIFICO do
    VTA_FINAL (RESULTADOS!H8, via MEMORIA_RESULTADOS!E26) nao o considerar
    validado.

    Aplica-se quando o VTA oficial nao pode ser exibido (mascarado por
    divergencia, indisponivel, ou com selo especifico REVISE) e o XLS possui
    VTA_FINAL numerico. O valor e apresentado como PREVIA — nunca como
    VALIDADO — e a divergencia permanece registrada (residual 26C intocado).

    VTA-M5: o gate deixou de usar status_resultados["geral"] (RESULTADOS!B3,
    agregado que inclui eixos alheios ao VTA — ex.: H33/posicao fisica atual)
    e passou a usar exclusivamente o selo especifico do VTA_FINAL (H8, via
    status_resultados["vta"]/MEMORIA_RESULTADOS!E26). Um VTA com valores conferentes e
    especificamente validado deixa de ser rebaixado so porque outro
    componente da apuracao esta ESTIMADO/REVISE.
    """
    if sintese.get("vta") is not None:
        # Igualdade XLS x Python torna o numero calculavel, mas o selo
        # especifico do VTA_FINAL pode mesmo assim marca-lo como REVISE
        # (MEMORIA_RESULTADOS!E26 sem os marcadores de calculo reconhecido).
        # Nessa situacao, preserva o numero e muda somente o selo documental
        # para PREVIA. Motivos alheios ao VTA (status geral agregado) nao
        # disparam mais este rebaixamento.
        if not _selo_vta_validado(status_resultados):
            sintese["vta_previa"] = round(float(sintese["vta"]), 2)
            sintese["vta"] = None
        return
    valores = (resultados_xls or {}).get("valores") or {}
    vta_xls = valores.get("VTA_FINAL")
    if isinstance(vta_xls, (int, float)) and not isinstance(vta_xls, bool):
        sintese["vta_previa"] = round(float(vta_xls), 2)


def _montar_identificacao(
    objeto: dict[str, Any],
    metodologia: dict[str, Any],
    memoria_calculo: dict[str, Any],
    identificacao: dict[str, Any] | None,
) -> dict[str, Any]:
    externo = identificacao or {}
    controle = (objeto.get("dados_operacionais") or {}).get("controle") or {}
    # Etapa 26H: o indice contratual canonico e CONTROLE!B7 (propagado pelo
    # leitor em controle.indice); METODO_FONTE da memoria segue como fallback.
    indice = (
        str(controle.get("indice") or "").strip()
        or _indice_contratual(metodologia, memoria_calculo)
        or externo.get("indice")
    )
    metodo = metodologia.get("escolhida") or externo.get("metodo")
    # Campos empresa, contrato, processo, versao_masterfile e objeto_processo_id
    # nao sao transportados para o PDF (requisito de privacidade Etapa 5 v2).
    return {
        "indice": _texto_ou_nao_informado(indice),
        "metodo": _texto_ou_nao_informado(metodo),
        "ciclo_vigente": _texto_ou_nao_informado(controle.get("ciclo_vigente")),
        "data_corte": _fmt_data(controle.get("data_corte")),
        "gerado_em": gerado_em_brasilia(),
    }


def _indice_contratual(
    metodologia: dict[str, Any], memoria_calculo: dict[str, Any]
) -> str | None:
    """Indice contratual canonico: METODO_FONTE gravado na memoria (Etapa 4)."""
    fontes: list[str] = []
    for registros in memoria_calculo.values():
        for reg in registros or []:
            if str(reg.get("tipo") or "").upper() == "RESULTADO":
                fonte = str(reg.get("metodo_fonte") or "").strip()
                if fonte and fonte not in fontes:
                    fontes.append(fonte)
    if fontes:
        return "; ".join(fontes)
    return None


def _montar_sintese(
    objeto: dict[str, Any],
    resultados: dict[str, Any],
    memoria_ciclo: dict[str, Any],
    metodologia: dict[str, Any],
    financeiro: dict[str, Any],
) -> dict[str, Any]:
    vta = memoria_ciclo.get("vta") or {}
    # Mesma regra de exibicao da secao financeira: sem evidencia e sem
    # retroativo consolidado, ausencia nao vira zero.
    retro = {
        "total": financeiro.get("retroativo_total"),
        "estado": financeiro.get("retroativo_estado"),
    }
    acumulado = resultados.get("indice_acumulado") or {}
    decisao = objeto.get("decisao") or {}
    if str(acumulado.get("ciclo_referencia") or "").upper() == "C0":
        # C0 e a base contratual, nao um ciclo de reajuste: sem ciclo
        # computado com fator, nao ha variacao acumulada a exibir.
        acumulado = {}
    return {
        "metodo_vta": ROTULO_METODO.get(str(vta.get("metodo") or ""), vta.get("metodo")),
        "vta": vta.get("valor_total_atualizado"),
        "vta_execucao_atualizada": vta.get("executado_atualizado"),
        "vta_saldo_remanescente_atualizado": vta.get(
            "potencial_restante_atualizado"
        ),
        "vta_natureza": vta.get("natureza"),
        "vta_motivo": vta.get("motivo"),
        # VTA-POT-1: decomposicao prudencial, lida pronta da cadeia canonica.
        # O documento nunca soma nem recalcula VTA.
        "vta_sem_potencial": vta.get("vta_sem_potencial"),
        "vta_retroativo_potencial": vta.get("retroativo_potencial_vta"),
        "vta_retroativo_potencial_apurado": vta.get(
            "retroativo_potencial_apurado"
        ),
        "vta_retroativo_potencial_contemplado": vta.get(
            "retroativo_potencial_contemplado"
        ),
        "vta_tem_parcela_potencial": bool(vta.get("tem_parcela_potencial")),
        "vta_tem_potencial_apurado": bool(vta.get("tem_potencial_apurado")),
        "variacao_acumulada": acumulado.get("indice_acumulado"),
        "ciclo_referencia_acumulado": acumulado.get("ciclo_referencia"),
        "retroativo_total": retro.get("total"),
        "retroativo_estado": retro.get("estado"),
        "situacao_processo": decisao.get("situacao_processo"),
        "resumo_executivo": decisao.get("resumo_executivo"),
        "justificativa_metodologia": metodologia.get("justificativa"),
    }


ROTULO_TOTAL_VTA = "Valor Total Atualizado — VTA"


def _montar_composicao_vta(
    dados_op: dict[str, Any], sintese: dict[str, Any]
) -> dict[str, Any]:
    """Composicao canonica do VTA pronta para apresentacao — nunca calculo.

    Nao compoe, nao reconstroi e nao estima VTA: apenas EXPOE as linhas que o
    motor de composicao (`_motor_composicao_vta.montar_composicao_vta`) ja
    produziu e que viajam no objeto do processo em
    `dados_operacionais.composicao_vta`. Cada metodo entra com a sua propria
    semantica — Financeiro: "Executado apurado" + "Ajustes ainda devidos" +
    "Remanescente atualizado"; PC e Consumido: execucao por ciclo + saldo (e
    aditivos computaveis, quando houver). Nenhuma linha e criada, renomeada ou
    somada para uniformizar visualmente os metodos.

    Fail-closed. A tabela so fica exibivel quando:
      * ha composicao disponivel e sem bloqueio de formalizacao;
      * toda linha traz descricao e valor atualizado numericos;
      * a soma das linhas fecha, ao centavo, com o MESMO VTA que o documento
        ja apresenta (`sintese["vta"]`) e com o total do proprio motor.
    Fora disso a secao nao aparece e o PDF segue exibindo somente o VTA total,
    exatamente como antes.
    """
    comp = dados_op.get("composicao_vta") or {}
    indisponivel = {
        "exibivel": False,
        "metodo": comp.get("metodo"),
        "componentes": [],
        "total": None,
    }
    vta = _num_ou_none(sintese.get("vta"))
    if vta is None or not comp.get("disponivel"):
        return indisponivel
    if comp.get("bloqueia_formalizacao"):
        return indisponivel

    componentes: list[dict[str, Any]] = []
    for linha in comp.get("linhas") or []:
        if not isinstance(linha, dict):
            return indisponivel
        descricao = str(linha.get("descricao") or "").strip()
        valor = _num_ou_none(linha.get("valor_atualizado"))
        if not descricao or valor is None:
            return indisponivel
        componentes.append({
            "descricao": descricao,
            "valor": round(valor, 2),
            # VTA-POT-1: o motor marca a linha da parcela prudencial. O
            # documento so propaga o rotulo — nao classifica nada por conta.
            "potencial": str(linha.get("natureza") or "") == "POTENCIAL",
        })
    if not componentes:
        return indisponivel

    vta_arredondado = round(float(vta), 2)
    if round(sum(c["valor"] for c in componentes), 2) != vta_arredondado:
        return indisponivel
    total_motor = _num_ou_none(comp.get("vta_composicao"))
    if total_motor is None or round(total_motor, 2) != vta_arredondado:
        return indisponivel

    return {
        "exibivel": True,
        "metodo": comp.get("metodo"),
        "componentes": componentes,
        "total": vta_arredondado,
        "sem_potencial": _num_ou_none(comp.get("vta_sem_potencial")),
        "retroativo_potencial": _num_ou_none(comp.get("retroativo_potencial_vta")),
        "retroativo_potencial_apurado": _num_ou_none(
            comp.get("retroativo_potencial_apurado")
        ),
        "retroativo_potencial_contemplado": _num_ou_none(
            comp.get("retroativo_potencial_contemplado")
        ),
        # RP-1: positivo apurado (= ja contemplado + adicional), pronto do motor.
        "retroativo_potencial_positivo_apurado": _num_ou_none(
            comp.get("retroativo_potencial_positivo_apurado")
        ),
        "tem_potencial_contemplado": bool(comp.get("tem_potencial_contemplado")),
        "tem_parcela_potencial": bool(comp.get("tem_parcela_potencial")),
        "tem_potencial_apurado": bool(comp.get("tem_potencial_apurado")),
    }


def _montar_secao_ciclos(
    parametros: dict[str, Any],
    resultados: dict[str, Any],
    identificacao: dict[str, Any] | None,
) -> list[dict[str, Any]]:
    """Requisitos 2-6: ciclos, periodos, pedidos, meses sem efeito, variacao."""
    pedidos = ((identificacao or {}).get("datas_pedido") or {})
    por_ciclo = parametros.get("por_ciclo") or {}
    indice_por_ciclo = {
        str(reg.get("ciclo") or ""): reg
        for reg in resultados.get("indice_por_ciclo") or []
    }
    saida: list[dict[str, Any]] = []
    for nome in ("C0", "C1", "C2", "C3", "C4"):
        reg = por_ciclo.get(nome)
        if not isinstance(reg, dict):
            continue
        indice = indice_por_ciclo.get(nome) or {}
        saida.append({
            "ciclo": nome,
            "eh_base": nome == "C0",
            "computar": _sim_nao(reg.get("computar_nesta_apuracao")),
            "data_inicio": _fmt_data(reg.get("data_inicio")),
            "data_fim": _fmt_data(reg.get("data_fim")),
            # Precedencia unica: identificacao explicita do chamador vence;
            # na falta dela, a data gravada em parametros!DATA_PEDIDO pelo
            # gerador. Sem nenhuma das duas, o campo sai vazio e cada documento
            # aplica a sua politica de ausencia.
            # Triestado da data do pedido: marcador em SITUACAO vence (o ciclo
            # nao teve pedido); na sequencia, a identificacao explicita do
            # chamador; depois parametros!DATA_PEDIDO. Ausencia sem marcador
            # continua sendo ausencia — nunca vira "nao houve pedido".
            "data_pedido": (
                NAO_HOUVE_PEDIDO if tem_sem_pedido(reg.get("situacao"))
                else _fmt_data(
                    pedidos.get(nome) if pedidos.get(nome) is not None
                    else reg.get("data_pedido")
                )
            ),
            # Apresentacao documental: inicio real do efeito financeiro do ciclo
            # (INICIO_EFEITO_FINANCEIRO). Nunca cai para data_inicio por conveniencia.
            "inicio_efeito_financeiro": _fmt_data(
                reg.get("inicio_efeito_financeiro")
                or reg.get("inicio_efeito_financeiro_parametros")
            ),
            "proxima_data_reajuste": _fmt_data(
                reg.get("proxima_data_reajuste")
            ),
            "situacao": _texto_ou_nao_informado(reg.get("situacao")),
            "percentual_reajuste": (
                NAO_APLICAVEL if nome == "C0"
                else _num_ou_none(reg.get("percentual_reajuste"))
            ),
            "fator_acumulado": _num_ou_none(reg.get("fator_acumulado")),
            "indice_acumulado": indice.get("indice_acumulado"),
            "meses_sem_efeito": _meses_sem_efeito(nome, reg),
        })
    return saida


def _meses_sem_efeito(nome: str, reg: dict[str, Any]) -> dict[str, Any]:
    """Requisito 5: competencias do ciclo anteriores ao inicio do efeito.

    Espelha a regra ja homologada da Calculadora (01_Calculo_Simples):
    competencias entre o mes de inicio do ciclo e o mes anterior ao
    INICIO_EFEITO_FINANCEIRO ficam sem efeito financeiro. Nada e estimado:
    sem inicio de efeito registrado, o quadro sai como nao informado.
    """
    if nome == "C0":
        return {"status": NAO_APLICAVEL, "quantidade": None, "competencias": []}
    inicio_ciclo = _como_date(reg.get("data_inicio"))
    inicio_efeito = _como_date(
        reg.get("inicio_efeito_financeiro")
        or reg.get("inicio_efeito_financeiro_parametros")
    )
    if inicio_ciclo is None or inicio_efeito is None:
        return {"status": NAO_INFORMADO, "quantidade": None, "competencias": []}
    competencias: list[str] = []
    ano, mes = inicio_ciclo.year, inicio_ciclo.month
    while (ano, mes) < (inicio_efeito.year, inicio_efeito.month):
        competencias.append(f"{mes:02d}/{ano}")
        mes += 1
        if mes > 12:
            mes, ano = 1, ano + 1
    return {
        "status": "ok",
        "quantidade": len(competencias),
        "competencias": competencias,
    }


def _potencial_positivo_composicao(comp: dict[str, Any]) -> Any:
    """Potencial positivo apurado da composicao (payload antigo: parcela no VTA)."""
    positivo = comp.get("retroativo_potencial_positivo_apurado")
    return positivo if positivo is not None else comp.get("retroativo_potencial")


def _potencial_positivo_pc_canonico(leitura: dict[str, Any]) -> Any:
    """R8/R11 (12.37): potencial positivo dos PCs ate o corte, da fonte canonica.

    Usado quando a composicao do VTA nao foi emitida (VTA bloqueado): o
    potencial tem evidencia propria (itens_PC) e nao depende do VTA. Mesma
    regra de MEMORIA_RESULTADOS!BP2 (soma das parcelas positivas, PC a PC).
    """
    totais = (leitura or {}).get("totais_canonicos_pc") or (
        ((leitura or {}).get("itens_pc_v10") or {}).get("totais_canonicos") or {}
    )
    bloco = totais.get("ate_o_corte") or {}
    return bloco.get("delta_potencial_positivo")


def _montar_secao_financeira(
    resultados: dict[str, Any], memoria_ciclo: dict[str, Any]
) -> dict[str, Any]:
    """Requisitos 7-10: pago, delta, reconhecido e em analise, por ciclo."""
    retro = resultados.get("retroativo") or {}
    linhas_financeiro: list[dict[str, Any]] = []
    linhas_pc: list[dict[str, Any]] = []
    for ciclo in memoria_ciclo.get("ciclos") or []:
        nome = ciclo.get("ciclo")
        blocos = ciclo.get("retroativo") or {}
        fin = blocos.get("financeiro") or {}
        pc = blocos.get("pc") or {}
        if int(fin.get("evidencias") or 0) > 0:
            linhas_financeiro.append({
                "ciclo": nome,
                "valor_pago": fin.get("base_original"),
                "valor_atualizado": fin.get("valor_atualizado"),
                "delta": fin.get("retroativo"),
                "evidencias": fin.get("evidencias"),
            })
        if int(pc.get("evidencias") or 0) > 0:
            linhas_pc.append({
                "ciclo": nome,
                "valor_pago": pc.get("base_original"),
                "valor_atualizado": pc.get("valor_atualizado"),
                "delta": pc.get("retroativo"),
                "evidencias": pc.get("evidencias"),
            })
    # Sem evidencia do metodo Financeiro e sem retroativo consolidado, o
    # quadro por estado sairia como zeros do assistente para um processo em
    # que nada foi apurado — ausencia nao vira zero.
    sem_retro_consolidado = (
        not linhas_financeiro and _f(retro.get("total")) == 0.0
    )
    if sem_retro_consolidado:
        retro = {}
    return {
        "financeiro_por_ciclo": linhas_financeiro,
        "pc_por_ciclo": linhas_pc,
        "delta_total_financeiro": (
            round(sum(float(linha["delta"]) for linha in linhas_financeiro), 2)
            if linhas_financeiro and all(_num_ou_none(linha["delta"]) is not None
                                        for linha in linhas_financeiro) else None
        ),
        "delta_total_pc": (
            round(sum(_f(linha["delta"]) for linha in linhas_pc), 2)
            if linhas_pc else None
        ),
        "retroativo_reconhecido_pago": retro.get("com_efeitos_financeiros"),
        "retroativo_em_analise": retro.get("sem_efeitos_financeiros"),
        # Retroativo potencial de PCs nao pagos (RESULTADOS!D9), do motor de
        # composicao do VTA. R8 (12.37): e o POSITIVO total apurado (BP2) — nao
        # a parcela adicional (que e zero quando o potencial ja esta contemplado)
        # nem o liquido tecnico.
        "retroativo_potencial_pc": _potencial_positivo_composicao(
            resultados.get("vta_composicao") or {}
        ),
        "retroativo_por_estado": copy.deepcopy(retro.get("por_estado") or {}),
        "retroativo_total": retro.get("total"),
        "retroativo_estado": retro.get("estado"),
        "hierarquia": list(memoria_ciclo.get("hierarquia_retroativo") or []),
        "controle_pcs": copy.deepcopy(memoria_ciclo.get("controle_pcs") or {}),
    }


def _montar_secao_itens(
    memoria_ciclo: dict[str, Any], parametros: dict[str, Any]
) -> list[dict[str, Any]]:
    """Requisito 11: item, VU/total em C0 e VU/total reajustado por ciclo.

    O VU por ciclo vem pronto de memoria_por_ciclo.vu_itens (objeto do
    processo); o total por ciclo apenas aplica a quantidade canonica ao VU
    canonico, sem novo fator. Somente ciclos com fator canonico registrado em
    parametros sao exibidos (o objeto emite VU=original para ciclos sem
    fator, o que nao representa reajuste concedido).
    """
    por_ciclo = parametros.get("por_ciclo") or {}
    ciclos_com_fator = {
        nome for nome in ("C1", "C2", "C3", "C4")
        if _num_ou_none((por_ciclo.get(nome) or {}).get("fator_acumulado"))
        is not None
    }
    saida: list[dict[str, Any]] = []
    for item in memoria_ciclo.get("vu_itens") or []:
        # A sanitizacao de privacidade do objeto renomeia
        # quantidade_contratada para quantidade_base.
        qtd = _num_ou_none(
            item.get("quantidade_contratada")
            if item.get("quantidade_contratada") is not None
            else item.get("quantidade_base")
        )
        ciclos_exibidos = ["C0"] + sorted(ciclos_com_fator)
        vu_por_ciclo_raw = item.get("vu_por_ciclo") or {
            "C0": item.get("vu_c0", item.get("vu_original")),
            **(item.get("vu_ciclos") or {}),
        }
        qtd_por_ciclo_raw = item.get("quantidade_por_ciclo") or {
            ciclo: qtd for ciclo in ciclos_exibidos
        }
        total_por_ciclo_raw = item.get("total_por_ciclo") or {}
        vu_por_ciclo = {
            ciclo: _num_ou_none(vu_por_ciclo_raw.get(ciclo))
            for ciclo in ciclos_exibidos
        }
        qtd_por_ciclo = {
            ciclo: _num_ou_none(qtd_por_ciclo_raw.get(ciclo))
            for ciclo in ciclos_exibidos
        }
        totais = {}
        for ciclo in ciclos_exibidos:
            total = _num_ou_none(total_por_ciclo_raw.get(ciclo))
            if total is None:
                q = qtd_por_ciclo[ciclo]
                vu = vu_por_ciclo[ciclo]
                total = (
                    round(q * vu, 2)
                    if q is not None and vu is not None else None
                )
            totais[ciclo] = total
        ciclo_nascimento = item.get("ciclo_nascimento")
        saida.append({
            "item": item.get("item"),
            "descricao": item.get("descricao"),
            "quantidade": qtd,
            "ciclo_nascimento": (
                int(ciclo_nascimento) if ciclo_nascimento is not None else None
            ),
            "ciclos": ciclos_exibidos,
            "quantidade_ciclos": qtd_por_ciclo,
            "vu_c0": vu_por_ciclo.get("C0"),
            "total_c0": totais.get("C0"),
            "vu_ciclos": {
                c: vu_por_ciclo[c] for c in ciclos_exibidos if c != "C0"
            },
            "total_ciclos": totais,
        })
    return saida


def _montar_secao_memoria(memoria_calculo: dict[str, Any]) -> list[dict[str, Any]]:
    """Requisito 12: memoria homologada da Etapa 4, agrupada por ciclo."""
    saida: list[dict[str, Any]] = []
    for nome in ("C0", "C1", "C2", "C3", "C4"):
        registros = memoria_calculo.get(nome)
        if not registros:
            continue
        linhas = []
        for reg in registros:
            linhas.append({
                "tipo": str(reg.get("tipo") or "").upper(),
                "ordem": reg.get("ordem"),
                "competencia": _fmt_competencia(reg.get("competencia")),
                "valor_indice": _num_ou_none(reg.get("valor_indice")),
                "fator_mensal": _num_ou_none(reg.get("fator_mensal")),
                "fator_acumulado": _num_ou_none(reg.get("fator_acumulado")),
                "variacao_final": _num_ou_none(reg.get("variacao_final")),
                "metodo_fonte": reg.get("metodo_fonte"),
            })
        saida.append({"ciclo": nome, "registros": linhas})
    return saida


def _montar_secao_aditivos(
    dados_op: dict[str, Any], parametros: dict[str, Any]
) -> dict[str, Any]:
    """Requisito 13: aditivos computaveis ja materializados pelo leitor.

    Regra auditada (leitor v10): so viram parcela os aditivos com
    K=CONSIDERADO NO CALCULO FINANCEIRO=Sim e valor atualizado J em cache do
    Excel — o fator aplicado tem fonte canonica no proprio XLS. A superficie
    documental usa rotulo humano derivado de instrumento ou tipo/ciclo/item e
    preserva o identificador tecnico apenas na estrutura interna.
    """
    vta_sombra = dados_op.get("vta_sombra") or {}
    parcelas = list(vta_sombra.get("parcelas_computadas") or [])
    # Supressoes chegam como parcelas negativas e o motor sombra as mantem na
    # lista nao computada por seguranca financeira. Para a superficie
    # documental, contudo, continuam sendo alteracoes contratuais reais e
    # devem aparecer com sinal, sem serem somadas novamente ao VTA.
    parcelas.extend(vta_sombra.get("parcelas_nao_computadas") or [])
    aditivos: list[dict[str, Any]] = []
    for parcela in parcelas:
        if str(parcela.get("fonte_parcela") or "") != "Aditivo":
            continue
        ciclo = str(parcela.get("ciclo") or "").upper()
        tipo = str(parcela.get("tipo_alteracao") or "").strip()
        tipo_norm = tipo.lower()
        if "supr" in tipo_norm:
            tipo = "Supressão"
        elif "acresc" in tipo_norm or "acrésc" in tipo_norm:
            tipo = "Acréscimo"
        else:
            tipo = tipo or "Alteração contratual"
        item = str(parcela.get("item") or "").strip()
        instrumento = str(parcela.get("instrumento") or "").strip()
        if instrumento:
            rotulo = instrumento
        elif ciclo and item:
            rotulo = f"{ciclo} — {tipo} — Item {item}"
        elif ciclo:
            rotulo = (
                f"Alteração contratual do {ciclo} — registro "
                f"{parcela.get('linha') or ''}"
            ).strip()
        else:
            rotulo = f"{tipo} — Item {item}" if item else tipo
        aditivos.append({
            "identificador_interno": parcela.get("identificador"),
            "rotulo_documental": rotulo,
            "instrumento": instrumento or None,
            "item": item or None,
            "tipo_alteracao": tipo,
            "ciclo": ciclo or NAO_INFORMADO,
            "linha": parcela.get("linha"),
            "data_alteracao": _fmt_data(parcela.get("data_aditivo")),
            "quantidade": _num_ou_none(parcela.get("quantidade")),
            "valor_original": _num_ou_none(parcela.get("valor_original")),
            "valor_atualizado": _num_ou_none(parcela.get("valor")),
            "justificativa": parcela.get("justificativa_vta"),
        })
    return {
        "itens": aditivos,
        "regra": (
            "Somente aditivos considerados no calculo financeiro (K=Sim) com "
            "valor atualizado canonico do Excel sao exibidos; nenhum fator "
            "novo e aplicado e nenhuma data ausente e presumida."
        ),
    }


def _montar_observacoes(
    objeto: dict[str, Any],
    pendencias: dict[str, Any],
    ciclos: list[dict[str, Any]],
) -> dict[str, Any]:
    evidencias = objeto.get("evidencias") or {}
    return {
        "bloqueantes": list(pendencias.get("bloqueantes") or []),
        "advertencias": list(pendencias.get("advertencias") or []),
        "ressalvas": list(pendencias.get("ressalvas") or []),
        "limitacoes_evidencias": list(evidencias.get("limitacoes") or []),
        "grau_confiabilidade": evidencias.get("grau_confiabilidade"),
        "reajuste_negativo": _observacoes_reajuste_negativo(ciclos),
    }


def _observacoes_reajuste_negativo(
    ciclos: list[dict[str, Any]],
) -> list[str]:
    """Explica somente os tratamentos canonicos persistidos pela Calculadora."""
    aplicados: list[str] = []
    neutralizados: list[str] = []
    marcador_neutralizado = " — VARIAÇÃO NEGATIVA NEUTRALIZADA EM 0,00%"
    marcador_aplicado = " — VARIAÇÃO NEGATIVA"

    for ciclo in ciclos or []:
        nome = str(ciclo.get("ciclo") or "").strip()
        situacao = str(ciclo.get("situacao") or "").strip()
        if marcador_neutralizado in situacao:
            neutralizados.append(nome)
        elif marcador_aplicado in situacao:
            aplicados.append(nome)

    if not aplicados and not neutralizados:
        return []

    observacoes: list[str] = []
    if aplicados:
        referencia_tcu = (
            "Observação sobre o reajuste negativo: o percentual aplicado "
            "corresponde à variação efetivamente apurada pelo índice de "
            "reajuste previsto contratualmente. Como referência interpretativa, "
            "o Manual de Licitações & Contratos – Orientações e Jurisprudência "
            "do TCU, 5ª edição, caracteriza o reajuste em sentido estrito pela "
            "aplicação do índice de correção monetária previsto no contrato, "
            "destinado a refletir a variação efetiva dos custos de produção."
        )
        if len(aplicados) == 1 and not neutralizados:
            observacoes.append(
                referencia_tcu
                + " No presente ciclo, a variação apurada foi negativa e foi "
                  "aplicada conforme a opção registrada na apuração."
            )
        else:
            observacoes.append(referencia_tcu)
            observacoes.extend(
                f"{nome}: a variação apurada foi negativa e foi aplicada "
                "conforme a opção registrada na apuração."
                for nome in aplicados
            )

    total_negativos = len(aplicados) + len(neutralizados)
    for nome in neutralizados:
        prefixo = (
            "Observação sobre o reajuste negativo: "
            if total_negativos == 1 else f"{nome}: "
        )
        observacoes.append(
            prefixo
            + "a variação final apurada pelo índice contratual no ciclo foi "
              "negativa. Conforme a opção registrada na apuração, essa variação "
              "foi neutralizada para 0,00% no percentual aplicado ao ciclo."
        )
    return observacoes


TEXTO_PERCENTUAL_FATOR = (
    "Para o cálculo, o percentual de reajuste de cada ciclo é considerado com "
    "duas casas decimais, sendo o fator correspondente aplicado aos valores "
    "unitários."
)


def texto_percentual_fator(
    ciclos: list[dict[str, Any]] | None, *, com_exemplo: bool
) -> str:
    """Paragrafo documental unico sobre percentual (2 casas) e fator do ciclo.

    Apenas CONSOME o percentual oficial ja publicado em ``ciclos`` (leitura
    oficializada pelo leitor v10) e o fator oficial da regra canonica
    (``fator_oficial``) — nada e recalculado aqui. O exemplo usa o ultimo
    ciclo computado com percentual oficial valido; sem ele, so a frase geral.
    """
    if not com_exemplo:
        return TEXTO_PERCENTUAL_FATOR
    exemplo = None
    for ciclo in ciclos or []:
        nome = str(ciclo.get("ciclo") or "").strip().upper()
        if ciclo.get("eh_base") or nome not in ("C1", "C2", "C3", "C4"):
            continue
        if str(ciclo.get("computar")) != "Sim":
            continue
        percentual = _num_ou_none(ciclo.get("percentual_reajuste"))
        if percentual is None or tem_precisao_superior_a_oficial(percentual):
            continue
        fator = fator_oficial(percentual)
        if fator is None:
            continue
        exemplo = (nome, percentual, fator)
    if exemplo is None:
        return TEXTO_PERCENTUAL_FATOR
    nome, percentual, fator = exemplo
    pct = f"{percentual * 100:.2f}".replace(".", ",")
    fat = f"{fator:.4f}".replace(".", ",")
    return (
        f"{TEXTO_PERCENTUAL_FATOR} No ciclo {nome}, por exemplo, o percentual "
        f"de {pct}% corresponde ao fator {fat}."
    )


# ---------------------------------------------------------------------------
# Formatadores de exibicao
# ---------------------------------------------------------------------------

def _f(valor: Any) -> float:
    try:
        return float(valor or 0.0)
    except (TypeError, ValueError):
        return 0.0


def _num_ou_none(valor: Any) -> float | None:
    if valor in (None, "") or isinstance(valor, bool):
        return None
    try:
        numero = float(valor)
    except (TypeError, ValueError):
        return None
    if numero != numero:  # NaN
        return None
    return numero


def _texto_ou_nao_informado(valor: Any) -> str:
    # Sanitiza emoji/pictograma: o Sumario Executivo e um ARQUIVO entregue.
    from _sanitizacao_documental import remover_emojis_leve
    texto = remover_emojis_leve(str(valor or "")).strip()
    return texto or NAO_INFORMADO


def _sim_nao(valor: Any) -> str:
    texto = str(valor or "").strip().lower()
    if texto in {"sim", "s", "true", "1", "yes"}:
        return "Sim"
    if texto in {"nao", "não", "n", "false", "0", "no"}:
        return "Não"
    return NAO_INFORMADO


def _como_date(valor: Any) -> date | None:
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto = str(valor or "").strip()
    if not texto:
        return None
    for formato in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(texto[:10], formato).date()
        except ValueError:
            continue
    return None


def _fmt_data(valor: Any) -> str:
    parsed = _como_date(valor)
    if parsed is None:
        return NAO_INFORMADO
    return parsed.strftime("%d/%m/%Y")


def _fmt_competencia(valor: Any) -> str:
    parsed = _como_date(valor)
    if parsed is None:
        return NAO_INFORMADO
    return parsed.strftime("%m/%Y")


def formatar_moeda(valor: Any) -> str:
    numero = _num_ou_none(valor)
    if numero is None:
        return NAO_INFORMADO
    numero = round(numero, 2)
    texto = f"{abs(numero):,.2f}".replace(",", "\x00").replace(".", ",").replace("\x00", ".")
    return f"{'-' if numero < 0 else ''}R$ {texto}"


def formatar_preco_unitario(valor: Any) -> str:
    """Preço unitário com as casas informadas (no mínimo duas); R$ 0,389 não vira R$ 0,39."""
    numero = _num_ou_none(valor)
    if numero is None:
        return NAO_INFORMADO
    inteiro, _, fracao = f"{numero:,.8f}".partition(".")
    return f"R$ {inteiro.replace(',', '.')},{fracao.rstrip('0').ljust(2, '0')}"


def formatar_percentual(valor: Any, casas: int = 4) -> str:
    """Percentual a partir do decimal canonico (0.0745 -> '7,4500%')."""
    numero = _num_ou_none(valor)
    if numero is None:
        return NAO_INFORMADO
    texto = f"{numero * 100:.{casas}f}".replace(".", ",")
    return f"{texto}%"


def formatar_fator(valor: Any, casas: int = 6) -> str:
    numero = _num_ou_none(valor)
    if numero is None:
        return NAO_INFORMADO
    return f"{numero:.{casas}f}".replace(".", ",")


def formatar_numero(valor: Any, casas: int = 2) -> str:
    numero = _num_ou_none(valor)
    if numero is None:
        return NAO_INFORMADO
    return f"{numero:,.{casas}f}".replace(",", "\x00").replace(".", ",").replace("\x00", ".")


# ---------------------------------------------------------------------------
# Renderizacao PDF (parte 2)
# ---------------------------------------------------------------------------

_COR_TEXTO = "#18324A"
_COR_TEXTO_SUAVE = "#52697D"
_COR_AZUL = "#1F5F8B"
_COR_BORDA = "#CBD8E2"
_COR_FUNDO_ALT = "#F8FAFC"
# VTA-POT-1: amarelo-palha muito claro, o mesmo do XLS e da web. Destaca APENAS
# a linha da parcela POTENCIAL — nunca o VTA inteiro, nunca vermelho.
_COR_POTENCIAL = "#FFF4CC"


def gerar_sumario_executivo_pdf(dados: dict[str, Any]) -> bytes:
    """Renderiza o Sumario Executivo em PDF pesquisavel (A4)."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.platypus import (
        SimpleDocTemplate, Spacer,
    )

    estilos = _estilos_pdf()
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=18 * mm,
        rightMargin=18 * mm,
        topMargin=16 * mm,
        bottomMargin=20 * mm,
        title="Sumário Executivo — Reajuste Contratual",
        author="Cl8us",
    )
    historia: list[Any] = []
    if not dados.get("disponivel"):
        historia.append(_paragrafo("Sumário Executivo", estilos["titulo"]))
        historia.append(Spacer(1, 8))
        historia.append(_paragrafo(
            f"Documento não gerado: {dados.get('motivo') or NAO_INFORMADO}",
            estilos["normal"],
        ))
        rodape = _rodape_factory(dados)
        doc.build(historia, onFirstPage=rodape, onLaterPages=rodape)
        return buffer.getvalue()

    if dados.get("parcelas_candidatas"):
        _bloco_identificacao(historia,dados,estilos)
        p=dados["parcelas_candidatas"]
        historia.append(_paragrafo("Quadro econômico — homologação, sem efeito formal",estilos["secao"]))
        historia.append(_paragrafo(p["motivo"],estilos["normal"]))
        historia.append(_paragrafo(p["nota"],estilos["normal"]))
        if p.get("escopo_pago"):
            historia.append(_paragrafo(p["escopo_pago"],estilos["normal"]))
        linhas=[["Indicador","Valor"]]+[[r["descricao"],formatar_moeda(r["valor"])] for r in p["linhas"]]
        largura=_largura_util()
        historia.append(_tabela(linhas,[largura*.7,largura*.3],estilos))
        rodape=_rodape_factory(dados)
        doc.build(historia,onFirstPage=rodape,onLaterPages=rodape)
        return buffer.getvalue()

    if dados.get("pagamento_pendente_experimental"):
        _bloco_identificacao(historia, dados, estilos)
        _bloco_pagamento_pendente_experimental(historia, dados, estilos)
        rodape = _rodape_factory(dados)
        doc.build(historia, onFirstPage=rodape, onLaterPages=rodape)
        return buffer.getvalue()

    _bloco_identificacao(historia, dados, estilos)
    if dados.get("pagamento_pendente_documental"):
        _bloco_pagamento_pendente_documental(historia, dados, estilos)
        _bloco_ciclos(historia, dados, estilos)
        _bloco_itens(historia, dados, estilos)
        _bloco_aditivos(historia, dados, estilos)
        rodape = _rodape_factory(dados)
        doc.build(historia, onFirstPage=rodape, onLaterPages=rodape)
        return buffer.getvalue()
    _bloco_resultados_nao_emitidos(historia, dados, estilos)
    _bloco_sintese(historia, dados, estilos)
    # VTA-U2 (regra global): o Sumario apresenta UM unico VTA oficial. O
    # quadro de referencias auditaveis (posicao atual / ultima abertura /
    # contrato integralmente reajustado) saiu da apresentacao externa —
    # eram valores que podiam ser lidos como um segundo VTA. Os dados
    # seguem disponiveis em leitura['referencias_vta'] para auditoria.
    _bloco_ciclos(historia, dados, estilos)
    _bloco_financeiro(historia, dados, estilos)
    _bloco_itens(historia, dados, estilos)
    _bloco_memoria(historia, dados, estilos)
    _bloco_aditivos(historia, dados, estilos)
    _bloco_observacao_reajuste_negativo(historia, dados, estilos)
    _bloco_fotografias_economicas(historia, dados, estilos)
    # Secao "8. Observacoes de consistencia" removida (requisito Etapa 5 v2).

    rodape = _rodape_factory(dados)
    doc.build(historia, onFirstPage=rodape, onLaterPages=rodape)
    return buffer.getvalue()


TEXTO_RESULTADOS_PARCIAIS = (
    "Este Sumário apresenta somente os resultados comprovados pela própria "
    "evidência. Os resultados listados abaixo não foram emitidos; enquanto "
    "permanecerem nessa situação, este documento não fundamenta aprovação, "
    "formalização do reajuste nem pagamento."
)


def _bloco_resultados_nao_emitidos(historia, dados, estilos) -> None:
    """R11 (12.37): resultados parciais declarados, com o motivo de cada um."""
    suficiencia = dados.get("suficiencia_resultados") or {}
    resultados = suficiencia.get("resultados") or {}
    bloqueados = [c for c in suficiencia.get("bloqueados") or [] if c in resultados]
    if not bloqueados:
        return
    largura = _largura_util()
    historia.append(_paragrafo("Resultados parciais — sem efeito de formalização", estilos["secao"]))
    historia.append(_paragrafo(TEXTO_RESULTADOS_PARCIAIS, estilos["normal"]))
    linhas = [["Resultado", "Situação", "Motivo"]]
    for chave in bloqueados:
        reg = resultados[chave]
        linhas.append([
            reg.get("rotulo") or chave,
            "Não emitido — " + str(reg.get("estado_rotulo") or "").lower(),
            "; ".join(m for m in reg.get("motivos") or [] if m) or NAO_INFORMADO,
        ])
    historia.append(_tabela(linhas, [largura * .26, largura * .24, largura * .50], estilos))


TITULO_FOTOGRAFIAS = ("Anexo — Fotografias econômicas por referência "
                      "(VTA demonstrativo, não oficial)")
TEXTO_FOTOGRAFIAS = (
    "Quadro demonstrativo, separado do VTA oficial apresentado na síntese. Cada abertura "
    "mostra a posição na data da fotografia, sem aditivos, consumos ou reajustes "
    "posteriores e sem a execução da própria data; a posição atual inclui os movimentos "
    "até a data de corte. A fotografia indicada como referência oficial reproduz o VTA "
    "oficial ao centavo; as demais não substituem o VTA oficial nem produzem efeito "
    "de formalização ou pagamento."
)


TEXTO_FOTOGRAFIAS_NAO_VALIDADO = (
    "Quadro demonstrativo. O VTA desta apuração é preliminar e ainda não foi validado. "
    "Cada abertura mostra a posição na data da fotografia, sem aditivos, consumos ou "
    "reajustes posteriores e sem a execução da própria data; a posição atual inclui os "
    "movimentos até a data de corte. Nenhum valor deste quadro é oficial nem produz efeito "
    "de formalização ou pagamento."
)


def _bloco_fotografias_economicas(historia, dados, estilos) -> None:
    """R2 (12.37): só quando Excel e Python convergem e o VTA oficial foi emitido."""
    fot = dados.get("fotografias_economicas") or {}
    if not fot.get("disponivel"):
        return
    largura = _largura_util()
    historia.append(_paragrafo(TITULO_FOTOGRAFIAS, estilos["secao"]))
    nao_validado = bool(dados.get("vta_nao_validado"))
    historia.append(_paragrafo(
        TEXTO_FOTOGRAFIAS_NAO_VALIDADO if nao_validado else TEXTO_FOTOGRAFIAS, estilos["normal"]))
    linhas = [["Referência", "Data", "Execução acumulada", "Saldo", "VTA demonstrativo"]]
    for x in fot.get("referencias") or []:
        if not x.get("disponivel"):
            continue
        linhas.append([
            (x.get("rotulo") or "") + (
                (" (referência do cálculo, não validada)" if nao_validado else " (referência oficial)")
                if x.get("oficial") else ""),
            _fmt_data(x.get("data")),
            formatar_moeda(x.get("execucao_acumulada")),
            formatar_moeda(x.get("saldo")),
            formatar_moeda(x.get("vta_demonstrativo")),
        ])
    if len(linhas) > 1:
        historia.append(_tabela(linhas, [largura * .28, largura * .14, largura * .20,
                                         largura * .19, largura * .19], estilos))


def _bloco_pagamento_pendente_documental(historia, dados, estilos) -> None:
    comp = dados["pagamento_pendente_documental"]
    largura = _largura_util()
    historia.append(_paragrafo("2. Síntese da apuração — Itens Consumidos", estilos["secao"]))
    linhas = [["Componente", "Valor"]]
    destaque = set()
    for r in comp["componentes"]:
        if r["potencial"]:
            destaque.add(len(linhas))
        linhas.append([r["descricao"], formatar_moeda(r["valor"])])
    linhas.append([ROTULO_TOTAL_VTA + _ressalva_vta(dados), formatar_moeda(comp["total"])])
    historia.append(_tabela(linhas, [largura*.68, largura*.32], estilos,
                           alinhamentos_direita={1}, linha_total=True, linhas_destaque=destaque))
    historia.append(_paragrafo("Parcelas declaradas por ciclo", estilos["subsecao"]))
    for r in comp["linhas"]:
        historia.append(_paragrafo(f"Ciclo {r['ciclo']}", estilos["subsecao"]))
        linhas = [["Indicador", "Valor"]]
        negativos, destaque = set(), set()
        for chave, rotulo in CAMPOS_PAGAMENTO_PENDENTE_DOCUMENTAL:
            valor = -r[chave] if chave == "glosa" else r[chave]
            if valor < 0:
                negativos.add((len(linhas), 1))
            if chave in ("principal_pendente", "retroativo_potencial_apurado"):
                destaque.add(len(linhas))
            linhas.append([rotulo, RETROATIVO_PENDENTE if chave == "retroativo" and valor is None
                           else formatar_moeda(valor)])
        historia.append(_tabela(linhas, [largura*.68, largura*.32], estilos,
                               alinhamentos_direita={1}, celulas_negativas=negativos,
                               linhas_destaque=destaque))
    historia.append(_paragrafo(TEXTO_NATUREZA_PAGAMENTO_PENDENTE, estilos["normal"]))


CAMPOS_PAGAMENTO_PENDENTE_DOCUMENTAL = (
    ("valor_calculado_execucao", "Base do consumo antes do reajuste"),
    ("valor_pago_considerado", "Valor pago considerado"),
    ("glosa", "Valor da dedução"),
    ("principal_pendente", "Principal pendente"),
    ("retroativo", "Retroativo sobre valor pago"),
    ("retroativo_potencial_apurado", "Retroativo potencial"),
)
TEXTO_NATUREZA_PAGAMENTO_PENDENTE = (
    "O principal pendente corresponde a consumo já realizado e não a saldo físico a executar. "
    "O retroativo potencial integra o VTA, mas não integra o valor reconhecido a pagar. "
    "A área gestora deverá confirmar a execução, o pagamento informado e a exigibilidade das parcelas, "
    "observada a instrução do processo. Os valores já incorporados ao VTA não são somados novamente."
)


def _bloco_pagamento_pendente_experimental(historia, dados, estilos) -> None:
    """Prévia segregada: não publica VTA oficial ou retroativo a pagar."""
    pendencia = dados["pagamento_pendente_experimental"]
    historia.append(_paragrafo("PRÉVIA EXPERIMENTAL — NÃO UTILIZAR PARA FORMALIZAÇÃO", estilos["secao"]))
    historia.append(_paragrafo(
        "Itens consumidos com pagamento pendente. Os valores abaixo são "
        "informativos, sujeitos à confirmação da área gestora e à homologação "
        "da apuração. Não constituem reconhecimento administrativo de obrigação "
        "nem autorizam pagamento.", estilos["normal"],
    ))
    if not pendencia["disponivel"]:
        historia.append(_paragrafo(
            "Base indisponível ou inconsistente. Valores não publicados.", estilos["normal"],
        ))
        return
    if pendencia["potencial_negativo_pendente_decisao"]:
        historia.append(_paragrafo(
            "Potencial negativo: tratamento pendente de decisão. VTA não publicado.",
            estilos["normal"],
        ))
    largura = _largura_util()
    campos = (
        ("valor_pago_considerado", "Pago considerado"),
        ("glosa", "Valor da dedução"),
        ("principal_pendente", "Principal pendente"),
        ("retroativo", "Retroativo sobre valor pago"),
        ("retroativo_potencial_apurado", "Retroativo potencial apurado"),
    )
    for linha in pendencia["linhas"]:
        historia.append(_paragrafo(f"Ciclo {linha['ciclo']}", estilos["subsecao"]))
        linhas = [["Indicador", "Valor"]]
        reducoes = set()
        for chave, rotulo in campos:
            valor = _num_ou_none(linha.get(chave))
            # G e magnitude positiva no motor (N = B - P - G). O sinal
            # negativo nesta linha e APENAS de apresentacao da deducao.
            if chave == "glosa" and valor is not None and valor > 0:
                valor = -valor
            if valor is not None and valor < 0:
                reducoes.add((len(linhas), 1))
            linhas.append([rotulo, RETROATIVO_PENDENTE if chave == "retroativo" and valor is None
                           else formatar_moeda(valor)])
        historia.append(_tabela(
            linhas, [largura * .65, largura * .35], estilos,
            alinhamentos_direita={1}, celulas_negativas=reducoes,
        ))
    historia.append(_paragrafo(
        "Valor da dedução: deduções definitivas da base do consumo, quando informadas "
        "nessa apuração. O principal pendente não é saldo físico a executar. O retroativo "
        "potencial não equivale a retroativo reconhecido a pagar. Não somar "
        "novamente valores já incorporados à execução econômica.", estilos["normal"],
    ))


def _estilos_pdf() -> dict[str, Any]:
    from reportlab.lib.enums import TA_LEFT, TA_RIGHT
    from reportlab.lib.styles import ParagraphStyle

    base = dict(fontName="Helvetica", fontSize=8.5, leading=11.5, textColor=_COR_TEXTO)
    return {
        "titulo": ParagraphStyle("titulo", fontName="Helvetica-Bold", fontSize=16,
                                 leading=20, textColor=_COR_AZUL),
        "subtitulo": ParagraphStyle("subtitulo", fontName="Helvetica", fontSize=9.5,
                                    leading=12, textColor=_COR_TEXTO_SUAVE),
        "secao": ParagraphStyle("secao", fontName="Helvetica-Bold", fontSize=11.5,
                                leading=15, textColor=_COR_AZUL, spaceBefore=10,
                                spaceAfter=4, keepWithNext=1),
        "subsecao": ParagraphStyle("subsecao", fontName="Helvetica-Bold", fontSize=9.5,
                                   leading=12.5, textColor=_COR_TEXTO, spaceBefore=8,
                                   spaceAfter=2, keepWithNext=1),
        "normal": ParagraphStyle("normal", **base),
        "celula": ParagraphStyle("celula", **base),
        "celula_dir": ParagraphStyle("celula_dir", alignment=TA_RIGHT, **base),
        "total": ParagraphStyle(
            "total", fontName="Helvetica-Bold", fontSize=8.5, leading=11.5,
            textColor=_COR_TEXTO,
        ),
        "total_dir": ParagraphStyle(
            "total_dir", fontName="Helvetica-Bold", fontSize=8.5, leading=11.5,
            textColor=_COR_TEXTO, alignment=TA_RIGHT,
        ),
        "cabecalho_tabela": ParagraphStyle(
            "cabecalho_tabela", fontName="Helvetica-Bold", fontSize=8.5,
            leading=11, textColor="#FFFFFF", alignment=TA_LEFT,
        ),
        "cabecalho_tabela_dir": ParagraphStyle(
            "cabecalho_tabela_dir", fontName="Helvetica-Bold", fontSize=8.5,
            leading=11, textColor="#FFFFFF", alignment=TA_RIGHT,
        ),
        "nota": ParagraphStyle("nota", fontName="Helvetica-Oblique", fontSize=8,
                               leading=10.5, textColor=_COR_TEXTO_SUAVE,
                               spaceBefore=3),
    }


def _rodape_factory(dados: dict[str, Any]):
    from reportlab.lib import colors
    from reportlab.lib.units import mm

    # Instante de materializacao destes bytes especificos — nao a apuracao,
    # o upload, o commit ou o deploy (fonte unica: gerado_em_brasilia()).
    data_rodape = (dados.get("identificacao") or {}).get("gerado_em") \
        or gerado_em_brasilia()

    def _rodape(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor(_COR_BORDA))
        canvas.setLineWidth(0.5)
        canvas.line(
            doc.leftMargin, 13 * mm,
            doc.pagesize[0] - doc.rightMargin, 13 * mm,
        )
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(colors.HexColor(_COR_TEXTO_SUAVE))
        canvas.drawString(
            doc.leftMargin, 9 * mm,
            f"Gerado em {data_rodape}.",
        )
        id_apuracao = str(dados.get("id_apuracao") or "").strip()
        if id_apuracao:
            canvas.drawRightString(
                doc.pagesize[0] - doc.rightMargin,
                9 * mm,
                f"ID da apuração: {id_apuracao}",
            )
        canvas.restoreState()

    return _rodape


def _tabela(
    linhas: list[list[Any]],
    larguras: list[float],
    estilos: dict[str, Any],
    alinhamentos_direita: set[int] | None = None,
    *,
    permitir_quebra: bool = True,
    alturas: list[float] | None = None,
    linha_total: bool = False,
    linhas_destaque: set[int] | None = None,
    celulas_negativas: set[tuple[int, int]] | None = None,
) -> Any:
    """LongTable com cabecalho repetido nas quebras de pagina.

    `linha_total` destaca a ultima linha (negrito e fundo suave) para quadros
    cuja ultima linha e o total — destaque discreto, sem exagero grafico.

    `linhas_destaque` recebe indices de linha (base 0, contando o cabecalho) que
    devem sair no amarelo-palha da parcela POTENCIAL (VTA-POT-1).
    """
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import LongTable, Paragraph, Table, TableStyle

    direita = alinhamentos_direita or set()
    ultima = len(linhas) - 1
    corpo: list[list[Any]] = []
    for i, linha in enumerate(linhas):
        conv: list[Any] = []
        for j, celula in enumerate(linha):
            if i == 0:
                estilo = estilos[
                    "cabecalho_tabela_dir" if j in direita else "cabecalho_tabela"
                ]
            elif linha_total and i == ultima:
                estilo = estilos["total_dir" if j in direita else "total"]
            else:
                estilo = estilos["celula_dir" if j in direita else "celula"]
            if (i, j) in (celulas_negativas or ()):
                estilo = ParagraphStyle("deducao", parent=estilo, textColor="#C00000")
            conv.append(Paragraph(_escapar(celula), estilo))
        corpo.append(conv)

    classe_tabela = LongTable if permitir_quebra else Table
    tabela = classe_tabela(
        corpo,
        colWidths=larguras,
        rowHeights=alturas,
        repeatRows=1 if permitir_quebra else 0,
        splitByRow=1 if permitir_quebra else 0,
    )
    tabela.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(_COR_AZUL)),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [colors.white, colors.HexColor(_COR_FUNDO_ALT)]),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor(_COR_BORDA)),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 2.5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2.5),
    ]))
    if linha_total and ultima > 0:
        tabela.setStyle(TableStyle([
            ("BACKGROUND", (0, ultima), (-1, ultima),
             colors.HexColor(_COR_FUNDO_ALT)),
            ("LINEABOVE", (0, ultima), (-1, ultima), 0.9,
             colors.HexColor(_COR_AZUL)),
        ]))
    for indice in sorted(linhas_destaque or ()):
        if 0 < indice <= ultima:
            tabela.setStyle(TableStyle([
                ("BACKGROUND", (0, indice), (-1, indice),
                 colors.HexColor(_COR_POTENCIAL)),
            ]))
    return tabela


def _largura_util() -> float:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    return A4[0] - 36 * mm


def _bloco_identificacao(historia, dados, estilos) -> None:
    from reportlab.platypus import Spacer

    ident = dados.get("identificacao") or {}
    historia.append(_paragrafo(
        "Sumário Executivo — Reajuste Contratual", estilos["titulo"],
    ))
    # Etapa 51D: a frase de consolidacao do cabecalho foi removida por
    # requisito; o titulo segue direto para a secao 1.
    historia.append(Spacer(1, 8))
    historia.append(_paragrafo("1. Identificação", estilos["secao"]))
    largura = _largura_util()
    # Etapa 26H.1: cabecalho da identificacao trocado de "Campo | Valor" para
    # "Informação | Resultado" por requisito do Gate.
    linhas = [
        ["Informação", "Resultado", "Informação", "Resultado"],
        ["Índice contratual", ident.get("indice"),
         "Método da apuração", ident.get("metodo")],
        ["Ciclo vigente", ident.get("ciclo_vigente"),
         "Data de corte", ident.get("data_corte")],
    ]
    historia.append(_tabela(
        linhas,
        [largura * 0.20, largura * 0.30, largura * 0.20, largura * 0.30],
        estilos,
    ))


def _ressalva_vta(dados) -> str:
    from _seguranca_documental import ROTULO_NAO_VALIDADO
    sintese = dados.get("sintese") or {}
    if sintese.get("vta") is None and sintese.get("vta_previa") is not None:
        return f" ({ROTULO_NAO_VALIDADO})"
    return ""


def _bloco_sintese(historia, dados, estilos) -> None:
    sintese = dados.get("sintese") or {}
    historia.append(_paragrafo("2. Síntese da apuração", estilos["secao"]))
    largura = _largura_util()
    vta_txt = formatar_moeda(sintese.get("vta"))
    ressalva_vta = _ressalva_vta(dados)
    if sintese.get("vta") is None:
        if sintese.get("vta_previa") is not None:
            # Etapa 26H: numero XLS oficial sem resultado definitivo -> PREVIA.
            vta_txt = f"{formatar_moeda(sintese.get('vta_previa'))} — PRÉVIA"
        elif sintese.get("vta_motivo"):
            vta_txt = f"{NAO_INFORMADO} — {sintese.get('vta_motivo')}"
    variacao_txt = formatar_percentual(sintese.get("variacao_acumulada"))
    if sintese.get("ciclo_referencia_acumulado"):
        variacao_txt += f" (referência {sintese.get('ciclo_referencia_acumulado')})"
    # Etapa 26H: as linhas de estado do retroativo e situacao do processo e a
    # conclusao (resumo executivo) foram retiradas do PDF por requisito.
    composicao = dados.get("composicao_vta") or {}
    detalhar_vta = bool(composicao.get("exibivel"))
    linhas = [
        ["Indicador", "Valor"],
        ["Método aplicável", _texto_ou_nao_informado(sintese.get("metodo_vta"))],
    ]
    if not detalhar_vta:
        # Sem composicao com valores conferentes, o VTA continua sendo apresentado aqui,
        # exatamente como antes.
        linhas.append(["Valor total atualizado (VTA)" + ressalva_vta, vta_txt])
    linhas += [
        ["Variação acumulada", variacao_txt],
        ["Retroativo total", "Pendente de confirmação" if sintese.get("retroativo_pendencia")
         else formatar_moeda(sintese.get("retroativo_total"))],
    ]
    historia.append(_tabela(linhas, [largura * 0.34, largura * 0.66], estilos))
    if sintese.get("retroativo_pendencia"):
        historia.append(_paragrafo(sintese["retroativo_pendencia"], estilos["normal"]))
    if detalhar_vta:
        # O VTA aparece UMA unica vez: como total do quadro que o compoe.
        historia.append(_paragrafo(
            "Composição do Valor Total Atualizado — VTA", estilos["subsecao"],
        ))
        linhas_composicao = [["Componente", "Valor"]]
        destaque_potencial: set[int] = set()
        for componente in composicao.get("componentes") or []:
            if componente.get("potencial"):
                destaque_potencial.add(len(linhas_composicao))
            linhas_composicao.append([
                componente.get("descricao"),
                formatar_moeda(componente.get("valor")),
            ])
        linhas_composicao.append([
            ROTULO_TOTAL_VTA + ressalva_vta, formatar_moeda(composicao.get("total")),
        ])
        historia.append(_tabela(
            linhas_composicao, [largura * 0.62, largura * 0.38], estilos,
            alinhamentos_direita={1}, linha_total=True,
            linhas_destaque=destaque_potencial,
        ))
        # VTA-POT-1: a parcela potencial nunca aparece sem a frase que diz o
        # que ela e — e o que ela NAO e.
        apurado = composicao.get("retroativo_potencial_apurado")
        contemplado = composicao.get("retroativo_potencial_contemplado")
        if composicao.get("tem_potencial_contemplado") and isinstance(
            contemplado, (int, float)
        ):
            # RP-1: o potencial do ciclo vigente ja esta na execucao/saldo
            # atualizados; permanece destacado, mas nao e somado de novo.
            # Valores prontos do motor: o renderer nao soma nem arredonda.
            positivo = composicao.get("retroativo_potencial_positivo_apurado")
            historia.append(_paragrafo(
                f"Retroativo potencial positivo apurado: {formatar_moeda(positivo)}. "
                f"Desse valor, {formatar_moeda(contemplado)} referem-se a Pedidos "
                "de Compra do ciclo vigente cujo consumo já integra a execução e o "
                "saldo atualizados, e não são somados novamente; a parcela "
                "potencial adicional incorporada ao VTA é de "
                f"{formatar_moeda(composicao.get('retroativo_potencial') or 0.0)}. "
                "O retroativo potencial permanece sujeito à confirmação pela área "
                "gestora e não representa valor reconhecido nem autorizado para "
                "pagamento.",
                estilos["normal"],
            ))
        elif composicao.get("tem_parcela_potencial"):
            historia.append(_paragrafo(
                "O Valor Total Atualizado inclui "
                f"{formatar_moeda(composicao.get('retroativo_potencial'))} de "
                "retroativo potencial, considerado por critério prudencial. "
                "A parcela permanece sujeita à confirmação pela área gestora e "
                "não representa, nesta data, retroativo reconhecido a pagar.",
                estilos["normal"],
            ))
        elif isinstance(apurado, (int, float)) and apurado < 0:
            # PISO PRUDENCIAL: informa o apurado sem soma-lo — o VTA acima
            # nao foi reduzido por ele.
            historia.append(_paragrafo(
                "POTENCIAL — NÃO INCORPORADO AO VTA. Parcela potencial "
                f"apurada: {formatar_moeda(apurado)}. Por critério prudencial, "
                "valores potenciais negativos não reduzem o VTA.",
                estilos["normal"],
            ))


def _bloco_ciclos(historia, dados, estilos) -> None:
    ciclos = dados.get("ciclos") or []
    historia.append(_paragrafo("3. Ciclos e efeitos financeiros", estilos["secao"]))
    if not ciclos:
        historia.append(_paragrafo(
            f"Ciclos: {NAO_INFORMADO} — parâmetros C0-C4 não localizados.",
            estilos["normal"],
        ))
        return
    largura = _largura_util()
    linhas: list[list[Any]] = [[
        "Ciclo", "Período", "Pedido de reajuste", "Situação",
        "Variação do ciclo", "Fator acumulado",
    ]]
    for c in ciclos:
        rotulo = f"{c['ciclo']} (base)" if c.get("eh_base") else c["ciclo"]
        variacao = (
            NAO_APLICAVEL if c.get("percentual_reajuste") == NAO_APLICAVEL
            else formatar_percentual(c.get("percentual_reajuste"))
        )
        linhas.append([
            rotulo,
            f"{c.get('data_inicio')} a {c.get('data_fim')}",
            c.get("data_pedido"), c.get("situacao"),
            variacao, formatar_fator(c.get("fator_acumulado")),
        ])
    historia.append(_tabela(
        linhas,
        [largura * 0.10, largura * 0.28, largura * 0.16, largura * 0.16,
         largura * 0.15, largura * 0.15],
        estilos, alinhamentos_direita={4, 5},
    ))
    historia.append(_paragrafo(
        texto_percentual_fator(ciclos, com_exemplo=True), estilos["normal"],
    ))

    historia.append(_paragrafo(
        "Meses sem efeito financeiro, por ciclo", estilos["subsecao"],
    ))
    linhas_sem = [["Ciclo", "Quantidade", "Competências sem efeito financeiro"]]
    for c in ciclos:
        bloco = c.get("meses_sem_efeito") or {}
        if bloco.get("status") == "ok":
            qtd = str(bloco.get("quantidade"))
            comp = ", ".join(bloco.get("competencias") or []) or "Nenhuma"
        else:
            qtd = bloco.get("status") or NAO_INFORMADO
            comp = bloco.get("status") or NAO_INFORMADO
        linhas_sem.append([c["ciclo"], qtd, comp])
    historia.append(_tabela(
        linhas_sem, [largura * 0.12, largura * 0.16, largura * 0.72], estilos,
    ))


def _bloco_financeiro(historia, dados, estilos) -> None:
    fin = dados.get("financeiro") or {}
    historia.append(_paragrafo("4. Valores financeiros", estilos["secao"]))
    largura = _largura_util()

    def _tabela_metodo(titulo: str, linhas_metodo: list[dict[str, Any]],
                       delta_total: Any) -> None:
        historia.append(_paragrafo(titulo, estilos["subsecao"]))
        if not linhas_metodo:
            historia.append(_paragrafo(
                f"{NAO_APLICAVEL} — sem evidências deste método no XLS processado.",
                estilos["normal"],
            ))
            return
        linhas = [["Ciclo", "Valor pago", "Valor atualizado", "Delta", "Evidências"]]
        for linha in linhas_metodo:
            linhas.append([
                linha.get("ciclo"), formatar_moeda(linha.get("valor_pago")),
                formatar_moeda(linha.get("valor_atualizado")),
                formatar_moeda(linha.get("delta")), str(linha.get("evidencias")),
            ])
        linhas.append(["Total (delta)", "", "", formatar_moeda(delta_total), ""])
        historia.append(_tabela(
            linhas,
            [largura * 0.16, largura * 0.24, largura * 0.24, largura * 0.22,
             largura * 0.14],
            estilos, alinhamentos_direita={1, 2, 3, 4},
        ))

    _tabela_metodo(
        "Método Financeiro — valor pago, valor atualizado e delta por ciclo",
        fin.get("financeiro_por_ciclo") or [],
        fin.get("delta_total_financeiro"),
    )
    _tabela_metodo(
        "Método Pedido de Compras — valor pago, valor atualizado e retroativo por ciclo",
        fin.get("pc_por_ciclo") or [],
        fin.get("delta_total_pc"),
    )

    historia.append(_paragrafo(
        "Situação do retroativo", estilos["subsecao"]
    ))
    if (fin.get("retroativo_total") is None
            and fin.get("retroativo_reconhecido_pago") is None
            and not fin.get("retroativo_por_estado")):
        historia.append(_paragrafo(
            f"{NAO_INFORMADO} — nenhum retroativo consolidado pelos motores "
            "oficiais no XLS processado.",
            estilos["normal"],
        ))
        return
    por_estado = fin.get("retroativo_por_estado") or {}
    linhas_estado = [["Situação", "Valor"]]
    # Quatro conceitos distintos (PR #200):
    # 1. reconhecido no calculo = retroativo sobre pagamento comprovado
    #    (PCs pagos / financeiro com efeito) — RESULTADOS!C9;
    # 2. em analise (potencial) = PCs nao pagos — RESULTADOS!D9;
    # 3. diferenca ja paga = so com evidencia de pagamento da propria diferenca;
    # 4. reconhecimento administrativo = nao comprovado nesta apuracao.
    linhas_estado.append([
        ROTULO_RECONHECIDO_CALCULO,
        formatar_moeda(por_estado.get("reconhecido", 0.0)),
    ])
    linhas_estado.append([ROTULO_EM_ANALISE, _texto_em_analise(fin, por_estado)])
    linhas_estado.append([
        ROTULO_DIFERENCA_PAGA, formatar_moeda(por_estado.get("pago", 0.0)),
    ])
    # Nenhuma evidencia de aprovacao administrativa e lida na apuracao:
    # TIPO_FINANCEIRO e tecnico e o pagamento do PC original nao a comprova.
    linhas_estado.append([ROTULO_RECONHECIMENTO_ADM, SEM_RECONHECIMENTO_ADM])
    historia.append(_tabela(
        linhas_estado, [largura * 0.62, largura * 0.38], estilos,
        alinhamentos_direita={1},
    ))


def _celulas_item_no_ciclo(item: dict[str, Any], ciclo: str) -> list[str]:
    """Formata (qtd, VU, total) de um item para um ciclo da tabela de itens.

    Pre-vigencia: ciclo anterior ao nascimento do item nao e dado ausente —
    celulas numericas ficam vazias (nunca zero nem "Nao informado", que fica
    reservado a ausencia real de dado em ciclo ja vigente).
    """
    nascimento = item.get("ciclo_nascimento")
    if nascimento is not None and int(ciclo[1:]) < int(nascimento):
        return ["", "", ""]
    vu = (
        item.get("vu_c0") if ciclo == "C0"
        else (item.get("vu_ciclos") or {}).get(ciclo)
    )
    total = (
        item.get("total_c0") if ciclo == "C0"
        else (item.get("total_ciclos") or {}).get(ciclo)
    )
    return [
        formatar_numero((item.get("quantidade_ciclos") or {}).get(ciclo)),
        formatar_moeda(vu),
        formatar_moeda(total),
    ]


def _bloco_itens(historia, dados, estilos) -> None:
    """5. Itens e valores atualizados — Item | C0..C(ciclo vigente).

    Etapa 51D: o capitulo consome dados["historico_vu"] (fonte canonica da
    aba historico_VU) e exibe UMA coluna monetaria por ciclo — o VALOR
    UNITARIO registrado. Sem quantidade e sem total. Ciclos preclusos
    permanecem como historia; ciclo futuro nunca aparece. Item nascido por
    aditivo mostra "—" nos ciclos anteriores ao nascimento; VU ausente apos
    o nascimento usa a convencao documental (nunca vira R$ 0,00). Nenhum
    valor e recalculado: a historia registrada prevalece.
    """
    from reportlab.platypus import FrameBreak

    estilo_titulo_paginado = estilos["secao"].clone(
        "secao_itens_paginada", keepWithNext=0,
    )
    hist = dados.get("historico_vu") or {}
    itens = hist.get("itens") or []
    if not hist.get("disponivel") or not itens:
        historia.append(_paragrafo(
            "5. Itens e valores atualizados", estilos["secao"]
        ))
        historia.append(_paragrafo(
            f"{NAO_INFORMADO} — valores unitários por ciclo não localizados "
            "na aba historico_VU do XLS processado.",
            estilos["normal"],
        ))
        return
    largura = _largura_util()
    ciclos_tabela = list(hist.get("ciclos") or ["C0"])
    linhas: list[list[Any]] = [["Item"] + ciclos_tabela]
    for i in itens:
        rotulo = str(i.get("item") if i.get("item") is not None else NAO_INFORMADO)
        if i.get("descricao"):
            rotulo = f"{rotulo} — {i['descricao']}"
        vus = i.get("vus") or {}
        # Pre-nascimento (aditivo): "—" ate o primeiro ciclo com VU
        # registrado; ausencia POS-nascimento nao vira zero.
        indices_com_vu = [
            n for n, ciclo in enumerate(ciclos_tabela)
            if vus.get(ciclo) is not None
        ]
        primeiro_vu = indices_com_vu[0] if indices_com_vu else None
        celulas: list[Any] = [rotulo]
        for n, ciclo in enumerate(ciclos_tabela):
            vu = vus.get(ciclo)
            if vu is not None:
                celulas.append(formatar_preco_unitario(vu))
            elif primeiro_vu is None or n < primeiro_vu:
                celulas.append("—")           # item ainda nao existia
            else:
                celulas.append(NAO_INFORMADO)  # existia, VU ausente
        linhas.append(celulas)
    n_valores = len(ciclos_tabela)
    larg_item = largura * 0.40
    larg_col = (largura - larg_item) / n_valores
    cabecalho, corpo = linhas[0], linhas[1:]
    blocos = [corpo[:10]]
    restante = corpo[10:]
    while restante:
        blocos.append(restante[:10])
        restante = restante[10:]
    for indice, bloco in enumerate(blocos):
        if indice == 0:
            titulo = "5. Itens e valores atualizados"
        else:
            historia.append(FrameBreak())
            titulo = "5. Itens e valores atualizados (continuação)"
        historia.append(_paragrafo(titulo, estilo_titulo_paginado))
        historia.append(_tabela(
            [cabecalho] + bloco,
            [larg_item] + [larg_col] * n_valores,
            estilos,
            alinhamentos_direita=set(range(1, 1 + n_valores)),
            permitir_quebra=False,
        ))


def _bloco_memoria(historia, dados, estilos) -> None:
    memoria = dados.get("memoria_calculo") or []
    historia.append(_paragrafo("6. Memória de cálculo", estilos["secao"]))
    if not memoria:
        historia.append(_paragrafo(
            f"{NAO_INFORMADO} — o XLS processado não possui a memória de "
            "cálculo persistida (arquivos legados anteriores à Etapa 4).",
            estilos["normal"],
        ))
        return
    largura = _largura_util()
    for bloco in memoria:
        historia.append(_paragrafo(
            f"Memória do ciclo {bloco['ciclo']}", estilos["subsecao"],
        ))
        linhas: list[list[Any]] = [[
            "Tipo", "Ord.", "Competência", "Índice", "Fator mensal",
            "Fator acumulado", "Variação final", "Método / fonte",
        ]]
        for reg in bloco.get("registros") or []:
            tipo = reg.get("tipo")
            if reg.get("valor_indice") is None:
                valor_indice = ""
            elif tipo == "INDICE":
                valor_indice = formatar_fator(reg.get("valor_indice"), 4)
            else:
                valor_indice = formatar_percentual(reg.get("valor_indice"))
            competencia = reg.get("competencia")
            if competencia == NAO_INFORMADO and tipo == "RESULTADO":
                competencia = ""
            linhas.append([
                tipo,
                "" if reg.get("ordem") is None else str(int(reg["ordem"])),
                competencia,
                valor_indice,
                formatar_fator(reg.get("fator_mensal"))
                if reg.get("fator_mensal") is not None else "",
                formatar_fator(reg.get("fator_acumulado"))
                if reg.get("fator_acumulado") is not None else "",
                formatar_percentual(reg.get("variacao_final"))
                if reg.get("variacao_final") is not None else "",
                reg.get("metodo_fonte") or "",
            ])
        historia.append(_tabela(
            linhas,
            [largura * 0.13, largura * 0.06, largura * 0.13, largura * 0.11,
             largura * 0.13, largura * 0.14, largura * 0.13, largura * 0.17],
            estilos, alinhamentos_direita={3, 4, 5, 6},
        ))


def _bloco_aditivos(historia, dados, estilos) -> None:
    aditivos = dados.get("aditivos") or {}
    historia.append(_paragrafo(
        "7. Alterações contratuais consideradas", estilos["secao"]
    ))
    itens = aditivos.get("itens") or []
    if not itens:
        historia.append(_paragrafo(
            f"{NAO_APLICAVEL} — nenhum aditivo computável no cálculo "
            "financeiro foi localizado no XLS processado.",
            estilos["normal"],
        ))
        return
    largura = _largura_util()
    linhas = [["Alteração", "Ciclo", "Valor atualizado", "Data da alteração"]]
    for a in itens:
        linhas.append([
            a.get("rotulo_documental"), a.get("ciclo"),
            formatar_moeda(a.get("valor_atualizado")),
            a.get("data_alteracao"),
        ])
    historia.append(_tabela(
        linhas,
        [largura * 0.40, largura * 0.12, largura * 0.24, largura * 0.24],
        estilos, alinhamentos_direita={2},
    ))


def _bloco_observacao_reajuste_negativo(historia, dados, estilos) -> None:
    observacoes = (
        (dados.get("observacoes") or {}).get("reajuste_negativo") or []
    )
    for texto in observacoes:
        historia.append(_paragrafo(texto, estilos["normal"]))


def _bloco_observacoes(historia, dados, estilos) -> None:
    obs = dados.get("observacoes") or {}
    historia.append(_paragrafo("8. Observações de consistência", estilos["secao"]))
    historia.append(_paragrafo(
        "Grau de confiabilidade das evidências: "
        f"{_texto_ou_nao_informado(obs.get('grau_confiabilidade'))}.",
        estilos["normal"],
    ))
    blocos = (
        ("Pendências bloqueantes", obs.get("bloqueantes") or []),
        ("Advertências", obs.get("advertencias") or []),
        ("Ressalvas", obs.get("ressalvas") or []),
        ("Limitações de evidência", obs.get("limitacoes_evidencias") or []),
    )
    algum = False
    for titulo, itens in blocos:
        if not itens:
            continue
        algum = True
        historia.append(_paragrafo(titulo, estilos["subsecao"]))
        for item in itens:
            historia.append(_paragrafo(f"• {item}", estilos["normal"]))
    if not algum:
        historia.append(_paragrafo(
            "Nenhuma pendência, advertência ou ressalva registrada.",
            estilos["normal"],
        ))


def _paragrafo(texto: Any, estilo) -> Any:
    from reportlab.platypus import Paragraph
    return Paragraph(_escapar(texto), estilo)


def _escapar(texto: Any) -> str:
    return (
        str("" if texto is None else texto)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


def gerar_sumario_executivo(
    leitura_ou_objeto: dict[str, Any] | None,
    identificacao: dict[str, Any] | None = None,
    memoria_calculo: dict[str, Any] | None = None,
) -> bytes:
    """Atalho: monta os dados canonicos e devolve o PDF em bytes."""
    dados = montar_dados_sumario_executivo(
        leitura_ou_objeto, identificacao=identificacao,
        memoria_calculo=memoria_calculo,
    )
    return gerar_sumario_executivo_pdf(dados)
