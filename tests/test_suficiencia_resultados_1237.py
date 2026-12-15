"""Cl8us 12.37 — R8 (potencial positivo × líquido técnico), R9 (zero declarado,
ausência, contradição, indeterminação, não aplicável) e R11 (disponibilidade de
cada resultado × autorização para emitir documentos).
"""
from __future__ import annotations

import copy

import pandas as pd
import pytest

from _capacidades_apuracao import (
    MENSAGEM_SALDO_DIVERGENTE_XLS_PYTHON,
    SUFICIENCIA_AUSENTE, SUFICIENCIA_CONTRADITORIO, SUFICIENCIA_DISPONIVEL,
    SUFICIENCIA_NAO_APLICAVEL, SUFICIENCIA_ZERO_DECLARADO, avaliar_suficiencia_resultados,
)
from _coleta_reajuste_documentos import aplicar_bloqueio_documental


# ------------------------------------------------------------------ R8

def test_r8_caso_misto_separa_positivo_negativo_e_liquido():
    from _leitor_masterfile_v10 import _totais_canonicos_pc
    from _sumario_executivo import _potencial_positivo_pc_canonico
    from _templates_documentos import _potencial_partes
    itens = [{"valor_pc": 1000.0, "delta_potencial": 100.0, "ciclo": "C1"},
             {"valor_pc": 500.0, "delta_potencial": -40.0, "ciclo": "C1"}]
    totais = _totais_canonicos_pc(itens)
    bloco = totais["ate_o_corte"]
    assert round(bloco["delta_potencial"], 2) == 60.0            # líquido técnico
    assert round(bloco["delta_potencial_positivo"], 2) == 100.0  # apresentado
    assert round(bloco["delta_potencial_negativo"], 2) == -40.0  # não confirmado
    assert _potencial_positivo_pc_canonico({"totais_canonicos_pc": totais}) == 100.0
    assert _potencial_partes({"potencial": 60.0, "potencial_negativo": -40.0}) == (100.0, -40.0, 60.0)
    # Payload anterior (sem a parcela negativa): um único sinal, nada é inventado.
    assert _potencial_partes({"potencial": -40.0}) == (0.0, -40.0, -40.0)


# ------------------------------------------------------------------ R9 / R11

def _resultado(retro=0.0, saldo=0.0, vta=1000.0, metodo="financeiro", zero_provado=True):
    return {
        "resultado_consolidado": {"metodo": {"codigo": metodo}, "retroativo_reconhecido": retro,
                                  "vta": vta, "medidas_potencial_aplicaveis": False},
        "politica_entrega_segura": {
            "indices": [{"ciclo": "C1", "completo": True, "indice_acumulado": 5.0}],
            "ciclos_apuracao": ["C1"],
            "retroativo": {"ciclos_execucao_zero": ["C1"] if zero_provado else [],
                           "ciclos_sem_evidencia": []},
        },
        "capacidades": {"calculos": {"valores_unitarios": {"disponivel": True}}},
        "remanescente_reajustado": saldo,
    }


def _estado(s, chave):
    return s["resultados"][chave]["estado"]


def test_r9_zero_declarado_compativel_e_valido():
    s = avaliar_suficiencia_resultados(_resultado())
    assert _estado(s, "retroativo") == SUFICIENCIA_ZERO_DECLARADO
    assert _estado(s, "saldo") == SUFICIENCIA_ZERO_DECLARADO
    assert _estado(s, "vta") == SUFICIENCIA_DISPONIVEL
    assert s["formalizacao_possivel"] is True and not s["bloqueados"]


def test_r9_ausencia_nao_vira_zero():
    s = avaliar_suficiencia_resultados(_resultado(retro=None, saldo=None))
    assert _estado(s, "retroativo") == SUFICIENCIA_AUSENTE
    assert _estado(s, "saldo") == SUFICIENCIA_AUSENTE
    assert s["resultados"]["retroativo"]["valor"] is None
    assert "retroativo" in s["indispensaveis_bloqueados"]


def test_r9_zero_contraditorio_continua_bloqueado():
    contradicao = {"mensagem": "Saldo zero contradiz os PCs posteriores.", "escopo": "resultado",
                   "afeta": ["vta", "saldo"], "categoria": "contraditorio"}
    s = avaliar_suficiencia_resultados(_resultado(), [contradicao])
    assert _estado(s, "saldo") == SUFICIENCIA_CONTRADITORIO
    assert _estado(s, "vta") == SUFICIENCIA_CONTRADITORIO
    assert _estado(s, "retroativo") == SUFICIENCIA_ZERO_DECLARADO  # não atingido
    assert s["formalizacao_possivel"] is False and s["algum_resultado_valido"] is True


def test_r9_nao_aplicavel_nao_bloqueia():
    s = avaliar_suficiencia_resultados(_resultado(metodo="consumidos"))
    assert _estado(s, "retroativo") == SUFICIENCIA_NAO_APLICAVEL
    assert "retroativo" not in s["indispensaveis_bloqueados"]


def test_r11_bloqueio_global_fecha_todos_os_resultados():
    global_ = {"mensagem": "Coleta legada.", "escopo": "global",
               "afeta": ["vta"], "categoria": "compatibilidade"}
    s = avaliar_suficiencia_resultados(_resultado(), [global_])
    assert s["bloqueio_global"] and not s["algum_resultado_valido"] and not s["formalizacao_possivel"]


_DOCS = {"sumario_executivo": {}, "despacho_saneador": {}, "termo_apostila": {},
         "minuta_apostila": {}, "adequacao_orcamentaria": {}}


def _capacidades():
    return {"documentos": {k: {"habilitado": True, "estado": "disponivel"} for k in _DOCS}}


def test_r11_bloqueio_por_resultado_libera_somente_documentos_parciais():
    motivo = "VTA não determinável: E3."
    vta_bloqueado = {"mensagem": motivo, "escopo": "resultado", "afeta": ["vta"],
                     "categoria": "indeterminavel"}
    s = avaliar_suficiencia_resultados(_resultado(), [vta_bloqueado])
    cap = aplicar_bloqueio_documental(copy.deepcopy(_capacidades()), [motivo],
                                      bloqueios_duros=[motivo], bloqueios_globais=[], suficiencia=s)
    docs = cap["documentos"]
    for parcial in ("sumario_executivo", "despacho_saneador"):
        assert docs[parcial]["habilitado"] and docs[parcial]["estado"] == "parcial"
        assert docs[parcial]["resultados_parciais"] is True
        assert "Valor Total Atualizado" in docs[parcial]["motivo"]
    for formalizador in ("termo_apostila", "minuta_apostila"):
        assert not docs[formalizador]["habilitado"] and docs[formalizador]["estado"] == "bloqueado"
    # Adequação depende do saldo elegível comprovado (zero comprovado), não do VTA.
    assert docs["adequacao_orcamentaria"]["habilitado"]


def test_r11_chamador_sem_escopo_mantem_comportamento_anterior():
    motivo = "Bloqueio duro."
    cap = aplicar_bloqueio_documental(copy.deepcopy(_capacidades()), [motivo],
                                      bloqueios_duros=[motivo])
    assert all(not d["habilitado"] for d in cap["documentos"].values())


def test_r11_textos_parciais_nao_concluem_aprovacao():
    from _sumario_executivo import TEXTO_RESULTADOS_PARCIAIS
    texto = TEXTO_RESULTADOS_PARCIAIS.lower()
    assert "não" in texto
    for conclusao in ("aprovado", "autorizo", "defiro"):
        assert conclusao not in texto


# ------------------------------------------- fechamento 12.37 — saldo publicado pela R11

def test_r11_motivo_pe_compromete_o_saldo():
    """O próprio PE declara que execução e saldo não puderam ser valorizados pelos preços
    vigentes no corte; o saldo exposto anteciparia o reajuste com efeito posterior
    (EPE_N_dois_pendentes_pc: 41.017,34 x oráculo 39.258,00)."""
    from _politica_entrega_segura import _classificar_motivo_auditoria
    from _travas_economicas_1233 import MOTIVO_PE
    escopo, afeta, _ = _classificar_motivo_auditoria(MOTIVO_PE)
    assert escopo == "resultado"
    assert "vta" in afeta and "saldo" in afeta
    assert "o saldo pelos preços vigentes no corte" in MOTIVO_PE


def _com_conciliacao(campo):
    r = _resultado(saldo=10729.34)
    r["reconciliacao_xls_python"] = {"divergencias_relevantes": [
        {"campo": campo, "xls": 8830.96, "python": 10729.34, "status": "DIVERGENCIA_RELEVANTE"}]}
    return r


@pytest.mark.parametrize("campo", ["REM_ATUALIZADO_OFICIAL", "REM_BASE_OFICIAL", "QTD_REM_OFICIAL"])
def test_r11_saldo_divergente_xls_python_nao_e_comprovado(campo):
    """E6N_AD_novo_itens_sem_posicao: Python 10.729,34 (abertura) x D35 8.830,96."""
    s = avaliar_suficiencia_resultados(_com_conciliacao(campo))
    assert _estado(s, "saldo") == SUFICIENCIA_CONTRADITORIO
    assert s["resultados"]["saldo"]["valor"] is None
    assert not s["resultados"]["adequacao"]["valido"]
    assert MENSAGEM_SALDO_DIVERGENTE_XLS_PYTHON in s["resultados"]["adequacao"]["motivos"]


def test_r11_divergencia_so_no_vta_preserva_o_saldo():
    s = avaliar_suficiencia_resultados(_com_conciliacao("VTA_FINAL"))
    assert _estado(s, "saldo") == SUFICIENCIA_DISPONIVEL
    assert s["resultados"]["saldo"]["valor"] == 10729.34
    assert s["resultados"]["adequacao"]["valido"]


def test_r11_adequacao_sem_saldo_comprovado_nao_tem_teto_e_exibe_o_motivo_do_saldo():
    from _adequacao_ui import saldo_elegivel_da_apuracao
    motivo = "VTA e retroativo não determináveis: E6."
    e6 = {"mensagem": motivo, "escopo": "resultado", "afeta": ["vta", "retroativo"],
          "categoria": "indeterminavel"}
    r = _com_conciliacao("REM_ATUALIZADO_OFICIAL")
    s = avaliar_suficiencia_resultados(r, [e6])
    cap = aplicar_bloqueio_documental(copy.deepcopy(_capacidades()), [motivo],
                                      bloqueios_duros=[motivo], bloqueios_globais=[], suficiencia=s)
    adequacao = cap["documentos"]["adequacao_orcamentaria"]
    assert not adequacao["habilitado"] and adequacao["estado"] == "bloqueado"
    assert MENSAGEM_SALDO_DIVERGENTE_XLS_PYTHON in adequacao["motivo"]
    # Página de Adequação: sem saldo comprovado, nenhum teto (nem a abertura de 9.959,12).
    r.update(suficiencia_resultados=s, remanescente_original=9959.12,
             df_remanescentes=pd.DataFrame([{"Ciclo": "C4"}]))
    info = saldo_elegivel_da_apuracao(r)
    assert info["valor"] is None and info["atualizado"] is None
    assert "não comprovado" in info["origem"]
    # Saldo comprovado: a regra 12.20 (preço original, posição) segue igual.
    r["suficiencia_resultados"] = avaliar_suficiencia_resultados(_resultado(saldo=10729.34))
    assert saldo_elegivel_da_apuracao(r)["valor"] == 9959.12


def test_teto_pc_incompleto_bloqueia_so_adequacao():
    r = _resultado(saldo=123.45, metodo="pc")
    r["teto_pc_corte"] = {"valor": None, "origem": "Pedido com data inválida."}
    matriz = avaliar_suficiencia_resultados(r)["resultados"]
    assert matriz["vta"]["valido"] and matriz["saldo"]["valido"]
    assert not matriz["adequacao"]["valido"]
    assert matriz["adequacao"]["motivos"] == ["Pedido com data inválida."]
