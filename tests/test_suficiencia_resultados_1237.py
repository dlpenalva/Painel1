"""Cl8us 12.37 — R8 (potencial positivo × líquido técnico), R9 (zero declarado,
ausência, contradição, indeterminação, não aplicável) e R11 (disponibilidade de
cada resultado × autorização para emitir documentos).
"""
from __future__ import annotations

import copy

from _capacidades_apuracao import (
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
