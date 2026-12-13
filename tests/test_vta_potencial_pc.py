"""VTA-POT-1 — o retroativo POTENCIAL compoe o VTA no metodo PC.

Regra prudencial (somente Pedidos de Compra):

    VTA = execucao considerada (base + retroativo reconhecido)
        + remanescente atualizado do ciclo vigente
        + retroativo POTENCIAL dos MESMOS PCs

A parcela potencial e incorporada UMA UNICA VEZ e permanece identificada como
POTENCIAL. Financeiro e Itens Consumidos ficam inalterados.

Prova aritmetica que sustenta a ausencia de dupla contagem: em ``itens_PC``,
``H`` (RETROATIVO_RECONHECIDO_A_PAGAR) e ``J`` (DELTA_POTENCIAL) sao mutuamente
exclusivos por construcao — ``H`` so e diferente de zero quando ``G="Sim"`` e
``J`` so quando ``G<>"Sim"``. Logo, para cada PC:

    valor_pc + reconhecido + potencial = VALOR_ATUALIZADO do PC

Os cenarios abaixo sao os seis exigidos pela tarefa, sem excedentes.
"""
from __future__ import annotations

import _motor_composicao_vta as C
from _resultado_consolidado import montar_resultado_consolidado

# Base itemizada minima (2 itens) — o suficiente para o remanescente do ciclo
# vigente existir sem depender do caso real do usuario.
_ITENS = [
    (1, 100.0, 110.0, 10, 6, 4),   # (item, VU_C0, VU_C2, qtd_C0, qtd_C1, qtd_C2)
    (2, 200.0, 220.0, 5, 3, 1),
]

REMANESCENTE_C2 = round(110.0 * 4 + 220.0 * 1, 2)   # 660,00


def _leitura(pcs, *, modo="pc", vigente="C2"):
    posicao = [{
        "ITEM": item, "VU_ORIGINAL": vu0,
        "QTD_REM_AJUSTADA_C0": q0, "QTD_REM_AJUSTADA_C1": q1,
        "QTD_REM_AJUSTADA_C2": q2, "QTD_REM_AJUSTADA_C3": 0,
        "QTD_REM_AJUSTADA_C4": 0,
    } for (item, vu0, vu2, q0, q1, q2) in _ITENS]
    historico = [{
        "item": item,
        "vu_ciclos": {"VU_C0": vu0, "VU_C1": vu0, "VU_C2": vu2,
                      "VU_C3": vu2, "VU_C4": vu2},
    } for (item, vu0, vu2, q0, q1, q2) in _ITENS]
    return {
        "controle": {"modo": modo, "ciclo_vigente": vigente},
        "parametros_v10": {"por_ciclo": {}},
        "posicao_contratual": {"itens": posicao},
        "historico_vu": {"itens": historico},
        "itens_pc_v10": {"itens": list(pcs)},
    }


def _pc(ciclo, base, *, reconhecido=0.0, potencial=0.0, dentro_do_corte=True,
        entra="Sim"):
    """Um PC ja normalizado pelo leitor.

    ``valor_historico_considerado`` = base + reconhecido e exatamente o que o
    leitor grava (``itens_PC!U``); ``delta_potencial`` e ``itens_PC!J``.
    """
    return {
        "ciclo": ciclo,
        "valor_pc": base,
        "valor_atualizado": round(base + reconhecido + potencial, 2),
        "valor_historico_considerado": round(base + reconhecido, 2),
        "retroativo_reconhecido_a_pagar": reconhecido,
        "delta_potencial": potencial,
        "dentro_do_corte": dentro_do_corte,
        "entra_no_calculo": entra,
    }


def _soma_linhas(comp):
    return round(sum(l["valor_atualizado"] for l in comp["linhas"]), 2)


# --------------------------------------------------------------------------
# ASSERTIVA MATEMATICA OBRIGATORIA (secao 19) — vale para TODO cenario PC.
# --------------------------------------------------------------------------
def _provar_composicao(comp):
    """O VTA exibido e a soma das parcelas exibidas, sem sobreposicao."""
    assert comp["vta_composicao"] == _soma_linhas(comp), (
        "VTA divergiu da soma das parcelas exibidas"
    )
    assert comp["vta_composicao"] == round(
        comp["vta_sem_potencial"] + comp["retroativo_potencial_vta"], 2
    ), "vta_total != vta_sem_potencial + retroativo_potencial_vta"
    # Trava contra base + potencial + potencial: a parcela potencial aparece
    # em UMA unica linha, e nenhuma linha de execucao/saldo a carrega junto.
    potenciais = [l for l in comp["linhas"] if l.get("natureza") == "POTENCIAL"]
    assert len(potenciais) <= 1, "parcela potencial duplicada na composicao"
    if potenciais:
        assert potenciais[0]["valor_atualizado"] == comp["retroativo_potencial_vta"]
        assert potenciais[0]["tipo"] == "potencial"
    outras = [l for l in comp["linhas"] if l.get("natureza") != "POTENCIAL"]
    assert round(sum(l["valor_atualizado"] for l in outras), 2) == (
        comp["vta_sem_potencial"]
    ), "o potencial vazou para dentro de uma parcela economica"


# ============================ CENARIO 1 ====================================
# PC com potencial = 0 -> novo VTA identico ao VTA anterior.
def test_cenario1_sem_potencial_preserva_vta_anterior():
    pcs = [
        _pc("C0", 1000.0),
        _pc("C1", 500.0, reconhecido=50.0),
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    assert comp["disponivel"] is True
    esperado = round(1000.0 + 550.0 + REMANESCENTE_C2, 2)
    assert comp["retroativo_potencial_vta"] == 0.0
    assert comp["tem_parcela_potencial"] is False
    assert comp["vta_sem_potencial"] == esperado
    assert comp["vta_composicao"] == esperado          # == comportamento main
    assert not [l for l in comp["linhas"] if l.get("natureza") == "POTENCIAL"]
    _provar_composicao(comp)


# ============================ CENARIO 2 ====================================
# PC com potencial > 0 -> o VTA reflete EXATAMENTE uma parcela potencial.
def test_cenario2_potencial_entra_uma_unica_vez():
    pcs = [
        _pc("C0", 1000.0),
        _pc("C1", 500.0, potencial=30.0),
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    sem_potencial = round(1000.0 + 500.0 + REMANESCENTE_C2, 2)
    assert comp["vta_sem_potencial"] == sem_potencial
    assert comp["retroativo_potencial_vta"] == 30.0
    assert comp["tem_parcela_potencial"] is True
    assert comp["vta_composicao"] == round(sem_potencial + 30.0, 2)
    # A base do PC nao pago entra pelo valor original: o potencial NAO esta
    # embutido nela (senao a soma daria 30,00 a mais).
    execucao_c1 = next(l for l in comp["linhas"] if l["ciclo"] == "C1")
    assert execucao_c1["valor_atualizado"] == 500.0
    _provar_composicao(comp)


def test_cenario2_potencial_por_ciclo_identificado():
    pcs = [_pc("C1", 500.0, potencial=30.0), _pc("C0", 1000.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    assert comp["potencial_por_ciclo"] == [{"ciclo": "C1", "valor": 30.0}]
    linha = next(l for l in comp["linhas"] if l.get("natureza") == "POTENCIAL")
    assert "POTENCIAL" in linha["descricao"]
    assert "criterio prudencial" in linha["observacao"]
    assert "nao representa" in linha["observacao"]


# ============================ CENARIO 3 ====================================
# Reconhecido > 0 E potencial > 0 -> ambos aparecem separados, sem sobreposicao.
def test_cenario3_reconhecido_e_potencial_separados():
    pcs = [
        _pc("C0", 1000.0),
        _pc("C1", 500.0, reconhecido=50.0),   # PC pago
        _pc("C1", 400.0, potencial=40.0),     # PC em analise
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    # Execucao de C1 = 500 + 50 (reconhecido) + 400 (base do nao pago) = 950.
    execucao_c1 = next(l for l in comp["linhas"] if l["ciclo"] == "C1")
    assert execucao_c1["valor_atualizado"] == 950.0
    assert comp["retroativo_potencial_vta"] == 40.0
    sem_potencial = round(1000.0 + 950.0 + REMANESCENTE_C2, 2)
    assert comp["vta_sem_potencial"] == sem_potencial
    assert comp["vta_composicao"] == round(sem_potencial + 40.0, 2)
    _provar_composicao(comp)


def test_cenario3_soma_das_partes_fecha_com_valor_atualizado_dos_pcs():
    """base + reconhecido + potencial == VALOR_ATUALIZADO, uma unica vez."""
    pcs = [
        _pc("C0", 1000.0),
        _pc("C1", 500.0, reconhecido=50.0),
        _pc("C1", 400.0, potencial=40.0),
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    elegiveis = [p for p in pcs if p["ciclo"] in ("C0", "C1")]
    assert comp["total_execucao_atualizada"] + comp["retroativo_potencial_vta"] == (
        round(sum(p["valor_atualizado"] for p in elegiveis), 2)
    )


# ============================ CENARIO 4 ====================================
# PC posterior ao corte / nao elegivel -> nao entra no potencial do VTA.
def test_cenario4_pc_posterior_ao_corte_fora_do_potencial():
    pcs = [
        _pc("C0", 1000.0),
        _pc("C1", 500.0, potencial=30.0),
        _pc("C1", 999.0, potencial=99.0, dentro_do_corte=False),
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    assert comp["retroativo_potencial_vta"] == 30.0          # 99,00 fora
    assert comp["vta_sem_potencial"] == round(1000.0 + 500.0 + REMANESCENTE_C2, 2)
    _provar_composicao(comp)


def test_cenario4_pc_do_ciclo_vigente_integra_o_potencial():
    """RP-1 (12.36): o potencial do PC do ciclo vigente integra o VTA UMA vez
    (ja contemplado na abertura atualizada). Nome original mantido: o gate
    diferencial trata id ausente como teste removido.

    Antes (PC-VTA-POT-TOTAL-1) este teste exigia VTA = 1.000 + 660 + 70. O
    ciclo vigente (C2), porém, entra pela abertura valorizada ao VU de C2
    (4 x 110,00 + 1 x 220,00 = 660,00): todo consumo de C2, inclusive o do PC
    de C2, já está nesse valor COM o reajuste. Somar os 70,00 do potencial
    contava o reajuste de C2 duas vezes. Demonstração: o PC (base 700,00,
    potencial 70,00) vale 770,00 atualizado — e esse consumo sai da abertura
    atualizada de C2; a base NÃO entra na execução (regra pétrea do mesmo
    corte) e o potencial NÃO entra na linha adicional.

    O potencial continua apurado, identificado por ciclo e publicado como
    "já contemplado" — nunca some (RP-1).
    """
    pcs = [
        _pc("C0", 1000.0),
        _pc("C2", 700.0, potencial=70.0),   # C2 e o ciclo vigente
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    assert comp["retroativo_potencial_apurado"] == 70.0
    assert comp["retroativo_potencial_positivo_apurado"] == 70.0
    assert comp["retroativo_potencial_contemplado"] == 70.0
    assert comp["tem_potencial_contemplado"] is True
    assert comp["retroativo_potencial_vta"] == 0.0          # nada adicional
    assert comp["tem_parcela_potencial"] is False
    assert comp["potencial_por_ciclo"] == [{"ciclo": "C2", "valor": 70.0}]
    # a base de 700,00 NAO entrou na execucao e o potencial nao foi somado:
    assert comp["vta_sem_potencial"] == round(1000.0 + REMANESCENTE_C2, 2)
    assert comp["vta_composicao"] == round(1000.0 + REMANESCENTE_C2, 2)
    assert any("nao e somado de novo" in a for a in comp["alertas"])
    _provar_composicao(comp)


def test_cenario4_pc_excluido_do_calculo_fora_do_potencial():
    pcs = [
        _pc("C0", 1000.0),
        _pc("C1", 500.0, potencial=30.0),
        _pc("C1", 800.0, potencial=80.0, entra="Nao"),
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    assert comp["retroativo_potencial_vta"] == 30.0
    _provar_composicao(comp)


# ================= CENARIOS 5 e 6 — CONTROLES DE REGRESSAO =================
# Financeiro e Itens Consumidos: VTA identico a main, sem linha POTENCIAL.
def _leitura_outro_metodo(modo):
    return {
        "controle": {"modo": modo, "ciclo_vigente": "C2"},
        "parametros_v10": {"por_ciclo": {"C1": {"fator_acumulado": 1.1}}},
        "reconciliacao": {"registros": [{
            "ciclo": "C1", "valor_computado": 1000.0, "fonte_principal": "financeiro",
            "status_reconciliacao": "OK",
        }]},
        "potencial_futuro": {
            "saldo_remanescente_base": 500.0,
            "fator_vigente": 1.1,
            "valor_atualizado_vigente": 550.0,
            "ciclo_vigente": "C2",
        },
    }


def test_cenario5_financeiro_sem_parcela_potencial():
    comp = C.montar_composicao_vta(_leitura_outro_metodo("principal"))
    assert comp.get("metodo") == "financeiro"
    assert "retroativo_potencial_vta" not in comp
    assert not [l for l in comp.get("linhas") or []
                if l.get("natureza") == "POTENCIAL"]


def test_cenario6_consumidos_sem_parcela_potencial():
    comp = C.montar_composicao_vta(_leitura_outro_metodo("d"))
    assert "retroativo_potencial_vta" not in comp
    assert not [l for l in comp.get("linhas") or []
                if l.get("natureza") == "POTENCIAL"]
    # O caminho generico segue somando execucao + saldo, sem terceira parcela.
    assert comp["vta_composicao"] == _soma_linhas(comp)


# ================ FONTE UNICA DE VERDADE PARA OS CONSUMIDORES ==============
def _resultado(comp, *, modo="pc"):
    return {
        "controle": {"modo": modo, "ciclo_vigente": "C2"},
        "composicao_vta": comp,
        "valor_atualizado_contrato": comp.get("vta_composicao"),
        "totais_canonicos_pc": {"ate_o_corte": {
            "quantidade": 2, "retroativo": 50.0, "delta_potencial": 30.0,
            "valor_atualizado_em_analise": 530.0,
        }},
    }


def test_consolidado_publica_os_tres_conceitos_verificaveis():
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, potencial=30.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    consolidado = montar_resultado_consolidado(_resultado(comp), {})
    assert consolidado["tem_parcela_potencial"] is True
    assert consolidado["retroativo_potencial_vta"] == comp["retroativo_potencial_vta"]
    assert consolidado["vta_sem_potencial"] == comp["vta_sem_potencial"]
    assert consolidado["vta"] == round(
        consolidado["vta_sem_potencial"] + consolidado["retroativo_potencial_vta"], 2
    )
    frase = consolidado["frase_parcela_potencial"]
    assert "critério prudencial" in frase
    assert "não representa" in frase
    assert "retroativo reconhecido a pagar" in frase


def test_consolidado_nao_confunde_reconhecido_com_potencial():
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, potencial=30.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    consolidado = montar_resultado_consolidado(_resultado(comp), {})
    assert consolidado["retroativo_reconhecido"] == 50.0
    assert consolidado["retroativo_potencial_vta"] == 30.0
    assert consolidado["retroativo_reconhecido"] != consolidado["retroativo_potencial_vta"]


def test_consolidado_fora_do_metodo_pc_nao_publica_parcela_potencial():
    comp = C.montar_composicao_vta(_leitura_outro_metodo("principal"))
    consolidado = montar_resultado_consolidado(_resultado(comp, modo="principal"), {})
    assert consolidado["tem_parcela_potencial"] is False
    assert consolidado["retroativo_potencial_vta"] is None
    assert consolidado["vta_sem_potencial"] is None
    assert consolidado["frase_parcela_potencial"] == ""


# ============ DOCUMENTOS — QUADRO DO VTA COM A PARCELA POTENCIAL ============
# Deterministico: exercita a camada de apresentacao com o payload canonico ja
# pronto, sem depender do selo do XLS (RESULTADOS!H8), cuja indisponibilidade
# sem a posicao fisica e dívida PRE-EXISTENTE, alheia ao VTA-POT-1.
def _comp_pc_com_potencial():
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, reconhecido=50.0),
           _pc("C1", 400.0, potencial=40.0)]
    return C.montar_composicao_vta(_leitura(pcs))


def test_sumario_expoe_componente_potencial_e_fecha_com_o_vta():
    from _sumario_executivo import _montar_composicao_vta

    comp = _comp_pc_com_potencial()
    quadro = _montar_composicao_vta(
        {"composicao_vta": comp}, {"vta": comp["vta_composicao"]}
    )
    assert quadro["exibivel"] is True
    assert quadro["total"] == comp["vta_composicao"]
    assert quadro["retroativo_potencial"] == comp["retroativo_potencial_vta"]
    assert quadro["sem_potencial"] == comp["vta_sem_potencial"]
    assert quadro["tem_parcela_potencial"] is True
    potenciais = [c for c in quadro["componentes"] if c["potencial"]]
    assert len(potenciais) == 1
    assert potenciais[0]["valor"] == comp["retroativo_potencial_vta"]
    # A soma dos componentes fecha ao centavo com o VTA exibido.
    assert round(sum(c["valor"] for c in quadro["componentes"]), 2) == quadro["total"]


def test_apostila_e_saneador_quebram_o_vta_em_tres_parcelas():
    from _templates_documentos import (
        ROTULO_PARCELA_POTENCIAL, _composicao_didatica_vta,
        _texto_parcela_potencial,
    )

    comp = _comp_pc_com_potencial()
    dados = {
        "vta": comp["vta_composicao"],
        "vta_execucao_atualizada": comp["total_execucao_atualizada"],
        "vta_saldo_remanescente_atualizado": (
            comp["saldo_remanescente"]["valor_atualizado"]
        ),
        "vta_retroativo_potencial": comp["retroativo_potencial_vta"],
        "vta_sem_potencial": comp["vta_sem_potencial"],
        "vta_tem_parcela_potencial": comp["tem_parcela_potencial"],
    }
    linhas = _composicao_didatica_vta(dados)
    rotulos = [d for d, _ in linhas]
    assert ROTULO_PARCELA_POTENCIAL in rotulos
    assert rotulos.index(ROTULO_PARCELA_POTENCIAL) == len(linhas) - 1
    assert round(sum(v for _, v in linhas), 2) == comp["vta_composicao"]
    valor_potencial = dict(linhas)[ROTULO_PARCELA_POTENCIAL]
    assert valor_potencial == comp["retroativo_potencial_vta"]

    frase = _texto_parcela_potencial(dados)
    assert "critério prudencial" in frase
    assert "não representa" in frase
    assert "retroativo reconhecido a pagar" in frase


# ================= PISO PRUDENCIAL — POTENCIAL NEGATIVO ===================
# Decisao de negocio: potencial_incorporado_ao_vta = max(potencial_apurado, 0).
# A regra e prudencial "para cima"; uma parcela ainda POTENCIAL nao pode
# REDUZIR o VTA antes de ser reconhecida. O apurado nao e escondido.
def test_piso_potencial_positivo_entra_integralmente():
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, potencial=40.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    base = round(1000.0 + 500.0 + REMANESCENTE_C2, 2)
    assert comp["retroativo_potencial_apurado"] == 40.0
    assert comp["retroativo_potencial_vta"] == 40.0
    assert comp["vta_composicao"] == round(base + 40.0, 2)
    _provar_composicao(comp)


def test_piso_potencial_zero_nao_altera_o_vta():
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    base = round(1000.0 + 500.0 + REMANESCENTE_C2, 2)
    assert comp["retroativo_potencial_apurado"] == 0.0
    assert comp["retroativo_potencial_vta"] == 0.0
    assert comp["tem_potencial_apurado"] is False
    assert comp["vta_composicao"] == base
    _provar_composicao(comp)


def test_piso_potencial_negativo_nao_reduz_o_vta_e_permanece_visivel():
    """-40 apurado -> 0,00 no VTA; o VTA fica igual ao de potencial zero."""
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, potencial=-40.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    base = round(1000.0 + 500.0 + REMANESCENTE_C2, 2)
    # 1. o apurado permanece visivel, com o sinal original
    assert comp["retroativo_potencial_apurado"] == -40.0
    assert comp["tem_potencial_apurado"] is True
    assert comp["potencial_por_ciclo"] == [{"ciclo": "C1", "valor": -40.0}]
    # 2. o que entra no VTA e zero
    assert comp["retroativo_potencial_vta"] == 0.0
    assert comp["tem_parcela_potencial"] is False
    # 3. o VTA NAO e reduzido: base, nunca base - 40
    assert comp["vta_composicao"] == base
    assert comp["vta_composicao"] != round(base - 40.0, 2)
    assert comp["vta_sem_potencial"] == base
    # 4. nenhuma linha aditiva negativa no quadro de composicao
    assert not [l for l in comp["linhas"] if l.get("natureza") == "POTENCIAL"]
    _provar_composicao(comp)
    # 5. o fato e dito em alerta, nao escondido
    assert any("nao reduz o VTA" in a for a in comp["alertas"])
    assert comp["retroativo_potencial_negativo"] == -40.0


def test_piso_potencial_negativo_no_consolidado_e_informativo():
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, potencial=-40.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    resultado = _resultado(comp)
    resultado["totais_canonicos_pc"]["ate_o_corte"]["delta_potencial"] = -40.0
    consolidado = montar_resultado_consolidado(resultado, {})
    assert consolidado["retroativo_potencial_apurado"] == -40.0
    assert consolidado["retroativo_potencial_vta"] == 0.0
    assert consolidado["tem_parcela_potencial"] is False
    assert consolidado["potencial_negativo_nao_incorporado"] is True
    frase = consolidado["frase_parcela_potencial"]
    assert "Parcela potencial apurada" in frase
    assert "não reduzem o VTA" in frase
    # a ressalva nao pode afirmar que o valor integra o VTA
    assert not any("integra o VTA" in r for r in consolidado["ressalvas"])
    assert any("não reduz o VTA" in r for r in consolidado["ressalvas"])


def test_piso_nao_altera_retroativo_reconhecido_negativo():
    """Reconhecido negativo segue exatamente como na main: entra no VTA."""
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, reconhecido=-50.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    execucao_c1 = next(l for l in comp["linhas"] if l["ciclo"] == "C1")
    assert execucao_c1["valor_atualizado"] == 450.0      # 500 + (-50)
    assert comp["retroativo_potencial_apurado"] == 0.0
    assert comp["vta_composicao"] == round(1000.0 + 450.0 + REMANESCENTE_C2, 2)
    _provar_composicao(comp)


# ====== HOTFIX: a nota do card do potencial acompanha o SINAL ==============
# O card "Retroativo potencial — em análise" continua exibindo o valor com o
# sinal original. O que nao pode e a NOTA afirmar que um potencial negativo
# "integra o VTA": com o piso prudencial ele nao integra nem reduz.
def _fonte_pagina() -> str:
    from pathlib import Path
    return (
        Path(__file__).resolve().parents[1] / "pages" / "03_Valor_Global.py"
    ).read_text(encoding="utf-8")


def _nota_potencial():
    """Extrai `_nota_potencial` do fonte da pagina e a executa isolada.

    A funcao so consulta o dicionario do consolidado, entao roda fora do
    Streamlit — o teste passa a exercitar o COMPORTAMENTO, e nao a redacao
    de um ternario inline.
    """
    fonte = _fonte_pagina()
    inicio = fonte.index("def _nota_potencial(")
    fim = fonte.index(chr(10) + "def ", inicio + 1)
    espaco: dict = {}
    exec(compile(fonte[inicio:fim], "<pagina>", "exec"), espaco)
    return espaco["_nota_potencial"]


def test_nota_do_card_positivo_preserva_a_redacao_atual():
    nota = _nota_potencial()({"tem_parcela_potencial": True})
    assert "Integra o VTA por critério prudencial" in nota
    assert "retroativo reconhecido a pagar" in nota


def test_nota_do_card_negativo_nao_afirma_que_integra_o_vta():
    nota = _nota_potencial()({"potencial_negativo_nao_incorporado": True})
    assert "Integra o VTA" not in nota
    assert "não reduz nem integra o VTA" in nota


def test_nota_do_card_misto_diz_as_duas_coisas():
    """PC-VTA-POT-TOTAL-1: incorporado e negativo coexistem no caso misto."""
    nota = _nota_potencial()({
        "tem_parcela_potencial": True,
        "potencial_negativo_nao_incorporado": True,
    })
    assert "A parcela positiva integra o VTA" in nota
    assert "não reduz o VTA e não compensa a positiva" in nota


def test_flag_do_sinal_chega_ao_consolidado_nos_dois_casos():
    """A nota depende da flag; a flag depende do sinal do potencial apurado."""
    for potencial, esperado in ((40.0, False), (-40.0, True)):
        pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, potencial=potencial)]
        comp = C.montar_composicao_vta(_leitura(pcs))
        resultado = _resultado(comp)
        resultado["totais_canonicos_pc"]["ate_o_corte"]["delta_potencial"] = potencial
        consolidado = montar_resultado_consolidado(resultado, {})
        assert consolidado["potencial_negativo_nao_incorporado"] is esperado
        # o valor exibido no card conserva o sinal original nos dois casos
        assert consolidado["retroativo_potencial"] == potencial


def test_piso_nao_vaza_para_financeiro_nem_consumidos():
    for modo in ("principal", "d"):
        comp = C.montar_composicao_vta(_leitura_outro_metodo(modo))
        assert "retroativo_potencial_apurado" not in comp
        assert "retroativo_potencial_vta" not in comp
        # Financeiro sem base completa nesta fixture fica fail-closed (VTA
        # None); quando ha VTA, ele continua sendo a soma das parcelas.
        if comp.get("vta_composicao") is not None:
            assert comp["vta_composicao"] == _soma_linhas(comp)


def test_documentos_sem_potencial_mantem_duas_parcelas():
    from _templates_documentos import _composicao_didatica_vta

    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, reconhecido=50.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    linhas = _composicao_didatica_vta({
        "vta": comp["vta_composicao"],
        "vta_execucao_atualizada": comp["total_execucao_atualizada"],
        "vta_saldo_remanescente_atualizado": (
            comp["saldo_remanescente"]["valor_atualizado"]
        ),
        "vta_retroativo_potencial": comp["retroativo_potencial_vta"],
        "vta_tem_parcela_potencial": comp["tem_parcela_potencial"],
    })
    assert len(linhas) == 2                      # == comportamento main
    assert round(sum(v for _, v in linhas), 2) == comp["vta_composicao"]


# ==================== PC-VTA-POT-TOTAL-1 — REGRA PATRIA =====================
# Os tres cenarios focais exigidos pela tarefa. Nada alem deles.
# ---------------------------------------------------------------------------
def test_regra_patria_cenario_a_todo_potencial_positivo_integra_o_vta():
    """CENARIO A — TODO o potencial positivo integra o VTA, uma única vez.

    Inclusive o do ciclo VIGENTE, que a regra mais antiga ignorava. RP-1
    (12.36): o do ciclo vigente (90,00) já está DENTRO do VTA pela abertura de
    C2 valorizada ao VU atualizado — é "já contemplado"; o do ciclo encerrado
    (30,00) não está em parcela nenhuma e é a parcela ADICIONAL. Antes a
    expectativa era 120,00 adicionais, o que contava os 90,00 duas vezes.
    """
    pcs = [
        _pc("C0", 1000.0),
        _pc("C1", 500.0, potencial=30.0),    # ciclo encerrado
        _pc("C2", 700.0, potencial=90.0),    # ciclo VIGENTE (na abertura de C2)
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    sem_potencial = round(1000.0 + 500.0 + REMANESCENTE_C2, 2)
    assert comp["vta_sem_potencial"] == sem_potencial
    assert comp["retroativo_potencial_apurado"] == 120.0          # 30 + 90, visivel
    assert comp["retroativo_potencial_positivo_apurado"] == 120.0
    assert comp["retroativo_potencial_contemplado"] == 90.0       # C2 vigente
    assert comp["retroativo_potencial_vta"] == 30.0               # C1 adicional
    assert comp["vta_composicao"] == round(sem_potencial + 30.0, 2)
    _provar_composicao(comp)


def test_regra_patria_cenario_b_potencial_negativo_visivel_e_nao_reduz():
    """CENARIO B — negativo permanece visivel; incorporado = 0; VTA nao cai."""
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, potencial=-40.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    base = round(1000.0 + 500.0 + REMANESCENTE_C2, 2)
    assert comp["retroativo_potencial_apurado"] == -40.0      # visivel
    assert comp["retroativo_potencial_negativo"] == -40.0
    assert comp["retroativo_potencial_vta"] == 0.0            # incorporado
    assert comp["vta_composicao"] == base                     # nao diminui
    _provar_composicao(comp)


def test_regra_patria_cenario_c_misto_negativo_nao_compensa_positivo():
    """CENARIO C — +100 e -40 no MESMO ciclo: incorporado = +100, nao +60."""
    pcs = [
        _pc("C0", 1000.0),
        _pc("C1", 500.0, potencial=100.0),
        _pc("C1", 300.0, potencial=-40.0),
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    sem_potencial = round(1000.0 + 500.0 + 300.0 + REMANESCENTE_C2, 2)
    assert comp["retroativo_potencial_vta"] == 100.0          # NAO 60,00
    assert comp["retroativo_potencial_apurado"] == 60.0       # liquido visivel
    assert comp["retroativo_potencial_negativo"] == -40.0
    assert comp["vta_sem_potencial"] == sem_potencial
    assert comp["vta_composicao"] == round(sem_potencial + 100.0, 2)
    _provar_composicao(comp)


def test_regra_patria_cenario_c_consolidado_publica_as_duas_medidas():
    """O consolidado (fonte da web e dos documentos) nao recalcula nada."""
    pcs = [
        _pc("C0", 1000.0),
        _pc("C1", 500.0, potencial=100.0),
        _pc("C1", 300.0, potencial=-40.0),
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    resultado = _resultado(comp)
    resultado["totais_canonicos_pc"]["ate_o_corte"]["delta_potencial"] = 60.0
    consolidado = montar_resultado_consolidado(resultado, {})
    assert consolidado["retroativo_potencial_vta"] == 100.0
    assert consolidado["retroativo_potencial_apurado"] == 60.0
    assert consolidado["retroativo_potencial_negativo"] == -40.0
    assert consolidado["tem_parcela_potencial"] is True
    assert consolidado["potencial_negativo_nao_incorporado"] is True
    assert consolidado["vta"] == round(
        consolidado["vta_sem_potencial"] + consolidado["retroativo_potencial_vta"], 2
    )
    frase = consolidado["frase_parcela_potencial"]
    assert "critério prudencial" in frase
    assert "não reduz o VTA nem compensa parcela potencial positiva" in frase


# --------- AUSENCIA DE DUPLA CONTAGEM (secao 16) -----------------------------
def test_regra_patria_potencial_entra_exatamente_uma_vez():
    """VTA_TOTAL = VTA_SEM_POTENCIAL + POTENCIAL_POSITIVO_INCORPORADO.

    Nenhuma parcela economica carrega o potencial: a soma das linhas que NAO
    sao POTENCIAL fecha exatamente com vta_sem_potencial.
    """
    pcs = [
        _pc("C0", 1000.0, potencial=10.0),
        _pc("C1", 500.0, reconhecido=50.0),
        _pc("C1", 400.0, potencial=40.0),
        _pc("C2", 700.0, potencial=90.0),
        _pc("C1", 999.0, potencial=99.0, dentro_do_corte=False),
        _pc("C1", 800.0, potencial=80.0, entra="Nao"),
    ]
    comp = C.montar_composicao_vta(_leitura(pcs))
    # Apurado positivo: 10 (C0) + 40 (C1) + 90 (C2 vigente); 99 fora do corte e
    # 80 excluido ficam fora. RP-1: os 90 do vigente ja estao na abertura de C2
    # valorizada ao VU atualizado; a parcela ADICIONAL e 10 + 40 = 50 (antes a
    # expectativa era 140, que contava os 90 duas vezes).
    assert comp["retroativo_potencial_positivo_apurado"] == 140.0
    assert comp["retroativo_potencial_contemplado"] == 90.0
    assert comp["retroativo_potencial_vta"] == 50.0
    linhas_potencial = [l for l in comp["linhas"] if l.get("natureza") == "POTENCIAL"]
    assert len(linhas_potencial) == 1
    assert linhas_potencial[0]["valor_atualizado"] == 50.0
    assert comp["vta_composicao"] == round(comp["vta_sem_potencial"] + 50.0, 2)
    _provar_composicao(comp)
