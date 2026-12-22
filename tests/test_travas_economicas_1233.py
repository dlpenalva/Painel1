"""Travas econômicas 12.33 (E1, E3, E4; A2, A4) — estrutura XLS e espelho Python.

O espelho Python é avaliado a partir das ENTRADAS da Coleta, sem depender do
cache; o cache BLOQUEADO também bloqueia (fail-closed). Cenários numéricos
completos ficam em test_economia_independente_libreoffice.py (opt-in).
"""
from __future__ import annotations

from _camada_1243 import controle_1242, sem_precisao
import io
from datetime import date

import pytest
from openpyxl import Workbook, load_workbook

import _travas_economicas_1233 as tv
from _coleta_oficial import obter_coleta_oficial_bytes


@pytest.fixture(scope="module")
def gerada():
    return load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))


# ------------------------------------------------------------ estrutura XLS
def test_travas_instaladas_e_b26_envolvido(gerada):
    m = gerada["MEMORIA_RESULTADOS"]
    assert m["BF1"].value == tv.MARCADOR
    for cel, f in tv._formulas().items():
        assert sem_precisao(controle_1242(m[cel].value)) == sem_precisao(f), cel
    assert m["B26"].value.startswith('=IF($BF$5="BLOQUEADO","",')
    assert m["E26"].value.startswith('=IF($BF$5="BLOQUEADO",')
    assert m.column_dimensions["BF"].hidden
    assert gerada["RESULTADOS_DETALHE"]["B3"].value.startswith(
        '=IF(MEMORIA_RESULTADOS!$BF$5="BLOQUEADO","REVISE",')


def test_trava_e1_nao_confunde_zero_com_ausencia(gerada):
    e1 = gerada["MEMORIA_RESULTADOS"]["BF2"].value
    # Ausência: fotografia incompleta (T26>0) e posição não adotada (T49<>1).
    assert "$T$49<>1" in e1 and "OR(NOT(ISNUMBER($T$26)),$T$26>0)" in e1
    # Nenhum teste de valor zero: quantidade 0 informada não bloqueia.
    assert "D35=0" not in e1 and "D32=0" not in e1


def test_instalacao_idempotente_e_area_reservada(gerada):
    antes = gerada["MEMORIA_RESULTADOS"]["B26"].value
    tv.instalar_travas_economicas(gerada)
    assert gerada["MEMORIA_RESULTADOS"]["B26"].value == antes
    wb = Workbook()
    m = wb.active
    m.title = "MEMORIA_RESULTADOS"
    m["BF9"] = "ocupado"
    with pytest.raises(ValueError):
        tv.instalar_travas_economicas(wb)


def test_a2_itens_sem_pagamento_nao_rotula_reconhecido(gerada):
    r = gerada["RESULTADOS"]
    for cel in ("C9", "E9", "C10", "E10"):
        assert r[cel].value.startswith('=IF(MEMORIA_RESULTADOS!$BF$7="DECOMPOSICAO",')


def test_a4_composicao_incremental_na_aba_tecnica(gerada):
    d = gerada["RESULTADOS_DETALHE"]
    for cel in ("A83", "B83", "A84", "B84", "A85", "B85"):
        assert d[cel].value.startswith('=IF(MEMORIA_RESULTADOS!$BF$8="INCREMENTAL",')
    # Sem cálculo novo na aba executiva RESULTADOS (contrato homologado).
    for cel in ("D17", "D18", "D19"):
        v = gerada["RESULTADOS"][cel].value
        novo = v.split(",", 1)[1].split('",', 1)[0]
        assert "ROUND(" not in novo and "SUM(" not in novo


# ------------------------------------------------------- espelho Python
def _wb(metodo="Financeiro (Mensalidade)", ciclo="C4", abertura=(664,), posicao=None,
        efeito=date(2027, 1, 1), foto=date(2027, 1, 1), g17="Reconstrução histórica"):
    wb = Workbook()
    c = wb.active
    c.title = "CONTROLE"
    c["B1"], c["B2"], c["B3"], c["G17"] = metodo, ciclo, date(2027, 12, 31), g17
    p = wb.create_sheet("parametros")
    for k in range(5):
        p.cell(2 + k, 1, "Sim" if k else "Nao")
        p.cell(2 + k, 3, date(2023 + k, 1, 1))
        p.cell(2 + k, 8, date(2023 + k, 1, 1) if k else None)
        p.cell(2 + k, 9, date(2023 + k, 1, 1))
    k = int(ciclo[1])
    p.cell(k + 2, 8, efeito)
    p.cell(k + 2, 9, foto)
    wb.create_sheet("MEMORIA_RESULTADOS")
    ir = wb.create_sheet("itens_Remanesc")
    for i, q in enumerate(abertura):
        ir.cell(2 + i, 1, f"I{i + 1}")
        ir.cell(2 + i, 2 * k + 3, q)
    cee = wb.create_sheet("CICLO_EM_EXECUCAO")
    if posicao is not None:
        cee["D5"] = date(2027, 12, 31)
        for i, q in enumerate(posicao):
            cee.cell(13 + i, 3, q)
    wb.create_sheet("itens_PC")
    it = wb.create_sheet("itens_Consumidos")
    it["A2"] = "I1"
    return wb


@pytest.mark.parametrize("metodo", ["Financeiro (Mensalidade)", "PC (Pedidos de Compra)"])
def test_e1_bloqueia_sem_fotografia_nem_posicao(metodo):
    a = tv.auditar_travas(_wb(metodo=metodo, abertura=(None,), efeito=date(2027, 1, 1)))
    assert a["bloqueado"] and a["travas"]["E1"] and tv.MOTIVO_E1 in a["motivos"]


@pytest.mark.parametrize("metodo", ["Financeiro (Mensalidade)", "PC (Pedidos de Compra)"])
@pytest.mark.parametrize("abertura,posicao", [((0,), None), ((None,), (0,)), ((664,), None), ((None,), (580,))])
def test_e1_zero_informado_ou_fonte_existente_nao_bloqueia(metodo, abertura, posicao):
    assert not tv.auditar_travas(_wb(metodo=metodo, abertura=abertura, posicao=posicao))["travas"]["E1"]


def test_e1_nao_se_aplica_a_itens():
    assert not tv.auditar_travas(_wb(metodo="Itens Consumidos", abertura=(None,)))["travas"]["E1"]


def test_e1_fotografia_parcial_bloqueia():
    assert tv.auditar_travas(_wb(abertura=(664, None)))["travas"]["E1"]


def test_e3_pc_antes_do_efeito_bloqueia_e_no_efeito_nao():
    wb = _wb(metodo="PC (Pedidos de Compra)", efeito=date(2027, 3, 1), foto=date(2027, 1, 1))
    pc = wb["itens_PC"]
    pc["B2"], pc["D2"] = date(2027, 2, 15), 100
    assert tv.auditar_travas(wb)["travas"]["E3"]
    pc["B2"] = date(2027, 3, 15)
    assert not tv.auditar_travas(wb)["travas"]["E3"]
    sem_risco = _wb(metodo="PC (Pedidos de Compra)", efeito=date(2027, 1, 1), foto=date(2027, 1, 1))
    sem_risco["itens_PC"]["B2"], sem_risco["itens_PC"]["D2"] = date(2027, 2, 15), 100
    assert not tv.auditar_travas(sem_risco)["travas"]["E3"]


def test_e3_consumo_fisico_sem_pc_antes_do_efeito_bloqueia():
    wb = _wb(metodo="PC (Pedidos de Compra)", efeito=date(2027, 3, 1), abertura=(664,), posicao=(580,))
    assert tv.auditar_travas(wb)["travas"]["E3"]


def test_e4_itens_efeito_parcial_com_consumo():
    wb = _wb(metodo="Itens Consumidos", ciclo="C3", efeito=date(2026, 4, 1))
    wb["itens_Consumidos"]["K2"] = 120  # consumo de C3
    assert tv.auditar_travas(wb)["travas"]["E4"]
    wb["itens_Consumidos"]["K2"] = 0
    assert not tv.auditar_travas(wb)["travas"]["E4"]


@pytest.mark.parametrize("g17", ["Último VTA formalizado"])
def test_fonte_incremental_fica_fora_das_travas(g17):
    assert not tv.auditar_travas(_wb(abertura=(None,), g17=g17))["bloqueado"]


def test_cache_bloqueado_isolado_tambem_bloqueia():
    wb = _wb(abertura=(664,))
    m = wb["MEMORIA_RESULTADOS"]
    m["BF1"], m["BF2"], m["BF3"], m["BF4"], m["BF5"] = tv.MARCADOR, "OK", "BLOQUEADO", "OK", "BLOQUEADO"
    a = tv.auditar_travas(wb)
    assert a["bloqueado"] and not any(a["travas"].values())


def test_mesclagem_usa_caminho_fail_closed_existente():
    aud = {"bloqueado": False, "motivos": ["x"]}
    tv.mesclar_em_auditoria(aud, {"bloqueado": True, "motivos": [tv.MOTIVO_E1]})
    assert aud["bloqueado"] and aud["motivos"] == ["x", tv.MOTIVO_E1]


# ------------------------------------------------- E6/E7 (aditivos), 12.33
def _com_aditivo(wb, item, data, tipo, qtd, base=None):
    ad = wb["aditivos"] if "aditivos" in wb.sheetnames else wb.create_sheet("aditivos")
    r = 2
    while ad.cell(r, 1).value:
        r += 1
    ad.cell(r, 1, item); ad.cell(r, 2, data); ad.cell(r, 4, tipo); ad.cell(r, 5, qtd)
    if base:
        ad.cell(r, 7, base)
    return wb


@pytest.mark.parametrize("metodo", ["PC (Pedidos de Compra)", "Itens Consumidos"])
def test_e6_novo_item_com_vu_ja_reajustado_bloqueia(metodo):
    wb = _com_aditivo(_wb(metodo=metodo), "I2", date(2026, 3, 15), "Acréscimo - novo item", 200, "C3")
    assert tv.auditar_travas(wb)["travas"]["E6"]
    base_c0 = _com_aditivo(_wb(metodo=metodo), "I2", date(2026, 3, 15), "Acréscimo - novo item", 200, "C0")
    assert not tv.auditar_travas(base_c0)["travas"]["E6"]  # VU em preço C0: fator integral correto
    depois = _com_aditivo(_wb(metodo=metodo), "I2", date(2028, 3, 15), "Acréscimo - novo item", 200, "C3")
    assert not tv.auditar_travas(depois)["travas"]["E6"]  # posterior ao corte


def test_e6_tambem_se_aplica_ao_financeiro():
    # Pagamentos do novo item recebem o fator integral da competência: o
    # retroativo reconhecido do Financeiro também seria superestimado.
    wb = _com_aditivo(_wb(), "I2", date(2026, 3, 15), "Acréscimo - novo item", 200, "C3")
    assert tv.auditar_travas(wb)["travas"]["E6"]


def _itens(wb, contratada):
    it = wb["itens_Consumidos"]
    it["B2"] = contratada
    wb["itens_Remanesc"]["B2"] = 1000
    return wb


@pytest.mark.parametrize("tipo,qtd,contratada,bloqueia", [
    ("Acréscimo", 100, 1000, True),     # aditivo ignorado no saldo
    ("Acréscimo", 100, 1100, False),    # convenção correta
    ("Supressão", 50, 1000, True),
    ("Supressão", 50, 950, False),
    ("Acréscimo", 100, 1200, True),     # contado em dobro
])
def test_e7_itens_quantidade_contratada_reflete_aditivos(tipo, qtd, contratada, bloqueia):
    wb = _com_aditivo(_itens(_wb(metodo="Itens Consumidos"), contratada), "I1", date(2026, 6, 15), tipo, qtd)
    assert tv.auditar_travas(wb)["travas"]["E7"] is bloqueia


def test_e7_sem_aditivo_nao_compara_abas():
    wb = _itens(_wb(metodo="Itens Consumidos"), 1234)
    assert not tv.auditar_travas(wb)["travas"]["E7"]


def test_e6_e7_instalados_no_xls(gerada):
    m = gerada["MEMORIA_RESULTADOS"]
    assert '*novo*' in m["BF9"].value and 'aditivos!$P$2:$P$200,">0"' in m["BF9"].value
    assert m["BF10"].value.count("$BG$2:$BG$200") == 1 and m["BG1"].value == "E7_ITENS_CONTRATADO_1233"
    assert "$BF$9" in m["BF5"].value and "$BF$10" in m["BF5"].value
    assert m["BG2"].value.startswith('=IFERROR(IF(OR(itens_Consumidos!$A$2="",')


# ------------------------------------------------------- A3 (reconciliação)
def test_a3_itens_retroativo_pela_regra_homologada():
    from _reconciliacao_xls_python import _retro_itens_homologado
    ciclos = [{"ciclo": "C1", "fator_acumulado": 1.0512,
               "retroativo": {"consumidos": {"evidencias": 1, "base_original": 867.72}}},
              {"ciclo": "C2", "fator_acumulado": 1.093248,
               "retroativo": {"consumidos": {"evidencias": 1, "base_original": 867.72}}}]
    leitura = {"parametros_v10": {"por_ciclo": {
        "C1": {"computar_nesta_apuracao": "Sim", "percentual_reajuste": 0.0512},
        "C2": {"computar_nesta_apuracao": "Sim", "percentual_reajuste": 0.04}}}}
    r = _retro_itens_homologado(leitura, {}, ciclos)
    assert r == {"C1": 44.43, "C2": 36.49}  # base x (F - F/D), igual a MEMORIA_RESULTADOS!D11:D12
    assert _retro_itens_homologado(leitura, {"ajustes_execucao_resumo": {"aplicados": ["C1"]}}, ciclos) is None
    ciclos[0]["fator_acumulado"] = None
    assert _retro_itens_homologado(leitura, {}, ciclos) is None  # sem fator: fecha
