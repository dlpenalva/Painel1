"""Travas econômicas 12.33 (E1, E3, E4; A2, A4) — estrutura XLS e espelho Python.

O espelho Python é avaliado a partir das ENTRADAS da Coleta, sem depender do
cache; o cache BLOQUEADO também bloqueia (fail-closed). Cenários numéricos
completos ficam em test_economia_independente_libreoffice.py (opt-in).
"""
from __future__ import annotations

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
        assert m[cel].value == f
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
