"""Coleta 12.14 — preclusão preserva os reajustes anteriores; Itens; gráfico 04.

A preclusão impede o reajuste PRÓPRIO do ciclo, mas não apaga os efeitos
econômicos dos reajustes já adquiridos. Parcela sem reajuste próprio (ciclo
precluso, ou competência anterior ao início do efeito) é avaliada pelo fator
acumulado ANTERIOR, nunca pelo preço original.

Parte 1 (CI): estrutura das fórmulas instaladas, espelho Python, detector de
Coleta antiga, prova de Itens e gráfico 04.
Parte 2 (opt-in RUN_EXCEL_INTEGRATION=1): matriz de cenários recalculada no
Excel nativo e confrontada com um ORÁCULO INDEPENDENTE (aritmética a partir
dos percentuais; não lê fórmulas da Coleta) e com o VTA Python do upload.
"""
from __future__ import annotations

from _precisao_literal_1243 import conferir
import io
import os
from datetime import date
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

import _fator_anterior_preservado as fa
from _coleta_oficial import gerar_coleta_oficial_preenchida, obter_coleta_oficial_bytes
from _seguranca_documental import VtaNaoOficialError, situacao_vta, vta_para_exibicao
from tests._vta_1243 import vta_conferido
from _itens_posicao_1214 import aplicar_prioridade_itens, formula_prova_itens, ler_prova_posicao_itens
from _metodo_apuracao import ROTULO_CONSUMIDOS, ROTULO_PC, ROTULO_PRINCIPAL
from _seguranca_xlsx import guia_visual_delimitado


@pytest.fixture(scope="module")
def gerada():
    return load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))


def _balanceada(formula: str) -> bool:
    return formula.count("(") == formula.count(")")


# ============================================================ Parte 1 — CI
def test_financeiro_e_f_usam_fator_anterior_sem_reajuste_proprio(gerada):
    f = gerada["financeiro"]
    for r in (2, 30, 73):
        e, fcol = f[f"E{r}"].value, f[f"F{r}"].value
        assert e == fa.formula_financeiro_e(r) and fcol == fa.formula_financeiro_f(r)
        assert fa.expressao_fator_anterior(f"A{r}", f"B{r}") in e
        # Ramo "Sim" homologado intacto: C × D.
        assert f'IF(G{r}="Sim",IF(NOT(ISNUMBER(D{r})),"",ROUND(C{r}*D{r},2))' in e
        assert _balanceada(e) and _balanceada(fcol) and e.isascii() and fcol.isascii()


def test_retro_por_ciclo_soma_todas_as_parcelas_do_ciclo(gerada):
    m = gerada["MEMORIA_RESULTADOS"]
    for k, r in enumerate(range(10, 15)):
        v = m[f"B{r}"].value
        assert f'SUMIFS(financeiro!$F$2:$F$73,financeiro!$B$2:$B$73,"c{k}"),2)' in v
        assert 'financeiro!$G$2:$G$73,"Sim"),2)' not in v


def test_itens_pc_retro_e_potencial_preservam_fator_anterior(gerada):
    pc = gerada["itens_PC"]
    for r in (2, 5001):
        assert pc[f"H{r}"].value == fa.formula_pc_h(r)
        assert pc[f"J{r}"].value == fa.formula_pc_j(r)
        assert fa.expressao_fator_anterior(f"B{r}", f"C{r}") in pc[f"H{r}"].value
        assert _balanceada(pc[f"H{r}"].value) and _balanceada(pc[f"J{r}"].value)


def test_instalacao_idempotente_e_fail_closed(gerada):
    antes = gerada["financeiro"]["E2"].value, gerada["itens_PC"]["H2"].value
    fa.instalar_fator_anterior(gerada)
    assert (gerada["financeiro"]["E2"].value, gerada["itens_PC"]["H2"].value) == antes
    wb = Workbook()
    ws = wb.active
    ws["E2"] = "=1+1"
    with pytest.raises(ValueError):
        fa._trocar(ws, "E2", fa.formula_financeiro_e_homologada(2), fa.formula_financeiro_e(2))


# (início do efeito de C0..C4 em parametros!H, FATOR_ACUMULADO_APURACAO C0..C4)
BASE = ([None, date(2024, 4, 1), date(2025, 3, 1), None, None],
        [1.0, 1.05, 1.092, 1.092, 1.092])


@pytest.mark.parametrize("data,esperado", [
    (date(2023, 6, 1), 1.0),      # C0
    (date(2024, 2, 1), 1.0),      # C1 antes do início do efeito: só C0
    (date(2024, 4, 1), 1.05),     # início do efeito de C1 (inclusive)
    (date(2025, 2, 1), 1.05),     # C2 antes do início: C1 adquirido
    (date(2026, 1, 1), 1.092),    # janela deslocada: C2 já adquirido
    (date(2027, 6, 1), 1.092),    # C3/C4 preclusos: sem início próprio
])
def test_espelho_python_do_fator_anterior(data, esperado):
    assert fa.fator_anterior(BASE, data) == esperado


@pytest.mark.parametrize("ciclo,esperado", [("c0", 1), ("c1", 1), ("c2", 1.05), ("C3", 1.092),
                                            ("c4", 1.092), ("", 1.092), (None, 1.092)])
def test_fator_anterior_nunca_inclui_o_reajuste_proprio(ciclo, esperado):
    """Marca "Nao" depois do início do efeito do próprio ciclo: só os ciclos
    anteriores ao da linha (regra homologada "o cálculo respeita G")."""
    assert fa.fator_anterior(BASE, date(2026, 1, 1), ciclo) == esperado
    assert "MIN(IFERROR(VALUE(RIGHT(B9,1)),5)," in fa.expressao_fator_anterior("A9", "B9")


def test_valor_com_fator_anterior_nao_reaplica_quando_fator_e_1():
    assert fa.valor_com_fator_anterior(100, 1.0) == Decimal("100")
    assert fa.valor_com_fator_anterior(100, 1.092) == Decimal("109.20")
    assert fa.valor_com_fator_anterior(33.33, 0.98) == Decimal("32.66")
    assert fa.valor_com_fator_anterior(None, 1.05) is None
    assert fa.valor_com_fator_anterior(100, None) is None


def _cache_minimo(e_fin, h_pc, marca="Nao"):
    wb = Workbook()
    p = wb.active
    p.title = "parametros"
    p["A10"], p["A11"] = "CICLO", "C0"
    for i, (inicio, fator) in enumerate(zip(*BASE)):
        p.cell(2 + i, 8, inicio)
        p.cell(11 + i, 5, fator)
    f = wb.create_sheet("financeiro")
    f["A2"], f["C2"], f["E2"], f["G2"] = date(2026, 3, 1), 100, e_fin, marca
    pc = wb.create_sheet("itens_PC")
    pc["B2"], pc["D2"], pc["H2"], pc["L2"], pc["AD2"] = date(2026, 6, 15), 100, h_pc, marca, "Sim"
    return wb


def test_detector_aponta_somente_cache_sem_fator_anterior():
    assert fa.detectar_coleta_sem_fator_anterior(_cache_minimo(100, 0)) == [
        "financeiro linha 2", "itens_PC linha 2"]
    assert fa.detectar_coleta_sem_fator_anterior(_cache_minimo(109.2, 9.2)) == []
    assert fa.detectar_coleta_sem_fator_anterior(_cache_minimo(100, 0, marca="Sim")) == []
    sem_quadro = _cache_minimo(100, 0)
    sem_quadro["parametros"]["A10"] = None
    assert fa.detectar_coleta_sem_fator_anterior(sem_quadro) == []


def test_itens_prova_instalada_e_ramo_padrao_preservado(gerada):
    m = gerada["MEMORIA_RESULTADOS"]
    assert 'IF($B$4="Itens",IF($BB$2=1,$AL$11,D33),"")' in m["D35"].value
    conferir("MEMORIA_RESULTADOS", "BB2", m["BB2"].value, formula_prova_itens())
    assert m["BB1"].value == "ITENS_POSICAO_OFICIAL" and m.column_dimensions["BB"].hidden
    for v in (m["BA2"].value, m["BA200"].value, m["BB2"].value):
        assert _balanceada(v) and v.isascii()
    aplicar_prioridade_itens(gerada)  # idempotente
    assert m["D35"].value.count("$BB$2=1") == 1
    assert ler_prova_posicao_itens(gerada, {}) == {}  # método não é Itens


def test_grafico_04_vu_por_ciclo_estrutura(gerada):
    g = gerada["GRAFICOS"]
    assert guia_visual_delimitado(gerada)
    assert "Evolução do valor unitário contratual por ciclo" in g["A69"].value
    for k, (r, col) in enumerate(zip(range(73, 78), "CDEFG")):
        assert f"historico_VU!${col}$2:${col}$210" in g[f"G{r}"].value
        assert "AVERAGE" not in g[f"G{r}"].value.upper()
    assert 'SEARCH("PRECLUSO",parametros!$G$5)' in g["A76"].value
    assert not g["C70"].protection.locked and g.protection.sheet
    assert any("C70" in str(dv.sqref) and dv.formula1 == "itens_Remanesc!$A$2:$A$200"
               for dv in g.data_validations.dataValidation)
    # Gráficos 01-03 preservados.
    assert "parametros!$E$3" in g["E6"].value and "RESULTADOS!$D$67" in g["E13"].value
    assert "MEMORIA_RESULTADOS!$AX$201" in g["E25"].value
    assert g.print_area.replace("$", "").endswith("A1:J80")


# =================================================== Parte 2 — Excel nativo
nativo = pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION") != "1",
                            reason="defina RUN_EXCEL_INTEGRATION=1 para executar o Excel COM")
CORTE = date(2027, 12, 31)


def _q(x) -> float:
    return float(Decimal(str(x)).quantize(Decimal(".01"), rounding=ROUND_HALF_UP))


class Oraculo:
    """Cadeia econômica independente: só percentuais, preclusão e início."""

    def __init__(self, ciclos):
        self.ciclos = ciclos  # {k: (pct, precluso, inicio_efeito)}

    def acumulado(self, k):
        fator = 1.0
        for j in range(1, k + 1):
            pct, precluso, _ = self.ciclos[j]
            if not precluso:
                fator *= 1 + pct
        return fator

    def fator_na_data(self, d):
        """Reajustes já adquiridos: ciclos não preclusos com início <= data."""
        fator = 1.0
        for pct, precluso, inicio in self.ciclos.values():
            if not precluso and inicio <= d:
                fator *= 1 + pct
        return fator

    def vu(self, k):
        return _q(100 * self.acumulado(k))


def _ciclo(k, pct, precluso, inicio):
    return dict(ciclo=f"C{k}", data_inicio=date(2023 + k, 1, 1), data_fim=date(2023 + k, 12, 31),
                data_pedido=None if precluso else min(inicio, date(2023 + k, 1, 10)),
                financeiro_inicio=None if precluso else inicio,
                data_abertura_fisica_exata=date(2023 + k, 1, 1),
                percentual_aplicado=0.0 if precluso else pct,
                ciclo_ja_concedido=False, objeto_analise_atual=True,
                situacao="❌ PRECLUSO" if precluso else "✅ TEMPESTIVO")


CENARIOS = {
    # C1, C2, C3, C4 = (pct, precluso, início do efeito)
    "consecutivos": {1: (.05, False, date(2024, 1, 1)), 2: (.04, False, date(2025, 1, 1)),
                     3: (0, True, None), 4: (0, True, None)},
    "intercalados": {1: (.05, False, date(2024, 1, 1)), 2: (0, True, None),
                     3: (.03, False, date(2026, 1, 1)), 4: (0, True, None)},
    "negativo": {1: (-.02, False, date(2024, 1, 1)), 2: (0, True, None),
                 3: (.04, False, date(2026, 1, 1)), 4: (0, True, None)},
    "primeiro_precluso": {1: (0, True, None), 2: (.04, False, date(2025, 1, 1)),
                          3: (0, True, None), 4: (.05, False, date(2027, 1, 1))},
    "efeito_parcial": {1: (.05, False, date(2024, 4, 1)), 2: (.04, False, date(2025, 3, 1)),
                       3: (0, True, None), 4: (0, True, None)},
}


def _coleta(cenario, metodo, caminho: Path, ajustar=None, *, com_saldo=False) -> Oraculo:
    ciclos = CENARIOS[cenario]
    dados = dict(origem="teste", indice="IST", data_base_original="01/01/2023", data_corte=CORTE,
                 ciclos=[_ciclo(k, *ciclos[k]) for k in range(1, 5)])
    wb = load_workbook(io.BytesIO(gerar_coleta_oficial_preenchida(dados)))
    wb["CONTROLE"]["B1"] = metodo
    rem = wb["itens_Remanesc"]
    rem["A2"], rem["B2"], rem["C2"] = "I1", 1000, 100
    if metodo == ROTULO_PRINCIPAL:
        f = wb["financeiro"]
        for r in range(2, 74):
            d = f.cell(r, 1).value
            if d is not None and d.date() <= CORTE:
                f.cell(r, 3, 100)
    elif metodo == ROTULO_PC:
        pc = wb["itens_PC"]
        for i, ano in enumerate(range(2023, 2028)):
            for col, v in ((1, f"PC-{ano}"), (2, date(ano, 6, 15)), (4, 100), (7, "Sim")):
                pc.cell(2 + i, col, v)
    else:
        it = wb["itens_Consumidos"]
        for k, v in {"A2": "I1", "B2": 1000, "C2": 100, "E2": 12}.items():
            it[k] = v
        for k in range(1, 5):
            it.cell(2, 5 + 2 * k, 12)
    if com_saldo:
        # Cada parcela de R$ 100 representa uma unidade ao VU original.
        # Financeiro: 12 unidades por ano; PCs: uma unidade por ano.
        # Fotografias de abertura e posição no corte independem do cache.
        assert metodo in (ROTULO_PRINCIPAL, ROTULO_PC)
        anual = 12 if metodo == ROTULO_PRINCIPAL else 1
        for k, col in enumerate("EGIK", 1):
            rem[f"{col}2"] = 1000 - k * anual
        wb["CICLO_EM_EXECUCAO"]["D5"] = CORTE
        wb["CICLO_EM_EXECUCAO"]["C13"] = 1000 - 5 * anual
        wb["cobertura_temporal"]["B13"] = CORTE
    if ajustar:
        ajustar(wb)
    wb.save(caminho)
    wb.close()
    from tests.test_coleta_oficial_runtime_excel import _recalcular_excel
    _recalcular_excel(caminho)
    return Oraculo(ciclos)


def _runtime(caminho: Path):
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    return processar_coleta_oficial_runtime(caminho.read_bytes())


@nativo
@pytest.mark.parametrize("cenario", list(CENARIOS))
def test_nativo_financeiro_preserva_fator_anterior(cenario, tmp_path):
    _verificar_financeiro(cenario, tmp_path, False)


@nativo
@pytest.mark.parametrize("cenario", list(CENARIOS))
def test_nativo_financeiro_preserva_fator_anterior_saldo_comprovado(cenario, tmp_path):
    _verificar_financeiro(cenario, tmp_path, True)


def _verificar_financeiro(cenario, tmp_path, com_saldo):
    caminho = tmp_path / f"fin_{cenario}_{com_saldo}.xlsx"
    oraculo = _coleta(cenario, ROTULO_PRINCIPAL, caminho, com_saldo=com_saldo)
    c = load_workbook(caminho, data_only=True)
    f, m = c["financeiro"], c["MEMORIA_RESULTADOS"]
    retro_ciclo = [0.0] * 5
    total_e = 0.0
    for r in range(2, 74):
        d = f.cell(r, 1).value
        if d is None or d.date() > CORTE:
            continue
        esperado = _q(100 * oraculo.fator_na_data(d.date()))
        assert f.cell(r, 5).value == pytest.approx(esperado, abs=0.005), (cenario, d, f.cell(r, 7).value)
        assert f.cell(r, 6).value == pytest.approx(_q(esperado - 100), abs=0.005)
        retro_ciclo[int(str(f.cell(r, 2).value)[1])] += esperado - 100  # ciclo da coluna B
        total_e += esperado
    for k in range(5):
        assert m[f"B{10 + k}"].value == pytest.approx(_q(retro_ciclo[k]), abs=0.01), (cenario, k)
    ak = [m[f"AK{r}"].value for r in range(2, 74)]
    assert set(ak) <= {"VALIDO", "VAZIO"} and ak.count("VALIDO") == 60  # 60 competências pagas
    resultado, diag = _runtime(caminho)
    assert diag["valido"]
    assert resultado["valor_represado_a_pagar"] == pytest.approx(_q(sum(retro_ciclo)), abs=0.01)
    if com_saldo:
        saldo = _q(940 * oraculo.vu(4))
        vta = _q(total_e + saldo)
        assert m["BF2"].value == "OK"
        assert m["D35"].value == pytest.approx(saldo, abs=0.01)
        assert m["B26"].value == pytest.approx(vta, abs=0.01)
        assert vta_conferido(resultado, m["CH5"].value) == pytest.approx(vta, abs=0.01)
        assert resultado["reconciliacao_xls_python"]["status_geral"] == "CONCILIADO"
    else:
        _assert_vta_sem_saldo(m, resultado, diag)
    # Gráfico 04: VU canônico por ciclo, continuidade no precluso.
    g = c["GRAFICOS"]
    for k in range(5):
        assert g[f"G{73 + k}"].value == pytest.approx(oraculo.vu(k), abs=0.005)
        assert g[f"J{73 + k}"].value == pytest.approx(oraculo.vu(k) / 100 - 1, abs=1e-6)
        assert ("precluso" in g[f"A{73 + k}"].value) == (k > 0 and CENARIOS[cenario][k][1])
    assert g["G78"].value == pytest.approx(oraculo.vu(4), abs=0.005)


def _assert_vta_sem_saldo(m, resultado, diag):
    """E1: consenso sobre retroativo não prova VTA nem autoriza formalização."""
    assert m["T25"].value == "CALCULO MANUAL REQUERIDO"
    assert m["BF2"].value == m["BF5"].value == "BLOQUEADO"
    assert m["B26"].value in (None, "")
    assert resultado["valor_atualizado_contrato"] is None
    assert resultado["formalizacao_bloqueada"]
    assert "VTA_FINAL" in diag["campos_nao_confiaveis_documentos"]
    campos = {x["campo"]: x for x in resultado["reconciliacao_xls_python"]["campos"]}
    assert campos["VTA_FINAL"]["xls"] is None
    assert campos["VTA_FINAL"]["python"] is None
    assert campos["VTA_FINAL"]["status"] is None
    assert campos["RETRO_OFICIAL"]["status"] == "CONCILIADO"


@nativo
@pytest.mark.parametrize("cenario", ["consecutivos", "intercalados", "efeito_parcial"])
def test_nativo_pc_preserva_fator_anterior(cenario, tmp_path):
    _verificar_pc(cenario, tmp_path, False)


@nativo
@pytest.mark.parametrize("cenario", ["consecutivos", "intercalados", "efeito_parcial"])
def test_nativo_pc_preserva_fator_anterior_saldo_comprovado(cenario, tmp_path):
    _verificar_pc(cenario, tmp_path, True)


def _verificar_pc(cenario, tmp_path, com_saldo):
    caminho = tmp_path / f"pc_{cenario}_{com_saldo}.xlsx"
    oraculo = _coleta(cenario, ROTULO_PC, caminho, com_saldo=com_saldo)
    c = load_workbook(caminho, data_only=True)
    pc = c["itens_PC"]
    retro = 0.0
    for i, ano in enumerate(range(2023, 2028)):
        r = 2 + i
        esperado = _q(100 * oraculo.fator_na_data(date(ano, 6, 15)))
        assert pc[f"H{r}"].value == pytest.approx(_q(esperado - 100), abs=0.005), (cenario, ano)
        assert pc[f"U{r}"].value == pytest.approx(esperado, abs=0.005)
        retro += esperado - 100
    resultado, diag = _runtime(caminho)
    assert diag["valido"]
    assert resultado["valor_represado_a_pagar"] == pytest.approx(_q(retro), abs=0.01)
    m = c["MEMORIA_RESULTADOS"]
    if com_saldo:
        vta = _q(500 + retro + 995 * oraculo.vu(4))
        assert m["BF2"].value == "OK"
        assert m["B26"].value == pytest.approx(vta, abs=0.01)
        assert vta_conferido(resultado, m["CH5"].value) == pytest.approx(vta, abs=0.01)
        assert resultado["reconciliacao_xls_python"]["status_geral"] == "CONCILIADO"
    else:
        _assert_vta_sem_saldo(m, resultado, diag)


def _posicao(qtd):
    def ajustar(wb):
        w = wb["CICLO_EM_EXECUCAO"]
        w["D5"] = CORTE
        w["C13"] = qtd
    return ajustar


@nativo
@pytest.mark.parametrize("qtd,oficial", [(None, False), (940, True), (930, False)])
def test_nativo_itens_posicao_oficial_sem_dupla_contagem(qtd, oficial, tmp_path):
    caminho = tmp_path / f"itens_{qtd}.xlsx"
    oraculo = _coleta("consecutivos", ROTULO_CONSUMIDOS, caminho, _posicao(qtd) if qtd else None)
    c = load_workbook(caminho, data_only=True)
    m = c["MEMORIA_RESULTADOS"]
    execucao = sum(_q(12 * 100 * oraculo.acumulado(k)) for k in range(5))
    saldo_derivado = _q((1000 - 60) * 100 * oraculo.acumulado(4))
    assert m["F20"].value == pytest.approx(execucao, abs=0.01)
    assert m["BB2"].value == (1 if oficial else 0)
    resultado, diag = _runtime(caminho)
    assert diag["valido"]
    if qtd == 930:
        # A3N: saldo derivado 940 contradiz fotografia de 930; não há fallback oficial.
        assert m["BF11"].value == m["BF5"].value == "BLOQUEADO"
        assert m["D33"].value == pytest.approx(saldo_derivado, abs=0.01)
        assert m["AL11"].value == pytest.approx(_q(qtd * oraculo.vu(4)), abs=0.01)
        assert all(m[a].value in (None, "") for a in ("B35", "C35", "D35", "B26"))
        assert resultado["valor_atualizado_contrato"] is None
        assert resultado["remanescente_reajustado"] is None
        assert resultado["formalizacao_bloqueada"]
        assert {"VTA_FINAL", "QTD_REM_OFICIAL", "REM_BASE_OFICIAL", "REM_ATUALIZADO_OFICIAL"} <= set(diag["campos_nao_confiaveis_documentos"])
    else:
        assert m["BF11"].value == "OK"
        saldo = _q(qtd * oraculo.vu(4)) if oficial else saldo_derivado
        assert m["D35"].value == pytest.approx(saldo, abs=0.01)
        assert m["B26"].value == pytest.approx(_q(execucao + saldo), abs=0.01)
        assert vta_conferido(resultado, m["CH5"].value) == pytest.approx(m["B26"].value, abs=0.01)
        assert resultado["remanescente_reajustado"] == pytest.approx(saldo, abs=0.01)


@nativo
def test_nativo_coleta_antiga_sem_fator_anterior_e_bloqueada(tmp_path):
    def reverter(wb):
        f = wb["financeiro"]
        for r in range(2, 74):
            f[f"E{r}"] = fa.formula_financeiro_e_homologada(r)
            f[f"F{r}"] = fa.formula_financeiro_f_homologada(r)
    caminho = tmp_path / "antiga.xlsx"
    _coleta("consecutivos", ROTULO_PRINCIPAL, caminho, reverter)
    with pytest.raises(ValueError, match="gerada antes da correção"):
        _runtime(caminho)


def test_layout_sem_quadro_oficial_mantem_forma_homologada():
    assert fa.fator_anterior(None, date(2026, 6, 1)) == 1.0
    assert fa.fator_anterior(BASE, None) is None


def _brl(v: float) -> str:
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


@nativo
def test_nativo_documentos_usam_os_valores_do_motor_corrigido(tmp_path):
    _verificar_documentos(tmp_path, False)


@nativo
def test_nativo_documentos_usam_os_valores_do_motor_corrigido_saldo_comprovado(tmp_path):
    _verificar_documentos(tmp_path, True)


def _verificar_documentos(tmp_path, com_saldo):
    """Cadeia documental: Termo, Despacho e Sumário saem do resultado do motor."""
    from docx import Document
    from _sumario_executivo import gerar_sumario_executivo
    from _templates_documentos import gerar_despacho_saneador, gerar_termo_apostila

    caminho = tmp_path / f"docs_{com_saldo}.xlsx"
    oraculo = _coleta("consecutivos", ROTULO_PRINCIPAL, caminho, com_saldo=com_saldo)
    resultado, diag = _runtime(caminho)
    retro = sum(_q(100 * oraculo.fator_na_data(date(a, m, 1))) - 100
                for a in range(2023, 2028) for m in range(1, 13))
    assert resultado["valor_represado_a_pagar"] == pytest.approx(_q(retro), abs=0.01)
    textos = {}
    documentos = {}
    for nome, gerar in (("termo", gerar_termo_apostila), ("despacho", gerar_despacho_saneador)):
        if nome == "termo" and not situacao_vta(resultado)["formaliza"]:
            # 12.43 (RP-13): sem VTA oficial o Termo é recusado; o Despacho segue para análise.
            with pytest.raises(VtaNaoOficialError):
                gerar(resultado)
            continue
        doc = Document(io.BytesIO(gerar(resultado)))
        documentos[nome] = doc
        partes = [p.text for p in doc.paragraphs]
        partes += [c.text for t in doc.tables for row in t.rows for c in row.cells]
        textos[nome] = "\n".join(partes)
    vta_esperado = _q(6000 + retro + 940 * oraculo.vu(4))
    if com_saldo:
        assert vta_para_exibicao(resultado) == pytest.approx(vta_esperado, abs=0.01)
        assert "termo" not in textos or _brl(vta_esperado) in textos["termo"]
        assert _brl(vta_esperado) in textos["despacho"]
    else:
        assert resultado["valor_atualizado_contrato"] is None
        assert resultado["formalizacao_bloqueada"]
        assert "VTA_FINAL" in diag["campos_nao_confiaveis_documentos"]
        for texto in textos.values():
            assert _brl(vta_esperado) not in texto
        # O mesmo número é legítimo como execução devida, mas não como VTA.
        for nome, doc in documentos.items():
            linhas = [[c.text.strip() for c in row.cells]
                      for t in doc.tables for row in t.rows]
            campos_vta = [linha[-1] for linha in linhas
                          if len(linha) >= 2 and linha[-2] == "Valor Total Atualizado do Contrato"]
            assert campos_vta, nome
            assert all(v in ("", "[PREENCHER: Valor Total Atualizado do Contrato]")
                       for v in campos_vta), (nome, campos_vta)
            assert _brl(_q(6000 + retro)) in textos[nome]
            assert _brl(_q(retro)) in textos[nome]
            for p in doc.paragraphs:
                if "Valor Total Atualizado do Contrato" in p.text:
                    assert _brl(_q(6000 + retro)) not in p.text, (nome, p.text)
        termo = documentos["termo"]
        quadros_financeiros = [t for t in termo.tables
                              if "Valor devido após o reajuste" in [c.text.strip() for c in t.rows[0].cells]]
        assert len(quadros_financeiros) == 1
        total = [c.text.strip() for c in quadros_financeiros[0].rows[-1].cells]
        assert total == ["Total", "R$ 6.000,00", "R$ " + _brl(_q(6000 + retro)),
                         "R$ " + _brl(_q(retro))]
        assert "O Valor Total Atualizado do Contrato ainda precisa ser apurado e validado." in textos["despacho"]
    # Valor de produção (sem o fator anterior) não pode aparecer.
    assert "6.170,40" not in textos.get("termo", "") and "6.170,40" not in textos["despacho"]
    assert gerar_sumario_executivo(resultado)[:4] == b"%PDF"


@pytest.mark.parametrize("manual,esperado", [(True, "DIVERGENCIA_RELEVANTE"),
                                             (False, "RESULTADO_XLS_INDISPONIVEL_POR_CACHE")])
def test_vta_vazio_no_excel_recalculado_diverge_do_python(manual, esperado):
    from _reconciliacao_xls_python import reconciliar_xls_python
    leitura = {
        "resultados_xls": {"disponivel": True, "cache_ausente": False,
                           "calculo_manual_requerido": manual,
                           "nomes_presentes": ["VTA_FINAL"], "valores": {"VTA_FINAL": ""}},
        "objeto_processo": {"memoria_por_ciclo": {"ciclos": [], "vta": {"valor_total_atualizado": 423.4}}},
        "controle": {"modo": "pc"},
    }
    assert reconciliar_xls_python(leitura)["status_geral"] == esperado


# Auditoria pós-CI 501: limites do fator e posição em datas distintas.
@pytest.mark.parametrize("computar_c2,pago,esperado", [
    ("Nao", 109.20, Decimal("109.20")),
    ("Sim", 105.00, Decimal("109.20")),
])
def test_base_pago_com_reajustes_ja_formalizados(computar_c2, pago, esperado):
    """A base informada incorpora C1 (e C2 se já formalizado)."""
    wb = Workbook()
    p = wb.active
    p.title = "parametros"
    p["A10"], p["A11"] = "CICLO", "C0"
    p["A3"], p["E3"], p["H3"] = "Nao", .05, date(2024, 1, 1)
    p["A4"], p["E4"], p["H4"] = computar_c2, .04, date(2025, 1, 1)
    p["A5"], p["A6"] = "Nao", "Nao"
    fator = fa.fator_anterior(fa.fatores_da_apuracao(wb), date(2026, 6, 1), "C3")
    assert fa.valor_com_fator_anterior(pago, fator) == esperado


def test_financeiro_pendente_pago_nao_inclui_reajuste_proprio(monkeypatch):
    """A conferência dos pagos deve respeitar o mesmo limite de ciclo do Excel."""
    import _financeiro_pendente_1214 as pend
    import _movimentos_financeiro_pendente as movimentos

    wb = Workbook()
    c = wb.active
    c.title = "CONTROLE"
    c["B2"], c["B3"], c["G17"] = "C4", CORTE, "Reconstrução histórica"
    p = wb.create_sheet("parametros")
    p["C2"], p["A10"], p["A11"] = date(2023, 1, 1), "CICLO", "C0"
    for i, (inicio, fator) in enumerate(zip(*BASE)):
        p.cell(2 + i, 8, inicio)
        p.cell(11 + i, 5, fator)
    m = wb.create_sheet("MEMORIA_RESULTADOS")
    m["B4"], m["T48"], m["T58"] = "Financeiro", 0, 0
    cobertura = wb.create_sheet("cobertura_temporal")
    cobertura["B13"] = CORTE
    f = wb.create_sheet("financeiro")
    for col, header in enumerate(pend.HEADERS, 13):
        f.cell(1, col, header)
    f["R76"] = "Sim"
    f["A2"], f["B2"], f["C2"], f["D2"] = date(2025, 6, 1), "c2", 100, 1.092
    f["E2"], f["F2"], f["G2"] = 105, 5, "Nao"
    f["M2"], f["N2"] = 1, "Nao"
    pos = {"valido": True, "completo": True, "data_posicao": CORTE, "ciclo": "C4"}
    monkeypatch.setattr(movimentos, "ler_movimentos", lambda *args: {})
    observados = []

    def conferir(pagos, *args, **kwargs):
        observados.extend(pagos)
        return None  # encerra após a verificação individual, sem simular saldo

    monkeypatch.setattr(pend, "execucao_na_referencia", conferir)
    pend.ler_financeiro_pendente(wb, {"ciclo_em_execucao": pos})
    assert observados
    assert observados[0] == (date(2025, 6, 1), 100, Decimal("105.00"))


@nativo
@pytest.mark.parametrize("confirmacao,oficial", [("Sim", True), (None, False)])
def test_nativo_itens_fotografia_anterior_ao_corte(confirmacao, oficial, tmp_path):
    """950 na foto anterior - 10 consumidos = 940 no corte; sem dupla contagem."""
    caminho = tmp_path / "itens_foto_anterior.xlsx"

    def ajustar(wb):
        w = wb["CICLO_EM_EXECUCAO"]
        w["D5"], w["C13"] = date(2027, 11, 30), 950
        wb["itens_Remanesc"]["BO2"] = 10
        wb["CONTROLE"]["G30"] = confirmacao

    oraculo = _coleta("consecutivos", ROTULO_CONSUMIDOS, caminho, ajustar)
    c = load_workbook(caminho, data_only=True)
    m = c["MEMORIA_RESULTADOS"]
    saldo = _q(940 * oraculo.vu(4))
    execucao = sum(_q(12 * 100 * oraculo.acumulado(k)) for k in range(5))
    assert m["BB2"].value == int(oficial)
    if oficial:
        assert m["AQ2"].value == pytest.approx(940)
        assert m["AL11"].value == pytest.approx(saldo, abs=.01)
    assert m["F20"].value == pytest.approx(execucao, abs=.01)
    assert m["D35"].value == pytest.approx(saldo, abs=.01)
    assert m["B26"].value == pytest.approx(execucao + saldo, abs=.01)
    if oficial:
        resultado, diag = _runtime(caminho)
        assert diag["valido"]
        assert vta_conferido(resultado, m["CH5"].value) == pytest.approx(execucao + saldo, abs=.01)
        assert resultado["remanescente_reajustado"] == pytest.approx(saldo, abs=.01)
