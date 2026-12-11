"""Gate econômico independente — Coleta gerada x oráculo Decimal (opt-in).

Execução: RUN_AUDITORIA_LO=1 python -m pytest -q tests/test_economia_independente_libreoffice.py
Requer LibreOffice com python3-uno (UNO_PYTHON, padrão /usr/bin/python3). O
LibreOffice é proxy do Excel; não substitui o gate Excel nativo.

Esperados vêm de tools/auditoria_economica/oraculo.py (não importa o Cl8us).
Critério, sem tolerância além de R$ 0,01: o VTA emitido (Excel B26 E upload
Python) coincide com o oráculo na política de valorização do método, OU o
sistema falha fechado (B26 vazio e VTA Python ausente). Os casos E1/E3/E4
DEVEM falhar fechado; os casos de saldo zero informado NÃO podem ser
bloqueados pela trava de ausência. O retroativo (Financeiro/PCs) deve
coincidir com o oráculo (preserva E5) e nenhum VTA Financeiro emitido pode
divergir do oráculo (preserva E2).
"""
from __future__ import annotations

import os
import sys
from decimal import Decimal as D
from pathlib import Path

import pytest

pytestmark = pytest.mark.skipif(
    os.environ.get("RUN_AUDITORIA_LO") != "1" and os.environ.get("RUN_AUDITORIA_EXCEL") != "1",
    reason="Gate opt-in: LibreOffice ou Microsoft Excel nativo (RUN_AUDITORIA_LO/EXCEL=1).",
)
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools" / "auditoria_economica"))

C = D("0.01")
FIN, PC, ITENS = 0, 1, 2


def _sem_abertura_vigente(wb, k=4):
    wb["itens_Remanesc"].cell(2, 2 * k + 3).value = None


def _sem_posicao(wb):
    wb["CICLO_EM_EXECUCAO"]["D5"] = None
    wb["CICLO_EM_EXECUCAO"]["C13"] = None


def _sem_fonte(wb):
    _sem_abertura_vigente(wb)
    _sem_posicao(wb)


def _itens_qtd_contratada_atual(wb):
    """Convenção correta: QTD_CONTRATADA = original + acréscimos - supressões até o corte."""
    ir, it, ad = wb["itens_Remanesc"], wb["itens_Consumidos"], wb["aditivos"]
    corte = wb["CONTROLE"]["B3"].value
    corte = corte.date() if hasattr(corte, "date") else corte
    for r in range(2, 201):
        item = it.cell(r, 1).value
        if not item:
            continue
        qtd = sum(ir.cell(i, 2).value or 0 for i in range(2, 201) if ir.cell(i, 1).value == item)
        for i in range(2, 201):
            d = ad.cell(i, 2).value
            d = d.date() if hasattr(d, "date") else d
            if ad.cell(i, 1).value == item and d and d <= corte:
                sinal = 1 if str(ad.cell(i, 4).value).upper().startswith("ACR") else -1
                qtd += sinal * ad.cell(i, 5).value
        it.cell(r, 2).value = qtd


def _pago_a_maior_no_ciclo(wb):
    """A1 negativo: pagamento do ciclo vigente sem consumo correspondente."""
    f = wb["financeiro"]
    for r in range(2, 74):
        d = f.cell(r, 1).value
        if d is not None and d.year == 2027 and d.month == 6:
            f.cell(r, 3).value = f.cell(r, 3).value + 50


def _pago_a_menor_no_ciclo(wb):
    """A1 negativo: consumo do ciclo vigente sem o pagamento correspondente."""
    f = wb["financeiro"]
    for r in range(2, 74):
        d = f.cell(r, 1).value
        if d is not None and d.year == 2027 and d.month == 6:
            f.cell(r, 3).value = round(f.cell(r, 3).value - 10.33, 2)


def _posicao_itens_divergente(wb):
    """A3 negativo: posição informada não fecha com o consumo declarado."""
    wb["CICLO_EM_EXECUCAO"]["C13"] = wb["CICLO_EM_EXECUCAO"]["C13"].value - 5


def _posicao_itens_divergente_mais(wb):
    wb["CICLO_EM_EXECUCAO"]["C13"].value += 5


def _posicoes_compensadas(wb):
    ws = wb["CICLO_EM_EXECUCAO"]
    ws["C13"].value -= 5
    ws["C14"].value += 5


# id: (cenário, método, ajuste, expectativa) — expectativa: "oraculo", "fechado", "oraculo_ou_fechado"
CASOS = {
    "S1_fin": ("S1_c4_vu_quebrado_negativo", FIN, None, "oraculo"),
    "S1_pc": ("S1_c4_vu_quebrado_negativo", PC, None, "oraculo"),
    "S1_itens": ("S1_c4_vu_quebrado_negativo", ITENS, None, "oraculo"),
    "S2_fin": ("S2_c4_precluso_intercalado_efeito_parcial", FIN, None, "oraculo"),
    "S2_pc": ("S2_c4_precluso_intercalado_efeito_parcial", PC, None, "oraculo"),
    "E4_S2_itens": ("S2_c4_precluso_intercalado_efeito_parcial", ITENS, None, "fechado"),
    "S3_fin": ("S3_c3_corte_no_meio_efeito_parcial", FIN, None, "oraculo"),
    "E3_S3_pc": ("S3_c3_corte_no_meio_efeito_parcial", PC, None, "fechado"),
    "E4_S3_itens": ("S3_c3_corte_no_meio_efeito_parcial", ITENS, None, "fechado"),
    "S4_fin": ("S4_c2_consumo_integral_ultimo_mes", FIN, None, "oraculo"),
    "S4_pc": ("S4_c2_consumo_integral_ultimo_mes", PC, None, "oraculo"),
    "S4_itens": ("S4_c2_consumo_integral_ultimo_mes", ITENS, None, "oraculo"),
    "S6_neg_fin": ("S6_c2_negativo_aplicado_c1", FIN, None, "oraculo"),
    "S6_neg_pc": ("S6_c2_negativo_aplicado_c1", PC, None, "oraculo"),
    "E1_V3_fin": ("S1_c4_vu_quebrado_negativo", FIN, _sem_fonte, "fechado"),
    "E1_V3_pc": ("S1_c4_vu_quebrado_negativo", PC, _sem_fonte, "fechado"),
    "V1_fin_so_posicao": ("S1_c4_vu_quebrado_negativo", FIN, _sem_abertura_vigente, "oraculo"),
    "V2_pc_so_abertura": ("S1_c4_vu_quebrado_negativo", PC, _sem_posicao, "oraculo"),
    "Z1_fin_zero_na_posicao": ("S5_c4_saldo_zero_explicito", FIN, _sem_abertura_vigente, "oraculo"),
    "Z2_fin_zero_completo": ("S5_c4_saldo_zero_explicito", FIN, None, "oraculo"),
    "Z3_pc_zero_completo": ("S5_c4_saldo_zero_explicito", PC, None, "oraculo"),
    # Alterações contratuais (acréscimo, supressão, novo item) com as travas 12.33.
    # Financeiro com alteração contratual: composição sem validação específica (12.14) — fecha.
    "AD_acr_fin": ("AD_acrescimo_C3", FIN, None, "oraculo_ou_fechado"),
    "AD_acr_pc": ("AD_acrescimo_C3", PC, None, "oraculo"),
    "E7_AD_acr_itens_qtd_original": ("AD_acrescimo_C3", ITENS, None, "fechado"),
    "AD_acr_itens_qtd_atual": ("AD_acrescimo_C3", ITENS, _itens_qtd_contratada_atual, "oraculo"),
    "AD_sup_fin": ("AD_supressao_C4", FIN, None, "oraculo_ou_fechado"),
    "AD_sup_pc": ("AD_supressao_C4", PC, None, "oraculo"),
    "E7_AD_sup_itens_qtd_original": ("AD_supressao_C4", ITENS, None, "fechado"),
    "AD_sup_itens_qtd_atual": ("AD_supressao_C4", ITENS, _itens_qtd_contratada_atual, "oraculo"),
    "E6_AD_novo_fin": ("AD_novo_item_C3", FIN, None, "fechado"),
    "E6_AD_novo_pc": ("AD_novo_item_C3", PC, None, "fechado"),
    "E6_AD_novo_itens": ("AD_novo_item_C3", ITENS, _itens_qtd_contratada_atual, "fechado"),
    # A1/A3: os VTAs válidos emitem (acima); divergência real continua fechando.
    "A1N_pago_a_maior": ("S2_c4_precluso_intercalado_efeito_parcial", FIN, _pago_a_maior_no_ciclo, "fechado"),
    "A1N_pago_a_menor": ("S2_c4_precluso_intercalado_efeito_parcial", FIN, _pago_a_menor_no_ciclo, "fechado"),
    # A3N: conflito real não pode produzir VTA ou saldo oficial. Ausência,
    # em contraste, mantém o método independente de consumo declarado.
    "A3N_posicao_itens_divergente": ("S1_c4_vu_quebrado_negativo", ITENS, _posicao_itens_divergente, "fechado"),
    "A3N_posicao_itens_divergente_mais": ("S1_c4_vu_quebrado_negativo", ITENS, _posicao_itens_divergente_mais, "fechado"),
    "A3N_compensacao_entre_itens": ("S1_c4_vu_quebrado_negativo", ITENS, _posicoes_compensadas, "fechado"),
    "A3_sem_posicao": ("S1_c4_vu_quebrado_negativo", ITENS, _sem_posicao, "saldo_derivado"),
    "A3_duplo": ("S1_c4_vu_quebrado_negativo", ITENS, None, "oraculo"),
    "A3_zero": ("S5_c4_saldo_zero_explicito", ITENS, None, "oraculo"),
}


@pytest.fixture(scope="module")
def resultados():
    from harness import RUNS, coleta_base, ler, recalcular
    from cenarios import dados_calculadora, mundo, preencher
    from _metodo_apuracao import ROTULO_CONSUMIDOS, ROTULO_PC, ROTULO_PRINCIPAL
    rot = (ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS)
    arquivos = {}
    for cid, (nome, idx, ajuste, _) in CASOS.items():
        w = mundo(nome)
        if cid in ("A3N_compensacao_entre_itens", "A3_duplo"):
            w.vu0["I2"] = w.vu0["I1"]
            w.q0["I2"] = w.q0["I1"]
            for (item, mes), quantidade in list(w.consumo.items()):
                if item == "I1":
                    w.consumo[("I2", mes)] = quantidade
        wb = coleta_base(dados_calculadora(w))
        preencher(wb, w, rot[idx], rot)
        if ajuste:
            ajuste(wb)
        arq = RUNS / f"gate_{cid}.xlsx"
        wb.save(arq)
        arquivos[cid] = (arq, w)
    recalcular([a for a, _ in arquivos.values()])
    return {cid: (ler(arq), w) for cid, (arq, w) in arquivos.items()}


def _esperado(w, idx):
    from oraculo import vta_fisico_vu_nao_arredondado, vta_hibrido_ciclo_vigente_fisico
    return (w.vta_reconstrucao_financeiro(), vta_hibrido_ciclo_vigente_fisico(w),
            vta_fisico_vu_nao_arredondado(w))[idx]


def _fechado(r):
    return r["MEMORIA_RESULTADOS!B26"] in (None, "") and r.get("py.vta") is None


def _igual(v, esp):
    return v not in (None, "") and abs(D(str(v)) - esp) <= C


@pytest.mark.parametrize("cid", list(CASOS))
def test_vta_oraculo_ou_falha_fechada(resultados, cid):
    nome, idx, _, expectativa = CASOS[cid]
    r, w = resultados[cid]
    esp = _esperado(w, idx)
    emitido = _igual(r["MEMORIA_RESULTADOS!B26"], esp) and _igual(r.get("py.vta"), esp)
    if expectativa == "fechado":
        assert _fechado(r), (cid, r["MEMORIA_RESULTADOS!B26"], r.get("py.vta"))
        if cid.startswith("E"):  # travas 12.33; A1N fecha pela prova BD2
            assert "BLOQUEADO" in str(r.get("MEMORIA_RESULTADOS!BF5")), r.get("MEMORIA_RESULTADOS!BF5")
    elif expectativa == "oraculo":
        assert emitido, (cid, esp, r["MEMORIA_RESULTADOS!B26"], r.get("py.vta"))
    elif expectativa == "saldo_derivado":
        from oraculo import vta_itens_saldo_derivado
        esp = vta_itens_saldo_derivado(w)
        derivado = _igual(r["MEMORIA_RESULTADOS!B26"], esp) and _igual(r.get("py.vta"), esp)
        assert derivado, (cid, esp, r["MEMORIA_RESULTADOS!B26"], r.get("py.vta"))
    else:
        assert emitido or _fechado(r), (cid, esp, r["MEMORIA_RESULTADOS!B26"], r.get("py.vta"))
    # Saldo informado como zero nunca é tratado como ausência.
    if cid.startswith("Z"):
        assert r.get("MEMORIA_RESULTADOS!BF2") == "OK"


@pytest.mark.parametrize("cid", [c for c, v in CASOS.items() if v[1] in (FIN, PC) and (v[3] != "fechado" or c.startswith("E1_"))])
def test_retroativo_igual_ao_oraculo(resultados, cid):
    r, w = resultados[cid]
    esp = w.retro_financeiro()
    assert _igual(r["RESULTADOS!C9"], esp), (cid, esp, r["RESULTADOS!C9"])
    assert _igual(r.get("py.retro"), esp), (cid, esp, r.get("py.retro"))


@pytest.mark.parametrize("cid", [c for c, v in CASOS.items() if v[1] == ITENS])
def test_itens_nao_rotula_decomposicao_como_reconhecido(resultados, cid):
    r, _ = resultados[cid]
    assert r["RESULTADOS!C9"] == "—" and r.get("py.retro") is None


@pytest.mark.parametrize("cid", [c for c, v in CASOS.items() if v[3] != "fechado" or c.startswith("A3N_")])
def test_composicao_resultados_fecha_com_vta(resultados, cid):
    r, _ = resultados[cid]
    if cid.startswith("A3N_"):
        assert _fechado(r) and r.get("py.composicao") is None
        return
    if r["MEMORIA_RESULTADOS!B26"] in (None, ""):
        pytest.skip("VTA não emitido")
    assert r["RESULTADOS!C23"] in (0, 0.0), (cid, r["RESULTADOS!C23"])


@pytest.mark.parametrize("cid", ["E6_AD_novo_fin", "E6_AD_novo_pc", "E6_AD_novo_itens"])
def test_e6_retroativo_reconhecido_nao_publicado(resultados, cid):
    r, _ = resultados[cid]
    assert r["MEMORIA_RESULTADOS!BF9"] == "BLOQUEADO"
    assert r["RESULTADOS!C9"] == "—"
    assert r["RESULTADOS!E9"] == "—"
    assert r.get("py.retro") is None


def test_a3n_divergencia_real_nao_libera_formalizacao(resultados):
    _assert_a3n(resultados, "A3N_posicao_itens_divergente")


@pytest.mark.parametrize("cid", ["A3N_posicao_itens_divergente_mais", "A3N_compensacao_entre_itens"])
def test_a3n_outras_contradicoes_nao_liberam_formalizacao(resultados, cid):
    _assert_a3n(resultados, cid)


def _assert_a3n(resultados, cid):
    r, _ = resultados[cid]
    assert "py.erro" not in r, r.get("py.erro")
    assert r["MEMORIA_RESULTADOS!BB2"] == 0
    assert r["MEMORIA_RESULTADOS!BF11"] == "BLOQUEADO"
    assert r["MEMORIA_RESULTADOS!BF5"] == "BLOQUEADO"
    assert _fechado(r)
    assert all(r["MEMORIA_RESULTADOS!"+a] in (None,"") for a in ("B35","C35","D35"))
    assert r.get("py.a3n") is True and r.get("py.bloq") is True
    assert r.get("py.saldo") is None and r.get("py.composicao") is None
    assert isinstance(r["MEMORIA_RESULTADOS!D33"], (int,float))
    assert isinstance(r["MEMORIA_RESULTADOS!AL11"], (int,float))
    if cid == "A3N_compensacao_entre_itens":
        assert r["MEMORIA_RESULTADOS!BA2"] == -5
        assert r["MEMORIA_RESULTADOS!BA3"] == 5


@pytest.mark.parametrize("cid", ["S1_itens","A3_sem_posicao","A3_duplo","A3_zero"])
def test_a3_fontes_validas_convergem_sem_bloqueio_a3n(resultados, cid):
    from oraculo import q2
    r,w = resultados[cid]
    derivado = cid == "A3_sem_posicao"
    k = w.ciclo_adquirido_na_data(w.corte, limite=w.ciclo_da_data(w.corte))
    esperado = sum((q2(w.saldo_qtd_corte(i) *
        (D(str(w.vu0[i]))*w.fator_item(i,k) if derivado else q2(D(str(w.vu0[i]))*w.fator_item(i,k))))
        for i in w.vu0),D(0))
    assert r["MEMORIA_RESULTADOS!BB2"] == (0 if derivado else 1)
    assert r["MEMORIA_RESULTADOS!BF11"] == "OK" and not r.get("py.a3n")
    assert _igual(r["MEMORIA_RESULTADOS!D35"],esperado)
    assert _igual(r.get("py.saldo"),esperado)
    assert r.get("py.fonte_saldo") == ("consumo_declarado" if derivado else "posicao_medida")
    assert _igual(r.get("py.composicao"),D(str(r.get("py.vta"))))



@pytest.mark.parametrize("pago,esperado", [(1092,"ATUAL"),(100,"BLOQUEADO"),(1000,"BLOQUEADO")])
def test_c4_com_reajustes_formalizados_base_pagamento(tmp_path,pago,esperado):
    # Caso nativo previamente homologado: C1/C2 já concedidos; o pago
    # incorpora ambos. O VTA correto é 11.466, não um bloqueio.
    from harness import recalcular
    from tests.test_vta_referencia_financeiro_segura import _executar_financeiro_ref_e_c4_isolado
    _executar_financeiro_ref_e_c4_isolado(tmp_path,pago,esperado,lambda caminho: recalcular([caminho]))
