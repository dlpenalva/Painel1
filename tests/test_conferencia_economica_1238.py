"""Cl8us 12.38 / Coleta 12.19 — conferência econômica, fotografia e terminologia.

Cenários mínimos do pacote: (1) PCs/Financeiro maior que o consumo físico,
(2) menor, (3) valores correspondentes, (4) fontes não comparáveis e (5)
fotografia deslocada do início do ciclo, com e sem reconstrução do impacto.
A planilha real do pacote é a evidência principal (homologação no Excel);
aqui só o comportamento novo, com fontes mínimas montadas em memória.
"""
from __future__ import annotations

from datetime import datetime

import pytest
from openpyxl import Workbook

import _conferencias_execucao as ce
from _apresentacao_1238 import formula_rotulo_referencia, ocorrencias_terminologia
from _fotografias_economicas import _rotulo
from _politica_entrega_segura import classificar_bloqueios_documentais
from tests._fabrica_coleta import workbook_coleta_oficial

INICIO, EFEITO, FOTO, CORTE = (datetime(2026, 2, 1), datetime(2026, 4, 1),
                               datetime(2026, 4, 9), datetime(2026, 10, 2))
TITULO_PCS = "ATENÇÃO! Pedidos de Compra em valor superior ao valor das quantidades consumidas."
TITULO_FIN = "ATENÇÃO! Valores financeiros superiores ao valor das quantidades consumidas."


def _coleta(metodo="PCs", pcs=(), competencias=(), foto=FOTO, aditivos=()):
    """Fontes mínimas: um item (100 contratadas x R$ 10,00; 40 remanescentes
    na fotografia de C1) -> consumo físico valorizado de R$ 600,00."""
    wb = Workbook()
    wb.active.title = "MEMORIA_RESULTADOS"
    wb["MEMORIA_RESULTADOS"]["B4"] = metodo
    c = wb.create_sheet("CONTROLE")
    c["B2"], c["B3"] = "C1", CORTE
    p = wb.create_sheet("parametros")
    p["A3"], p["C3"], p["H3"], p["I3"] = "Sim", INICIO, EFEITO, foto
    r = wb.create_sheet("itens_Remanesc")
    r["A2"], r["B2"], r["C2"], r["E2"] = "N001", 100, 10.0, 40
    pc = wb.create_sheet("itens_PC")
    for i, (data, valor) in enumerate(pcs, start=2):
        pc[f"A{i}"], pc[f"B{i}"], pc[f"D{i}"] = f"PC{i}", data, valor
    fin = wb.create_sheet("financeiro")
    for i, (data, pago, pendente, deducao) in enumerate(competencias, start=2):
        fin[f"A{i}"], fin[f"C{i}"], fin[f"M{i}"], fin[f"O{i}"] = data, pago, pendente, deducao
    ad = wb.create_sheet("aditivos")
    for i, data in enumerate(aditivos, start=2):
        ad[f"A{i}"], ad[f"B{i}"] = "N001", data
    return wb


# (1) execução maior que o consumo físico ----------------------------------

def test_pcs_superiores_ao_consumo_ficam_pendentes_sem_compensacao():
    wb = _coleta(pcs=[(datetime(2026, 3, 1), 400.0), (datetime(2026, 4, 8), 250.0),
                      (datetime(2026, 4, 9), 999.0)])  # na data da foto: fora
    c = ce.conferir_consumo_execucao(wb)
    assert c["status"] == ce.CE_PENDENTE and c["rotulo"] == "Pendente de confirmação"
    assert (c["fisico"], c["execucao"], c["diferenca"]) == (600.0, 650.0, 50.0)
    assert c["sentido"] == "superior" and c["titulo"] == TITULO_PCS
    assert c["data_referencia"] == "2026-04-09" and "09/04/2026" in c["mensagem"]
    assert "R$ 50,00 (8,33%)" in c["mensagem"]
    assert "Nenhuma compensação" in c["orientacao"] and c["impede_formalizacao"]
    bloqueios = classificar_bloqueios_documentais({"conferencia_economica": c})
    assert [(list(b["afeta"]), b["categoria"]) for b in bloqueios] == [(["vta"], "pendente_confirmacao")]

    wb["itens_Remanesc"]["E2"] = 100
    sem_consumo = ce.conferir_consumo_execucao(wb)
    assert sem_consumo["status"] == ce.CE_PENDENTE
    assert sem_consumo["diferenca"] == 650.0 and sem_consumo["percentual"] is None
    assert "R$ 650,00 (percentual não determinável" in sem_consumo["mensagem"]


def test_financeiro_superior_ao_consumo_usa_titulo_proprio():
    wb = _coleta("Financeiro", competencias=[(datetime(2026, 3, 1), 700.0, None, None),
                                            (datetime(2026, 4, 1), 5000.0, None, None)],
                 foto=datetime(2026, 4, 1))
    c = ce.conferir_consumo_execucao(wb)
    assert c["status"] == ce.CE_PENDENTE and c["titulo"] == TITULO_FIN
    assert c["diferenca"] == 100.0 and c["impede_formalizacao"]


# (2) execução menor que o consumo físico ----------------------------------

def test_pcs_inferiores_ao_consumo_nao_presumem_a_causa():
    c = ce.conferir_consumo_execucao(_coleta(pcs=[(datetime(2026, 3, 1), 550.0)]))
    assert c["status"] == ce.CE_PENDENTE and c["sentido"] == "inferior"
    assert c["diferenca"] == -50.0 and c["titulo"].startswith("ATENÇÃO! Valor das quantidades consumidas")
    assert "a causa não é presumida" in c["orientacao"] and c["impede_formalizacao"]


# (3) valores correspondentes ----------------------------------------------

@pytest.mark.parametrize("valor, arredondamento", [(600.0, False), (600.01, True)])
def test_valores_correspondentes_e_arredondamento_validam(valor, arredondamento):
    c = ce.conferir_consumo_execucao(_coleta(pcs=[(datetime(2026, 3, 1), valor)]))
    assert c["status"] == ce.CE_VALIDADO and c["arredondamento"] is arredondamento
    assert not c["impede_formalizacao"]
    assert classificar_bloqueios_documentais({"conferencia_economica": c}) == []


def test_financeiro_com_deducao_e_pendencia_valida_com_ressalva():
    wb = _coleta("Financeiro", competencias=[(datetime(2026, 3, 1), 550.0, 30.0, 20.0)],
                 foto=datetime(2026, 4, 1))
    c = ce.conferir_consumo_execucao(wb)
    assert c["status"] == ce.CE_RESSALVA and c["rotulo"] == "Validado com ressalva"
    assert not c["impede_formalizacao"]


# (4) fontes não comparáveis -----------------------------------------------

def test_fontes_nao_comparaveis_nao_conferem_nem_bloqueiam():
    aditivo = _coleta(pcs=[(datetime(2026, 3, 1), 900.0)], aditivos=[datetime(2026, 3, 15)])
    competencia = _coleta("Financeiro", competencias=[(datetime(2026, 3, 1), 900.0, None, None)])
    sem_itens = _coleta(pcs=[(datetime(2026, 3, 1), 900.0)])
    sem_itens["itens_Remanesc"]["A2"] = None
    for wb, codigo in ((aditivo, "MOVIMENTOS"), (competencia, "COMPETENCIA"), (sem_itens, "ITENS")):
        c = ce.conferir_consumo_execucao(wb)
        assert (c["status"], c["motivo_codigo"]) == (ce.CE_NAO_CONFERIVEL, codigo)
        assert c["rotulo"] == "Não foi possível conferir" and not c["impede_formalizacao"]


# (5) fotografia deslocada, com e sem reconstrução ---------------------------

def test_fotografia_deslocada_nao_e_abertura_contratual():
    deslocada = _coleta(pcs=[(datetime(2026, 2, 10), 600.0)])
    no_inicio = _coleta(pcs=[(datetime(2026, 2, 10), 600.0)], foto=INICIO)
    assert _rotulo(61, deslocada) == "Fotografia física C1"
    assert _rotulo(61, no_inicio) == "Abertura C1"
    # A conferência usa a data da própria fotografia (bases compatíveis).
    assert ce.conferir_consumo_execucao(deslocada)["status"] == ce.CE_VALIDADO
    # Na abertura de 01/02 o PC de 10/02 é posterior: nada antes da foto.
    assert ce.conferir_consumo_execucao(no_inicio)["status"] == ce.CE_PENDENTE


def test_coleta_gerada_impacto_nao_apurado_so_sem_reconstrucao():
    wb = workbook_coleta_oficial()
    g = wb["GRAFICOS"]
    # Com reconstrução (impacto numérico em AU201) o valor é exibido; sem ela,
    # "não apurado" com motivo; ciclo fora da apuração continua "—".
    assert g["I22"].value.startswith(
        "=IF(ISNUMBER(MEMORIA_RESULTADOS!$AU$201),MEMORIA_RESULTADOS!$AU$201,")
    assert '"não apurado","—"))' in g["I22"].value
    assert "Impacto monetário não apurado em C1. Motivo: " in g["A26"].value
    assert "a fotografia física é de " in g["A26"].value
    assert wb["RESULTADOS"]["B68"].value == formula_rotulo_referencia(1)
    assert g["A61"].value == formula_rotulo_referencia(1)


# Coleta 12.19: terminologia, hipotéticos e CONTROLE --------------------------

def test_coleta_gerada_sem_terminologia_nem_hipoteticos():
    wb = workbook_coleta_oficial()
    assert ocorrencias_terminologia(wb) == []
    det, m = wb["RESULTADOS_DETALHE"], wb["MEMORIA_RESULTADOS"]
    assert det["B12"].value is None and det["C23"].value is None and det["D23"].value is None
    for ref in ("G17", "H17", "G20", "H20"):
        assert "$88" not in det[ref].value and "$89" not in det[ref].value
    assert "$BP$8" in m["W48"].value and "$BP$8" in m["W50"].value
    assert m["BQ1"].value == "CONFERENCIA_ECONOMICA_1238"
    assert 'ISNUMBER($BQ$18)' in m["BQ22"].value
    for motivo in ce.CE_MOTIVOS.values():
        assert motivo in m["BQ22"].value
    controle = wb["CONTROLE"]
    assert "EM TESTE" not in controle["D13"].value and "OPCIONAL" in controle["D13"].value
    fonte = lambda ref: (controle[ref].font.b, controle[ref].font.i, controle[ref].font.sz)
    assert fonte("A16") == fonte("A17") == fonte("A14") and fonte("B16") == fonte("B14")
