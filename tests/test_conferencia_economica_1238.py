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
from _seguranca_xlsx import validar_geometria_workbook, validar_xlsx_antes_do_parser
from tests._fabrica_coleta import bytes_coleta_oficial, workbook_coleta_oficial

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


# R19: dados fictícios com o mesmo padrão do caso homologado fora do Git.
def test_r19_pc_candidato_item_quatro_unidades_e_residual():
    wb = _coleta(pcs=[(INICIO, 749.97)])
    rem = wb["itens_Remanesc"]
    rem["C2"] = 12.5
    rem["A19"], rem["B19"], rem["C19"], rem["E19"] = "19", 16, 30, 16
    for linha in range(3, 7):
        rem[f"A{linha}"], rem[f"C{linha}"] = f"N00{linha}", 0
    pc = wb["itens_PC"]
    pc["A46"], pc["B46"], pc["C46"], pc["D46"], pc["F46"] = "PC-046", INICIO, "C0", 120, 140
    c = ce.conferir_consumo_execucao(wb)
    assert (c["fisico"], c["execucao"], c["diferenca"], c["tolerancia"]) == (750, 869.97, 119.97, .03)
    assert c["status"] == ce.CE_PENDENTE and c["impede_formalizacao"]
    d = c["diagnostico"]
    candidato, = d["candidatos"]
    assert (candidato["numero"], candidato["linha"], candidato["ciclo"],
            candidato["valor"], candidato["residual"]) == ("PC-046", 46, "C0", 120, .03)
    item, = d["correspondencias"][120]
    assert (item["item"], item["preco_unitario"], item["quantidade_equivalente"],
            item["consumida"], item["remanescente"]) == ("19", 30, 4, 0, 16)
    assert not d["ambiguo"]
    assert "PC nº PC-046 corresponde a quatro unidades do item 19" in d["orientacao"]
    assert "baixa" in " ".join(d["causas"])

    rem["A20"], rem["B20"], rem["C20"], rem["E20"] = "20", 9, 60, 9
    d = ce.conferir_consumo_execucao(wb)["diagnostico"]
    assert d["ambiguo"]
    assert [(i["item"], i["quantidade_equivalente"]) for i in d["correspondencias"][120]] == [
        ("19", 4), ("20", 2)]


def test_r19_fotografia_repetidos_e_sentido_inverso():
    wb = _coleta(pcs=[(INICIO, 300), (FOTO, 100), (INICIO, 200)])
    pc = wb["itens_PC"]
    pc["A3"] = pc["A2"].value
    c = ce.conferir_consumo_execucao(wb)
    assert (c["sentido"], c["execucao"], c["diferenca"]) == ("inferior", 500, -100)
    d = c["diagnostico"]
    assert d["candidatos"] == [] and d["correspondencias"] == {}
    fora, = d["fora_da_foto"]
    assert fora["linha"] == 3 and "Na data da fotografia" in fora["observacao"]
    assert [pc["linha"] for pc in d["repetidos"]] == [2, 3]
    assert any("Pedidos ausentes" in causa for causa in d["causas"])
    assert "documentos de origem" in d["orientacao"]


def test_r19_sem_divergencia_real_ou_comparavel_e_financeiro():
    for pcs, status_excel in (
        ([(INICIO, 600)], ce.CE_VALIDADO),
        ([(INICIO, 600.01)], ce.CE_PENDENTE),  # apenas a prova dupla diverge
        ([(INICIO, None)], ce.CE_NAO_CONFERIVEL),
    ):
        wb = _coleta(pcs=pcs)
        m = wb["MEMORIA_RESULTADOS"]
        m["BQ1"], m["BQ16"] = "CONFERENCIA_ECONOMICA_1238", status_excel
        assert "diagnostico" not in ce.conferir_consumo_execucao(wb)

    wb = _coleta("Financeiro", competencias=[(datetime(2026, 3, 1), 550, 10, 5)],
                 foto=datetime(2026, 4, 1))
    c = ce.conferir_consumo_execucao(wb)
    assert (c["diferenca"], c["pendente"], c["deducao"]) == (-35, 10, 5)
    assert "competências" in c["diagnostico"]["orientacao"]
    assert "candidatos" not in c["diagnostico"]


def test_r19_excel_diagnostico_compacto_e_aceito_no_upload():
    wb = workbook_coleta_oficial()
    assert validar_xlsx_antes_do_parser(bytes_coleta_oficial())
    validar_geometria_workbook(wb)
    formula = wb["RESULTADOS"]["C13"].value
    assert 'IF(MEMORIA_RESULTADOS!$BQ$16="PENDENTE",' in formula
    assert "Possível origem da diferença" in formula and "WEB (Valor Global)" in formula
    assert wb["CONTROLE"]["B16"].value == "12.22"
