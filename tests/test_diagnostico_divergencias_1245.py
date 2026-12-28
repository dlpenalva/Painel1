"""Cl8us 12.45, Bloco 2 — diagnóstico das divergências físico-financeiras. Dados sintéticos, contas feitas à mão."""
from __future__ import annotations

import copy
import os
import re
import sys
from datetime import datetime as D
from pathlib import Path

import pytest
from openpyxl import Workbook

import _conferencias_execucao as ce
import _diagnostico_divergencias_1245 as dg
from test_conferencia_economica_1238 import INICIO, _coleta

FOTO = D(2026, 4, 1)


def _financeiro(*meses, itens=()):
    """Consumo físico de R$ 600,00 (60 un. a R$ 10,00), mais ``itens``: (nome, contratado, preço, saldo)."""
    wb = _coleta("Financeiro", competencias=meses, foto=FOTO)
    for r, (nome, base, preco, saldo) in enumerate(itens, 3):
        for c, v in zip("ABCE", (nome, base, preco, saldo)):
            wb["itens_Remanesc"][f"{c}{r}"] = v
    return wb


def _diagnosticar(wb):
    leitura = {"conferencia_economica": ce.conferir_consumo_execucao(wb)}
    antes = copy.deepcopy(leitura)
    d = dg.diagnosticar(wb, leitura)
    assert leitura == antes  # só informa: conferência e situação ficam como estavam
    return d


def test_pagamento_igual_a_diferenca_e_apontado_com_celula_e_competencia():
    # 600 + 137,50 pagos contra 600 consumidos: a diferença é o próprio lançamento de 02/2026.
    divergencia, = _diagnosticar(_financeiro((D(2026, 1, 1), 600, None, None), (D(2026, 2, 1), 137.5, None, None)))["divergencias"]
    assert divergencia["diferenca"] == 137.5 and divergencia["sentido"] == "O financeiro supera o consumo físico"
    h = divergencia["hipoteses"][0]
    assert (h["evidencia"], h["onde"], h["competencia"]) == (dg.EXATA, "financeiro!C3", "02/2026")
    assert "pode estar repetido" in h["texto"].lower()


def test_dois_pagamentos_iguais_nao_viram_duplicidade():
    d = _diagnosticar(_financeiro((D(2026, 1, 1), 600, None, None), (D(2026, 2, 1), 600, None, None)))
    hipoteses = d["divergencias"][0]["hipoteses"]
    assert [h["evidencia"] for h in hipoteses if h["onde"].startswith("financeiro!C")] == [dg.INDICIO] * 2
    assert not d["cuidados"]
    assert not any(p in str(d).lower() for p in ("comprovada", "duplicidade"))


def test_reajuste_ja_contido_no_pagamento_pede_cuidado():
    wb = _financeiro((D(2026, 1, 1), 300, None, None), (D(2026, 2, 1), 330, None, None))
    for r, delta in ((2, None), (3, 33)):  # 330 = 300 x 1,10: sobra 30, e DELTA é 33
        wb["financeiro"][f"B{r}"], wb["financeiro"][f"F{r}"] = "c0", delta
    h = _diagnosticar(wb)["divergencias"][0]["hipoteses"][0]
    assert h["cuidado"] and h["evidencia"] == dg.EXATA and "contado de novo" in h["texto"]


def test_item_inteiro_nao_pago_e_quantidade_equivalente():
    # Item B: 20 un. a R$ 7,25 = R$ 145,00 consumidos e não pagos. Item C: 5 un. a R$ 29,00 dá o mesmo valor.
    wb = _financeiro((D(2026, 1, 1), 600, None, None), itens=(("B", 50, 7.25, 30), ("C", 10, 29, 10)))
    divergencia, = _diagnosticar(wb)["divergencias"]
    assert divergencia["diferenca"] == 145 and divergencia["sentido"] == "O consumo físico supera o financeiro"
    itens = [h for h in divergencia["hipoteses"] if h.get("item")]
    assert [(h["item"], h["evidencia"]) for h in itens] == [("B", dg.EXATA)]  # C não teve consumo: não explica


def test_quantidade_exige_unidade_inteira_e_saldo_disponivel():
    sobra = lambda saldo: _diagnosticar(_financeiro(
        (D(2026, 1, 1), 600, None, None), (D(2026, 2, 1), 50, None, None), (D(2026, 3, 1), 45, None, None),
        itens=(("B", saldo, 9.5, saldo),)))["divergencias"][0]["hipoteses"]
    assert any(h.get("item") == "B" and "10 un." in h["texto"] and h["evidencia"] == dg.INDICIO for h in sobra(10))
    assert not any(h.get("item") == "B" for h in sobra(9)) and not any(h.get("item") == "B" for h in sobra(10.5))


def test_muitas_coincidencias_nao_orientam_e_o_limite_e_quatro():
    itens = tuple((f"I{n}", 100, 5, 100) for n in range(4))
    d = _diagnosticar(_financeiro((D(2026, 1, 1), 630, None, None), (D(2026, 2, 1), 5, None, None), itens=itens))
    hipoteses = d["divergencias"][0]["hipoteses"]
    assert not any(str(h.get("item")).startswith("I") for h in hipoteses) and 1 <= len(hipoteses) <= dg.MAXIMO


def test_competencia_vazia_e_apontada_sem_ser_tratada_como_zero():
    d = _diagnosticar(_financeiro((D(2026, 1, 1), 550, None, None), (D(2026, 2, 1), None, None, None)))
    h = d["divergencias"][0]["hipoteses"][0]
    assert h["evidencia"] == dg.DOCUMENTAL and "02/2026" in h["texto"] and "não prova" in h["texto"]


def test_sem_diferenca_nao_ha_diagnostico():
    assert _diagnosticar(_financeiro((D(2026, 1, 1), 600, None, None))) == {}


def test_pcs_reaproveitam_os_candidatos_e_avisam_mesmo_valor_e_data():
    wb = _coleta(pcs=[(INICIO, 480), (INICIO, 120), (INICIO, 120)])
    d = _diagnosticar(wb)
    assert d["metodo"] == "PCs" and d["divergencias"][0]["diferenca"] == 120
    assert {h["evidencia"] for h in d["divergencias"][0]["hipoteses"]} == {dg.INDICIO}  # dois candidatos: nenhum é exato
    cuidado, = d["cuidados"]
    assert "PC3, PC4" in cuidado["texto"] and "são pedidos diferentes?" in cuidado["pergunta"]


def test_pagamentos_e_pcs_com_totais_diferentes_e_ajuste_igual_ao_retroativo():
    wb = _financeiro((D(2026, 1, 1), 600, None, None))
    wb["itens_PC"]["A2"], wb["itens_PC"]["B2"], wb["itens_PC"]["D2"], wb["itens_PC"]["G2"] = "PC-1", INICIO, 580, "Sim"
    wb["MEMORIA_RESULTADOS"]["B24"], wb["MEMORIA_RESULTADOS"]["B16"] = 77.7, 77.7
    textos = [c["texto"] for c in _diagnosticar(wb)["cuidados"]]
    assert len(textos) == 2 and "R$ 600,00" in textos[0] and "R$ 580,00" in textos[0] and "R$ 77,70" in textos[1]


def test_itens_compara_consumo_declarado_e_posicao_fisica():
    wb = Workbook()
    wb.active.title = "MEMORIA_RESULTADOS"
    wb["MEMORIA_RESULTADOS"]["B4"] = "Itens"
    c = wb.create_sheet("CICLO_EM_EXECUCAO")
    c["D5"] = D(2026, 12, 31)
    for r, (item, dif) in enumerate((("A", 3), ("B", 0), ("C", -10)), 13):
        c[f"A{r}"], c[f"E{r}"], c[f"M{r}"], c[f"N{r}"] = item, 11, dif, 1
    d = dg.diagnosticar(wb, {})
    divergencia, = d["divergencias"]
    assert divergencia["diferenca"] == 143 and [h["item"] for h in divergencia["hipoteses"]] == ["C", "A"]
    assert "a menos" in divergencia["hipoteses"][0]["texto"] and "a mais" in divergencia["hipoteses"][1]["texto"]


@pytest.mark.parametrize("linhas, repetida", [
    ([("1.1", D(2026, 5, 1), "Acréscimo", 10), ("1.1", D(2026, 5, 1), "Acréscimo", 10)], True),
    ([("1.1", D(2026, 5, 1), "Acréscimo", 10), ("1.10", D(2026, 5, 1), "Acréscimo", 10)], False),
    ([("1.1", D(2026, 5, 1), "Acréscimo", 10), ("1.1", D(2026, 6, 1), "Acréscimo", 10)], False),
    ([("1.1", D(2026, 5, 1), "Acréscimo", 10), ("1.1", D(2026, 5, 1), "Supressão", 10)], False),
    ([("1.1", D(2026, 5, 1), "Acréscimo", 10), ("1.1", D(2026, 5, 1), "Acréscimo", 12)], False)])
def test_aditivo_repetido_so_com_os_quatro_campos_iguais(linhas, repetida):
    wb = Workbook()
    ad = wb.create_sheet("aditivos")
    for r, valores in enumerate(linhas, 2):
        for coluna, v in zip("ABDE", valores):
            ad[f"{coluna}{r}"] = v
    assert dg.linhas_de_aditivo_repetidas(wb) == ([("1.1", [2, 3])] if repetida else [])


def test_mensagem_pergunta_sem_afirmar_causa():
    d = _diagnosticar(_financeiro((D(2026, 1, 1), 550, None, None), (D(2026, 2, 1), None, None, None)))
    texto = dg.mensagem_ao_fiscal(d)
    assert "R$ 50,00" in texto and "[CONTRATO: a preencher]" in texto and "financeiro!C3" in texto
    assert "não indicam, por si, erro" in texto and texto.count("?") >= 2
    assert not re.search(r"multa|glosa|concilia", texto + str(d), re.I)
    assert dg.mensagem_ao_fiscal({}) == ""


def test_web_mostra_hipoteses_e_mensagem_sem_o_quadro_da_planilha():
    fonte = (Path(__file__).parents[1] / "pages/03_Valor_Global.py").read_text(encoding="utf-8")
    trecho = fonte[fonte.index("def _render_diagnostico_divergencias"):fonte.index("def _render_conferencia_economica")]
    assert "Gerar solicitação de esclarecimento ao fiscal" in trecho and "CUIDADO" in trecho
    assert "Base física monetizada" not in trecho


@pytest.mark.parametrize("celulas, esperado", [
    ({"CF8": "DIVERGENTE", "CF6": -40, "CF2": "PERIODO"}, (-40, True)),
    ({"CF8": "DIVERGENTE", "CF6": 12.5, "CF2": "CONTRATO"}, (12.5, False)),
    ({"CG9": "CORREÇÃO NECESSÁRIA — VTA indisponível.", "CG2": False, "CG6": 100, "CG8": 70}, (30, True)),
    ({"CG9": "CORREÇÃO NECESSÁRIA — VTA indisponível.", "CG2": True, "CG5": 9}, (9, False)),
    ({"CG9": "INFORMAÇÃO INSUFICIENTE — VTA indisponível.", "CG2": False, "CG6": 100, "CG8": 70}, None), ({}, None)])
def test_diferenca_no_corte_segue_a_conferencia_da_coleta(celulas, esperado):
    wb = Workbook()
    m = wb.create_sheet("MEMORIA_RESULTADOS")
    for celula, v in celulas.items():
        m[celula] = v
    obtido = dg._diferenca_no_corte(wb, {})
    assert (obtido and (float(obtido[0]), obtido[1])) == esperado


def test_nao_pago_ja_somado_a_conferencia_nao_explica_falta_de_pagamento():
    x = dict(linha=5, data=D(2026, 3, 1).date(), ciclo="C1", vazio=False, pago=dg.Decimal(10), delta=None, pendente=dg.Decimal(80), deducao=None)
    assert dg._por_competencia([x], dg.Decimal(80), False, True) == []
    assert dg._por_competencia([x], dg.Decimal(80), False, False)[0]["onde"] == "financeiro!M5"
    duplo, = dg._por_competencia([x], dg.Decimal(80), True, True)
    assert duplo["cuidado"] and "dentro do valor pago" in duplo["texto"]


@pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION") != "1", reason="Excel nativo sob opt-in")
def test_excel_e_python_impedem_vta_oficial_com_aditivo_repetido(tmp_path):
    """Mesma Coleta com e sem a repetição: só a repetida perde o VTA oficial, pelos dois caminhos."""
    from openpyxl import load_workbook
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _metodo_apuracao import ROTULO_CONSUMIDOS, ROTULO_PC, ROTULO_PRINCIPAL
    from _seguranca_documental import situacao_vta
    from tests._excel_com import com_abrir, com_metodo, excel_privado
    from tests._vta_1243 import com_regra_das_casas
    auditoria = str(Path(__file__).parents[1] / "tools/auditoria_economica")
    if auditoria not in sys.path:
        sys.path.insert(0, auditoria)
    from cenarios import dados_calculadora, mundo, preencher
    from harness import coleta_base
    w = mundo("AD_acrescimo_C3")
    for nome in ("unico", "repetido"):
        wb = coleta_base(dados_calculadora(w))
        preencher(wb, w, ROTULO_CONSUMIDOS, (ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS))
        com_regra_das_casas(wb, itens=True)
        if nome == "repetido":
            for coluna in "ABDEGH":
                wb["aditivos"][f"{coluna}3"] = wb["aditivos"][f"{coluna}2"].value
        wb.save(tmp_path / f"{nome}.xlsx")

    def calcular(app):
        for nome in ("unico", "repetido"):
            livro = com_abrir(app, tmp_path / f"{nome}.xlsx")
            com_metodo(app, "CalculateFullRebuild")
            livro.SaveCopyAs(str((tmp_path / f"{nome}_r.xlsx").resolve()))
            com_metodo(livro, "Close", False)

    with excel_privado() as sessao:
        calcular(sessao.app)
    for nome, oficial in (("unico", True), ("repetido", False)):
        m = load_workbook(tmp_path / f"{nome}_r.xlsx", data_only=True)["MEMORIA_RESULTADOS"]
        resultado, _ = processar_coleta_oficial_runtime((tmp_path / f"{nome}_r.xlsx").read_bytes())
        situacao = situacao_vta(resultado)
        assert (m["B336"].value, m["CH5"].value == "OFICIAL") == (not oficial, oficial), nome
        assert situacao["oficial"] is situacao["formaliza"] is oficial, nome


def test_pcs_a_menos_apontam_pedido_ainda_nao_somado():
    # Consumo 600; PCs anteriores 480 (360 + 120). O de 120 já está na soma; o posterior, de 120, não.
    d = _diagnosticar(_coleta(pcs=[(INICIO, 360), (INICIO, 120), (D(2026, 4, 20), 120)]))
    pedidos = [h for h in d["divergencias"][0]["hipoteses"] if "PC" in h["texto"] and h["evidencia"] != dg.GERAL]
    assert len(pedidos) == 1 and "não entrou na soma" in pedidos[0]["texto"] and pedidos[0]["onde"] == "itens_PC, linha 4"


def test_pendente_ja_somado_na_fotografia_nao_vira_explicacao():
    d = _diagnosticar(_financeiro((D(2026, 1, 1), 440, 80, None)))
    assert d["divergencias"][0]["diferenca"] == 80
    assert not any(h["onde"] == "financeiro!M2" for h in d["divergencias"][0]["hipoteses"])


def test_consumo_no_corte_usa_quantidade_e_nao_valor():
    wb = _financeiro((D(2026, 1, 1), 600, None, None))
    ce = wb["CICLO_EM_EXECUCAO"] if "CICLO_EM_EXECUCAO" in wb.sheetnames else wb.create_sheet("CICLO_EM_EXECUCAO")
    if "aditivos" not in wb.sheetnames:
        wb.create_sheet("aditivos")
    ce["A13"], ce["C13"], ce["D13"], ce["F13"] = wb["itens_Remanesc"]["A2"].value, 30, 10, 110
    item, = dg._itens_no_corte(wb, True, FOTO.date())
    assert item["consumo"] == 10
    assert not dg._por_item([item], dg.Decimal(500), False)
    assert dg._por_item([item], dg.Decimal(100), False)[0]["evidencia"] == dg.EXATA


def test_ciclo_com_mesma_base_usa_o_preco_pago(monkeypatch):
    import _mesma_base_1243
    wb = _financeiro((D(2026, 1, 1), 600, None, None))
    wb["MEMORIA_RESULTADOS"]["CH13"] = "MESMA_BASE_DE_PRECO"
    monkeypatch.setattr(_mesma_base_1243, "fator_concedido", lambda *_: 1.1)
    assert [x["preco"] for x in dg._itens(wb, 1, None)] == [dg.Decimal("11.00")]
