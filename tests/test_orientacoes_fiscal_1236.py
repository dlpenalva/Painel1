"""Orientações ao fiscal (Coleta 12.17, fechamento 12.36): título de aditivos!G,
mensagens de entrada nos campos de preenchimento e caixa do Financeiro."""
from __future__ import annotations

import io

import pytest
from openpyxl import load_workbook

import _orientacoes_fiscal_1236 as of
from _coleta_oficial import obter_coleta_oficial_bytes


@pytest.fixture(scope="module")
def gerada():
    return load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))


def _dv(ws, faixa):
    return next(d for d in ws.data_validations.dataValidation if str(d.sqref) == faixa)


def test_titulo_da_coluna_g_e_lista_preservada(gerada):
    ad = gerada["aditivos"]
    assert ad["G1"].value == "O PREÇO DO ITEM NOVO CORRESPONDE A QUAL CICLO?"
    dv = _dv(ad, "G2:G200")
    assert (dv.type, dv.formula1) == ("list", '"C0,C1,C2,C3,C4"')  # lista e semântica intactas
    assert ad["P1"].value == "INDICE_BASE_ECONOMICA_VU" and ad.column_dimensions["P"].hidden


def test_texto_aprovado_do_financeiro_na_integra(gerada):
    fin = gerada["financeiro"]
    assert fin["A75"].value is None  # coluna A: exclusiva das competências
    assert fin["B75"].value == (
        "Como preencher o valor mensal? Informe o valor pago na competência em que o serviço ou "
        "fornecimento foi solicitado, independentemente da data de execução ou de pagamento. "
        "Exemplo: se o serviço foi solicitado em março/2025, executado em agosto/2025 e pago em "
        "setembro/2025, registre o valor na competência março/2025. Para competências sem valores "
        "a informar, preencha com R$ 0,00. Não deixe campos vazios.")
    assert "B75:L78" in {str(r) for r in fin.merged_cells.ranges}
    assert fin["B75"].fill.fgColor.rgb.endswith("FFF2CC")
    # Geometria homologada: nenhuma linha ou coluna nova (gate de upload).
    assert fin.max_column == 18 and fin.max_row == 78


def test_mensagens_so_em_validacoes_existentes(gerada):
    for aba, faixa, titulo, texto in of.ORIENTACOES:
        dv = _dv(gerada[aba], faixa)
        assert dv.showInputMessage and dv.promptTitle == titulo and dv.prompt == texto, (aba, faixa)
        assert len(titulo) <= 32 and len(texto) <= 255
    # Mesmas faixas e tipos. 12.43 (RP-10): M, N, O e P com orientação própria e
    # C2:C73 só com mensagem de entrada, sem regra nova.
    assert {str(d.sqref) for d in gerada["itens_PC"].data_validations.dataValidation} == {"G2:G5001"}
    assert _dv(gerada["itens_PC"], "G2:G5001").type == "list"
    assert {str(d.sqref) for d in gerada["financeiro"].data_validations.dataValidation} == {
        "G2:G73", "M2:M73", "O2:O73", "P2:P73", "N2:N73", "C2:C73", "R76", "R77", "R78", "J3", "K11"}
    assert _dv(gerada["financeiro"], "J3").type == "date"  # confirmação do histórico (12.43)
    assert _dv(gerada["financeiro"], "C2:C73").type is None
    assert {_dv(gerada["financeiro"], f"{c}2:{c}73").type for c in "MOP"} == {"decimal"}
    assert {str(d.sqref) for d in gerada["aditivos"].data_validations.dataValidation} == {
        "A2:A200", "D2:D200", "E2:E200", "G2:G200", "H2:H200 M2:M200",
        "Q2:Q200"}  # 12.44: aditivo já incluído no último VTA (Sim/Não)
    assert _dv(gerada["aditivos"], "Q2:Q200").type == "list"


def test_sem_comentarios_e_idempotente(gerada):
    assert all(c.comment is None for ws in gerada.worksheets for row in ws.iter_rows() for c in row)
    antes = len(gerada["itens_PC"].data_validations.dataValidation)
    of.instalar_orientacoes_fiscal(gerada)
    assert len(gerada["itens_PC"].data_validations.dataValidation) == antes
    assert gerada["aditivos"]["G1"].value == of.TITULO_ADITIVOS_G


def test_cabecalho_fora_do_formato_falha_fechado():
    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    wb["aditivos"]["G1"] = "outro"
    with pytest.raises(ValueError):
        of.instalar_orientacoes_fiscal(wb)
