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
    assert fin["T2"].value == (
        "Como preencher o valor mensal? Informe o valor pago na competência em que o serviço ou "
        "fornecimento foi solicitado, independentemente da data de execução ou de pagamento. "
        "Exemplo: se o serviço foi solicitado em março/2025, executado em agosto/2025 e pago em "
        "setembro/2025, registre o valor na competência março/2025. Para competências sem valores "
        "a informar, preencha com R$ 0,00. Não deixe campos vazios.")
    assert "T2:Y11" in {str(r) for r in fin.merged_cells.ranges}
    assert fin["T2"].fill.fgColor.rgb.endswith("FFF2CC")


def test_mensagens_de_entrada_nos_campos_sem_restringir_valores(gerada):
    for aba, faixa, titulo, texto in of.ORIENTACOES:
        dv = _dv(gerada[aba], faixa)
        assert dv.showInputMessage and dv.promptTitle == titulo and dv.prompt == texto, (aba, faixa)
        assert len(titulo) <= 32 and len(texto) <= 255
    for aba, faixa in (("financeiro", "C2:C73"), ("itens_PC", "B2:B5001"), ("itens_PC", "D2:D5001")):
        assert _dv(gerada[aba], faixa).type is None  # só orienta; nada é bloqueado
    assert _dv(gerada["itens_PC"], "G2:G5001").type == "list"  # validação existente preservada
    assert "R$ 0,00" in _dv(gerada["financeiro"], "C2:C73").prompt
    assert "zero explícito" in _dv(gerada["itens_Consumidos"], "E2:E200 G2:G200 I2:I200 K2:K200 M2:M200").prompt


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
