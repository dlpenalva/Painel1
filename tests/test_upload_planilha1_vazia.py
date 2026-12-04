import pytest
from openpyxl import Workbook
from _seguranca_xlsx import (
    ABAS_PERMITIDAS, ErroSegurancaXlsx, validar_geometria_workbook,
)

def workbook_com_extra(nome="Planilha1"):
    wb = Workbook()
    wb.remove(wb.active)
    for nome_oficial in sorted(ABAS_PERMITIDAS):
        wb.create_sheet(nome_oficial)
    return wb, wb.create_sheet(nome)

def test_aceita_planilha1_vazia():
    wb, _ = workbook_com_extra()
    validar_geometria_workbook(wb)

@pytest.mark.parametrize("valor", [0, "texto", "=1+1"])
def test_rejeita_planilha1_com_conteudo(valor):
    wb, ws = workbook_com_extra()
    ws["A1"] = valor
    with pytest.raises(ErroSegurancaXlsx):
        validar_geometria_workbook(wb)

def test_rejeita_nome_desconhecido():
    wb, _ = workbook_com_extra("Outra")
    with pytest.raises(ErroSegurancaXlsx):
        validar_geometria_workbook(wb)

def test_rejeita_mais_de_uma_aba_extra():
    wb, _ = workbook_com_extra()
    wb.create_sheet("Outra")
    with pytest.raises(ErroSegurancaXlsx):
        validar_geometria_workbook(wb)
