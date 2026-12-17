"""Configuração na Coleta atual, tratamento de colagem e compatibilidade."""
import pytest
from openpyxl import Workbook

from _metodologia_coleta import (
    EFETIVOS, INTEGRAL, NATUREZA_DEMANDA, NATUREZA_FIXA, PRO_RATA, ler_metodologia_coleta,
)
from _seguranca_xlsx import validar_geometria_workbook, validar_xlsx_antes_do_parser
from tests._fabrica_coleta import bytes_coleta_oficial, workbook_coleta_oficial


def test_coleta_gerada_possui_os_campos_e_as_listas_em_controle():
    wb = workbook_coleta_oficial()
    validar_xlsx_antes_do_parser(bytes_coleta_oficial())
    validar_geometria_workbook(wb)
    controle = wb["CONTROLE"]
    assert (controle.max_row, controle.max_column) == (96, 12)
    assert controle.protection.sheet and controle.column_dimensions["J"].hidden
    assert (controle["A18"].value, controle["A19"].value) == (
        "Natureza da remuneração", "Critério de cálculo",
    )
    for ref in ("B18", "B19"):
        assert controle[ref].value is None and not controle[ref].protection.locked
    natureza, = [dv for dv in controle.data_validations.dataValidation if "B18" in dv]
    criterio, = [dv for dv in controle.data_validations.dataValidation if "B19" in dv]
    assert natureza.formula1 == f'"{NATUREZA_FIXA},{NATUREZA_DEMANDA}"'
    assert criterio.formula1 == f'IF($B$18="{NATUREZA_DEMANDA}",$L$58:$L$58,$L$56:$L$58)'
    assert all(dv.type == "list" and dv.showErrorMessage and dv.errorStyle == "stop"
               for dv in (natureza, criterio))
    assert [controle[f"L{lin}"].value for lin in (56, 57, 58)] == [INTEGRAL, PRO_RATA, EFETIVOS]


@pytest.mark.parametrize("criterio", [INTEGRAL, PRO_RATA, EFETIVOS])
def test_remuneracao_fixa_reconhece_o_criterio_escolhido(criterio):
    controle = Workbook().active
    controle["B18"], controle["B19"] = NATUREZA_FIXA, criterio
    assert ler_metodologia_coleta(controle, "12.21") == {
        "natureza": NATUREZA_FIXA, "criterio": criterio, "aviso": "",
    }


def test_sob_demanda_nao_assume_proporcionalidade_e_legado_preserva_metodologia():
    controle = Workbook().active
    controle["B18"] = NATUREZA_DEMANDA
    for escolha in (PRO_RATA, INTEGRAL, None, EFETIVOS):
        controle["B19"] = escolha
        atual = ler_metodologia_coleta(controle, "12.21")
        assert atual["criterio"] == EFETIVOS
        assert bool(atual["aviso"]) == (escolha != EFETIVOS)
        assert ler_metodologia_coleta(controle, "12.20") is None
        assert ler_metodologia_coleta(controle, None) is None

    controle["B18"], controle["B19"] = None, PRO_RATA
    sem_natureza = ler_metodologia_coleta(controle, "12.21")
    assert sem_natureza["criterio"] is None
    assert "CONTROLE!B18" in sem_natureza["aviso"]
