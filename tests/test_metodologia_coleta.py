"""Configuração e apuração diária da remuneração mensal fixa."""
from datetime import date
from decimal import Decimal

import pytest
from openpyxl import Workbook

from _metodologia_coleta import (
    EFETIVOS, INTEGRAL, NATUREZA_DEMANDA, NATUREZA_FIXA, PRO_RATA, ler_metodologia_coleta,
)
from _seguranca_xlsx import validar_geometria_workbook, validar_xlsx_antes_do_parser
from _pro_rata_financeiro import (
    efeito_para_saldo, ler_pro_rata_financeiro, ler_remuneracao_financeira,
)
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
    assert wb["financeiro"]["E2"].value.startswith("=IF(MEMORIA_RESULTADOS!$BT$8,")
    assert wb["MEMORIA_RESULTADOS"]["CH2"].value.startswith('=IF(NOT($BT$8),"",')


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


def _mensalidade(corte=date(2026, 4, 30)):
    wb = Workbook()
    c = wb.active
    c.title = "CONTROLE"
    for ref, valor in {
        "B1": "Financeiro (Mensalidade)", "B16": "12.21",
        "B18": NATUREZA_FIXA, "B19": PRO_RATA, "B51": 100_000,
        "B52": date(2025, 4, 1), "B53": date(2026, 4, 30), "B3": corte,
        "G56": date(2026, 4, 16),
    }.items():
        c[ref] = valor
    wb.create_sheet("MEMORIA_RESULTADOS")["B4"] = "Financeiro"
    p = wb.create_sheet("parametros")
    p["C2"], p["A3"], p["E3"], p["H3"] = date(2025, 4, 1), "Sim", .05, date(2026, 4, 1)
    fin = wb.create_sheet("financeiro")
    fin["A2"], fin["B2"], fin["C2"], fin["G2"] = date(2026, 4, 1), "c1", 100_000, "Sim"
    fin["E2"], fin["F2"] = 102_500, 2_500
    return wb


def test_pro_rata_abril_integra_as_parcelas_financeiras_com_prova_dupla():
    from _leitor_masterfile_v10 import _ler_parcelas_sombra_financeiro

    wb = _mensalidade()
    prova = ler_pro_rata_financeiro(wb)
    item = prova["linhas"][2]
    assert (item["valor"], item["diferenca"], item["motivo"]) == (102_500, 2_500, "")
    assert [(f["inicio"].day, f["fim"].day, f["dias"], f["divisor"],
             f["preco_atualizado"], f["valor"]) for f in item["faixas"]] == [
        (1, 15, 15, 30, 100_000, 50_000), (16, 30, 15, 30, 105_000, 52_500)]
    pago, retro = _ler_parcelas_sombra_financeiro(wb, prova)
    assert (pago["valor"], pago["valor_atualizado"], retro["valor"]) == (100_000, 102_500, 2_500)

    wb["financeiro"]["F2"] = 5_000
    assert "diverge" in ler_pro_rata_financeiro(wb)["linhas"][2]["motivo"]
    wb["financeiro"]["C2"] = 90_000
    assert "pagamento informado difere" in ler_pro_rata_financeiro(wb)["linhas"][2]["motivo"]
    wb["CONTROLE"]["G56"] = None
    assert "data exata" in ler_pro_rata_financeiro(wb)["avisos"][0]


def test_pro_rata_limita_por_vigencia_corte_e_movimento():
    wb = _mensalidade(date(2026, 4, 24))
    c, f = wb["CONTROLE"], wb["financeiro"]
    c["B52"], c["B53"] = date(2026, 4, 10), date(2026, 4, 26)
    c["A56"], c["B56"], c["D56"] = date(2026, 4, 20), 120_000, "Instrumento de teste"
    f["C2"], f["E2"], f["F2"] = 53_333.33, 55_000, 1_666.67
    item = ler_pro_rata_financeiro(wb)["linhas"][2]
    assert [(f["inicio"].day, f["fim"].day, f["valor"]) for f in item["faixas"]] == [
        (10, 15, 20_000), (16, 19, 14_000), (20, 24, 21_000)]
    assert item["diferenca"] == Decimal("1666.67") and not item["motivo"]

    c["B3"] = date(2026, 4, 30)
    item = ler_pro_rata_financeiro(wb)["linhas"][2]
    assert item["faixas"][-1]["fim"].day == 26 and item["valor"] == 63_400
    c["D56"] = None
    assert "instrumento" in ler_pro_rata_financeiro(wb)["avisos"][0]


def test_pro_rata_antes_do_efeito_demanda_e_coleta_anterior():
    wb = _mensalidade(date(2026, 4, 15))
    c, f = wb["CONTROLE"], wb["financeiro"]
    f["C2"], f["E2"], f["F2"] = 50_000, 50_000, 0
    item = ler_pro_rata_financeiro(wb)["linhas"][2]
    assert item["diferenca"] == 0 and not item["motivo"]
    assert efeito_para_saldo(wb, 1, date(2026, 4, 1)) == date(2026, 4, 16)
    c["B18"] = NATUREZA_DEMANDA
    assert ler_pro_rata_financeiro(wb) == {}
    c["B18"], c["B16"] = NATUREZA_FIXA, "12.20"
    assert ler_pro_rata_financeiro(wb) == {}


def test_integral_preserva_abril_e_reajusta_a_primeira_competencia_cheia():
    wb = _mensalidade(date(2026, 5, 31))
    c, f = wb["CONTROLE"], wb["financeiro"]
    c["B19"] = INTEGRAL
    f["E2"], f["F2"] = 100_000, 0
    for col, valor in zip("ABCEFG", (date(2026, 5, 1), "c1", 100_000, 105_000, 5_000, "Sim")):
        f[f"{col}3"] = valor
    itens = ler_remuneracao_financeira(wb)["linhas"]
    assert [(i["valor"], i["diferenca"], i["motivo"]) for i in itens.values()] == [
        (100_000, 0, ""), (105_000, 5_000, ""),
    ]
    assert ler_pro_rata_financeiro(wb) == {}
    f["E2"], f["F2"] = 105_000, 5_000
    assert "diverge" in ler_remuneracao_financeira(wb)["linhas"][2]["motivo"]
    c["G56"] = date(2026, 4, 1)
    assert not ler_remuneracao_financeira(wb)["linhas"][2]["motivo"]


def test_fevereiro_bissexto_31_dias_e_reajuste_anterior():
    wb = _mensalidade(date(2024, 3, 31))
    c, p, f = wb["CONTROLE"], wb["parametros"], wb["financeiro"]
    c["B52"], c["B53"] = date(2022, 1, 1), date(2024, 12, 31)
    p["C2"] = c["B52"].value
    p["H3"], c["G56"] = date(2023, 2, 1), date(2023, 2, 16)
    p["A4"], p["H4"], p["E4"], c["G57"] = "Sim", date(2024, 2, 1), .04, date(2024, 2, 16)
    c["A56"], c["B56"], c["D56"] = date(2024, 3, 17), 110_000, "Aditivo fictício"
    for r, entrada in enumerate((
        (date(2023, 2, 1), "c1", 100_000, 102_321.43, 2321.43, "Sim"),
        (date(2024, 2, 1), "c2", 100_000, 107_027.59, 7027.59, "Sim"),
        (date(2024, 3, 1), "c2", 104_838.71, 110_080.65, 5241.94, "Não"),
    ), 2):
        for col, valor in zip("ABCEFG", entrada):
            f[f"{col}{r}"] = valor
    itens = ler_pro_rata_financeiro(wb)["linhas"]
    assert [[(x["dias"], x["divisor"], x["preco_atualizado"]) for x in item["faixas"]]
            for item in itens.values()] == [
        [(15, 28, 100_000), (13, 28, 105_000)],
        [(15, 29, 105_000), (14, 29, 109_200)],
        [(16, 31, 105_000), (15, 31, 115_500)],
    ]
    assert all(not item["motivo"] for item in itens.values())


@pytest.mark.parametrize("metodo", ["PCs", "Itens"])
def test_pro_rata_fica_inativo_em_metodos_nao_suportados(metodo):
    wb = _mensalidade()
    wb["CONTROLE"]["B1"] = metodo
    # B4 ainda tem o cache financeiro de antes da troca do método.
    assert ler_remuneracao_financeira(wb) == {}
