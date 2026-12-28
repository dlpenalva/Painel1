"""Guia, percentuais e segurança no arquivo realmente gerado."""
from io import BytesIO

import pytest
from openpyxl import Workbook, load_workbook

from _coleta_oficial import obter_coleta_oficial_bytes
from _seguranca_xlsx import (
    ABAS_PERMITIDAS, LIMITE_LINHAS_GRAFICOS, XlsxLimiteError, validar_geometria_workbook,
    validar_xlsx_antes_do_parser,
)


@pytest.fixture(scope="module")
def wb():
    dados = obter_coleta_oficial_bytes()
    validar_xlsx_antes_do_parser(dados)
    plan = load_workbook(BytesIO(dados), data_only=False)
    validar_geometria_workbook(plan)
    return plan


def test_guia_visual_real_preserva_resultados(wb):
    assert wb.sheetnames[-2:] == ["RESULTADOS", "GRAFICOS"]
    guia = wb["GRAFICOS"]
    assert guia.sheet_state == "visible"
    assert guia.protection.sheet
    assert guia.max_row <= LIMITE_LINHAS_GRAFICOS == 80 and guia.max_column <= 10
    assert "REPT(" in guia["E6"].value and "REPT(" in guia["E25"].value
    assert "parametros!$E$3" in guia["E6"].value
    assert "RESULTADOS!$D$67" in guia["E13"].value
    assert "MEMORIA_RESULTADOS!$AT$6" in guia["E21"].value
    assert "MEMORIA_RESULTADOS!$AU$201" in guia["E22"].value
    assert "MEMORIA_RESULTADOS!$AX$201" in guia["E25"].value
    assert "Impacto monetário" in guia["A20"].value
    assert all(guia.row_dimensions[r].hidden for r in range(28,68))
    assert not any(guia.row_dimensions[r].hidden for r in range(1,28))
    # 12.14: gráfico 04 (linhas 69-80) visível e impresso; 28-67 seguem ocultas.
    assert not any(guia.row_dimensions[r].hidden for r in range(69,81))
    assert "A1:J80" in guia.print_area.replace("$","")
    assert "R$" in wb["CONTROLE"]["G8"].number_format
    assert "não é VTA" in guia["A29"].value
    assert guia["F35"].value == '=IF(ISNUMBER(RESULTADOS!D71),RESULTADOS!D71,"")'
    assert "a conferir" in guia["A43"].value
    assert "MEMORIA_RESULTADOS!W48" in guia["G43"].value
    assert "MEMORIA_RESULTADOS!W50" in guia["G44"].value
    assert "não estão disponíveis" in guia["A46"].value


def test_percentual_historico_nao_confunde_fator(wb):
    p = wb["parametros"]
    for r in range(3, 7):
        assert p[f"E{r}"].number_format == "0.00%"
        assert p[f"F{r}"].data_type == "f"
        assert p[f"F{r}"].number_format != "0.00%"
    assert any("E3:E6" == str(dv.sqref) and dv.type == "custom"
               and "ROUND(E3,4)" in dv.formula1
               for dv in p.data_validations.dataValidation)
    assert wb["RESULTADOS"]["F6"].number_format == "0.00%"
    assert wb["RESULTADOS"]["G9"].number_format == "0.00%"


def test_alerta_condicional_sem_reescrever_o_vta(wb):
    assert "GRAFICOS" in wb["RESULTADOS"]["C13"].value
    assert "MEMORIA_RESULTADOS!$W$51" in wb["RESULTADOS"]["C13"].value
    assert "B26" in str(wb["MEMORIA_RESULTADOS"]["B26"].coordinate)
    assert "$D$20+B21+D35" in wb["MEMORIA_RESULTADOS"]["B26"].value


@pytest.mark.parametrize("violacao", ["coluna", "linha", "oculta"])
def test_guia_tem_orcamento_proprio_restrito(violacao):
    plan = Workbook()
    plan.remove(plan.active)
    for nome in sorted(ABAS_PERMITIDAS):
        plan.create_sheet(nome)["A1"] = nome
    validar_geometria_workbook(plan)
    guia = plan["GRAFICOS"]
    if violacao == "coluna":
        guia["K1"] = "fora"
    elif violacao == "linha":
        guia[f"A{LIMITE_LINHAS_GRAFICOS + 1}"] = "fora"
    else:
        guia.sheet_state = "hidden"
    with pytest.raises(XlsxLimiteError):
        validar_geometria_workbook(plan)


def test_guia_sem_comentarios_e_mensagens_idempotentes(wb):
    from _conferencias_execucao import aplicar_conferencias
    from _guia_visual_vta import formula_alerta_vta, formula_observacao_vta
    from _conferencias_execucao import FORMULAS_MENSAGENS_1243
    assert wb["CONTROLE"]["G18"].comment is None
    assert wb["CONTROLE"]["G19"].comment is None
    assert wb["itens_Remanesc"]["BJ1"].comment is None
    anterior=(wb["RESULTADOS"]["C13"].value,wb["RESULTADOS"]["D20"].value)
    aplicar_conferencias(wb)
    assert anterior==(wb["RESULTADOS"]["C13"].value,wb["RESULTADOS"]["D20"].value)
    from tests._extensoes_coleta_1214 import TRAVAS_1233
    cond,novo=TRAVAS_1233[("RESULTADOS","D20")]  # 12.33: trava econômica externa
    # 12.38: alerta da conferência econômica antes de C13; datas de D20 no
    # formato independente do idioma do Excel.
    from _apresentacao_1238 import formula_data_neutra
    from _conferencias_execucao import PREFIXO_ALERTA_C13
    from tests._extensoes_coleta_1214 import c13_corte_mensal
    from tests._extensoes_coleta_1214 import situacao_1243
    from tests._camada_1244 import com_continuidade  # 12.44: envoltório externo exato
    assert anterior==(situacao_1243("C13",c13_corte_mensal(PREFIXO_ALERTA_C13+formula_alerta_vta(FORMULAS_MENSAGENS_1243["C13"])[1:])),
                      com_continuidade("D20",formula_data_neutra(f"=IF({cond},{novo},{formula_observacao_vta()[1:]})")))


def test_terminologia_conferencia_preserva_chaves_e_formulas(wb):
    from _terminologia_apresentacao import texto_conferencia, padronizar_textos_coleta
    assert texto_conferencia("Reconciliação de valores")=="Conferência de valores"
    assert texto_conferencia("RECONCILIACAO DE EVIDENCIAS")=="CONFERÊNCIA DE EVIDENCIAS"
    assert texto_conferencia("reconciliações")=="conferências"
    assert texto_conferencia("status_reconciliacao")=="status_reconciliacao"
    assert texto_conferencia("RECONCILIACAO_MONETARIA_DIVERGENTE")=="RECONCILIACAO_MONETARIA_DIVERGENTE"
    m=wb["MEMORIA_RESULTADOS"]
    assert "NAO RECONCILIADAS" not in m["W52"].value
    assert "DECOMPOSICOES DO VTA DIVERGENTES" in m["W52"].value
    antes={c:m[c].value for c in ("B26","T49","T50","W52")}
    padronizar_textos_coleta(wb)
    assert antes=={c:m[c].value for c in antes}
    for ws in wb.worksheets:
        if ws.sheet_state=="visible":
            for cel in ws._cells.values():
                if cel.data_type=="s" and isinstance(cel.value,str):
                    assert texto_conferencia(cel.value)==cel.value, f"{ws.title}!{cel.coordinate}"
