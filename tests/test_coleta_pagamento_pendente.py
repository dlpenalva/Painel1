"""Coleta 12.12: entradas experimentais e compatibilidade com o bloco anterior."""
from io import BytesIO
import pytest
from openpyxl import load_workbook, Workbook
from _leitor_masterfile_v10 import (
    _ler_ajustes_execucao_consumidos, _mapear_colunas_por_cabecalho,
)
from _coleta_oficial import obter_coleta_oficial_bytes
from test_consumo_pendente_integracao import leitura, calcular, conferencia


def entrada(tipo, pago, outros=None, coluna=True):
    ws = Workbook().active
    cab = ["AJUSTE_CICLO", "AJUSTE_TIPO", "AJUSTE_VALOR_INFORMADO"]
    if coluna:
        cab.append("AJUSTE_OUTROS_INFORMADOS")
    ws.append(cab)
    ws.append(["C1", tipo, pago] + ([outros] if coluna else []))
    return _ler_ajustes_execucao_consumidos(ws, _mapear_colunas_por_cabecalho(ws))


@pytest.mark.parametrize("tipo,pago,outros,vta,pendente,potencial", [
    ("Pago + pendência", 90000, None, 162000, 10000, 800),
    ("Pago + outros + pendência", 85000, 5000, 156600, 10000, 800),
    ("Pago + pendência", 0, None, 162000, 100000, 8000),
    ("Pago + outros + pendência", 90000, 0, 162000, 10000, 800),
])
def test_leitor_motor_novas_modalidades(tipo,pago,outros,vta,pendente,potencial):
    d = leitura()
    d["itens_consumidos_v10"]["ajustes_execucao"] = entrada(tipo,pago,outros)
    m = calcular(d)
    assert m["vta"]["valor_total_atualizado"] == vta
    p = m["ajustes_execucao_resumo"]["pagamento_pendente"]
    assert p["principal_pendente"] == pendente
    assert p["retroativo_potencial_apurado"] == potencial


@pytest.mark.parametrize("tipo,pago,outros,coluna", [
    ("Pago + outros + pendência",90000,None,True),
    ("Pago + outros + pendência",95000,10000,True),
    ("Pago + pendência",90000,0,True),
    ("Pago + pendência",90000,None,False),
    ("Valor pago",90000,100,True),
    (None,None,100,True),
])
def test_leitor_nao_descarta_entradas_invalidas(tipo,pago,outros,coluna):
    d = leitura()
    d["itens_consumidos_v10"]["ajustes_execucao"] = entrada(tipo,pago,outros,coluna)
    m = calcular(d)
    assert m["ajustes_execucao_resumo"]["status"] == "REVISAR"
    assert not conferencia(m)["disponivel"]


@pytest.mark.parametrize("tipo", ["Outros","Glosa"])
def test_outros_preserva_regra_historica(tipo):
    d=leitura()
    d["itens_consumidos_v10"]["ajustes_execucao"] = entrada(tipo,10000)
    m=calcular(d)
    assert m["vta"]["valor_total_atualizado"] == 151200
    assert "pagamento_pendente" not in m["ajustes_execucao_resumo"]


def test_coleta_gerada_usa_formulas_e_protecao_do_bloco_novo():
    from _seguranca_xlsx import garantir_xlsx_validado, validar_geometria_workbook
    conteudo = obter_coleta_oficial_bytes()
    garantir_xlsx_validado(conteudo)
    wb = load_workbook(BytesIO(conteudo), data_only=False)
    try:
        ws = wb["itens_Consumidos"]
        validar_geometria_workbook(wb)
        # 12.12: AM:AP; 12.17 (Issue #218, E4): AQ:AT, consumo antes do efeito por ciclo.
        assert ws.max_column == 46
        assert [ws[f"{c}1"].value for c in ("AQ", "AR", "AS", "AT")] == [
            f"QTD_CONS_C{k}_ANTES_DO_EFEITO" for k in range(1, 5)]
        assert all(c.comment is None for aba in wb.worksheets for row in aba.iter_rows() for c in row)
        assert ws["AM9"].value.startswith("Valor pago:")
        assert "informe em AM" in ws["AM11"].value
        assert ws["AC1"].value == "AJUSTE_OUTROS"
        assert ws["AM1"].value == "AJUSTE_OUTROS_INFORMADOS"
        for r in range(2,7):
            assert ws[f"AM{r}"].value is None
            assert not ws[f"AM{r}"].protection.locked
            for col in ("AN","AO","AP"):
                assert ws[f"{col}{r}"].value.startswith("=")
                assert ws[f"{col}{r}"].protection.locked
            assert "[Red]" in ws[f"AC{r}"].number_format
            assert f"itens_Consumidos!$AP${r}" in wb["MEMORIA_RESULTADOS"]["F20"].value
        assert '"<0"' in wb["MEMORIA_RESULTADOS"]["F20"].value
        assert '"REVISE"' in wb["RESULTADOS_DETALHE"]["B3"].value
    finally:
        wb.close()
