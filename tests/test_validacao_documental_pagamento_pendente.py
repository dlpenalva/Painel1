"""Aceitação da evidência documental, preservando o layout vigente."""
from copy import deepcopy
from io import BytesIO
import pytest
from openpyxl import Workbook, load_workbook
from _validacao_pagamento_pendente import auditar_pagamento_pendente, projetar_composicao_pendente
from _coleta_oficial import obter_coleta_oficial_bytes
from test_consumo_pendente_integracao import leitura, calcular
from _consumo_pagamento_pendente import OPCOES_PENDENCIA


def _caso(pago=85000, outros=5000, taxa=.08):
    m=calcular(leitura(pago, OPCOES_PENDENCIA[1], outros, taxa=taxa))
    wb=Workbook()
    ws=wb.active
    ws.title="itens_Consumidos"
    mem=wb.create_sheet("MEMORIA_RESULTADOS")
    r=m["ajustes_execucao_por_ciclo"]["C1"]
    for col, chave in (("Y","valor_calculado_execucao"),("AB","valor_pago_considerado"),
                      ("AC","glosa"),("AD","fator"),("AE","valor_pago_atualizado"),
                      ("AF","retroativo"),("AN","principal_pendente"),
                      ("AO","retroativo_potencial_apurado"),("AP","pendente_atualizado")):
        ws[f"{col}3"]=r.get(chave)
    ws["X3"]="C1"
    ws["AG3"]=r["status"]
    mem["F20"]=m["vta"].get("executado_atualizado")
    mem["B26"]=m["vta"].get("valor_total_atualizado")
    return wb,m,{"valores":{"VTA_FINAL":mem["B26"].value}}


@pytest.mark.parametrize("pago,outros,total",[(85000,5000,156600),(90000,0,162000),(0,0,162000),(100000,0,162000)])
def test_prova_e_composicao(pago,outros,total):
    wb,m,xls=_caso(pago,outros)
    original=deepcopy(m)
    p=auditar_pagamento_pendente(wb,m,xls)
    assert p["valido"],p["motivos"]
    comp=p["composicao"]
    assert comp["total"]==total
    assert round(sum(c["valor"] for c in comp["componentes"]),2)==total
    assert comp["retroativo_sobre_pago_novas_modalidades"]==m["ajustes_execucao_por_ciclo"]["C1"]["retroativo"]
    assert m==original


@pytest.mark.parametrize("cel,valor",[("AB3",None),("AO3",801),("AC3",-5000),("X3","C2"),("AG3","REVISAR"),("AD3",1.09)])
def test_prova_recusa_cache_ausente_ou_divergente(cel,valor):
    wb,m,xls=_caso()
    wb["itens_Consumidos"][cel].value=valor
    assert not auditar_pagamento_pendente(wb,m,xls)["valido"]


def test_recusa_vta_sem_cache():
    wb,m,xls=_caso()
    assert not auditar_pagamento_pendente(wb,m,{})["valido"]
    wb["MEMORIA_RESULTADOS"]["B26"]=None
    assert not auditar_pagamento_pendente(wb,m,xls)["valido"]


def test_negativo_invalido_e_legado():
    for m in (calcular(leitura(taxa=-.05)),calcular(leitura(95000,OPCOES_PENDENCIA[1],10000))):
        assert not projetar_composicao_pendente(m)["disponivel"]
    assert projetar_composicao_pendente(calcular(leitura(ajuste=False))) is None


def test_preserva_leiaute_coleta_1212():
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    try:
        ws=wb["itens_Consumidos"]
        # Cores da Coleta 12.12, sem nova camada de estilo.
        assert ws["AM2"].fill.fgColor.rgb.endswith("FFF2CC")
        assert ws["AN2"].fill.fgColor.rgb.endswith("FFEB9C")
        assert not ws["AM2"].protection.locked
        assert ws["AN2"].protection.locked
        # 12.17 (Issue #218, E4): AQ:AT acrescentadas à direita, no mesmo padrão visual de
        # entrada (largura 24, FFF2CC, desbloqueadas); AM:AP da 12.12 intactas.
        assert ws.max_column==46
        assert all(ws.column_dimensions[c].width==24 for c in ("AM","AN","AO","AP"))
        for c in ("AQ","AR","AS","AT"):
            assert ws.column_dimensions[c].width==24 and not ws.column_dimensions[c].hidden
            assert ws[f"{c}2"].fill.fgColor.rgb.endswith("FFF2CC")
            assert not ws[f"{c}2"].protection.locked
        controle=wb["CONTROLE"]
        assert controle["D5"].fill.fgColor.rgb.endswith("DCE8F0")
        assert controle["G7"].fill.fgColor.rgb.endswith("FFF4D6")
        assert controle["G8"].fill.fgColor.rgb.endswith("FFF4D6")
        assert not controle["G7"].protection.locked
        assert not controle["G8"].protection.locked
        assert not controle["G9"].protection.locked
    finally:
        wb.close()


def test_conferencia_temporal_preserva_regra_anterior():
    from _coleta_pagamento_pendente import _formula_conferencia_remanescente_pendente
    original = '=IF(B32=B33,"CALCULADO - CONFERIR","DIVERGENTE")'
    f = _formula_conferencia_remanescente_pendente(original, '$B$1="novo"')
    assert f.endswith("," + original[1:] + ")")
    assert 'SEARCH("DIVERGENTE",' + original[1:] in f
    assert '$B$4="Itens"' in f and '$F$44=0' in f and '$H$44=0' in f
    assert "'CICLO_EM_EXECUCAO'!$D$5=CONTROLE!$B$3" in f
    assert 'posicao_referencia!$I$10="VALIDADO"' in f
    assert 'COUNTIF(' in f and '$AH$2:$AH$200' in f and '$AI$2:$AI$200' in f
    assert 'SUMPRODUCT' not in f
    assert f.count("(") == f.count(")")
    assert len(f) < 8192
    with pytest.raises(ValueError):
        _formula_conferencia_remanescente_pendente('=1', 'TRUE')


def test_conferencia_por_item_escalar():
    from _coleta_pagamento_pendente import _formulas_conferencia_item
    for r in (2, 200):
        consumo, posicao = _formulas_conferencia_item(r)
        for formula in (consumo, posicao):
            assert formula.startswith("=IF(")
            assert formula.count("(") == formula.count(")")
            assert "SUMPRODUCT" not in formula
            assert "REVISE" in formula
        assert f"itens_Consumidos!A{r}" in consumo
        assert f"'CICLO_EM_EXECUCAO'!A{r+11}" in posicao
        assert "SUMIF(" in consumo and "ISNUMBER(" in consumo
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    try:
        mem=wb["MEMORIA_RESULTADOS"]
        assert mem["AH2"].value.startswith("=")
        assert mem["AI200"].value.startswith("=")
        assert mem.column_dimensions["AH"].hidden
        assert mem.column_dimensions["AI"].hidden
    finally:
        wb.close()
