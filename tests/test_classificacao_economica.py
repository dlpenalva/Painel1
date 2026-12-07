from decimal import Decimal
from io import BytesIO
import pytest
from openpyxl import load_workbook

from _classificacao_economica import compor_financeiro_por_competencia, classificar_metodo
from _coleta_oficial import obter_coleta_oficial_bytes
from _seguranca_xlsx import validar_geometria_workbook


@pytest.mark.parametrize("pago,pendente,saldo,comprometido",[(0,0,1000,100),(300,200,500,100),(0,500,500,0),(1000,0,0,0)])
def test_vta_sem_dupla_contagem(pago,pendente,saldo,comprometido):
    r=compor_financeiro_por_competencia(pago=pago,pago_atualizado=pago*1.1,
        registros=[dict(principal=pendente,fator=1.1,comprometido=comprometido,glosa=0)],
        saldo=saldo*1.1)
    assert r["disponivel"]
    assert r["vta"]==1100
    assert r["retroativo_potencial_vta"]==pendente/10
    assert r["saldo_disponivel"]+r["saldo_comprometido"]==r["saldo_remanescente"]


def test_pagamento_posterior_reclassifica_sem_aumentar_vta():
    a=compor_financeiro_por_competencia(pago=0,pago_atualizado=0,saldo=550,
        registros=[dict(principal=500,fator=1.1,comprometido=0,glosa=0)])
    b=compor_financeiro_por_competencia(pago=500,pago_atualizado=550,saldo=550,registros=[])
    assert a["vta"]==b["vta"]==1100
    assert a["retroativo_potencial_vta"]==b["retroativo_reconhecido"]==50
    assert b["retroativo_potencial_vta"]==0


@pytest.mark.parametrize("r,saldo",[
    (dict(principal=100,fator=.9,comprometido=0,glosa=0),900),
    (dict(principal=100,fator=1.1,comprometido=1001,glosa=0),900),
    (dict(principal=-1,fator=1.1,comprometido=0,glosa=0),900),
])
def test_inconsistencia_bloqueia(r,saldo):
    assert not compor_financeiro_por_competencia(pago=0,pago_atualizado=0,registros=[r],saldo=saldo)["disponivel"]


def test_glosa_nao_entra_e_arredondamento_por_competencia():
    r=compor_financeiro_por_competencia(pago=0,pago_atualizado=0,saldo=10,
        registros=[dict(principal=.05,fator=1.1,comprometido=0,glosa=100)]*2)
    assert r["retroativo_potencial_vta"]==.02 and r["vta"]==10.12
    assert r["glosa"]==200


def test_pc_nao_inventa_principal_pendente():
    r=classificar_metodo({"vta":{"metodo":"pc","disponivel":True,"valor_total_atualizado":100}},
                       {"retroativo_potencial_apurado":-10,"retroativo_potencial_vta":20})
    assert r["principal_pendente"] is None and r["retroativo_potencial_vta"]==20


def test_estrutura_financeiro_preserva_roteiro_legado():
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    validar_geometria_workbook(wb)
    f=wb["financeiro"]; m=wb["MEMORIA_RESULTADOS"]
    assert not f["M2"].protection.locked and f["Q2"].protection.locked
    assert "R$" in f["M2"].number_format
    assert m.column_dimensions["AL"].hidden and m.column_dimensions["AM"].hidden
    assert "$AL$9" in m["B26"].value and "$D$20+B21+D35" in m["B26"].value
    assert "SUM(" in m["AL5"].value
    assert "RESULTADOS!D9" in m["T66"].value
    wb.close()
