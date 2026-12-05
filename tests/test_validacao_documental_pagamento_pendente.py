"""Aceitação da evidência documental e invariância do layout."""
from copy import deepcopy
from io import BytesIO
import pytest
from openpyxl import Workbook, load_workbook
from _validacao_pagamento_pendente import auditar_pagamento_pendente, projetar_composicao_pendente
from _leiaute_pagamento_pendente import aplicar_leiaute_pagamento_pendente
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


def test_leiaute_preserva_conteudo_validacoes_e_protecao():
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    def snapshot():
        return {
            nome: (
                {c.coordinate:(c.value,c.number_format,c.protection.locked) for row in wb[nome].iter_rows() for c in row if c.value is not None},
                str(wb[nome].data_validations), str(wb[nome].merged_cells),
                str(wb[nome].auto_filter),wb[nome].freeze_panes,
            ) for nome in ("itens_Consumidos","CONTROLE")
        }
    antes=snapshot()
    aplicar_leiaute_pagamento_pendente(wb)
    assert snapshot()==antes
    ws=wb["itens_Consumidos"]
    assert ws["AM2"].fill.fgColor.rgb.endswith("FFF4D6")
    assert ws["AN2"].fill.fgColor.rgb.endswith("FFEBC6")
    assert ws["AB2"].fill.fgColor.rgb.endswith("EAF1F6")
    assert not ws["AM2"].protection.locked
    assert ws["AN2"].protection.locked
    assert ws.max_column==42
    wb.close()
