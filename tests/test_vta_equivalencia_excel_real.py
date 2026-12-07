"""Gate de equivalência econômica e de implementação: Excel COM nativo.

Execução explícita no Windows com Excel e pywin32:
    set RUN_EXCEL_INTEGRATION=1
    py -m pytest -q tests/test_vta_equivalencia_excel_real.py

Os valores esperados derivam de uma base sintética comum, não do cache.
O teste exige VTA_FINAL e resultado do upload iguais ao oráculo. Uma
divergência não pode ser convertida em aprovação. Não usa arquivos fiscais.
"""
from datetime import date
from io import BytesIO
import os

import pytest
from openpyxl import load_workbook

from _coleta_oficial import gerar_coleta_oficial_preenchida
from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
from _metodo_apuracao import ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS
from _previa_vta_formalizado import MODO
from _leitor_masterfile_v10 import ler_masterfile_v10
from test_coleta_oficial_runtime_excel import _recalcular_excel

pytestmark=pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION")!="1",
                            reason="Gate exige Excel COM nativo; execute explicitamente no Windows.")


def _dados(n):
    return dict(origem="Gate de equivalência sintético",indice="IST",
        data_base_original="01/01/2023",data_corte=date(2023+n,12,31),
        ciclos=[dict(ciclo=f"C{k}",data_inicio=date(2023+k,1,1),
            data_fim=date(2023+k,12,31),data_pedido=date(2023+k,1,1),
            financeiro_inicio=date(2023+k,1,1),
            data_abertura_fisica_exata=date(2023+k,1,1),
            percentual_aplicado=.10 if k==n else 0.,
            ciclo_ja_concedido=k!=n,objeto_analise_atual=k==n,
            situacao="TEMPESTIVO") for k in range(1,n+1)])


def _preencher(wb,n,metodo,consumo):
    c=wb["CONTROLE"]
    for k,v in {"B1":metodo,"G7":"Sim","G8":10000,"G9":"Instrumento sintético",
                "G14":date(2023+n-1,12,31),"G15":"Sim","G16":"Sim","G17":MODO}.items():
        c[k]=v
    rem=wb["itens_Remanesc"]
    for k,v in {"A2":"I1","B2":1000,"C2":10}.items():
        rem[k]=v
    for k in range(1,n+1):
        rem.cell(2,2*k+3,900)
    atual=wb["CICLO_EM_EXECUCAO"]
    atual["D5"]=date(2023+n,12,31)
    atual["C13"]=900-consumo
    if metodo==ROTULO_PRINCIPAL:
        f=wb["financeiro"]
        for r in range(2,74):
            d=f.cell(r,1).value
            if not isinstance(d,date):
                continue
            if d.year>2023+n:
                continue
            valor=1000 if d.year==2023 and d.month==12 else (
                consumo*10 if d.year==2023+n and d.month==12 else 0)
            f.cell(r,3,valor)
            f.cell(r,7,"Sim" if d.year==2023+n else "Nao")
    elif metodo==ROTULO_PC:
        pc=wb["itens_PC"]
        for r,ano,v in ((2,2023,1000),(3,2023+n,consumo*10)):
            if v==0:
                continue
            for k,x in ((1,f"PC-{r}"),(2,date(ano,12,31)),(4,v),(7,"Sim")):
                pc.cell(r,k,x)
    else:
        it=wb["itens_Consumidos"]
        for k,v in {"A2":"I1","B2":1000,"C2":10,"E2":100}.items():
            it[k]=v
        for k in range(1,n+1):
            it.cell(2,5+2*k,consumo if k==n else 0)


@pytest.mark.parametrize("n",[1,4])
@pytest.mark.parametrize("metodo",[ROTULO_PRINCIPAL,ROTULO_PC,ROTULO_CONSUMIDOS])
@pytest.mark.parametrize("consumo",[0,300,900])
def test_excel_python_documentos_mesma_base(tmp_path,n,metodo,consumo):
    wb=load_workbook(BytesIO(gerar_coleta_oficial_preenchida(_dados(n))))
    _preencher(wb,n,metodo,consumo)
    caminho=tmp_path/"equivalencia.xlsx"
    wb.save(caminho)
    wb.close()
    _recalcular_excel(caminho)
    cache=load_workbook(caminho,data_only=True)
    guia=cache["GRAFICOS"]
    esperado=10900.0  # C0: 1000; saldo elegível 900 x 11. Incremental: 10000 + 900.
    assert guia["G55"].value==pytest.approx(esperado,abs=.005,rel=0)
    if metodo==ROTULO_PRINCIPAL:
        assert guia["G66"].value==pytest.approx(esperado,abs=.005,rel=0)
    oficial=cache["MEMORIA_RESULTADOS"]["B26"].value
    cache.close()
    dados=caminho.read_bytes()
    leitura=ler_masterfile_v10(dados,exigir_modelo_oficial=True)
    assert leitura["ok"]
    assert leitura["previa_vta_formalizado"]["valor"]==pytest.approx(esperado,abs=.005,rel=0)
    if metodo==ROTULO_PRINCIPAL:
        assert leitura["conferencia_vta_financeiro"]["valor"]==pytest.approx(esperado,abs=.005,rel=0)
    resultado,_=processar_coleta_oficial_runtime(dados)
    assert oficial==pytest.approx(esperado,abs=.005,rel=0), "VTA_FINAL não corresponde à base econômica"
    assert resultado["valor_atualizado_contrato"]==pytest.approx(esperado,abs=.005,rel=0)
    assert not any(d.get("campo")=="VTA_FINAL" for d in resultado["reconciliacao_xls_python"]["divergencias_relevantes"])


def test_financeiro_pendente_excel_python(tmp_path):
    """Gate nativo: principal pago, não pago, potencial e saldo no mesmo corte."""
    from _previa_vta_formalizado import HISTORICO
    wb=load_workbook(BytesIO(gerar_coleta_oficial_preenchida(_dados(1))))
    _preencher(wb,1,ROTULO_PRINCIPAL,300)
    wb["CONTROLE"]["G17"]=HISTORICO
    wb["cobertura_temporal"]["B13"]=date(2024,12,31)
    f=wb["financeiro"]
    for r in range(2,74):
        d=f.cell(r,1).value
        if isinstance(d,date) and d.year==2024 and d.month==12:
            f.cell(r,3,2000); f.cell(r,13,1000); f.cell(r,14,"Sim"); f.cell(r,16,1000)
            break
    else:
        raise AssertionError("Competência de dezembro de 2024 ausente")
    f["R76"]="Sim"
    caminho=tmp_path/"financeiro_pendente.xlsx"
    wb.save(caminho); wb.close()
    _recalcular_excel(caminho)
    cache=load_workbook(caminho,data_only=True)
    m=cache["MEMORIA_RESULTADOS"]; res=cache["RESULTADOS"]
    assert m["AL9"].value=="OK"
    assert m["B26"].value==pytest.approx(10900,abs=.005)
    assert res["C9"].value==pytest.approx(200,abs=.005)
    assert res["D9"].value==pytest.approx(100,abs=.005)
    cache.close()
    leitura=ler_masterfile_v10(caminho.read_bytes(),exigir_modelo_oficial=True)
    assert leitura["ok"]
    assert leitura["financeiro_pendente"]["disponivel"],leitura["financeiro_pendente"]
    assert leitura["composicao_vta"]["vta_composicao"]==pytest.approx(10900,abs=.005)
