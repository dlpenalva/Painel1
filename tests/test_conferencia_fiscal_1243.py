"""Identidade acumulada sobre entradas sintéticas, incluindo o centavo e a competência parcial."""
from datetime import date
import os

import pytest
from openpyxl import Workbook, load_workbook

from _conferencias_execucao import conferir_consumo_execucao


def entradas(pago, parcial=0):
    w = Workbook()
    for nome in ("CONTROLE","MEMORIA_RESULTADOS","parametros","itens_Remanesc","financeiro","aditivos"):
        w.create_sheet(nome)
    m,c,p,ir,f = (w[n] for n in ("MEMORIA_RESULTADOS","CONTROLE","parametros","itens_Remanesc","financeiro"))
    m["B4"],c["B2"],c["B3"]="Financeiro","C1",date(2026,2,22)
    p["C2"],p["I3"],p["A3"]=date(2026,1,1),date(2026,2,18),"Sim"
    ir["A2"],ir["B2"],ir["C2"],ir["E2"]="A",100,10,90
    for r,v in enumerate([pago,parcial],2):
        f[f"A{r}"],f[f"C{r}"],f[f"E{r}"],f[f"G{r}"]=date(2026,r-1,1),v,v,"Nao"
    return w


@pytest.mark.parametrize("pago,parcial,status,dif", [
    (100,0,"VALIDADO",0),(99.99,0,"PENDENTE",-.01),(110,0,"PENDENTE",10),
    (95,5,"PENDENTE",0),(None,0,"NAO_CONFERIVEL",-100)])
def test_identidade_sem_c2(pago,parcial,status,dif):
    conf=conferir_consumo_execucao(entradas(pago,parcial))
    assert (conf["status"],conf["diferenca"])==(status,dif)
    assert conf["impede_formalizacao"] == (status!="VALIDADO")
    assert conf["fisico"]==100 and conf["saldo_original"]==900


@pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION")!="1", reason="Requer Excel nativo")
def test_excel_no_fluxo_oficial(tmp_path):
    from test_conferencia_mr_1243 import _cenario
    from _excel_com import recalcular
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    wb=_cenario(pago=0)
    wb["parametros"]["I3"]=date(2024,12,18)
    wb["CONTROLE"]["B3"]=wb["CICLO_EM_EXECUCAO"]["D5"]=date(2024,12,22)
    wb["CICLO_EM_EXECUCAO"]["C13"]=900
    path=tmp_path/"igualdade.xlsx"
    wb.save(path)
    recalcular(path)
    w=load_workbook(path,data_only=True)
    assert w["RESULTADOS"]["G6"].value=="VALIDADO"
    assert w["RESULTADOS"]["G90"].value==0
    resultado,_=processar_coleta_oficial_runtime(path.read_bytes())
    assert resultado["conferencia_economica"]["status"]=="VALIDADO"

