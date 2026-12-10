"""Cobertura da prévia integrada e ausência de promoção a VTA oficial."""
from datetime import date
from io import BytesIO

import pytest
from openpyxl import Workbook, load_workbook

from _previa_vta_formalizado import MODO, MODO_LEGADO, HISTORICO, ler_previa_base_formalizada, formula_previa
from _coleta_oficial import obter_coleta_oficial_bytes
from _seguranca_xlsx import validar_geometria_workbook


def _wb(n=4):
    w=Workbook()
    w.remove(w.active)
    for nome in ("CONTROLE","parametros","itens_Remanesc","historico_VU",
                 "aditivos","MEMORIA_RESULTADOS","GUIA_VISUAL"):
        w.create_sheet(nome)
    c=w["CONTROLE"]
    for k,v in dict(B1="Financeiro (Mensalidade)",B2=f"C{n}",B3=date(2026,12,7),
                    G7="Sim",G8=12000000,G9="Instrumento de teste",
                    G14=date(2026,7,1),G15="Sim",G16="Sim",G17=MODO_LEGADO).items():
        c[k]=v
    p=w["parametros"]
    for row in range(3,n+3):
        p.cell(row,5,0.0444)
    p.cell(n+2,1,"Sim")
    p.cell(n+2,8,date(2026,8,1))
    p.cell(n+2,9,date(2026,8,1))
    w["itens_Remanesc"]["A2"]="1"
    w["itens_Remanesc"].cell(2,2*n+3,1000000)
    h=w["historico_VU"]
    h["A2"]="1"
    h.cell(2,n+2,10)
    h.cell(2,n+3,10.44)
    w["MEMORIA_RESULTADOS"]["T48"]=0
    w["MEMORIA_RESULTADOS"]["B26"]=999
    # Cache sintético para testar a fronteira de leitura (não é recálculo Excel).
    w["GUIA_VISUAL"]["G55"]=12440000
    return w


@pytest.mark.parametrize("n",[1,2,3,4])
@pytest.mark.parametrize("metodo",["Financeiro (Mensalidade)","PCs","Itens"])
def test_previa_ciclo_isolado(n,metodo):
    w=_wb(n)
    w["CONTROLE"]["B1"]=metodo
    r=ler_previa_base_formalizada(w)
    assert r["disponivel"] and r["valor"]==12440000
    assert r["oficial"] is False and r["impacto"]==440000
    assert w["MEMORIA_RESULTADOS"]["B26"].value==999


def test_fotografia_13_08_com_efeito_01_08():
    w=_wb()
    w["parametros"]["I6"]=date(2026,8,13)
    r=ler_previa_base_formalizada(w)
    assert r["valor"] is None and "data de início" in r["motivo"]


@pytest.mark.parametrize("aba,celula,valor",[
    ("CONTROLE","G8",None),("CONTROLE","G9",None),("CONTROLE","G15","Não"),
    ("CONTROLE","G16","Não"),("parametros","A5","Sim"),("parametros","E3",None),
    ("parametros","E3",0.044444),("itens_Remanesc","K2",None),
    ("historico_VU","F2",None),("aditivos","B2",date(2026,9,1)),
    ("GUIA_VISUAL","G55",None),("GUIA_VISUAL","G55",12440001),
])
def test_bloqueios(aba,celula,valor):
    w=_wb()
    w[aba][celula]=valor
    r=ler_previa_base_formalizada(w)
    assert r["selecionada"] and not r["disponivel"] and r["valor"] is None


def test_arquivo_legado_e_modo_historico():
    w=_wb()
    w["CONTROLE"]["G17"]=HISTORICO
    assert ler_previa_base_formalizada(w)=={"selecionada":False}
    w.remove(w["GUIA_VISUAL"])
    assert ler_previa_base_formalizada(w)=={}


def test_coleta_gerada_contem_previa_sem_mudar_b26():
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()),data_only=False)
    validar_geometria_workbook(wb)
    c=wb["CONTROLE"]
    assert c["G17"].value==HISTORICO
    assert not c["G14"].protection.locked
    m=wb["MEMORIA_RESULTADOS"]
    assert m["AT2"].value==formula_previa()
    assert m.column_dimensions["AT"].hidden and m["AT2"].protection.locked
    assert "AT$2" in wb["GRAFICOS"]["G55"].value
    assert "GRAFICOS" not in m["B26"].value and "GUIA_VISUAL" not in m["B26"].value
    assert "G55" not in m["B26"].value and "AT4" in m["B26"].value

def test_aditivos_com_movimento_liquido_comprovado():
    w=_wb()
    w["aditivos"]["A2"]="1"
    w["aditivos"]["B2"]=date(2026,9,1)
    w["CONTROLE"]["G19"]=-1000
    w["GUIA_VISUAL"]["G55"]=12439000
    r=ler_previa_base_formalizada(w)
    assert r["disponivel"] and r["valor"]==12439000
    assert r["movimentos"]==-1000 and r["impacto"]==440000


def test_quantidade_elegivel_comprovada_dispensa_coincidencia_de_datas():
    w=_wb()
    w["parametros"]["I6"]=date(2026,8,13)
    w["itens_Remanesc"]["K2"]=999000
    w["itens_Remanesc"]["BJ2"]=1000000
    r=ler_previa_base_formalizada(w)
    assert r["disponivel"] and r["valor"]==12440000
    assert r["fontes"]==["quantidade elegível comprovada"]


def test_posicao_atual_tem_prioridade_quando_comprovada():
    w=_wb()
    w.create_sheet("CICLO_EM_EXECUCAO")
    w["CICLO_EM_EXECUCAO"]["D5"]=date(2026,8,1)
    w["CICLO_EM_EXECUCAO"]["C3"]="C4"
    w["CICLO_EM_EXECUCAO"]["A13"]="1"
    w["CICLO_EM_EXECUCAO"]["C13"]=1000000
    w["MEMORIA_RESULTADOS"]["W49"]=1
    w["itens_Remanesc"]["K2"]=950000
    r=ler_previa_base_formalizada(w)
    assert r["disponivel"] and r["fontes"]==["CICLO_EM_EXECUCAO"]


def test_formula_cabe_no_limite_excel():
    assert len(formula_previa())<=8192


def test_memoria_por_item_protegida_e_dentro_limite():
    from _previa_vta_formalizado import formulas_por_item
    for r in (2,200):
        q,impacto=formulas_por_item(r)
        assert len(q)<=8192 and len(impacto)<=8192
        assert f"$BJ{r}" in q
        assert f"$BK{r}" in impacto
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()),data_only=False)
    ir=wb["itens_Remanesc"]
    for col in ("BK","BL"):
        assert ir.column_dimensions[col].hidden
        assert ir[f"{col}2"].protection.locked
        assert ir[f"{col}200"].data_type=="f"
    validar_geometria_workbook(wb)


@pytest.mark.parametrize("foto,saldo,consumo,alteracoes",[
    (date(2026,8,13),999000,1200,200),
    (date(2026,7,20),1001000,1200,200),
])
def test_reconstituir_quantidade_com_movimentos_abertura(foto,saldo,consumo,alteracoes):
    from _previa_vta_formalizado import MOV_ABERTURA
    w=_wb()
    w["CONTROLE"]["G18"]=MOV_ABERTURA
    w["parametros"]["I6"]=foto
    ir=w["itens_Remanesc"]
    ir["K2"],ir["BM2"],ir["BN2"]=saldo,consumo,alteracoes
    r=ler_previa_base_formalizada(w)
    assert r["disponivel"] and r["valor"]==12440000
    assert r["fontes"]==["reconstrução por movimentos comprovados"]


def test_reconstituir_quantidade_posicao_atual():
    from _previa_vta_formalizado import MOV_ATUAL
    w=_wb()
    w["CONTROLE"]["G18"]=MOV_ATUAL
    atual=w.create_sheet("CICLO_EM_EXECUCAO")
    atual["D5"],atual["C3"],atual["A13"],atual["C13"]=date(2026,8,13),"C4","1",999000
    w["MEMORIA_RESULTADOS"]["W49"]=1
    ir=w["itens_Remanesc"]
    ir["BM2"],ir["BN2"]=1200,200
    r=ler_previa_base_formalizada(w)
    assert r["disponivel"] and r["valor"]==12440000


@pytest.mark.parametrize("consumo,alteracoes",[(None,0),(1000,None),(-1,0),(0,2000000)])
def test_movimentos_sem_prova_nao_produzem_vta(consumo,alteracoes):
    from _previa_vta_formalizado import MOV_ABERTURA
    w=_wb()
    w["CONTROLE"]["G18"]=MOV_ABERTURA
    w["parametros"]["I6"]=date(2026,8,13)
    w["itens_Remanesc"]["BM2"]=consumo
    w["itens_Remanesc"]["BN2"]=alteracoes
    assert not ler_previa_base_formalizada(w)["disponivel"]


def test_estrutura_reconstrucao_por_movimentos():
    from _previa_vta_formalizado import formulas_por_item
    f,_=formulas_por_item(2)
    assert "$BM2" in f and "$BN2" in f and len(f)<=8192
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    for col in ("BM","BN"):
        assert wb["itens_Remanesc"].column_dimensions[col].hidden is False
        assert wb["itens_Remanesc"][f"{col}2"].protection.locked is False
    validar_geometria_workbook(wb)
    wb.close()


def test_precisao_percentual_escalar_sem_round_matricial():
    f=formula_previa()
    assert "ROUND(parametros!$E$3:$E$6" not in f
    for r in range(3,7):
        assert f"ROUND(parametros!$E${r},4)" in f


def test_incremental_independe_de_aba_visual_e_preserva_divergencia():
    from _integracao_vta_incremental import aplicar_incremental_ao_vta,montar_composicao_incremental
    w=_wb()
    w.remove(w["GUIA_VISUAL"])
    m=w["MEMORIA_RESULTADOS"]
    w["CONTROLE"]["G17"]=MODO
    m["AT1"]="VTA_INCREMENTAL_1214";m["AT2"]=12440000;m["AT4"]="OK";m["B26"]=12440000
    r=ler_previa_base_formalizada(w)
    assert r["oficial"] and r["valor"]==12440000
    h={"disponivel":True,"valor_total_atualizado":12000000,"executado_atualizado":100,"potencial_restante_atualizado":11999900}
    v=aplicar_incremental_ao_vta(h,r,"financeiro")
    assert v["valor_total_atualizado"]==12440000 and v["executado_atualizado"] is None
    assert not v["decomposicao_historica_comprovada"]
    assert aplicar_incremental_ao_vta(h,r,"financeiro",pendente=True) is None
    c=montar_composicao_incremental({},r,v)
    assert sum(x["valor_atualizado"] for x in c["linhas"])==12440000
    assert c["bloqueia_formalizacao"]
    m["B26"]=12440001
    assert not ler_previa_base_formalizada(w)["disponivel"]


def test_legado_sem_memoria_incremental_e_sem_guia():
    w=Workbook()
    w.active.title="CONTROLE"
    assert ler_previa_base_formalizada(w)=={}
    w.create_sheet("MEMORIA_RESULTADOS")["AT1"]="VTA_INCREMENTAL_1214"
    w["CONTROLE"]["G17"]=HISTORICO
    assert ler_previa_base_formalizada(w)=={}


def test_modo_integrado_sem_marcador_nao_faz_fallback():
    w=_wb()
    w["CONTROLE"]["G17"]=MODO
    r=ler_previa_base_formalizada(w)
    assert r["modo_integrado"] and not r["disponivel"]


def test_incremental_nao_contorna_bloqueio_do_metodo():
    w=_wb()
    w["CONTROLE"]["G17"]=MODO
    m=w["MEMORIA_RESULTADOS"]
    for k,v in dict(AT1="VTA_INCREMENTAL_1214",AT2=12440000,AT4="OK",B26=12440000,T58=1).items():
        m[k]=v
    r=ler_previa_base_formalizada(w)
    assert not r["disponivel"] and r["modo_integrado"]
