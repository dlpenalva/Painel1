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


def _cache_financeiro_sintetico():
    """Cache construído do oráculo; teste de fronteira, não recálculo Excel."""
    from openpyxl import Workbook
    from datetime import date
    from _financeiro_pendente_1214 import HEADERS
    w=Workbook(); w.remove(w.active)
    for n in ("financeiro","CONTROLE","MEMORIA_RESULTADOS","parametros","aditivos",
              "cobertura_temporal","itens_Remanesc"):
        w.create_sheet(n)
    c=w["CONTROLE"]; m=w["MEMORIA_RESULTADOS"]; p=w["parametros"]; f=w["financeiro"]
    corte=date(2024,12,31)
    for k,v in dict(B2="C1",B3=corte,G17="Reconstrução histórica").items():
        c[k]=v
    p["C2"]=date(2023,1,1); p["A3"]="Sim"; p["E3"]=.10
    w["cobertura_temporal"]["B13"]=corte
    # Identidade do cenário: 3000 pagos + 1000 não pagos + 600 x 10 = 1000 x 10.
    p["I3"]=p["H3"]=date(2024,1,1)
    w["itens_Remanesc"]["A2"]="I1"; w["itens_Remanesc"]["B2"]=1000; w["itens_Remanesc"]["C2"]=10
    for k,v in dict(B4="Financeiro",T48=0,T58=0,N263=0,AL3=3200,AL4=1000,AL5=100,
                    AL6=1000,AL7=0,AL8=10900,AL9="OK",AL10=3000,AL11=6600,
                    AL12=6000,AL13=600,B26=10900).items():
        m[k]=v
    for i,h in enumerate(HEADERS,13):
        f.cell(1,i,h)
    for i in range(24):
        r=i+2
        for k,v in enumerate((date(2023+i//12,i%12+1,1),"c"+str(i//12),0,1 if i<12 else 1.1,0,0,"Nao"),1):
            f.cell(r,k,v)
    f["C13"]=1000; f["E13"]=1000
    for k,v in dict(C25=2000,D25=1.1,E25=2200,F25=200,G25="Sim",
                    M25=1000,N25="Sim",P25=1000,Q25=100,R25="OK",R76="Sim").items():
        f[k]=v
    leitura={"ciclo_em_execucao":{"valido":True,"completo":True,"ciclo":"C1","data_posicao":corte,
             "total_valor_remanescente":6600,"itens":[{"item":"I1","remanescente_atual":600}]}}
    return w,leitura


def test_leitor_financeiro_independente_e_composicao():
    from _financeiro_pendente_1214 import ler_financeiro_pendente,composicao_financeiro_pendente
    w,l=_cache_financeiro_sintetico()
    r=ler_financeiro_pendente(w,l)
    assert r["disponivel"],r
    assert (r["pago"],r["principal_pendente"],r["retroativo_reconhecido"],r["retroativo_potencial_vta"],r["vta"])==(3000,1000,200,100,10900)
    c=composicao_financeiro_pendente(r)
    assert sum(x["valor_atualizado"] for x in c["linhas"])==10900
    assert c["vta_sem_potencial"]==10800


@pytest.mark.parametrize("aba,cel,valor",[
    ("financeiro","R76","Nao"),("financeiro","Q25",99),("financeiro","N25",None),
    ("financeiro","P25",7000),("financeiro","M25",1000.001),("financeiro","C26",1),
    ("MEMORIA_RESULTADOS","B26",10901),("MEMORIA_RESULTADOS","AL8",None),
    ("aditivos","A2","I1"),
])
def test_leitor_financeiro_recusa_cache_ou_base_invalida(aba,cel,valor):
    from _financeiro_pendente_1214 import ler_financeiro_pendente
    w,l=_cache_financeiro_sintetico()
    w[aba][cel].value=valor
    assert not ler_financeiro_pendente(w,l)["disponivel"]


def test_confirmacao_do_historico_so_e_exigida_com_competencia_em_branco():
    """12.43 (RP-10): vazio nunca vira zero; histórico todo preenchido dispensa J3."""
    from _financeiro_pendente_1214 import ler_financeiro_pendente
    w,l=_cache_financeiro_sintetico()
    w["cobertura_temporal"]["B13"].value=None
    assert ler_financeiro_pendente(w,l)["vta"]==10900
    w["financeiro"]["C5"].value=None
    assert not ler_financeiro_pendente(w,l)["disponivel"]


@pytest.mark.parametrize("metodo",["pc","consumidos"])
def test_comprometido_comum_nao_altera_vta(metodo):
    mem={"vta":{"metodo":metodo,"disponivel":True,"potencial_restante_atualizado":600,"valor_total_atualizado":1000}}
    r=classificar_metodo(mem,{},comprometido=dict(ativo=True,valor=200,status="OK",cache_comprometido=200,cache_disponivel=400))
    assert r["vta"]==1000 and r["saldo_comprometido"]==200 and r["saldo_disponivel"]==400
    assert r["comprometido_disponivel"]
    r=classificar_metodo(mem,{},comprometido=dict(ativo=True,valor=700,status="OK",cache_comprometido=700,cache_disponivel=-100))
    assert not r["comprometido_disponivel"] and r["vta"]==1000


@pytest.mark.parametrize("delta,manual,complemento",[(100,0,0),(-50,0,0),(100,125,75),(-50,-25,10)])
def test_financeiro_pendente_com_aditivos_e_ajustes(delta,manual,complemento):
    from datetime import date
    from _financeiro_pendente_1214 import ler_financeiro_pendente,composicao_financeiro_pendente
    w,l=_cache_financeiro_sintetico()
    pos=l["ciclo_em_execucao"]; item=pos["itens"][0]
    item.update(data_referencia=date(2024,1,1),alteracoes_liquidas_periodo=delta,remanescente_atual=600+delta,
                ciclo_referencia="C1",remanescente_inicio=900)
    pos["total_valor_remanescente"]=(600+delta)*11
    a=w["aditivos"]
    for k,v in dict(A2="I1",B2=date(2024,6,1),D2="Acrescimo" if delta>0 else "Supressao",
                    E2=abs(delta),J2=11,L2=delta*11,N2=delta,O2="OK").items():
        a[k]=v
    w["financeiro"]["R77"]="Sim"
    det=w.create_sheet("RESULTADOS_DETALHE")
    for r,v in ((44,manual),(47,complemento)):
        if v:
            for k,x in zip("CDEFGH",(v,"Justificativa comprovada","Fiscal",date(2024,12,31),"Sim","VALIDADO")):
                det[f"{k}{r}"]=x
    m=w["MEMORIA_RESULTADOS"]
    total=10900+delta*11+manual+complemento
    for k,v in dict(AO1="FIN_ADITIVO_VALIDO",AL17=1,AL18=1,AL14=manual,AL15=complemento,AL16=delta*11,
                    AL11=(600+delta)*11,AL12=(600+delta)*10,AL13=600+delta,AL8=total,B26=total,
                    B24=manual or None,N263=complemento).items():
        m[k]=v
    r=ler_financeiro_pendente(w,l)
    assert r["disponivel"],r
    assert r["vta"]==total
    assert r["aditivos_refletidos"]==delta*11
    assert r["movimentos_liquidos"]==manual+complemento
    assert sum(x["valor_atualizado"] for x in composicao_financeiro_pendente(r)["linhas"])==total
    item["alteracoes_liquidas_periodo"]=delta+1
    assert not ler_financeiro_pendente(w,l)["disponivel"]
    item["alteracoes_liquidas_periodo"]=delta
    w["financeiro"]["R77"]="Nao"
    assert not ler_financeiro_pendente(w,l)["disponivel"]


def test_ajuste_substitutivo_nao_misturado_com_composicao():
    from _financeiro_pendente_1214 import ler_financeiro_pendente
    w,l=_cache_financeiro_sintetico()
    w["MEMORIA_RESULTADOS"]["B25"]=10000
    assert not ler_financeiro_pendente(w,l)["disponivel"]


def test_reconstrucao_saldo_entre_foto_e_corte_com_aditivo():
    from datetime import date
    from _financeiro_pendente_1214 import ler_financeiro_pendente
    w,l=_cache_financeiro_sintetico()
    pos=l["ciclo_em_execucao"]; pos["data_posicao"]=date(2024,10,31)
    pos["total_valor_remanescente"]=7700
    pos["itens"][0].update(remanescente_atual=700,vu_atualizado=11,ciclo_referencia="C1",remanescente_inicio=850,
                           data_referencia=date(2024,1,1),alteracoes_liquidas_periodo=0)
    w["itens_Remanesc"]["BO2"]=150
    a=w["aditivos"]
    for k,v in dict(A2="I1",B2=date(2024,11,1),D2="Acrescimo",E2=50,J2=11,L2=550,N2=50,O2="OK").items():
        a[k]=v
    f=w["financeiro"]; f["R77"]="Sim"; f["R78"]="Sim"
    m=w["MEMORIA_RESULTADOS"]
    for k,v in dict(AO1="FIN_ADITIVO_VALIDO",AL17=1,AL18=1,AL14=0,AL15=0,AL16=550,
                    AQ1="FIN_QTD_NO_CORTE",AQ2=600,AR2=6000,AS2=6600,AL19=1).items():
        m[k]=v
    r=ler_financeiro_pendente(w,l)
    assert r["disponivel"],r
    assert r["vta"]==10900 and r["saldo_remanescente"]==6600
    assert r["data_fotografia"]=="2024-10-31" and r["data_saldo"]=="2024-12-31"
    w["itens_Remanesc"]["BO2"]=None
    assert not ler_financeiro_pendente(w,l)["disponivel"]
    w["itens_Remanesc"]["BO2"]=150
    m["AQ2"]=601
    assert not ler_financeiro_pendente(w,l)["disponivel"]


def test_reclassificacao_parcial_e_posterior_sem_dupla_contagem():
    from _classificacao_economica import compor_financeiro_por_competencia
    def comp(p,n):
        return compor_financeiro_por_competencia(pago=p,pago_atualizado=p*1.1,
            registros=[dict(principal=n,fator=1.1,comprometido=100,glosa=0)],saldo=6600)
    estados=[comp(3000,1000),comp(3500,500),comp(4000,0)]
    assert all(r["disponivel"] for r in estados)
    assert len({r["vta"] for r in estados})==1
    assert [r["retroativo_potencial_vta"] for r in estados]==[100,50,0]
    assert [r["retroativo_reconhecido"] for r in estados]==[300,350,400]


def test_conferencia_temporal_itens_sem_compensar_divergencias():
    from _saldo_temporal_comum import comparar_itens_corte
    r=comparar_itens_corte([dict(item="A",quantidade_corte=600),dict(item="B",quantidade_corte=40)],
        [dict(item="A",qtd_contratada=1000,qtd_total=410,check="OK"),
         dict(item="B",qtd_contratada=100,qtd_total=50,check="OK")])
    assert [x["diferenca"] for x in r]==[10,-10]
    assert [x["status"] for x in r]==["CONFERIR","CONFERIR"]
    assert all("vta" not in x for x in r)
    assert comparar_itens_corte([dict(item="A",quantidade_corte=0)],[])[0]["status"]=="BASE INSUFICIENTE"

def test_saldo_temporal_comum_pc_itens():
    from datetime import date
    from _saldo_temporal_comum import ler_saldo_temporal_comum
    w,l=_cache_financeiro_sintetico()
    pos=l["ciclo_em_execucao"]
    pos.update(data_posicao=date(2024,10,31),data_fim=date(2024,12,31),total_valor_remanescente=7700)
    pos["itens"][0].update(remanescente_atual=700,vu_atualizado=11,
                           data_referencia=date(2024,1,1),alteracoes_liquidas_periodo=0)
    w["CONTROLE"]["B16"]="12.14";w["CONTROLE"]["G29"]="Sim"
    w["itens_Remanesc"]["BO2"]=150
    a=w["aditivos"]
    for k,v in dict(A2="I1",B2=date(2024,11,1),D2="Acrescimo",E2=50,J2=11,L2=550,N2=50,O2="OK").items():
        a[k]=v
    m=w["MEMORIA_RESULTADOS"]
    for k,v in dict(AO1="FIN_ADITIVO_VALIDO",AL18=1,AQ1="FIN_QTD_NO_CORTE",AQ2=600,AR2=6000,AS2=6600,AL19=1).items():
        m[k]=v
    l["itens_consumidos_v10"]={"itens":[dict(item="I1",qtd_contratada=1050,qtd_total=450,check="OK")]}
    for metodo in ("PCs","Itens"):
        m["B4"]=metodo
        r=ler_saldo_temporal_comum(w,l)
        assert r["disponivel"],r
        assert r["saldo"]==6600 and r["quantidade"]==600 and not r["oficial"]
        if metodo=="Itens":
            assert r["conferencia_itens"][0]["status"]=="OK"
    w["itens_Remanesc"]["BO2"]=None
    assert not ler_saldo_temporal_comum(w,l)["disponivel"]


def test_pc_temporal_prova_execucao_e_saldo_por_item():
    from datetime import date
    from _saldo_temporal_comum import ler_saldo_temporal_comum
    w,l=_cache_financeiro_sintetico()
    pos=l["ciclo_em_execucao"]
    pos.update(data_posicao=date(2024,10,31),data_fim=date(2024,12,31),total_valor_remanescente=7700)
    pos["itens"][0].update(remanescente_atual=700,vu_atualizado=11,
                           quantidade_consumida=200,ciclo_referencia="C1",
                           data_referencia=date(2024,1,1),alteracoes_liquidas_periodo=0)
    w["CONTROLE"]["B16"]="12.14"; w["CONTROLE"]["G29"]="Sim"
    w["parametros"]["I3"]=date(2024,1,1)
    w["itens_Remanesc"]["BO2"]=150
    a=w["aditivos"]
    for k,v in dict(A2="I1",B2=date(2024,11,1),D2="Acrescimo",E2=50,J2=11,L2=550,N2=50,O2="OK").items():
        a[k]=v
    m=w["MEMORIA_RESULTADOS"]
    for k,v in dict(B4="PCs",AO1="FIN_ADITIVO_VALIDO",AL18=1,AQ1="FIN_QTD_NO_CORTE",AQ2=600,AR2=6000,AS2=6600,AL19=1,
                    T26=0,W49=1,T58=0,AY2=3850,AY201=3850,AY202="OK",T49=1,T50=3850,T51=6600,T52=600,T53=6000).items():
        m[k]=v
    r=ler_saldo_temporal_comum(w,l)
    assert r["disponivel"] and r["oficial"] and r["pc_aplicavel"],r
    assert r["execucao_fisica_atualizada"]==3850 and r["saldo"]==6600
    m["AY2"]=3849
    assert not ler_saldo_temporal_comum(w,l)["pc_aplicavel"]
