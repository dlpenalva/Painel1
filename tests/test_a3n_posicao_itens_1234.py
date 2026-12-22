"""A3N: conflito físico é diferente de ausência; nenhum saldo oficial sem prova."""
from _precisao_literal_1243 import conferir
from datetime import date
from io import BytesIO
import pytest
from openpyxl import Workbook, load_workbook
from _itens_posicao_1214 import ler_prova_posicao_itens, formula_conflito_itens, MOTIVO_A3N, composicao_itens_canonica
from _travas_economicas_1233 import auditar_travas, MARCADOR


def _caso(monkeypatch, medidos, declarados, *, excel=0, versao="12.15",
          metodo="Itens", fonte="Reconstrução histórica", posicao=True):
    from _saldo_financeiro_temporal import recompor_saldo_ao_corte
    import _saldo_financeiro_temporal as sf
    import _movimentos_financeiro_pendente as mf
    # Importa antes do monkeypatch: _saldo_temporal_comum copia
    # recompor_saldo_ao_corte/ler_eventos_quantitativos no import. Se o primeiro
    # import acontecesse com o patch ativo, o falso ficaria preso no modulo e
    # contaminaria os testes seguintes (ex.: test_classificacao_economica).
    import _saldo_temporal_comum  # noqa: F401
    w=Workbook();c=w.active;c.title="CONTROLE"
    for nome in ("parametros","MEMORIA_RESULTADOS","itens_Remanesc","itens_Consumidos"):
        w.create_sheet(nome)
    c["B1"]="Itens Consumidos" if metodo=="Itens" else metodo
    c["B2"]="C4";c["B3"]=date(2027,12,31);c["B16"]=versao;c["G17"]=fonte
    m=w["MEMORIA_RESULTADOS"];m["B4"]=metodo;m["BB1"]="ITENS_POSICAO_OFICIAL"
    m["BB2"]=excel;m["T48"]=0;m["AL18"]=1;m["AQ1"]="FIN_QTD_NO_CORTE"
    m["BF1"]=MARCADOR;m["BF5"]="OK"
    regs=[dict(item=f"I{i}",qtd_contratada=100,qtd_total=100-q,check="OK") for i,q in enumerate(declarados)]
    itens=[dict(item=f"I{i}",quantidade_corte=q) for i,q in enumerate(medidos)]
    leitura=dict(ciclo_em_execucao=dict(ciclo="C4",data_inicio=date(2027,1,1),
        data_fim=date(2027,12,31),data_posicao=date(2027,12,31) if posicao else None,
        completo=posicao,itens=[dict(item=x["item"],remanescente_atual=x["quantidade_corte"]) for x in itens],erros=[]),itens_consumidos_v10=dict(itens=regs))
    monkeypatch.setattr(mf,"ler_eventos_quantitativos",lambda *a: [])
    monkeypatch.setattr(sf,"recompor_saldo_ao_corte",lambda *a,**k:
        dict(itens=itens,saldo=sum(medidos)*11,saldo_base=sum(medidos)*10,
             quantidade=sum(medidos),data_saldo="2027-12-31",fonte_saldo="posição atual"))
    return w,leitura


@pytest.mark.parametrize("medidos,declarados", [([55],[60]),([65],[60]),([55,65],[60,60])])
@pytest.mark.parametrize("versao",["12.14","12.15","12.16","12.17","12.18"])
def test_a3n_divergencia_independente_de_cache(monkeypatch,medidos,declarados,versao):
    w,l=_caso(monkeypatch,medidos,declarados,versao=versao)
    prova=ler_prova_posicao_itens(w,l)
    assert prova["conflito_dados"] and not prova["oficial"]
    a=auditar_travas(w,prova)
    assert a["bloqueado"] and a["travas"]["A3N"] and MOTIVO_A3N in a["motivos"]


@pytest.mark.parametrize("qtd",[60,0])
def test_a3_posicao_coincidente_inclusive_zero(monkeypatch,qtd):
    w,l=_caso(monkeypatch,[qtd],[qtd],excel=1)
    prova=ler_prova_posicao_itens(w,l)
    assert prova["oficial"] and not prova["conflito_dados"]
    assert prova["saldo"]==qtd*11
    assert not auditar_travas(w,prova)["bloqueado"]


def test_a3_posicao_ausente_nao_e_conflito(monkeypatch):
    w,l=_caso(monkeypatch,[55],[60],posicao=False)
    prova=ler_prova_posicao_itens(w,l)
    assert not prova["oficial"] and not prova.get("conflito_dados")
    assert not auditar_travas(w,prova)["bloqueado"]


def test_a3n_cache_bloqueado_independente_de_prova(monkeypatch):
    w,l=_caso(monkeypatch,[60],[60],excel=1)
    w["MEMORIA_RESULTADOS"]["BF11"]="BLOQUEADO"
    assert auditar_travas(w,ler_prova_posicao_itens(w,l))["bloqueado"]


def test_a3n_cache_aprovado_incompativel_bloqueia(monkeypatch):
    w,l=_caso(monkeypatch,[55],[60],excel=1)
    prova=ler_prova_posicao_itens(w,l)
    assert prova["divergente"] and auditar_travas(w,prova)["bloqueado"]


def test_a3n_fonte_incremental_nao_tem_nova_trava(monkeypatch):
    w,l=_caso(monkeypatch,[55],[60],fonte="Último VTA formalizado")
    assert not auditar_travas(w,ler_prova_posicao_itens(w,l))["bloqueado"]


def test_a3n_metodo_nao_itens_nao_tem_nova_trava(monkeypatch):
    w,l=_caso(monkeypatch,[55],[60],metodo="PCs")
    assert not ler_prova_posicao_itens(w,l)
    assert not auditar_travas(w,{"conflito_dados":True})["travas"].get("A3N")


def test_a3n_formula_gerada_preserva_travas_e_fontes():
    from _coleta_oficial import obter_coleta_oficial_bytes
    w=load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    m=w["MEMORIA_RESULTADOS"]
    assert w["CONTROLE"]["B16"].value=="12.24"
    conferir("MEMORIA_RESULTADOS","BF11",m["BF11"].value,formula_conflito_itens())
    assert "$BF$11" in m["BF5"].value and len(MOTIVO_A3N)<=255
    assert 'COUNTIF($BA$2:$BA$200,">"&0.0000001)' in m["BF11"].value
    assert 'COUNTIF($BA$2:$BA$200,"<"&-0.0000001)' in m["BF11"].value
    for a in ("B35","C35","D35"):
        assert m[a].value.startswith('=IF($BF$11="BLOQUEADO","",')
    assert m["D33"].data_type=="f" and m["AL11"].data_type=="f"
    w.close()


def test_a3_composicao_canonica_sem_somar_aditivo_duas_vezes():
    mem=dict(saldo_consumidos_oficial=dict(valor_original=600,valor_atualizado=660,fonte="consumo_declarado"),
        vta=dict(metodo="consumidos",executado_atualizado=440,valor_total_atualizado=1100),
        ciclos=[dict(ciclo="C4",fator_acumulado=1.1,retroativo=dict(consumidos=dict(evidencias=1,base_original=400,valor_atualizado=440)))])
    c=composicao_itens_canonica(mem,dict(aditivos=[{"valor_atualizado":99}],bloqueia_formalizacao=True),"C4")
    assert c["vta_composicao"]==1100 and sum(x["valor_atualizado"] for x in c["linhas"])==1100
    assert c["aditivos"]==[] and c["bloqueia_formalizacao"]
    mem["vta"]["valor_total_atualizado"]=1200
    assert composicao_itens_canonica(mem,{},"C4") is None


def test_a3n_contradicao_no_corte_nao_depende_cache_reconstruido(monkeypatch):
    import _saldo_financeiro_temporal as sf
    w,l=_caso(monkeypatch,[55],[60],versao="12.14",excel=0)
    def cache_invalido(*a,**k):
        raise ValueError("Memória de saldo divergente: AQ2")
    monkeypatch.setattr(sf,"recompor_saldo_ao_corte",cache_invalido)
    prova=ler_prova_posicao_itens(w,l)
    assert prova["conflito_dados"] and not prova["oficial"]
    assert auditar_travas(w,prova)["bloqueado"]


def test_patch_do_caso_nao_vaza_para_saldo_temporal_comum():
    """Depois dos casos acima, o modulo consumidor segue com as funcoes reais."""
    import _movimentos_financeiro_pendente as mf
    import _saldo_financeiro_temporal as sf
    import _saldo_temporal_comum as stc
    assert stc.recompor_saldo_ao_corte is sf.recompor_saldo_ao_corte
    assert stc.ler_eventos_quantitativos is mf.ler_eventos_quantitativos
