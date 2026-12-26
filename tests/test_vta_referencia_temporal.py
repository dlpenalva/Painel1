from datetime import date
from decimal import Decimal

import pytest

from _vta_referencia_temporal import (
    selecionar_fotografia, observar_composicao, quantidade_na_data_efeito,
)
from _guia_visual_vta import formula_observacao_vta


def posicao(d, ciclo="C4", **kw):
    p = dict(data=d,ciclo=ciclo,executado=3000000,saldo=7000000,
             ajustes=0,movimentos=0,completa=True,execucao_compativel=True)
    p.update(kw)
    return p


@pytest.mark.parametrize("metodo",["Financeiro","PCs","Itens"])
def test_prioridade_atual_sobre_abertura_valida(metodo):
    atual=posicao(date(2026,12,7))
    abertura=posicao(date(2026,8,1),executado=0,saldo=10000000)
    r=selecionar_fotografia(metodo=metodo,corte=date(2026,12,7),
                           atual=atual,aberturas=[abertura])
    assert r["fonte"]=="CICLO_EM_EXECUCAO"
    assert r["valor"]==Decimal("10000000.00")
    assert "07/12/2026" in observar_composicao(r)


@pytest.mark.parametrize("metodo",["Financeiro","PCs","Itens"])
@pytest.mark.parametrize("invalidade",["ausente","incompleta","incompativel","posterior"])
def test_alternativa_ultima_abertura(metodo,invalidade):
    atual=posicao(date(2026,12,7))
    if invalidade=="ausente":
        atual=None
    elif invalidade=="incompleta":
        atual["completa"]=False
    elif invalidade=="incompativel":
        atual["execucao_compativel"]=False
    else:
        atual["data"]=date(2026,12,8)
    r=selecionar_fotografia(metodo=metodo,corte=date(2026,12,7),atual=atual,
                           aberturas=[posicao(date(2025,8,1),"C3"),
                                      posicao(date(2026,8,1))])
    assert r["fonte"]=="itens_Remanesc"
    assert r["data"]=="2026-08-01"
    assert "Abertura" in observar_composicao(r) or "abertura" in observar_composicao(r)


def test_sem_posicao_compativel_nao_inventa_vta():
    r=selecionar_fotografia(metodo="Financeiro",corte=date(2026,12,7),
                           atual=posicao(date(2026,12,7),execucao_compativel=False),
                           aberturas=[posicao(date(2026,8,1),executado=None)])
    assert r["valor"] is None
    assert "não determinado" in observar_composicao(r)


@pytest.mark.parametrize("consumido",[0,1,3000000,9999999,10000000])
def test_ritmo_irregular_e_consumo_integral(consumido):
    r=selecionar_fotografia(metodo="Financeiro",corte=date(2026,12,7),
                           atual=posicao(date(2026,12,7),executado=consumido,saldo=10000000-consumido),
                           aberturas=[])
    assert r["valor"]==Decimal("10000000.00")


def test_reconstituicao_de_fotografia_com_movimentos():
    efeito=date(2026,8,1)
    assert quantidade_na_data_efeito(saldo_foto=100000,data_foto=date(2026,8,13),
        data_efeito=efeito,consumo_intervalo=2000,alteracoes_liquidas_intervalo=0)==Decimal("102000.00")
    assert quantidade_na_data_efeito(saldo_foto=100000,data_foto=date(2026,7,20),
        data_efeito=efeito,consumo_intervalo=2000,alteracoes_liquidas_intervalo=500)==Decimal("98500.00")
    assert quantidade_na_data_efeito(saldo_foto=100000,data_foto=date(2026,8,13),
        data_efeito=efeito,sem_movimentos=True)==Decimal("100000.00")
    assert quantidade_na_data_efeito(saldo_foto=100000,data_foto=date(2026,8,13),
        data_efeito=efeito) is None


def test_observacao_da_regra_efetiva_e_override():
    f=formula_observacao_vta()
    for trecho in ("B$26","B$25","T$49","CICLO_EM_EXECUCAO","itens_Remanesc",
                   "Financeiro","PCs","Itens Consumidos","ajuste manual"):
        assert trecho in f


def test_quantidade_fracionaria_na_referencia_da_coleta_1224():
    from _vta_referencia_temporal import quantidade_na_data_efeito
    qtd = quantidade_na_data_efeito(
        saldo_foto=0.085, data_foto=date(2025, 8, 13), data_efeito=date(2025, 8, 1),
        consumo_intervalo=0.0025, alteracoes_liquidas_intervalo=0, casas=10,
    )
    assert str(qtd) == "0.0875000000"
