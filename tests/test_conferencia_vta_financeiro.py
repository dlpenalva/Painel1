from datetime import date
from decimal import Decimal
from io import BytesIO

import pytest
from openpyxl import load_workbook

from _conferencia_vta_financeiro import execucao_na_referencia
from _coleta_oficial import obter_coleta_oficial_bytes
from _seguranca_xlsx import validar_geometria_workbook

INICIO=date(2026,7,1)
REGS=[(date(2026,7,1),100,100),
      (date(2026,8,1),200,210),
      (date(2026,9,1),0,0),
      (date(2026,10,1),None,"")]


def test_abertura_primeiro_dia_exclui_mes_da_fotografia():
    r=execucao_na_referencia(REGS,INICIO,date(2026,8,1),None,abertura=True)
    assert r["atualizado"]==Decimal("100.00")


def test_abertura_dia_13_nao_inclui_mes_inteiro_sem_prova():
    assert execucao_na_referencia(REGS,INICIO,date(2026,8,13),None,abertura=True) is None
    assert execucao_na_referencia(REGS,INICIO,date(2026,8,13),date(2026,9,30),abertura=True) is None


def test_conferencia_exata_ate_dia_13():
    r=execucao_na_referencia(REGS,INICIO,date(2026,8,13),date(2026,8,13),abertura=True)
    assert r["pago"]==Decimal("300.00")
    assert r["atualizado"]==Decimal("310.00")


def test_mes_zero_explicito():
    r=execucao_na_referencia(REGS,INICIO,date(2026,9,30),None,abertura=False)
    assert r["atualizado"]==Decimal("310.00")


def test_mes_vazio_so_zero_com_cobertura():
    assert execucao_na_referencia(REGS,INICIO,date(2026,10,31),None,abertura=False) is None
    r=execucao_na_referencia(REGS,INICIO,date(2026,10,31),date(2026,10,31),abertura=False)
    assert r["atualizado"]==Decimal("310.00")


def test_mes_parcial_sem_pagamento_coberto():
    r=execucao_na_referencia(REGS,INICIO,date(2026,10,7),date(2026,10,7),abertura=False)
    assert r["atualizado"]==Decimal("310.00")


def test_valor_pago_sem_atualizacao_nao_vira_zero():
    r=execucao_na_referencia([(INICIO,100,None)],INICIO,date(2026,7,31),
                             date(2026,7,31),abertura=False)
    assert r is None


def test_competencia_duplicada_invalida():
    assert execucao_na_referencia(REGS+[REGS[0]],INICIO,date(2026,9,30),None,abertura=False) is None


def test_estrutura_integrada_coleta():
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    validar_geometria_workbook(wb)
    guia=wb["GUIA_VISUAL"]
    assert guia["A60"].value=="Abertura C0"
    assert guia["A64"].value=="Abertura C4"
    assert guia["A65"].value=="Posição atual"
    assert "MEMORIA_RESULTADOS!$W$49" in guia["J65"].value
    assert "MEMORIA_RESULTADOS!$W$45" in guia["J64"].value
    assert "cobertura_temporal!$B$13" in guia["F65"].value
    assert "J65" in guia["G66"].value
    assert "G66" not in wb["MEMORIA_RESULTADOS"]["B26"].value

def test_zero_explicito_na_competencia_parcial_e_valido():
    r=execucao_na_referencia(REGS,INICIO,date(2026,9,7),None,abertura=False)
    assert r["atualizado"]==Decimal("310.00")
