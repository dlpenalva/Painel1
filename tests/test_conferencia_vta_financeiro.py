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
    guia=wb["GRAFICOS"]
    assert guia["A60"].value=="Abertura C0"
    # 12.38: fotografia deslocada do início do ciclo não é "Abertura".
    from _apresentacao_1238 import formula_rotulo_referencia
    assert guia["A64"].value==formula_rotulo_referencia(4)
    assert guia["A65"].value=="Posição atual"
    assert "MEMORIA_RESULTADOS!$W$49" in guia["J65"].value
    assert "MEMORIA_RESULTADOS!$W$45" in guia["J64"].value
    assert "cobertura_temporal!$B$13" in guia["F65"].value
    assert "J65" in guia["G66"].value
    assert "G66" not in wb["MEMORIA_RESULTADOS"]["B26"].value

def test_zero_explicito_na_competencia_parcial_e_valido():
    r=execucao_na_referencia(REGS,INICIO,date(2026,9,7),None,abertura=False)
    assert r["atualizado"]==Decimal("310.00")


@pytest.mark.parametrize("pago,fator,efeito,atualizado,delta,esperado", [
    (0,None,None,None,None,"0.00"),
    (0,None,"Sim",0,0,"0.00"),
    (100,1.1,"Sim",110,10,"110.00"),
    (100,1.1,"Nao",100,0,"100.00"),
    (100,None,"Não",100,None,"100.00"),
    (100,0.95,"Sim",95,-5,"95.00"),
    (100,1.1,"Sim",100,0,None),
    (100,1.1,"Sim",110,None,None),
    (100,1.1,"Sim",110,9.99,None),
    (100,1.1,"Não",110,10,None),
    (100,1.1,"inválido",100,0,None),
    (0,None,None,1,1,None),
    (None,None,None,None,None,None),
])
def test_valor_economico_independente_do_cache(pago,fator,efeito,atualizado,delta,esperado):
    from _conferencia_vta_financeiro import valor_financeiro_comprovado
    r=valor_financeiro_comprovado(pago,fator,efeito,atualizado,delta)
    assert r==(Decimal(esperado) if esperado is not None else None)


def test_formula_tem_prova_do_efeito_e_cabe_no_limite_excel():
    from _conferencia_vta_financeiro import _formula_execucao
    for row in range(60,66):
        f=_formula_execucao(row,row!=65,"E")
        assert len(f)<=8192
        assert "MEMORIA_RESULTADOS!$AJ$2:$AJ$73" in f
        assert "MEMORIA_RESULTADOS!$AK$2:$AK$73" in f
        assert "COUNTIFS(" in f
        assert "SUMPRODUCT(" not in f
    from _conferencia_vta_financeiro import _formulas_competencia
    data,pago=_formulas_competencia(73)
    assert "DAY(financeiro!$A$73)" in data
    for coluna in ("C","D","E","F","G"):
        assert f"financeiro!${coluna}$73" in pago
    assert "ROUND(" in pago and "INVALIDO" in pago
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    m=wb["MEMORIA_RESULTADOS"]
    assert m["AJ73"].value==data and m["AK73"].value==pago
    assert m.column_dimensions["AJ"].hidden and m.column_dimensions["AK"].hidden
    wb.close()


@pytest.mark.parametrize("fisico,financeiro,esperado",[
    (5000.25,4750.31,249.94),(0,0,0),(200,300,-100),
    (None,0,None),(0,None,None),(-1,0,None),
])
def test_divergencia_fisica_financeira_sem_mascarar(fisico,financeiro,esperado):
    from _conferencia_vta_financeiro import comparar_consumo_financeiro
    r=comparar_consumo_financeiro(fisico,financeiro)
    assert r["diferenca"]==esperado
    assert r["disponivel"]==(esperado is not None)


def test_diferenca_c4_numeros_do_diagnostico_sem_ajuste():
    from _conferencia_vta_financeiro import comparar_consumo_financeiro
    # Reprodução aritmética dos números relatados, não upload fiscal real.
    r=comparar_consumo_financeiro(4811361.30,4562645.36)
    assert r["disponivel"] and r["diferenca"]==248715.94
    assert "vta" not in r and "ajuste" not in r

def test_corte_mensal_completo_dispensa_fracionamento_e_preserva_lacuna():
    args = dict(abertura=False, corte_mensal=True)
    completo = execucao_na_referencia(REGS, INICIO, date(2026, 8, 13), None, **args)
    assert completo == {"pago": Decimal("300.00"), "atualizado": Decimal("310.00")}
    assert execucao_na_referencia(REGS[1:], INICIO, date(2026, 8, 13), None, **args) is None


def test_confirmacao_posterior_nao_separa_pagamento_da_competencia_do_corte():
    assert execucao_na_referencia(
        REGS, INICIO, date(2026, 8, 13), date(2026, 8, 31),
        abertura=False, corte_mensal=True,
    ) is None
