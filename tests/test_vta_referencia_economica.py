"""Identidades econômicas e bloqueios; cenários sintéticos sem dados contratuais."""
from decimal import Decimal
import pytest
from tools.vta_referencia_economica import (
    valor_posicao, impacto_parcela, reconstruir, por_ultimo_vta, comparar,
)


@pytest.mark.parametrize("consumido", [0, 1, 300000, 999999, 1000000])
def test_independencia_do_ritmo_de_consumo(consumido):
    abertura = reconstruir(execucao=2000000, saldo=10000000,
                            movimentos=0, referencias_compativeis=True)
    atual = reconstruir(execucao=2000000 + valor_posicao(consumido, 10),
                         saldo=valor_posicao(1000000-consumido, 10),
                         movimentos=0, referencias_compativeis=True)
    assert abertura == atual == Decimal("12000000.00")


def test_ultimo_vta_equivale_reconstrucao_sem_reaplicar_retroativo():
    delta = impacto_parcela(1000000, 10, 10.44)
    assert delta == Decimal("440000.00")
    assert por_ultimo_vta(anterior=12000000, impactos=[delta], movimentos=0,
                          base_confirmada=True) == reconstruir(
        execucao=2000000, saldo=10440000, movimentos=0,
        referencias_compativeis=True)
    # Retroativo da parte já executada está dentro dos 440 mil.


def test_movimento_aditivo_uma_unica_vez():
    assert por_ultimo_vta(anterior=1000, impactos=[100], movimentos=-50,
                          base_confirmada=True) == Decimal("1050.00")


def test_pagamentos_e_consumo_nao_equivalentes():
    a = reconstruir(execucao=200, saldo=1000, movimentos=0,
                     referencias_compativeis=True)
    b = reconstruir(execucao=450, saldo=700, movimentos=0,
                     referencias_compativeis=True)
    assert comparar(a,b) == {"status":"CONFERIR", "diferenca": Decimal("-50.00")}


def test_ausencia_nao_e_zero():
    assert reconstruir(execucao=None, saldo=100, movimentos=0,
                        referencias_compativeis=True) is None
    assert reconstruir(execucao=0, saldo=100, movimentos=0,
                        referencias_compativeis=True) == Decimal("100.00")
    assert comparar(None, 100)["status"] == "BASE_INSUFICIENTE"


def test_datas_incompativeis_e_base_nao_confirmada_bloqueiam():
    assert reconstruir(execucao=100, saldo=200, movimentos=0,
                        referencias_compativeis=False) is None
    assert por_ultimo_vta(anterior=1000, impactos=[100], movimentos=0,
                          base_confirmada=False) is None
    assert por_ultimo_vta(anterior=1000, impactos=[None], movimentos=0,
                          base_confirmada=True) is None


def test_centavos_e_valores_invalidos():
    assert valor_posicao("1.5", "1.01") == Decimal("1.52")
    assert impacto_parcela("1.5", "1.00", "1.01") == Decimal("0.02")
    with pytest.raises(ValueError):
        valor_posicao(None, 10)


# Gate programático complementar ao teste opt-in Excel COM. Não escreve
# caches sintéticos em VTA_FINAL e não se apresenta como teste do upload.
@pytest.mark.parametrize("ciclo", [1,4])
@pytest.mark.parametrize("metodo", ["Financeiro","PCs","Itens"])
@pytest.mark.parametrize("consumo", [0,300,900])
def test_equivalencia_economica_tres_metodos_sem_excel(ciclo,metodo,consumo):
    from datetime import date
    from _vta_referencia_temporal import selecionar_fotografia, quantidade_na_data_efeito
    from _vta_ciclo_isolado import apurar_vta_por_base_formalizada
    from _conferencia_vta_financeiro import execucao_na_referencia, valor_financeiro_comprovado

    efeito=date(2023+ciclo,1,1)
    corte=date(2023+ciclo,12,31)
    abertura=Decimal("900")
    vu_anterior=Decimal("10")
    vu_novo=Decimal("11")
    realizado=Decimal(consumo)
    saldo=abertura-realizado
    base=Decimal("10000")
    esperado=Decimal("10900.00")
    # Espelho explícito da equação econômica das células por referência.
    # As três fontes só equivalem porque este cenário fixa o mesmo universo.
    if metodo=="Financeiro":
        regs=[]
        for ano in range(2023,2024+ciclo):
            for mes in range(1,13):
                pago=1000 if (ano,mes)==(2023,12) else consumo*10 if (ano,mes)==(2023+ciclo,12) else 0
                fator=1.1 if ano==2023+ciclo else 1
                atualizado=round(pago*fator,2)
                v=valor_financeiro_comprovado(pago,fator,"Sim",atualizado,round(atualizado-pago,2))
                assert v is not None
                regs.append((date(ano,mes,1),pago,v))
        ab=execucao_na_referencia(regs,date(2023,1,1),efeito,None,abertura=True)
        at=execucao_na_referencia(regs,date(2023,1,1),corte,None,abertura=False)
        assert ab and at
        executado_ab=ab["atualizado"]
        executado_at=at["atualizado"]
    elif metodo=="PCs":
        # PCs sintéticos pagos integralmente; o principal e seu retroativo
        # entram uma vez. Este não é o parser ou motor PC de produção.
        pcs=[(date(2023,12,31),Decimal("1000"),Decimal("1")),
             (corte,realizado*vu_anterior,Decimal("1.1"))]
        executado_ab=sum(v*f for d,v,f in pcs if d<efeito)
        executado_at=sum(v*f for d,v,f in pcs if d<=corte)
    else:
        # Consumo sintético sem glosas ou pendências. Testes específicos
        # continuam necessários para as respectivas políticas do motor.
        executado_ab=Decimal("100")*vu_anterior
        executado_at=executado_ab+realizado*vu_novo
    comum=dict(ciclo=f"C{ciclo}",ajustes=0,movimentos=0,completa=True,execucao_compativel=True)
    a=dict(comum,data=efeito,executado=executado_ab,saldo=abertura*vu_novo)
    b=dict(comum,data=corte,executado=executado_at,saldo=saldo*vu_novo)
    ab=selecionar_fotografia(metodo=metodo,corte=corte,atual=None,aberturas=[a])
    at=selecionar_fotografia(metodo=metodo,corte=corte,atual=b,aberturas=[a])
    assert ab["valor"]==at["valor"]==esperado
    assert at["fonte"]=="CICLO_EM_EXECUCAO"
    qtd=quantidade_na_data_efeito(saldo_foto=saldo,data_foto=corte,data_efeito=efeito,
                                consumo_intervalo=realizado,alteracoes_liquidas_intervalo=0)
    assert qtd==abertura
    inc=apurar_vta_por_base_formalizada(anterior=base,data_base=date(2023+ciclo-1,12,31),
         data_efeito=efeito,data_quantidades=efeito,data_corte=corte,escopo_confirmado=True,
         precos_confirmados=True,movimentos_confirmados=True,
         parcelas=[dict(item="I1",quantidade=qtd,vu_anterior=vu_anterior,vu_novo=vu_novo)],
         movimentos_nao_incluidos=0)
    assert inc["valor"]==esperado
    assert inc["impacto"]==Decimal("900.00")


def test_auditoria_estrutural_formulas_coleta_1214():
    """Comprimento/erros literais globais e sintaxe das novas fórmulas.
    Não avalia Excel nem certifica ausência de erros dinâmicos de cálculo.
    """
    import re
    from io import BytesIO
    from openpyxl import load_workbook
    from openpyxl.formula import Tokenizer
    from _coleta_oficial import obter_coleta_oficial_bytes
    from _seguranca_xlsx import validar_geometria_workbook
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()),data_only=False)
    validar_geometria_workbook(wb)
    problemas=[]
    total=0
    for ws in wb.worksheets:
        for cel in ws._cells.values():
            if cel.data_type=="e":
                problemas.append(f"{ws.title}!{cel.coordinate}: erro literal {cel.value}")
            if cel.data_type!="f":
                continue
            f=cel.value if isinstance(cel.value,str) else getattr(cel.value,"text",None)
            if not f:
                continue
            total+=1
            if len(f)>8192:
                problemas.append(f"{ws.title}!{cel.coordinate}: {len(f)} caracteres")
            sem_strings=re.sub(r'"(?:[^"]|"")*"','',f)
            if "#REF!" in sem_strings:
                problemas.append(f"{ws.title}!{cel.coordinate}: referência quebrada")
    novas=list(c for c in wb["GRAFICOS"]._cells.values() if c.data_type=="f")
    novas += [wb["itens_Remanesc"][f"{col}{r}"] for col in ("BK","BL") for r in range(2,201)]
    novas += [wb["RESULTADOS"][c] for c in ("C13","D20")]
    novas += [wb["MEMORIA_RESULTADOS"][f"{col}{r}"] for col in ("AJ","AK") for r in range(2,74)]
    novas += [c for c in wb["MEMORIA_RESULTADOS"]._cells.values() if c.column in (38,39,40,41,42,43,44,45,46,47,48,49,50) and c.data_type=="f"]
    novas += [wb["financeiro"][f"{col}{r}"] for col in ("Q","R") for r in range(2,74)]
    for cel in novas:
        profundidade=0
        for tok in Tokenizer(cel.value).items:
            if tok.type=="FUNC" and tok.subtype=="OPEN":
                profundidade+=1
                if profundidade>64:
                    problemas.append(f"{cel.parent.title}!{cel.coordinate}: aninhamento >64")
            if tok.type=="FUNC" and tok.subtype=="CLOSE":
                profundidade-=1
            if tok.type=="OPERAND" and tok.subtype=="RANGE" and "!" in tok.value:
                nome=tok.value.rsplit("!",1)[0].strip("'").replace("''","'")
                if nome not in wb.sheetnames:
                    problemas.append(f"{cel.parent.title}!{cel.coordinate}: aba desconhecida {nome}")
        if profundidade!=0:
            problemas.append(f"{cel.parent.title}!{cel.coordinate}: funções desbalanceadas")
    assert total>0 and len(novas)>398
    assert not problemas, "\n".join(problemas[:30])
    wb.close()


def test_impacto_por_ciclo_nao_confunde_execucao():
    from _impacto_reajuste_ciclo import impacto_ciclo,formula_item
    assert impacto_ciclo([dict(qtd=900,anterior=10,novo=11)])==900
    assert impacto_ciclo([dict(qtd=600,anterior=11,novo=10)])==-600
    assert impacto_ciclo([dict(qtd=0,anterior=None,novo=None)])==0
    assert impacto_ciclo([dict(qtd=900,anterior=10,novo=None)]) is None
    assert "ROUND(" in formula_item(2,4) and "COUNTIFS(" in formula_item(2,4)
