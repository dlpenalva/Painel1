from datetime import date
from decimal import Decimal
from pathlib import Path
from io import BytesIO
import os
import pytest
from openpyxl import Workbook, load_workbook
from _vta_referencia_financeiro_segura import auditar_referencia, instalar_referencia_segura, MARCADOR
from tests._vta_1243 import vta_conferido


def _base():
    w=Workbook(); w.remove(w.active)
    for name in ('CONTROLE','parametros','MEMORIA_RESULTADOS','financeiro','itens_Remanesc','historico_VU','posicao_contratual','aditivos','CICLO_EM_EXECUCAO','cobertura_temporal','RESULTADOS_DETALHE'):
        w.create_sheet(name)
    c,p,m,f,ir,h,pos=(w[s] for s in ('CONTROLE','parametros','MEMORIA_RESULTADOS','financeiro','itens_Remanesc','historico_VU','posicao_contratual'))
    c['B2']='C4'; c['B3']=date(2027,12,31); c['G7']='Sim'; c['G17']='Reconstrução histórica'
    for r,v in enumerate((.05,.04,0,.05),3):
        p.cell(r,1,'Sim' if r==6 else 'Nao');p.cell(r,5,v)
    p['G5']='PRECLUSO';p['I6']=date(2027,1,1)
    m['B4']='Financeiro';m['T26']=0;m['T20']=4;m['T49']=0
    f['A2']=date(2027,1,1);f['C2']=1092
    ir['A2']='I1';ir['C2']=100;ir['B2']=100;pos['Y2']=0;h['A2']='I1'
    for col,v in zip('CDEFG',(100,105,109.2,109.2,114.66)):h[f'{col}2']=v
    return w


def test_bloqueia_pagamento_no_mes_da_fotografia():
    w=_base();w['parametros']['I6']=date(2027,1,13)
    a=auditar_referencia(w)
    assert a['bloqueado'] and a['temporal']['linhas']==[2] and a['preco']['status']=='OK'


def test_nao_inventa_duplicidade_quando_pagamento_anterior():
    w=_base();w['financeiro']['A2']=date(2026,12,1)
    assert not auditar_referencia(w)['bloqueado']


def test_zero_explicito_nao_e_pagamento():
    w=_base();w['financeiro']['C2']=0
    assert not auditar_referencia(w)['bloqueado']


def test_c4_isolado_preserva_c2_sem_c3():
    w=_base();w['financeiro']['C2']=0
    a=auditar_referencia(w);assert a['preco']['status']=='OK'
    assert a['preco']['itens'][0]['esperado']==[105,109.2,109.2,114.66]
    w['historico_VU']['G2']=105  # preço original reajustado apenas pelo C4
    assert auditar_referencia(w)['preco']['status']=='BLOQUEADO'


def test_ciclo_anterior_desconhecido_nao_vira_zero():
    w=_base();w['parametros']['E3']=None
    assert auditar_referencia(w)['preco']['status']=='BLOQUEADO'


def test_indice_teorico_do_precluso_nao_prova_reajuste():
    w=_base();w['parametros']['E5']=.03
    assert auditar_referencia(w)['preco']['status']=='BLOQUEADO'


def _prova(w):
    m=w['MEMORIA_RESULTADOS'];m['BD1']=MARCADOR;m['BD2']='ATUAL';m['T49']=1
    w['cobertura_temporal']['B13']=date(2027,12,31)
    s=w['CICLO_EM_EXECUCAO'];s['D5']=date(2027,12,31);s['C3']='C4'
    for addr,v in {'A13':'I1','C13':90,'E13':114.66,'K13':'OK','P13':'C4','Q13':date(2027,1,1)}.items():s[addr]=v
    for addr,v in {'D20':1092,'B21':54.6,'B35':90,'C35':9000,'D35':10319.4,'B26':11466}.items():m[addr]=v
    return {'disponivel':True,'fonte':'CICLO_EM_EXECUCAO','data':'2027-12-31','executado':1092,'ajustes':54.6,'saldo':10319.4,'valor':11466,'comparacao_consumo':{'disponivel':True,'diferenca':0,'diferenca_original':0,'data_abertura':'2027-01-01','data_posicao':'2027-12-31','ciclo':'C4'}}


def test_posicao_atual_so_com_prova_independente():
    w=_base();p=_prova(w);a=auditar_referencia(w,p)
    assert not a['bloqueado'] and a['temporal']['vta']==11466 and a['temporal']['saldo']==10319.4
    # 12.33 (A1): a prova é a identidade em preço original (qtd x VU0 = pago).
    p['comparacao_consumo']['diferenca_original']=.01
    assert auditar_referencia(w,p)['bloqueado']
    del p['comparacao_consumo']['diferenca_original']
    assert auditar_referencia(w,p)['bloqueado']  # sem a prova, fecha


def test_a1_arredondamento_reajustado_nao_bloqueia_com_identidade_original():
    # Diferença em valores reajustados (parcela x VU, efeito parcial) é
    # informativa; pagamento e consumo idênticos em preço original provam.
    w=_base();p=_prova(w);p['comparacao_consumo']['diferenca']=-.24
    assert not auditar_referencia(w,p)['bloqueado']


def test_cache_antigo_nao_promovido_mesmo_com_conferencia():
    w=_base();p=_prova(w);w['MEMORIA_RESULTADOS']['BD1']=None
    assert auditar_referencia(w,p)['bloqueado']


def test_cache_do_saldo_divergente_bloqueia():
    w=_base();p=_prova(w);w['MEMORIA_RESULTADOS']['B26']=11466.01
    assert auditar_referencia(w,p)['bloqueado']


def test_provas_de_pendencia_e_incremental_nao_contornadas():
    w=_base();w['CONTROLE']['G17']='Último VTA formalizado'
    assert auditar_referencia(w)['temporal']['status']=='INATIVO'
    w['CONTROLE']['G17']='Reconstrução histórica';m=w['MEMORIA_RESULTADOS'];m['AL1']='FINANCEIRO_PENDENTE_1214';m['AL2']=1
    assert auditar_referencia(w)['temporal']['status']=='INATIVO'


def test_formulas_da_trava_sem_colisao_e_balanceadas():
    w=_base();m=w['MEMORIA_RESULTADOS'];det=w['RESULTADOS_DETALHE']
    for a in ('T49','B26','E26','W52'):m[a]='=1'
    det['B3']='=1';instalar_referencia_segura(w)
    assert m['BD1'].value==MARCADOR and m['B26'].value.startswith('=IF(OR($BD$2=')
    for s in (m,det):
        for row in s.iter_rows():
            for x in row:
                if x.data_type=='f':assert x.value.count('(')==x.value.count(')'),x.coordinate
    with pytest.raises(ValueError):instalar_referencia_segura(w)


def _payload(pcts=(.05,.04,0,.05)):
    ciclos=[]
    for k,pct in enumerate(pcts,1):
        d=date(2023+k,1,1)
        ciclos.append(dict(ciclo=f'C{k}',data_inicio=d,data_fim=date(2023+k,12,31),data_abertura_fisica_exata=d,
            financeiro_inicio=None if k==3 else d,percentual_aplicado=pct,ciclo_ja_concedido=k in (1,2),objeto_analise_atual=k==4,
            situacao='PRECLUSO' if k==3 else 'TEMPESTIVO'))
    return dict(origem='teste',indice='IPCA',data_base_original='01/01/2023',data_corte=date(2027,12,31),ciclos=ciclos)


def test_gerador_preserva_percentuais_anteriores_do_c4_isolado():
    from _coleta_oficial import normalizar_dados_calculadora
    p=normalizar_dados_calculadora(_payload((.0612,.0274,0,.0396)))
    assert [c['percentual'] for c in p['ciclos']]==[.0612,.0274,0,.0396]
    assert [c['possui_efeito_financeiro'] for c in p['ciclos']]==['Não','Não','Não','Sim']


def test_incremental_so_impacto_e_movimentos_elegiveis():
    from _vta_ciclo_isolado import apurar_vta_por_base_formalizada
    d=date(2027,1,1)
    kwargs=dict(anterior=10000,data_base=date(2026,12,31),data_efeito=d,data_quantidades=d,data_corte=date(2027,12,31),
        escopo_confirmado=True,precos_confirmados=True,movimentos_confirmados=True,parcelas=[dict(item='I1',quantidade=100,vu_anterior=109.2,vu_novo=114.66)],movimentos_nao_incluidos=0)
    r=apurar_vta_por_base_formalizada(**kwargs);assert r['valor']==Decimal('10546.00')
    kwargs['data_quantidades']=date(2027,1,13);assert not apurar_vta_por_base_formalizada(**kwargs)['disponivel']


@pytest.mark.skipif(os.environ.get('RUN_EXCEL_INTEGRATION')!='1',reason='Excel COM opt-in')
@pytest.mark.parametrize('pago,esperado',[(1092,'ATUAL'),(100,'BLOQUEADO'),(1000,'BLOQUEADO')])
def test_nativo_financeiro_ref_e_c4_isolado(tmp_path,pago,esperado):
    from tests.test_coleta_oficial_runtime_excel import _recalcular_excel
    _executar_financeiro_ref_e_c4_isolado(tmp_path,pago,esperado,_recalcular_excel)


def _executar_financeiro_ref_e_c4_isolado(tmp_path,pago,esperado,recalcular):
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _metodo_apuracao import ROTULO_PRINCIPAL
    w=load_workbook(BytesIO(gerar_coleta_oficial_preenchida(_payload())))
    c=w['CONTROLE'];c['B1']=ROTULO_PRINCIPAL;c['G7']='Sim'
    ir=w['itens_Remanesc'];ir['A2']='I1';ir['B2']=100;ir['C2']=100
    for col in 'EGIK':ir[f'{col}2']=100
    for r in range(2,74):
        f=w['financeiro'];d=f.cell(r,1).value
        if d and d.date()<=date(2027,12,31):f.cell(r,3,pago if d.date()==date(2027,1,1) else 0)
    w['cobertura_temporal']['B13']=date(2027,12,31)
    w['CICLO_EM_EXECUCAO']['D5']=date(2027,12,31);w['CICLO_EM_EXECUCAO']['C13']=90
    caminho=tmp_path/f'c4_{pago}_{esperado}.xlsx';w.save(caminho);w.close();recalcular(caminho)
    v=load_workbook(caminho,data_only=True);m=v['MEMORIA_RESULTADOS'];h=v['historico_VU']
    assert [h[f'{col}2'].value for col in 'DEFG']==pytest.approx([105,109.2,109.2,114.66],abs=.005)
    assert m['BE201'].value==pytest.approx(1.092,abs=1e-10)
    assert m['BE2'].value==pytest.approx(1092,abs=.005)
    assert m['BD2'].value==esperado, {a:m[a].value for a in ('BD2','BD4','BD5','BD6','BD7','BD8','BD9','T49','B26','D35','BE2','BE201')}
    r,d=processar_coleta_oficial_runtime(caminho.read_bytes())
    if esperado=='ATUAL':
        assert m['B26'].value==pytest.approx(11466,abs=.005)
        assert vta_conferido(r,m['CH5'].value)==pytest.approx(11466,abs=.005)
        assert r['reconciliacao_xls_python']['status_geral']=='CONCILIADO'
    else:
        assert m['B26'].value in (None,'') and r['valor_atualizado_contrato'] is None
        assert r['formalizacao_bloqueada']
    v.close()


# Regressão sintética: dois itens originais, acréscimo em C0, C1/C2 concedidos,
# C3 precluso e C4 isolado. Preços calculados independentemente por Decimal.
PRECOS_SINTETICOS = [(1234.57, 1312.47, 1355.39, 1355.39, 1423.16),
               (987.65, 1049.97, 1084.30, 1084.30, 1138.52)]


def _base_cenario_sintetico_c4():
    w=_base(); p=w['parametros']; ir=w['itens_Remanesc']; h=w['historico_VU']; pos=w['posicao_contratual']; a=w['aditivos']
    for r,v in enumerate((.0631,.0327,0,.05),3):p.cell(r,5,v)
    for r,vs in enumerate(PRECOS_SINTETICOS,2):
        ir.cell(r,1,r-1); ir.cell(r,2,40 if r==2 else 3); ir.cell(r,3,vs[0]); pos.cell(r,25,0); h.cell(r,1,r-1)
        for col,v in zip('CDEFG',vs):h[f'{col}{r}']=v
    for addr,v in {'A2':1,'B2':date(2022,11,21),'C2':'C0','D2':'Acrescimo','E2':15,'F2':1234.57,'H2':'Sim','M2':'Nao','P2':0}.items():a[addr]=v
    w['financeiro']['C2']=0
    return w


def test_c4_cenario_sintetico_com_aditivo_no_item_original():
    w=_base_cenario_sintetico_c4(); a=auditar_referencia(w)['preco']
    assert a['status']=='OK' and len(a['itens'])==2
    assert [x['esperado'][-1] for x in a['itens']]==[1423.16,1138.52]
    # Reproduz exatamente o erro relatado: aplica só C4 ao preço de C0.
    w['historico_VU']['G2']=1296.30
    a=auditar_referencia(w)['preco']; assert a['status']=='BLOQUEADO' and a['falhas']==['1']
    w['historico_VU']['G2']=1423.16;w['historico_VU']['G3']=1037.03
    a=auditar_referencia(w)['preco']; assert a['status']=='BLOQUEADO' and a['falhas']==['2']


def test_cenario_sintetico_sem_informacao_c3_nao_autoriza_c4():
    w=_base_cenario_sintetico_c4();w['parametros']['E5']=None
    assert auditar_referencia(w)['preco']['status']=='BLOQUEADO'


def test_formula_c4_nao_exclui_item_original_com_aditivo():
    w=_base_cenario_sintetico_c4();m=w['MEMORIA_RESULTADOS'];det=w['RESULTADOS_DETALHE']
    for addr in ('T49','B26','E26','W52'):m[addr]='=1'
    det['B3']='=1';instalar_referencia_segura(w)
    assert 'COUNTIF(aditivos!' not in m['BD10'].value
    assert 'historico_VU!G2' in m['BD10'].value


@pytest.mark.skipif(os.environ.get('RUN_EXCEL_INTEGRATION')!='1',reason='Excel COM opt-in')
def test_nativo_c4_isolado_cenario_sintetico_0631_0327_com_aditivo(tmp_path):
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from _metodo_apuracao import ROTULO_PRINCIPAL
    from tests.test_coleta_oficial_runtime_excel import _recalcular_excel
    # Dados integralmente fictícios; mesma classe de erro econômico.
    dados=_payload((.0631,.0327,0,.05))
    dados.update(data_base_original='20/10/2022',data_corte=date(2027,9,30))
    inicios=[date(2023,10,1),date(2025,1,1),date(2026,2,1),date(2027,2,1)]
    efeitos=[date(2024,1,1),date(2025,2,1),None,date(2027,2,1)]
    fotos=[date(2024,1,18),date(2025,2,1),date(2026,2,1),date(2027,2,1)]
    for ciclo,d,e,foto in zip(dados['ciclos'],inicios,efeitos,fotos):
        ciclo.update(data_inicio=d,financeiro_inicio=e,data_abertura_fisica_exata=foto)
    w=load_workbook(BytesIO(gerar_coleta_oficial_preenchida(dados)))
    c=w['CONTROLE'];c['B1']=ROTULO_PRINCIPAL;c['G7']='Sim';c['G8']=150000
    p=w['parametros'];p['G13']='Sim';p['G14']='Sim'
    ir=w['itens_Remanesc'];a=w['aditivos']
    for r,vs in enumerate(PRECOS_SINTETICOS,2):
        ir.cell(r,1,r-1);ir.cell(r,2,40 if r==2 else 3);ir.cell(r,3,vs[0]);
        for col,v in zip('EGIK',(25,12,12,12) if r==2 else (0,0,0,0)):ir[f'{col}{r}']=v
    for addr,v in {'A2':1,'B2':date(2022,11,21),'D2':'Acrescimo','E2':15,'H2':'Sim','M2':'Nao'}.items():a[addr]=v
    caminho=tmp_path/'c4_cenario_sintetico_reconstituido.xlsx';w.save(caminho);w.close();_recalcular_excel(caminho)
    v=load_workbook(caminho,data_only=True);h=v['historico_VU'];p=v['parametros'];m=v['MEMORIA_RESULTADOS']
    assert v['CONTROLE']['B2'].value=='C4'
    assert [p[f'A{r}'].value for r in range(3,7)]==['Nao','Nao','Nao','Sim']
    assert [p[f'E{r}'].value for r in range(3,7)]==pytest.approx([.0631,.0327,0,.05])
    assert v['aditivos']['O2'].value=='OK'
    for r,vs in enumerate(PRECOS_SINTETICOS,2):
        assert [h[f'{col}{r}'].value for col in 'CDEFG']==pytest.approx(vs,abs=.005)
    assert m['BD3'].value=='OK' and m['BD10'].value=='OK' and m['BD11'].value=='OK'
    assert auditar_referencia(v)['preco']['status']=='OK'
    v.close()


def test_cobertura_completa_comprovada_pelo_motor_sem_declaracao_redundante():
    w=_base(); p=_prova(w); w['cobertura_temporal']['B13']=None
    assert auditar_referencia(w,p)['temporal']['status']=='ATUAL'
    p['comparacao_consumo']['data_posicao']='2027-12-30'
    assert auditar_referencia(w,p)['bloqueado']


def test_sem_cobertura_comprovada_nao_libera_mesmo_com_cache_atual():
    w=_base(); p=_prova(w); w['cobertura_temporal']['B13']=None
    p['disponivel']=False
    assert auditar_referencia(w,p)['bloqueado']


def test_contagem_excel_exclui_formulas_que_retornam_vazio():
    w=_base(); m=w['MEMORIA_RESULTADOS']; det=w['RESULTADOS_DETALHE']
    for a in ('T49','B26','E26','W52'):m[a]='=1'
    det['B3']='=1'; instalar_referencia_segura(w)
    assert m['BD4'].value=='=SUMPRODUCT(--(CICLO_EM_EXECUCAO!$A$13:$A$211<>""))'
    assert m['BD5'].value=='=SUMPRODUCT(--(itens_Remanesc!$A$2:$A$200<>""))'
    assert 'B13' not in m['BD2'].value and 'B13' not in m['BD8'].value
    assert 'AND($BD$7,$BD$8,$BD$9)' in m['BD2'].value


@pytest.mark.parametrize("pago,diferenca", [(1092,0),(1000,92),(1100,-8)])
def test_a1_base_pagamento_reajustes_ja_formalizados(pago,diferenca):
    from _conferencia_vta_financeiro import _comparacao_consumo
    w=_base()
    p=w["parametros"]
    p["H3"]=date(2024,1,1);p["H4"]=date(2025,1,1)
    s=w["CICLO_EM_EXECUCAO"]
    s["A13"]="I1";s["D13"]=10;s["F13"]=1146.6
    s["P13"]="C4";s["Q13"]=date(2027,1,1)
    abertura=dict(data=date(2027,1,1),ciclo="C4",executado=0,ajustes=0)
    atual=dict(data=date(2027,12,31),executado=pago,ajustes=54.6)
    comp=_comparacao_consumo(w,abertura,atual)
    assert comp["fator_base_pagamento"]==1.092
    assert comp["fisico_original"]==1092
    assert comp["diferenca_original"]==diferenca


@pytest.mark.parametrize("invalido", ["data_ausente","efeito_posterior","precluso"])
def test_a1_base_pagamento_sem_prova_nao_autoriza(invalido):
    from _conferencia_vta_financeiro import fator_base_pagamento
    w=_base();p=w["parametros"]
    p["H3"]=date(2024,1,1);p["H4"]=date(2025,1,1)
    if invalido=="data_ausente":
        p["H4"]=None
    elif invalido=="efeito_posterior":
        p["H4"]=date(2027,2,1)
    else:
        p["G4"]="PRECLUSO"
    assert fator_base_pagamento(w,"C4",date(2027,1,1)) is None
