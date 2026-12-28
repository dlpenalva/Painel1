"""Cl8us 12.44 / Coleta 12.25 — continuidade a partir do último VTA formalizado e
adequação metodológica excepcional. Dados sintéticos; valores calculados à mão.

Contrato: I1 = 1.000 x R$ 10,00 e I2 = 500 x R$ 4,00 (R$ 12.000,00). Remanescentes na data de
cada efeito: C1 900/450, C2 600/300, C3 400/200, C4 200/100. Reajustes: 10%, 5%, 4% e 3%.
Preços a 2 casas: I1 10 / 11 / 11,55 / 12,01 / 12,37; I2 4 / 4,40 / 4,62 / 4,80 / 4,95 (4,9489).
Cada VTA correto é o anterior mais remanescente x diferença de preço:
12.000 -> 13.080 (C1) -> 13.476 (C2) -> 13.696 (C3) -> 13.783 (C4).
Metodologia inadequada: contrato inteiro x 1,155 = 13.860, isto é, 384 acima de 13.476.
"""
from __future__ import annotations

import io
import os
from datetime import datetime as D

import pytest
from openpyxl import load_workbook

nativo = pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION") != "1",
                            reason="defina RUN_EXCEL_INTEGRATION=1 para executar o Excel COM")

from _continuidade_1244 import APLICAR, MANTER, opcoes_da_escolha


def opcao(metodologia, base, diferenca, vta_a):
    """Texto da lista de CONTROLE B18 para estes valores, calculados à mão."""
    return opcoes_da_escolha(base, diferenca, vta_a)[metodologia == APLICAR]


# 13.860 - 13.476 = 384; Resultado A = 13.860 + 220 = 14.080 e Resultado B = 13.696.
K_APLICAR, K_MANTER = (opcao(x, 13860, 384, 14080) for x in (APLICAR, MANTER))

V="Último VTA formalizado"
# 12.26: a regra das casas do preço, com documento, só é usada nos cenários em que ela altera o retroativo.
REGRA_DUAS_CASAS={('CONTROLE','B20'):"Arredondar em 2 casas",('CONTROLE','G20'):"Cláusula 8.3 (sintética)"}
ITENS="Itens Consumidos"
def base(n,g8,g15=None):
    ab={1:(900,450),2:(600,300),3:(400,200),4:(200,100)}; pos={2:(450,220),3:(250,120),4:(150,60)}
    d={('CONTROLE','B1'):ITENS,('CONTROLE','B2'):f'C{n}',('CONTROLE','G7'):'Sim',('CONTROLE','G8'):g8,('CONTROLE','G9'):'Apostila sintética 1',
     ('CONTROLE','G11'):'Não',('CONTROLE','G14'):D(2022+n,6,1),('CONTROLE','G15'):g15 or f'C{n-1}',('CONTROLE','G16'):'Sim',('CONTROLE','G17'):V,
     ('CONTROLE','G18'):None,('CONTROLE','G19'):None,('CONTROLE','B18'):None,**REGRA_DUAS_CASAS,('itens_Consumidos','E2'):None,('itens_Consumidos','E3'):None,('itens_Consumidos','Z5'):None,('itens_Consumidos','AA5'):None,
     ('CICLO_EM_EXECUCAO','D5'):D(2023+n,12,31),('CICLO_EM_EXECUCAO','D6'):None}
    for i,(item,q,vu) in enumerate((("I1",1000,10),("I2",500,4))):
        r=2+i
        d.update({('itens_Remanesc',f'A{r}'):item,('itens_Remanesc',f'B{r}'):q,('itens_Remanesc',f'C{r}'):vu,('itens_Remanesc',f'BQ{r}'):None,('itens_Remanesc',f'BJ{r}'):None,
          ('itens_Consumidos',f'A{r}'):item,('itens_Consumidos',f'B{r}'):q,('itens_Consumidos',f'C{r}'):vu,
          ('CICLO_EM_EXECUCAO',f'C{13+i}'):pos[n][i]})
        d.update({('itens_Consumidos',f'{c}{r}'):None for c in ("AQ","AR","AS","AT")})
        for k,c in enumerate("EGIK",1): d[('itens_Remanesc',f'{c}{r}')]=ab[k][i] if k==n else None
        for k,c in enumerate("GIKM",1): d[('itens_Consumidos',f'{c}{r}')]=ab[n][i]-pos[n][i] if k==n else None
    for c in "ABDEHQ": d[('aditivos',f'{c}2')]=None
    P={1:.10,2:.05,3:.04,4:.03}
    for k in range(1,n+1): d[('parametros',f'E{k+2}')]=P[k]; d[('parametros',f'A{k+2}')]='Sim' if k==n else 'Nao'
    return d
def ab(*ks):
    v={1:(900,450),2:(600,300),3:(400,200),4:(200,100)}
    return {('itens_Remanesc',f'{"EGIK"[k-1]}{2+i}'):v[k][i] for k in ks for i in (0,1)}
def adt(q=None,data=D(2026,6,1)):
    return {('aditivos','A2'):'I1',('aditivos','B2'):data,('aditivos','D2'):'Acrescimo',('aditivos','E2'):50,('aditivos','H2'):'Sim',('aditivos','Q2'):q,('CICLO_EM_EXECUCAO','C13'):300}
def cons(*ks):
    q={2:(200,100),3:(200,100)}
    return {('itens_Consumidos',f'{"GIKM"[k-1]}{2+i}'):q[k][i] for k in ks for i in (0,1)}
C=lambda **k:{('CONTROLE',a):v for a,v in k.items()}
P=lambda **k:{('parametros',a):v for a,v in k.items()}
O,PR,IN="VTA OFICIAL VALIDADO","VTA PRELIMINAR — NÃO VALIDADO","VTA INDISPONÍVEL — BASE INSUFICIENTE"
# nome:(n, base, alterações, rótulo, valor, situação CN26)
INTEIRO={('itens_Remanesc',f'{c}{r}'):q for c in "EG" for r,q in ((2,1000),(3,500))}
CEN={
 "A_c1_c2":(2,13080,{},O,13476,"OK"),
 "B_c1c2_c3":(3,13476,{},O,13696,"OK"),
 "B_assinado_depois":(3,13476,C(G14=D(2026,3,1)),O,13696,"OK"),
 "B_legado_sim":(3,13476,C(G15="Sim"),O,13696,"OK"),
 "B_legado_sim_data_posterior":(3,13476,C(G15="Sim",G14=D(2026,3,1)),IN,None,"INDISPONIVEL"),
 "B_ciclo_repetido":(3,13476,C(G15="C3"),IN,None,"INDISPONIVEL"),
 "B_ciclo_faltante":(3,13476,C(G15="C1"),IN,None,"INDISPONIVEL"),
 "C_c1_precluso":(3,12360,P(E3=0),O,12562,"OK"),
 "D_c2_precluso":(3,13080,P(E4=0),O,13292,"OK"),
 "E_c3_c4":(4,13696,{},O,13783,"OK"),
 "F_c3c4_conjunto":(4,13476,{**P(A5="Sim"),**C(G15="C2"),**ab(3),**cons(3)},O,13783,"OK"),
 "F_sem_abertura_c3":(4,13476,{**P(A5="Sim"),**C(G15="C2")},IN,None,"INDISPONIVEL"),
 "F_quantidade_cresce":(4,13476,{**P(A5="Sim"),**C(G15="C2"),**ab(3),('itens_Remanesc','I2'):150},PR,13668,"CICLOS"),
 "F_sem_consumo_c3":(4,13476,{**P(A5="Sim"),**C(G15="C2"),**ab(3)},PR,13783,"OK"),
 "G_c3_precluso_conjunto":(4,13080,{**P(A4="Sim",A5="Sim",E5=0),**C(G15="C1"),**ab(2),**cons(2,3)},O,13560,"OK"),
 "H_posterior_g19_zero":(3,13476,{**adt(),**C(G19=0)},PR,13696,"ADITIVO_PENDENTE"),
 "H_posterior_informado":(3,13476,{**adt(),**C(G19=600.5)},O,14296.5,"OK"),
 "H_incluido_sem_diferenca":(3,14053.5,{**adt("Sim"),**C(G19=0,G14=D(2026,7,1))},PR,14273.5,"ADITIVO_PRECO"),
 "H_incluido_com_diferenca":(3,14053.5,{**adt("Sim"),**C(G19=23,G14=D(2026,7,1))},O,14296.5,"OK"),
 "I_preco_formalizado":(3,13470,{('itens_Remanesc','BQ2'):11.54},O,13690,"OK"),
 "J_consumo_zero":(3,13476,{('itens_Consumidos','K2'):0,('itens_Consumidos','K3'):0,('CICLO_EM_EXECUCAO','C13'):400,('CICLO_EM_EXECUCAO','C14'):200},O,13696,"OK"),
 "K_proposto":(3,13860,{**C(G11="Sim"),**ab(1,2)},PR,14080,"PROPOSTO"),
 "K_aplicado":(3,13860,{**C(G11="Sim",B18=K_APLICAR),**ab(1,2)},O,13696,"OK"),
 # Escolha feita para 384 não vale para outra diferença, nem o texto sem os valores.
 "K_escolha_vencida":(3,13900,{**C(G11="Sim",B18=K_APLICAR),**ab(1,2)},PR,14120,"PROPOSTO"),
 "K_escolha_vencida_quantidade":(3,13860,{**C(G11="Sim",B18=K_MANTER),**ab(1,2),('itens_Remanesc','G2'):590},PR,14080,"PROPOSTO"),
 "K_escolha_sem_valores":(3,13860,{**C(G11="Sim",B18=APLICAR),**ab(1,2)},PR,14080,"PROPOSTO"),
 # Consumo do ciclo e texto do instrumento não mudam o VTA nem a diferença: a escolha continua.
 "K_escolha_preservada":(3,13860,{**C(G11="Sim",B18=K_APLICAR,G9="Apostila sintética 1-A"),**ab(1,2),('itens_Consumidos','K2'):140,('CICLO_EM_EXECUCAO','C13'):260},O,13696,"OK"),
 "K_mantido":(3,13860,{**C(G11="Sim",B18=K_MANTER),**ab(1,2)},O,14080,"OK"),
 # Valor numérico das versões de trabalho anteriores não é escolha de metodologia.
 "K_escolha_invalida":(3,13860,{**C(G11="Sim",B18=384),**ab(1,2)},PR,14080,"PROPOSTO"),
 "K_nao_com_divergencia":(3,13860,{**C(G11="Não"),**ab(1,2)},PR,14080,"PROPOSTO"),
 "K_datas_nao_provadas":(3,13860,{**C(G11="Sim",B18=K_APLICAR),**ab(1,2),('parametros','I3'):D(2024,2,1)},PR,14080,"CONTRADICAO"),
 "L_c4_apos_ajuste":(4,13696,{**ab(1,2,3)},O,13783,"OK"),
 "L_c4_escolha_antiga_nao_repete":(4,13696,{**ab(1,2,3),**C(B18=K_APLICAR)},O,13783,"OK"),
 # Nada executado antes dos efeitos: com as quantidades integrais, o reajuste integral é legítimo...
 "B_integral_comprovado":(3,13860,INTEIRO,O,14080,"OK"),
 # ...mas não com execução registrada em C0, nem (N_indicio) com as quantidades em branco.
 "N_integral_com_execucao":(3,13860,{**INTEIRO,('itens_Consumidos','E2'):50},PR,14080,"INDICIO"),
 # C3 a 12,012 e 4,8048: 13.476 + 400 x 0,462 + 200 x 0,1848 = 13.697,76, em vez de 13.696,00.
 "Q_arredondamento_demonstrado":(4,13697.76,ab(1,2,3),O,13784.76,"OK"),
 # R$ 1,00 cabe no limite de meio centavo por unidade (R$ 6,75), mas nada o demonstra.
 "Q_arredondamento_so_compativel":(4,13697,ab(1,2,3),PR,13784,"PROPOSTO"),
 "M_nao_sei_suficiente":(3,13476,{**C(G11="Não sei"),**ab(1,2)},O,13696,"OK"),
 "N_sim_insuficiente":(3,13860,C(G11="Sim"),PR,14080,"INSUFICIENTE"),
 "N_indicio":(3,13860,{},PR,14080,"INDICIO"),
 "N_nao_sei":(3,13500,C(G11="Não sei"),PR,13720,"NAO_SEI"),
 "N_sem_resposta":(3,13476,C(G11=None),PR,13696,"SEM_RESPOSTA"),
 "N_sinal_oposto":(3,13000,{**ab(1,2)},PR,13220,"SINAL_OPOSTO"),
}

# Pela regra comprovada (duas casas), consumo x diferença entre os preços do quadro acima:
# C3: 150 x 0,46 + 80 x 0,18 = 83,40 (com BQ de 11,54, C3 = 12,00: mesma diferença). C4: 50 x 0,36 + 40 x 0,15 = 24,00.
# C3 e C4 juntos: 200 x 0,46 + 100 x 0,18 = 110,00 e 50 x 0,82 + 40 x 0,33 = 54,20. C3 precluso: 132 + 132 e 50 x 0,90
# + 40 x 0,36 = 59,40. C1 precluso: 150 x 0,42 + 80 x 0,17 = 76,60. C2 precluso: 150 x 0,44 + 80 x 0,18 = 80,40.
RETRO={"A_c1_c2":100.10,"B_c1c2_c3":83.40,"K_aplicado":83.40,"K_mantido":83.40,"I_preco_formalizado":83.40,"E_c3_c4":24.00,"F_c3c4_conjunto":110+54.20,"G_c3_precluso_conjunto":132+132+59.40,"C_c1_precluso":76.60,"D_c2_precluso":80.40,"J_consumo_zero":0}


# Financeiro e PCs: o que foi pago está ao preço formalizado de C2 (11,55 e 4,62).
# C3 em execução: 150 x 11,55 + 80 x 4,62 = 2.102,10. C3 inteiro: 200 x 11,55 + 100 x 4,62 = 2.772,00;
# C4 em execução: 50 x 11,55 + 40 x 4,62 = 762,30. Retroativos: 4% e, em C4, 7,12% (1,04 x 1,03).
def pago(metodo, **por_ano):
    d = {('itens_Consumidos', f'{c}{r}'): None for c in "ABCGIKM" for r in (2, 3)}
    d.update({('financeiro', f'C{r}'): None for r in range(2, 74)})
    d.update({('itens_PC', f'{c}{r}'): None for c in "ABDG" for r in range(2, 8)})
    d[('CONTROLE', 'B1')] = metodo
    for i, (ano, valor) in enumerate(por_ano.items()):
        ano = int(ano[1:])
        if metodo.startswith("PC"):
            d.update({('itens_PC', f'A{2+i}'): f'PC{i}', ('itens_PC', f'B{2+i}'): D(ano, 12, 15),
                      ('itens_PC', f'D{2+i}'): valor, ('itens_PC', f'G{2+i}'): 'Sim'})
        else:
            primeira = 2 + 12 * (ano - 2023)  # competências mensais desde janeiro de 2023
            d.update({('financeiro', f'C{r}'): 0 for r in range(primeira, primeira + 12)})
            d[('financeiro', f'C{primeira + 11}')] = valor
            # Ciclo concluído segue o padrão da Coleta ("Nao"): o preço pago já é o definitivo.
            d.update({('financeiro', f'G{r}'): 'Sim' if ano >= 2026 else 'Nao' for r in range(primeira, primeira + 12)})
    return d
FIN, PCS = "Financeiro (Mensalidade)", "PC (Pedidos de Compra)"
AUT = {**C(G11="Sim", B18=K_APLICAR), **ab(1, 2)}
CONJ = {**P(A5="Sim"), **C(G15="C2"), **ab(3)}
CEN_METODOS = {f"{sigla}_{nome}": (n, g8, {**alt, **pago(metodo, **anos)}, rot, vta, sit)
               for sigla, metodo in (("FIN", FIN), ("PC", PCS))
               for nome, n, g8, alt, anos, rot, vta, sit in (
                   ("c3", 3, 13476, {}, dict(a2026=2102.10), O, 13696, "OK"),
                   ("c3_proposto", 3, 13860, {**C(G11="Sim"), **ab(1, 2)}, dict(a2026=2102.10), PR, 14080, "PROPOSTO"),
                   ("c3_aplicado", 3, 13860, AUT, dict(a2026=2102.10), O, 13696, "OK"),
                   ("c3c4", 4, 13476, CONJ, dict(a2026=2772, a2027=762.30), O, 13783, "OK"))}
# Ciclos preclusos marcados em apuração: nada devido neles, nem retroativo. C3 precluso: C4 a 11,90 e 4,76
# (3% sobre 11,55 e 4,62); 13.476 + 200 x 0,35 + 100 x 0,14 = 13.560; retroativo 762,30 x 3% = 22,87.
# C2 e C3 preclusos: C4 a 11,33 e 4,53; 13.080 + 200 x 0,33 + 100 x 0,13 = 13.159; 726 x 3% = 21,78.
_C3_PRECLUSO = {**P(A5="Sim", E5=0), **C(G15="C2"), **ab(3)}
_C2C3_PRECLUSOS = {**P(A4="Sim", E4=0, A5="Sim", E5=0), **C(G15="C1"), **ab(2, 3)}
for _s, _m in (("FIN", FIN), ("PC", PCS)):
    CEN_METODOS[f"{_s}_c3_precluso_em_apuracao"] = (
        4, 13476, {**_C3_PRECLUSO, **pago(_m, a2026=2772, a2027=762.30)}, O, 13560, "OK")
    CEN_METODOS[f"{_s}_c2c3_preclusos_em_apuracao"] = (
        4, 13080, {**_C2C3_PRECLUSOS, **pago(_m, a2025=2640, a2026=2640, a2027=726)}, O, 13159, "OK")
    RETRO.update({f"{_s}_c3_precluso_em_apuracao": 22.87, f"{_s}_c2c3_preclusos_em_apuracao": 21.78})
# Pago x posição física: 2.102,10 = consumo ao preço formalizado; os R$ 0,68 restantes são, ao centavo,
# o arredondamento dos preços novos. Um pagamento R$ 0,40 maior (dentro de meio centavo por unidade)
# ou R$ 10,00 maior não tem essa prova, e o VTA continua preliminar.
CEN_METODOS["FIN_pago_centavos"] = (3, 13476, pago(FIN, a2026=2102.50), PR, 13696, "OK")
CEN_METODOS["FIN_pago_diverge"] = (3, 13476, pago(FIN, a2026=2112.10), PR, 13696, "OK")
RETRO.update({f"{s}_{k}": v for s in ("FIN", "PC") for k, v in dict(
    c3=84.08, c3_proposto=84.08, c3_aplicado=84.08, c3c4=110.88 + 54.28).items()})


# ------------------------------------------------------------------ Regra Econômica nº 1
# Um item a R$ 100,00 e reajustes de 10%: 100 / 110 / 121 / 133,10 / 146,41. Contratado 1.000; remanescente
# 800 em C1, 650 em C2, 500 em C3 e 300 em C4. VTA: 100.000 -> 108.000 -> 115.150 -> 121.200 -> 125.193.
# Reconstrução: 200x100 + 150x110 + 150x121 = 54.650; + 500 x 133,10 = 121.200; ou + 200 x 133,10
# + 300 x 146,41 = 125.193. Impacto de C3 e C4: 6.050 + 3.993 = 2.420 + 7.623 = 10.043.
_Q = {1: 800, 2: 650, 3: 500, 4: 300}


def eq(n, g8, abertas, consumo=None, **alt):
    d = {(a, f"{c}3"): None for a, cs in (("itens_Remanesc", "ABCEGIK"), ("itens_Consumidos", "ABCEGIKM"),
                                         ("CICLO_EM_EXECUCAO", "C")) for c in cs}
    d.update({("parametros", f"E{k + 2}"): .10 for k in range(1, n + 1)})
    for aba in ("itens_Remanesc", "itens_Consumidos"):
        d.update({(aba, "B2"): 1000, (aba, "C2"): 100})
    d.update({("itens_Remanesc", f"{'EGIK'[k - 1]}2"): _Q[k] if k in abertas else None for k in range(1, n + 1)})
    gasto = {0: 200, 1: 150, 2: 150, 3: 200} if consumo is None else consumo
    d.update({("itens_Consumidos", f"{'EGIKM'[k]}2"): gasto.get(k) for k in range(n)})
    d[("itens_Consumidos", f"{'EGIKM'[n]}2")] = 100
    d[("CICLO_EM_EXECUCAO", "C13")] = _Q[n] - 100
    d[("CICLO_EM_EXECUCAO", "C14")] = d.pop(("CICLO_EM_EXECUCAO", "C3"))
    return (n, g8, {**d, **{("CONTROLE", k): v for k, v in alt.items()}})


_CONJ = {("parametros", "A5"): "Sim", ("CONTROLE", "G15"): "C2"}
# nome: (cenário..., rótulo, valor, situação CN26, conferência cruzada, retroativo)
CEN_REGRA1 = {
    "R_c3_so_ultimo_vta": (*eq(3, 115150, (3,), {}), O, 121200, "OK", "CONFERÊNCIA INDISPONÍVEL", 1210),
    "R_c3_historico_completo": (*eq(3, 115150, (1, 2, 3)), O, 121200, "OK", "CONFERIDO", 1210),
    "R_c3_divergencia": (*eq(3, 115150, (1, 2, 3), {0: 200, 1: 140, 2: 150}), PR, 121200, "OK", "DIVERGÊNCIA IDENTIFICADA", 1210),
    # Contrato inteiro x 1,21 = 121.000: diferença de 5.850 sobre 115.150, comparada em bases equivalentes.
    "R_c3_aplicado": (*eq(3, 121000, (1, 2, 3), G11="Sim", B18=opcao(APLICAR, 121000, 5850, 127050)), O, 121200, "OK", "CONFERIDO", 1210),
    "R_c3_mantido": (*eq(3, 121000, (1, 2, 3), G11="Sim", B18=opcao(MANTER, 121000, 5850, 127050)), O, 127050, "OK", "CONFERIDO", 1210),
    "R_c4_apos_c3": (*eq(4, 121200, (4,), {}), O, 125193, "OK", "CONFERÊNCIA INDISPONÍVEL", 1331),
    "R_c3c4_conjunto": (*(lambda x: (x[0], x[1], {**x[2], **_CONJ}))(eq(4, 115150, (3, 4), {3: 200})),
                        O, 125193, "OK", "CONFERÊNCIA INDISPONÍVEL", 2 * 1210 + 2541),
    "R_c3c4_historico_completo": (*(lambda x: (x[0], x[1], {**x[2], **_CONJ}))(eq(4, 115150, (1, 2, 3, 4))),
                                  O, 125193, "OK", "CONFERIDO", 2 * 1210 + 2541),
    # Abertura intermediária 0,002 maior: R$ 0,03 cabe no arredondamento, mas a quantidade não confere.
    "R_c3c4_abertura_intermediaria": (*(lambda x: (x[0], x[1], {**x[2], **_CONJ, ("itens_Remanesc", "I2"): 500.002}))(
        eq(4, 115150, (1, 2, 3, 4))), PR, 125193.03, "OK", "DIVERGÊNCIA IDENTIFICADA", 2 * 1210 + 2541),
}
# Financeiro com todos os ciclos pagos ao preço da época: 1.200 + 3.960 + 2.772 + 2.772 (C3 ao preço de C2) + 762,30.
# O fator cheio daria R$ 0,88 a mais que os preços a centavos: diferença demonstrada, não divergência.
CEN_REGRA1["R_fin_c3c4_historico_completo"] = (
    4, 13476, {**CONJ, **pago(FIN, a2023=1200, a2024=3960, a2025=2772, a2026=2772, a2027=762.30)},
    O, 13783, "OK", "CONFERIDO", 110.88 + 54.28)
# A mesma execução registrada em PCs: mesma reconstrução e mesma conclusão. Só com os PCs dos ciclos em
# apuração não há histórico independente, e a conferência não é apresentada como realizada.
CEN_REGRA1["R_pc_c3c4_historico_completo"] = (
    4, 13476, {**CONJ, **pago(PCS, a2023=1200, a2024=3960, a2025=2772, a2026=2772, a2027=762.30)},
    O, 13783, "OK", "CONFERIDO", 110.88 + 54.28)
CEN_REGRA1["R_pc_c3c4_sem_historico"] = (
    4, 13476, {**CONJ, **pago(PCS, a2026=2772, a2027=762.30)}, O, 13783, "OK", "CONFERÊNCIA INDISPONÍVEL", 110.88 + 54.28)

# Preclusões consecutivas: 100 / 105 (C1, 5%) / 105 / 105 (C2 e C3 preclusos) / 109,20 (C4, 4%).
# VTA: 100.000 + 800 x 5 = 104.000 e, em C4, + 300 x 4,20 = 105.260. Reconstrução: 200 x 100
# + (150 + 150 + 200) x 105 + 300 x 109,20 = 105.260. Retroativo de C4: 100 x 4,20 = 420.
_PRECLUSOS = {("parametros", f"E{r}"): v for r, v in ((3, .05), (4, 0), (5, 0), (6, .04))}


def preclusos(abertas, consumo=None, *, g15="C3", em_apuracao=False):
    n, g8, d = eq(4, 104000, abertas, consumo, G15=g15)
    return n, g8, {**d, **_PRECLUSOS, **(P(A4="Sim", A5="Sim") if em_apuracao else {})}


CEN_REGRA1.update({
    "P_c4_apos_preclusos": (*preclusos((4,), {}), O, 105260, "OK", "CONFERÊNCIA INDISPONÍVEL", 420),
    "P_c4_apos_preclusos_g15_c1": (*preclusos((4,), {}, g15="C1"), O, 105260, "OK", "CONFERÊNCIA INDISPONÍVEL", 420),
    "P_c2_a_c4_em_apuracao": (*preclusos((4,), {}, g15="C1", em_apuracao=True), O, 105260, "OK", "CONFERÊNCIA INDISPONÍVEL", 420),
    "P_c4_historico_completo": (*preclusos((1, 2, 3, 4)), O, 105260, "OK", "CONFERIDO", 420),
})
# Aditivo de 50 un. em C2 (50 x 121 = 6.050), fora do último VTA e somado em G19: 115.150 + 550 x 12,10 + 6.050 =
# 127.855. A reconstrução já o tem no contratado: não há conferência adicional, e o VTA continua sustentado.
_ADT_C2 = {**adt("Não", D(2025, 9, 1)), ("itens_Remanesc", "I2"): 550, ("CICLO_EM_EXECUCAO", "C13"): 450}
CEN_REGRA1["R_c3_aditivo_bases_nao_comparaveis"] = (
    *(lambda x: (x[0], x[1], {**x[2], **_ADT_C2}))(eq(3, 115150, (1, 2, 3), G19=6050)),
    O, 127855, "OK", "BASES NÃO COMPARÁVEIS", 1210)
# Preço comprovado de C2 a 122,00 (e não 121,00): C3 = 134,20. VTA: 108.000 + 650 x 12 = 115.800 e, em C3,
# + 500 x 12,20 = 121.900. Reconstrução: 200 x 100 + 150 x 110 + 150 x 122 + 500 x 134,20 = 121.900.
_COM_BQ = {("itens_Remanesc", "BQ2"): 122}
CEN_REGRA1["R_c3_preco_comprovado"] = (
    *(lambda x: (x[0], x[1], {**x[2], **_COM_BQ}))(eq(3, 115800, (1, 2, 3))), O, 121900, "OK", "CONFERIDO", 1220)
# Dedução de R$ 200,00 em C3: pago 12.200 - 200 = 12.000 e retroativo de 10% = 1.200.
CEN_REGRA1["R_c3_preco_comprovado_com_deducao"] = (
    *(lambda x: (x[0], x[1], {**x[2], **_COM_BQ, ("itens_Consumidos", "Z5"): "Dedução definitiva",
                              ("itens_Consumidos", "AA5"): 200}))(eq(3, 115800, (1, 2, 3))),
    O, 121900, "OK", "CONFERIDO", 1200)
# Totais auxiliares: H, J, L (C1 a C3) e P (total); Y5 (base do valor pago em C3); D33 (saldo de 400 un.).
AUXILIARES = {"R_c3_historico_completo": (16500, 18150, 13310, 67960, 12100, 53240),
              "R_c3_preco_comprovado": (16500, 18300, 13420, 68220, 12200, 53680)}
# RESULTADOS_DETALHE C16:C20 e C22: consumo aos preços de cada ciclo (Itens) ou pago + retroativo.
DETALHE = {
    "R_c3_historico_completo": (20000, 16500, 18150, 13310, "", 67960),
    "R_c3_preco_comprovado": (20000, 16500, 18300, 13420, "", 68220),
    # Preclusos: C2 e C3 seguem a R$ 105,00, sem reajuste próprio.
    "P_c4_historico_completo": (20000, 15750, 15750, 21000, 10920, 83420),
    "FIN_c3c4": ("", "", "", 2882.88, 816.58, 3699.46),
}
# Efeito de C3 em abril: das 100 un. de C3, 40 foram consumidas antes dele. VTA: 115.150 + 460 x 12,10 = 120.716;
# retroativo só de 60 un. = 726; consumo = 60 x 133,10 + 40 x 121 = 12.826.
_EFEITO_PARCIAL = {("parametros", "H5"): D(2026, 4, 1), ("itens_Consumidos", "AS2"): 40, ("itens_Remanesc", "BJ2"): 460}
CEN_REGRA1["R_c3_efeito_parcial"] = (
    *(lambda x: (x[0], x[1], {**x[2], **_EFEITO_PARCIAL}))(eq(3, 115150, (3,), {})),
    O, 120716, "OK", "CONFERÊNCIA INDISPONÍVEL", 726)
# Efeito depois do corte: VTA indisponível, sem retroativo, e consumo ao preço de C2 (100 x 121).
CEN_REGRA1.update({
    # PD-5: 121.200 já contém o impacto de C3 (6.050). A escolha em B18 não o torna oficial em dobro.
    "R_c3_vta_ja_contem_c3": (*eq(3, 121200, (1, 2, 3), G11="Não", B18=opcao(MANTER, 121200, 6050, 127250)),
                              PR, 127250, "DUPLICIDADE", None, 1210),
    "R_c3_vta_ja_contem_c3_sem_historico": (*eq(3, 121200, (1, 2, 3), {}, G11="Não"),
                                            PR, 127250, "DUPLICIDADE", "CONFERÊNCIA INDISPONÍVEL", 1210),
    # C3 e C4 em apuração e só C3 já incluído: 121.200 + 10.043.
    "R_c3c4_vta_ja_contem_c3": (*(lambda x: (x[0], x[1], {**x[2], **_CONJ, ("CONTROLE", "G11"): "Sim",
        ("CONTROLE", "B18"): opcao(MANTER, 121200, 6050, 131243)}))(eq(4, 121200, (1, 2, 3, 4))),
        PR, 131243, "DUPLICIDADE", None, 2 * 1210 + 2541),
})
CEN_REGRA1["R_c3_efeito_apos_o_corte"] = (
    *(lambda x: (x[0], x[1], {**x[2], ("parametros", "H5"): D(2027, 2, 1)}))(eq(3, 115150, (3,), {})),
    IN, None, "INDISPONIVEL", None, 0)
DETALHE["R_c3_efeito_apos_o_corte"] = ("", "", "", 12100, "", 12100)
# Com preço comprovado de R$ 122,00 em C2: 115.800 + 460 x 12,20 = 121.412 e 60 x 12,20 = 732.
CEN_REGRA1["R_c3_efeito_parcial_preco_comprovado"] = (
    *(lambda x: (x[0], x[1], {**x[2], **_EFEITO_PARCIAL, **_COM_BQ}))(eq(3, 115800, (3,), {})),
    O, 121412, "OK", "CONFERÊNCIA INDISPONÍVEL", 732)
DETALHE["R_c3_efeito_parcial"] = ("", "", "", 12826, "", 12826)
DETALHE["R_c3_efeito_parcial_preco_comprovado"] = ("", "", "", 12932, "", 12932)
# Mesmo aditivo sem valor em G19: a dúvida é do cálculo principal, e o VTA não é oficial.
CEN_REGRA1["R_c3_aditivo_pendente_no_calculo"] = (
    *(lambda x: (x[0], x[1], {**x[2], **_ADT_C2}))(eq(3, 115150, (1, 2, 3), G19=0)),
    PR, 121805, "ADITIVO_PENDENTE", None, 1210)
RETRO.update({k: v[7] for k, v in CEN_REGRA1.items()})
# Mesma apuração de F_c3c4_conjunto na reconstrução histórica: o retroativo é o mesmo (C4: 762,30 x 7,12%).
HIST = (4, 13476, {**P(A5="Sim"), **C(G15="C2", G17="Reconstrução histórica"), **ab(3), **cons(3)})


def _dados(n):
    pct = {1: .10, 2: .05, 3: .04, 4: .03}
    return dict(origem="Sintético", indice="IST", data_base_original="01/01/2023", data_corte=D(2023 + n, 12, 31).date(),
                contexto_contratual_anterior={"ultimo_ciclo_concedido": f"C{n - 1}"} if n > 1 else {},
                ciclos=[dict(ciclo=f"C{k}", data_inicio=D(2023 + k, 1, 1).date(), data_fim=D(2023 + k, 12, 31).date(),
                             data_pedido=D(2023 + k, 1, 1).date(), financeiro_inicio=D(2023 + k, 1, 1).date(),
                             data_abertura_fisica_exata=D(2023 + k, 1, 1).date(), percentual_aplicado=pct[k],
                             ciclo_ja_concedido=k != n, objeto_analise_atual=k == n, situacao="TEMPESTIVO")
                        for k in range(1, n + 1)])


# ------------------------------------------------------------------ Excel e Python
def _calcular(app, origem, destino, casos):
    """Todo proxy COM vive só aqui; ao retornar, o Excel pode encerrar."""
    from tests._excel_com import com_abrir, com_metodo
    import sys
    lidos = {}
    base_calculada = destino / "base_recalculada.xlsx"
    pasta = com_abrir(app, origem)
    com_metodo(app, "CalculateFullRebuild")
    app.Calculation = -4135
    pasta.SaveCopyAs(str(base_calculada.resolve()))
    com_metodo(pasta, "Close", False)
    for nome, (n, g8, alteracoes, *_) in casos.items():
        # Mesma instância privada; cada cenário parte do arquivo original fechado sem salvar.
        sys.audit("cl8us.homologacao.antes_cenario", nome)
        pasta = com_abrir(app, base_calculada)
        for (aba, cel), v in {**base(n, g8), **alteracoes}.items():
            w = pasta.Worksheets(aba)
            if w.ProtectContents and w.Range(cel).Locked:
                assert (aba, cel) == ("CONTROLE", "B2"), f"{aba}!{cel} deveria ser editável"
                w.Unprotect()
            w.Range(cel).Value2 = (v - D(1899, 12, 30)).days if isinstance(v, D) else v
        com_metodo(app, "Calculate")
        lidos[nome] = tuple(pasta.Worksheets(aba).Range(cel).Value2 for aba, cel in (
            ("RESULTADOS", "B8"), ("RESULTADOS", "B9"), ("MEMORIA_RESULTADOS", "CN26"), ("RESULTADOS_DETALHE", "D22"),
            ("RESULTADOS", "G6"), ("MEMORIA_RESULTADOS", "CN51"),
            *(("itens_Consumidos", x) for x in ("H2", "J2", "L2", "P2", "Y5")), ("MEMORIA_RESULTADOS", "D33"),
            *(("RESULTADOS_DETALHE", x) for x in ("C16", "C17", "C18", "C19", "C20", "C22"))))
        copia = (destino / f"{nome}.xlsx").resolve()
        pasta.SaveCopyAs(str(copia))
        sys.audit("cl8us.homologacao.planilha_salva", str(copia))
        com_metodo(pasta, "Close", False)
    return lidos


@nativo
@pytest.mark.parametrize("n,parte", [(2, 0), (3, 0), (3, 1), (3, 2), (4, 0), (3, "metodos"), (4, "metodos"), (3, "regra1"), (4, "regra1")])
def test_excel_e_python_coincidem(tmp_path, n, parte):
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _seguranca_documental import rotulo_situacao_vta, situacao_vta, vta_para_exibicao
    from tests._excel_com import excel_privado

    fonte = {"metodos": CEN_METODOS, "regra1": CEN_REGRA1}.get(parte, CEN)
    # Mantém a ordem histórica da parametrização e os mesmos grupos de cenários.
    do_ciclo = sorted((k for k, v in fonte.items() if v[0] == n), key=lambda k: ("CONTROLE", "B1") in fonte[k][2])
    casos = {k: fonte[k] for k in (do_ciclo[parte::3] if n == 3 and isinstance(parte, int) else do_ciclo)}
    falhas, lidos, por_data = [], {}, {}
    for nome, caso in casos.items():
        por_data.setdefault(caso[2].get(("parametros", "H5")), {})[nome] = caso
    # A data do efeito vem da geração: alterá-la só na planilha é divergência, e não informação.
    for k, (efeito, grupo) in enumerate(por_data.items()):
        dados, pasta = _dados(n), tmp_path / f"efeito_{k}"
        if efeito:
            dados["ciclos"][2]["financeiro_inicio"] = efeito.date()
        pasta.mkdir()
        origem = pasta / "base.xlsx"
        origem.write_bytes(gerar_coleta_oficial_preenchida(dados))
        with excel_privado() as sessao:
            lidos.update(_calcular(sessao.app, origem, tmp_path, grupo))
    for nome, (_, _, _, rotulo, valor, situacao, *conferencia) in casos.items():
        b8, b9, cn26, retro, painel, cruzada, *auxiliares = lidos[nome]
        r, _ = processar_coleta_oficial_runtime((tmp_path / f"{nome}.xlsx").read_bytes())
        py = vta_para_exibicao(r)
        ok = (b8 == rotulo == rotulo_situacao_vta(r) and cn26 == situacao
              and (b9 == "—" and py is None if valor is None else abs(b9 - valor) < .005 and abs(py - valor) < .005)
              and situacao_vta(r)["formaliza"] is (rotulo == O) and (painel == "VALIDADO") is (rotulo == O)
              and (not conferencia or conferencia[0] is None or cruzada == conferencia[0] == r["previa_vta_formalizado"]["conferencia_cruzada"]["estado"])
              and (nome not in AUXILIARES or tuple(auxiliares[:6]) == AUXILIARES[nome])
              and (nome not in DETALHE or [x or "" for x in auxiliares[6:]] == pytest.approx(list(DETALHE[nome])))
              and (nome not in RETRO or abs(retro - RETRO[nome]) < .006))
        if not ok:
            falhas.append((nome, b8, b9, cn26, retro, painel, rotulo_situacao_vta(r), py))
    assert not falhas


# ------------------------------------------------------------------ estrutura da Coleta
@pytest.fixture(scope="module")
def coleta():
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    return load_workbook(io.BytesIO(gerar_coleta_oficial_preenchida(_dados(3))))


def _dv(ws, cel):
    return next(d for d in ws.data_validations.dataValidation if cel in d.sqref)


def test_entradas_novas_sao_opcionais_editaveis_e_vazias(coleta):
    c, ir, a = coleta["CONTROLE"], coleta["itens_Remanesc"], coleta["aditivos"]
    assert _dv(c, "G15").formula1 == '"Nenhum,C1,C2,C3,C4"' and _dv(c, "G11").formula1 == '"Sim,Não,Não sei"'
    assert "opcional" in ir["BQ1"].value and "opcional" in a["Q1"].value
    for ws, cel in ((c, "G11"), (c, "G15"), (c, "B18"), (ir, "BQ2"), (ir, "BQ200"), (a, "Q2")):
        assert ws[cel].value is None and not ws[cel].protection.locked, cel


def test_ciclo_da_calculadora_so_orienta_g15(coleta):
    c = coleta["CONTROLE"]
    assert "Na Calculadora foi informado C2" in _dv(c, "G15").prompt and len(_dv(c, "G15").prompt) <= 255
    assert c["G15"].value is None  # inferência nunca vira resposta


def test_retroativo_de_itens_parte_do_ultimo_preco_formalizado(coleta):
    assert coleta["itens_Consumidos"]["AD6"].value.startswith(
        '=IF(AND(ISNUMBER(parametros!$D15),ISNUMBER(parametros!$E15)),parametros!$E15')
    assert "parametros!$D15" not in coleta["MEMORIA_RESULTADOS"]["D14"].value


def test_painel_nao_diz_validado_com_ressalva_e_alerta_mede_o_impacto(coleta):
    assert coleta["RESULTADOS_DETALHE"]["B3"].value.count('"VALIDADO","CONFERIR")') == 1
    # A redução deduzida não diminui o valor em risco de duplicidade (PD-5).
    assert "+N($CN$21)-" in coleta["MEMORIA_RESULTADOS"]["CH22"].value


# ------------------------------------------------------------------ retroativo em Python
def test_fator_da_apuracao_nao_repete_reajuste_formalizado():
    from _objeto_processo_reajuste import _fator_da_apuracao as f
    def ciclos(*sim):
        return {f"C{k}": dict(percentual_reajuste=p, computar_nesta_apuracao="Sim" if k in sim else "Nao")
                for k, p in ((1, .10), (2, .05), (3, .04), (4, .03))}
    assert f("C3", ciclos(3)) == 1.04
    assert f("C4", ciclos(3, 4)) == round(1.04 * 1.03, 12)
    assert f("C2", ciclos(3)) == 1.0
    assert f("C3", {}) is None


# ------------------------------------------------------------------ documentos
def _doc(**ajuste):
    base_ = dict(estado="APLICADO", aplicado=True, mantido=False, metodologia=APLICAR, quantificado=True, ciclos=["C1", "C2"], recomposto=13476.0,
                 diferenca=384.0, valor_deduzido=384.0, sobre_valor_integral=True, motivo="")
    return {"vta": 13696.0, "continuidade_vta": {"ajuste": {**base_, **ajuste}, "base": 13860.0, "ciclos": ["C3"], "impacto": 220.0,
                                                 "movimentos": 0.0, "valor": 13696.0}}


def test_termo_traz_os_subitens_so_com_ajuste_validado():
    from _templates_documentos import _paragrafos_ajuste_termo as f
    t = f(_doc())
    assert len(t) == 3 and "(C0)" in t[0] and "redução de R$ 384,00" in t[1] and "autoriz" not in " ".join(t)
    assert t[2] == ("Em razão da redução mencionada no item anterior e do reajuste referente ao terceiro ciclo contratual "
                    "(C3), o valor total atualizado do contrato passa de R$ 13.860,00 para R$ 13.696,00.")
    assert "indevido" not in " ".join(t) and "arredondamento" not in " ".join(t)
    assert f(_doc(aplicado=False, estado="PROPOSTO")) == [] and f(_doc(aplicado=False, mantido=True, estado="MANTIDO")) == []
    assert f({**_doc(), "vta": None}) == [] and f({"vta": 1.0}) == []


def test_termo_nao_afirma_causa_nem_c0_sem_comprovacao_e_flexiona_o_plural():
    from _templates_documentos import _paragrafos_ajuste_termo as f
    assert "C0" not in f(_doc(ciclos=["C2"]))[0]
    sem_causa = f(_doc(sobre_valor_integral=False))
    assert "metodologia anterior" not in " ".join(sem_causa)
    d = _doc()
    d["continuidade_vta"].update(ciclos=["C3", "C4"], movimentos=600.5)
    assert ("anterior, dos reajustes referentes ao terceiro ciclo contratual (C3) e ao quarto ciclo contratual (C4) e das "
            "alterações contratuais") in f(d)[2]


@pytest.mark.parametrize("ajuste,presentes,ausentes", [
    ({}, ("(metodologia adotada)", APLICAR, "13.696,00", "Diferença metodológica demonstrada", "não caracteriza pagamento indevido", "tramitação"), ("PENDÊNCIA", "utoriza")),
    (dict(estado="MANTIDO", aplicado=False, mantido=True, metodologia=MANTER, valor_deduzido=0.0), (MANTER, "384,00", "tramitação"), ("PENDÊNCIA", "utoriza")),
    (dict(estado="PROPOSTO", aplicado=False, metodologia="", valor_deduzido=0.0, motivo="Falta escolher."), ("preliminar", "Falta escolher."),
     ("(metodologia adotada)", "utoriza")),
    (dict(estado="INSUFICIENTE", aplicado=False, metodologia="", quantificado=False, motivo="Faltam dados."), ("Faltam dados.",),
     ("Quadro 2-A", "EFEITOS FINANCEIROS")),
    (dict(sobre_valor_integral=False), ("não está comprovada",), ("aplicou o percentual acumulado",)),
])
def test_saneador_secao_condicional(ajuste, presentes, ausentes):
    from docx import Document
    from _templates_documentos import _ds_ajuste_historico
    doc = Document()
    _ds_ajuste_historico(doc, _doc(**ajuste))
    texto = " ".join(p.text for p in doc.paragraphs) + " ".join(
        c.text for t in doc.tables for linha in t.rows for c in linha.cells)
    assert all(x in texto for x in presentes) and not any(x in texto for x in ausentes)


def test_saneador_sem_ajuste_nao_ganha_secao():
    from docx import Document
    from _templates_documentos import _ds_ajuste_historico
    doc = Document()
    antes = len(doc.element.body)
    for dados in ({}, {"continuidade_vta": {}}, _doc(estado="ARREDONDAMENTO")):
        _ds_ajuste_historico(doc, dados)
    assert len(doc.element.body) == antes


# ------------------------------------------------------------------ retroativo e leiaute (homologação)
def _texto_do_quadro2(dados):
    from docx import Document
    from _templates_documentos import _ds_secao3_resultado
    doc = Document()
    _ds_secao3_resultado(doc, dados, {})
    return {linha.cells[0].text: linha.cells[1].text for t in doc.tables for linha in t.rows}


def test_saneador_de_itens_usa_o_retroativo_do_termo_sem_dizer_que_e_devido():
    rotulo = "Retroativo apurado sobre o consumo declarado"
    q = _texto_do_quadro2({"metodo": "d", "retroativo_consumidos": 1210.0, "vta": 121200.0})
    assert q[rotulo] == "R$ 1.210,00" and "Retroativo a pagar" not in q
    # Valor pago não é presumido a partir do consumo; zero apurado é zero, e ausência continua ausência.
    assert q["Valor pago no período analisado"].startswith("[PREENCHER")
    assert _texto_do_quadro2({"metodo": "d", "retroativo_consumidos": 0.0})[rotulo] == "R$ 0,00"
    for dados in ({"metodo": "d", "retroativo_consumidos": None},
                  {"metodo": "d", "retroativo_consumidos": 1210.0, "_modo_branco": True}):
        assert _texto_do_quadro2(dados)["Retroativo a pagar"].startswith("[PREENCHER")
    # Financeiro continua com a própria fonte e o próprio rótulo.
    fin = _texto_do_quadro2({"metodo": "principal", "financeiro": {"delta_total_financeiro": 84.08},
                             "retroativo_consumidos": 1210.0})
    assert fin["Retroativo a pagar"] == "R$ 84,08" and rotulo not in fin


def test_retroativo_e_consumo_atualizado_respeitam_o_inicio_do_efeito(coleta):
    m, d = coleta["MEMORIA_RESULTADOS"], coleta["RESULTADOS_DETALHE"]
    for j, antes in enumerate(("AQ", "AR", "AS", "AT"), 1):
        assert m[f"CN{69 + j}"].value.count(f"itens_Consumidos!${antes}$2:${antes}$200") == 1
        assert f"SUMPRODUCT(itens_Consumidos!${antes}$2:${antes}$200,itens_Consumidos!$C$2:$C$200)" in m[f"D{10 + j}"].value
    for r in range(16, 21):  # Financeiro e PCs mantêm base + diferença
        assert d[f"C{r}"].value.startswith('=IF($B$5="Itens",')
        assert d[f"C{r}"].value.endswith(f'IF(OR(B{r}="",D{r}=""),"",ROUND(B{r}+D{r},2)))')


def test_leitura_do_consumo_anterior_ao_efeito_soma_item_repetido():
    from openpyxl import Workbook
    from _continuidade_1244 import _antes_do_efeito, antes_do_efeito, consumo_ao_vu_formalizado
    wb = Workbook()
    ic, m = wb.create_sheet("itens_Consumidos"), wb.create_sheet("MEMORIA_RESULTADOS")
    for r, (q, antes) in enumerate(((100, 40), (20, 5)), 2):  # mesmo item em duas linhas
        ic[f"A{r}"], ic[f"C{r}"], ic[f"K{r}"], ic[f"AS{r}"] = "I1", 100, q, antes
    assert _antes_do_efeito(wb) == {}
    m["CN72"] = 2
    lido = _antes_do_efeito(wb)["C3"]
    assert lido == {"qtd": {"I1": 45}, "base": 4500.0, "contradiz": False, "tudo": False}
    leitura = {"continuidade_1244": {"primeiro_ciclo": 3, "vu_formalizado": {"I1": 122}, "antes_do_efeito": {"C3": lido}},
               "itens_consumidos_v10": {"itens": [{"item": "I1", "consumos": {"C3": {"qtd": q}}} for q in (100, 20)]}}
    assert consumo_ao_vu_formalizado(leitura, "C3") == 120 * 122
    assert consumo_ao_vu_formalizado(leitura, "C3", so_com_efeito=True) == 75 * 122
    assert antes_do_efeito({}, "C3") == {}
    ic["AS3"] = 21  # mais que as 20 un. da linha
    assert _antes_do_efeito(wb)["C3"]["contradiz"] is True
    m["CN72"] = 3   # efeito posterior ao corte: todo o consumo
    assert _antes_do_efeito(wb)["C3"] == {"qtd": {"I1": 120}, "base": 12000.0, "contradiz": False, "tudo": True}


def test_leiaute_dos_documentos():
    from docx import Document
    from docx.oxml.ns import qn
    from docx.shared import Cm
    from _templates_documentos import _acabamento_de_leiaute, _adicionar_tabela
    doc = Document()
    doc.add_paragraph("Passa de R$ 13.860,00 para R$ 13.696,00.")
    tabela = _adicionar_tabela(doc, ["Ref.", "Descrição", "Valor"], [["A", "Último VTA", "R$ 13.860,00"]])
    seguinte = doc.add_paragraph("Texto após o quadro.")
    _acabamento_de_leiaute(doc)
    xml = [t.text for t in doc.element.body.iter(qn("w:t"))]
    assert "Passa de R$\u00a013.860,00 para R$\u00a013.696,00." in xml and "R$\u00a013.860,00" in xml
    ref, descricao, valor = (c.width for c in tabela.rows[1].cells)
    composicao = _adicionar_tabela(doc, ["Ref.", "Descrição", "Valor"], [["Total (A − B + C)", "VTA", "R$ 1,00"]])
    _acabamento_de_leiaute(doc)
    assert Cm(3) < composicao.rows[1].cells[0].width < Cm(4)
    assert ref < Cm(1.5) < valor < descricao and seguinte.paragraph_format.space_before.pt == 8


# ------------------------------------------------------------------ composição
def test_ajuste_autorizado_entra_uma_unica_vez_com_sinal_negativo():
    from _integracao_vta_incremental import montar_composicao_incremental as f
    previa = dict(modo_integrado=True, base=13860.0, ajuste=384.0, impacto=220.0, movimentos=0.0, valor=13696.0,
                  homologada=True)
    vta = dict(disponivel=True, fonte_vta="ultimo_formalizado", metodo="consumidos", decomposicao_historica_comprovada=False)
    linhas = f({}, previa, vta)["linhas"]
    assert [x["valor_atualizado"] for x in linhas] == [13860.0, -384.0, 220.0, 0.0]
    assert sum(x["valor_atualizado"] for x in linhas) == 13696.0
    assert len(f({}, {**previa, "ajuste": 0}, vta)["linhas"]) == 3


def test_quadro_antes_e_depois_da_autorizacao():
    """Resultados A e B com as mesmas parcelas; a escolha só muda qual deles é o adotado."""
    from _continuidade_1244 import demonstracao as f, titulos_da_demonstracao as titulos
    a = dict(recomposto=13476.0, diferenca=384.0, valor_deduzido=0.0, aplicado=False, mantido=False)
    b = {**a, "valor_deduzido": 384.0, "aplicado": True}
    k = dict(base=13860.0, impacto=220.0, movimentos=0.0)
    antes = f(a, valor=14080.0, oficial=False, **k)
    assert [x[1:3] for x in antes] == [(13860.0, 13860.0), (None, 384.0), (13860.0, 13476.0), (220.0, 220.0), (14080.0, 13696.0)]
    assert "preliminar" in antes[-1][0] and "oficial" not in [x[-1] for x in antes]
    depois = f(b, valor=13696.0, oficial=True, **k)
    assert depois[-1][1:] == (14080.0, 13696.0, "oficial") and depois[:-1] == antes[:-1]
    assert not any("adotada" in x for x in titulos(a)) and "adotada" in titulos(b)[2] and "adotada" not in titulos(b)[1]


def test_painel_segue_a_classificacao_do_vta(monkeypatch):
    import _seguranca_documental as s
    for situacao, esperado in ((s.VTA_OFICIAL, "VALIDADO"), (s.VTA_PRELIMINAR, "CONFERIR"),
                               (s.VTA_INDISPONIVEL, "BASE INSUFICIENTE")):
        monkeypatch.setattr(s, "situacao_vta", lambda r, x=situacao: {"situacao": x})
        assert s.status_do_painel({}, "VALIDADO") == esperado and s.status_do_painel({}, "REVISE") == "REVISE"


def test_terminologia_e_sinal_unico():
    import inspect
    import re
    import _continuidade_1244 as ct
    from _templates_documentos import _parcela_com_sinal, formatar_moeda
    import _conferencia_cruzada_1244 as cc
    textos = [x for _, f in (*ct.formulas_memoria().values(), *cc.formulas_memoria().values()) for x in str(f).split('"')[1::2]]
    textos += [*ct.MOTIVOS.values(), *ct.BOX.values(), ct.PERGUNTA]
    assert not [t for t in textos if re.search(r"\b[Aa]justes?\b", t)]
    assert not re.search(r"[Aa]juste (hist|valid|propo|autor|decorr)", inspect.getsource(ct))
    assert formatar_moeda(-384) == "−R$ 384,00" and formatar_moeda(-0.001) == "R$ 0,00"
    assert _parcela_com_sinal(ct._REDUCAO, -384.0) == (f"(−) {ct._REDUCAO}", 384.0)


def test_instrumento_quebra_e_painel_na_coleta(coleta):
    c, r = coleta["CONTROLE"], coleta["RESULTADOS"]
    assert "obrigatório ao usar o último VTA" in c["D9"].value and 'CONTROLE!$G$9<>""' in coleta["MEMORIA_RESULTADOS"]["AT2"].value
    assert [b.id for b in r.row_breaks.brk] == [14, 35] and r["B27"].value == "Soma das parcelas do VTA"
    assert '$CH$5<>"OFICIAL"' in r["G6"].value


# ------------------------------------------------------------------ conferência cruzada
def test_conferencia_cruzada_e_independente_e_nao_circular():
    """A reconstrução não lê o último VTA, o resultado principal nem a classificação."""
    import _conferencia_cruzada_1244 as cc
    from _conferencia_incremental_1243 import formula_conferencia
    f = cc.formulas_memoria()
    reconstrucao = f[46][1] + cc.formula_valor(2) + cc.formula_quantidade(2)
    # itens_Consumidos!$AT é a coluna do consumo anterior ao efeito, não o VTA de MEMORIA_RESULTADOS!AT2.
    assert "MEMORIA_RESULTADOS!" not in reconstrucao
    reconstrucao = reconstrucao.replace("itens_Consumidos!$AT$2:$AT$200", "")
    assert not [x for x in ("$G$8", "$AT$2", "$B$26", "VTA_FINAL", "$CH$", "$CN$15", "$CN$48") if x in reconstrucao]
    assert not [i for i, (_, x) in f.items() if i != 45 and ("$CH$" in x or "VTA_FINAL" in x)]
    assert "$CN$46" in formula_conferencia() and "$AT$3-" not in formula_conferencia()
    for estado in (cc.CONFERIDO, cc.INDISPONIVEL, cc.NAO_COMPARAVEL):
        assert cc.TEXTOS[estado] and cc.TITULO not in cc.TEXTOS[estado]


def test_painel_da_conferencia_e_escolha_da_metodologia(coleta):
    c, r = coleta["CONTROLE"], coleta["RESULTADOS"]
    assert _dv(c, "B18").formula1 == "$A$19:$B$19" and c["A19"].protection.locked and c["B19"].protection.locked
    assert "Metodologia adotada para a proposta de formalização" in c["A18"].value and c["A18"].value.startswith("=IF(OR(")
    assert r["B13"].value == "=MEMORIA_RESULTADOS!$CN$62"
    regras = [(str(cf.sqref), g) for cf in r.conditional_formatting if str(cf.sqref) in ("B13", "C13:G13") for g in cf.rules]
    # Amarelo para a divergência; laranja, só em B13, para a diferença metodológica preservada.
    assert sorted((a, g.dxf.fill.bgColor.rgb[-6:]) for a, g in regras) == [
        ("B13", "FCE4D6"), ("B13", "FFF2CC"), ("C13:G13", "FFF2CC")]
    assert not any(g.stopIfTrue for _, g in regras)


def test_escolha_so_vale_para_os_valores_em_que_foi_feita():
    from _continuidade_1244 import escolha_vigente as f
    assert K_APLICAR == ("Aplicar a adequação metodológica. VTA de R$ 13.696,00 (último VTA de R$ 13.860,00; "
                         "redução de R$ 384,00).")
    assert f(K_APLICAR, 13860, 384, 14080) == "APLICADO" and f(K_MANTER, 13860, 384, 14080) == "MANTIDO"
    # Separador decimal de outro idioma do Excel não muda a escolha; valor diferente, sim.
    assert f(K_APLICAR.translate(str.maketrans(",.", ".,")), 13860, 384, 14080) == "APLICADO"
    for base_, dif, vta in ((13900, 424, 14120), (13860, 384.01, 14080), (13860, 384, 14080.01), (13861, 384, 14081)):
        assert f(K_APLICAR, base_, dif, vta) == f(K_MANTER, base_, dif, vta) == ""
    assert f(APLICAR, 13860, 384, 14080) == f(None, 13860, 384, 14080) == f(384, 13860, 384, 14080) == ""


def test_diferenca_preservada_nao_e_apresentada_como_equivalencia():
    import _conferencia_cruzada_1244 as cc
    f = cc.formulas_memoria()[62][1]
    # O texto da diferença preservada vem antes da frase de equivalência.
    assert 0 < f.index(cc.COM_DIFERENCA) < f.index(cc.TEXTOS[cc.CONFERIDO][:60])
    assert '$CN$20="MANTIDO"' in f and '$CN$20="CONTRADICAO"' not in cc.formulas_memoria()[48][1]


def test_retroativo_reune_reajustes_devidos_e_impacto_separa_os_ciclos():
    from _reconciliacao_xls_python import _retro_itens_homologado as f
    ciclos = [dict(ciclo="C4", fator_acumulado=1.1 * 1.05 * 1.04 * 1.03,
                   retroativo={"consumidos": dict(evidencias=2, base_original=660.0)})]
    pct = {f"C{k}": dict(percentual_reajuste=p, computar_nesta_apuracao="Sim" if k > 2 else "Nao")
           for k, p in ((1, .10), (2, .05), (3, .04), (4, .03))}
    leitura = {"parametros_v10": {"por_ciclo": pct}}
    assert f(leitura, {}, ciclos) == {"C4": 23.78}  # Coleta antiga: regra com que foi gerada
    assert f({**leitura, "continuidade_1244": {"primeiro_ciclo": 3}}, {}, ciclos) == {"C4": 54.28}
    # Com dedução ou valor pago informado, vale o retroativo da memória: a base não é mais o consumo.
    com_deducao = {"ajustes_execucao_resumo": {"ciclos_ajustados": ["C4"]}}
    assert f({**leitura, "continuidade_1244": {"primeiro_ciclo": 3}}, com_deducao, ciclos) is None
    assert f(leitura, com_deducao, ciclos) == {"C4": 23.78}  # Coleta antiga: regra preservada


def test_ciclo_sem_reajuste_devido_so_zera_o_retroativo_no_metodo_itens(coleta):
    """Em Financeiro e PCs, D11:D14 com zero criaria diferença entre métodos em MEMORIA_RESULTADOS!F16."""
    for j in range(1, 5):
        formula = coleta["MEMORIA_RESULTADOS"][f"D{10 + j}"].value
        # 12.26: em Itens vale a memória da consolidação; a fórmula anterior segue para os outros métodos.
        assert formula.startswith(f'=IF($B$4="Itens",{"BCDE"[j - 1]}$314,IF(OR(AND(CONTROLE!$G$17="Último VTA formalizado",$B$4="Itens",parametros!$A${j + 2}="Sim",')
        assert f'$B$4="Itens",N(itens_Consumidos!$AD${j + 2})=1' in coleta["RESULTADOS_DETALHE"]["H14"].value


def test_totais_auxiliares_usam_o_preco_comprovado_so_a_partir_do_ultimo_formalizado():
    from _continuidade_1244 import consumo_ao_vu_formalizado as consumo, saldo_ao_vu_vigente as saldo
    itens = [dict(item="I1", consumos={"C1": dict(qtd=150), "C2": dict(qtd=150), "C3": dict(qtd=100)})]
    leitura = {"itens_consumidos_v10": {"itens": itens}, "continuidade_1244": {
        "primeiro_ciclo": 3, "vu_formalizado": {"I1": 122}, "vu_vigente": {"I1": 134.2}}}
    assert consumo(leitura, "C1") is None  # o preço de C2 não alcança C1
    assert float(consumo(leitura, "C2")) == 18300 and float(consumo(leitura, "C3")) == 12200
    assert saldo(leitura, [("I1", 400.0)]) == 53680 and saldo(leitura, [("I2", 1.0)]) is None
    assert consumo({}, "C3") is None and saldo({}, [("I1", 400.0)]) is None
