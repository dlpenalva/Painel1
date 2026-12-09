import sys, json
from harness import *
from cenarios import mundo, dados_calculadora, preencher
from _metodo_apuracao import ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS
ROT = (ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS)
def sem_abertura_c4(wb): wb["itens_Remanesc"].cell(2, 2*4+3).value = None
def sem_posicao(wb): wb["CICLO_EM_EXECUCAO"]["D5"] = None; wb["CICLO_EM_EXECUCAO"]["C13"] = None
def sem_ambos(wb): sem_abertura_c4(wb); sem_posicao(wb)
VAR = {"V1_sem_abertura_vigente": sem_abertura_c4, "V2_sem_posicao_atual": sem_posicao, "V3_sem_abertura_nem_posicao": sem_ambos}
casos = []
w = mundo("S1_c4_vu_quebrado_negativo")
for nome, fn in VAR.items():
    for met in ROT[:2]:
        wb = coleta_base(dados_calculadora(w)); preencher(wb, w, met, ROT); fn(wb)
        arq = RUNS / f"{nome}_{met[:5]}.xlsx"; wb.save(arq); casos.append((arq, nome, met))
recalcular([a for a, *_ in casos])
for arq, nome, met in casos:
    r = ler(arq); r.update(cenario=nome, metodo=met)
    print(json.dumps(r, default=str, ensure_ascii=False))
