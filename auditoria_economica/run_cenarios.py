import sys, json
from harness import *
from cenarios import CENARIOS, mundo, dados_calculadora, preencher
from _metodo_apuracao import ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS
ROT = (ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS)
nomes = sys.argv[1].split(",") if len(sys.argv) > 1 else list(CENARIOS)
casos = []
for nome in nomes:
    w = mundo(nome)
    for met in ROT:
        wb = coleta_base(dados_calculadora(w)); preencher(wb, w, met, ROT)
        arq = RUNS / f"{nome}_{met[:5]}.xlsx"; wb.save(arq); casos.append((arq, nome, met))
recalcular([a for a, *_ in casos])
out = []
for arq, nome, met in casos:
    r = ler(arq); r.update(cenario=nome, metodo=met); out.append(r)
    print(json.dumps(r, default=str, ensure_ascii=False))
json.dump(out, open(RUNS / f"cen_{'_'.join(n[:2] for n in nomes)}.json", "w"), default=str, ensure_ascii=False, indent=1)
