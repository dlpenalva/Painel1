"""Reexecuta a base sintética do próprio repositório (equivalência C1/C4) no modo
HISTÓRICO e no INCREMENTAL, nos três métodos — saída bruta para confronto."""
import sys, json
from harness import *
sys.path.insert(0, str(REPO / "tests"))
from test_vta_equivalencia_excel_real import _dados, _preencher
from _metodo_apuracao import ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS
from _previa_vta_formalizado import HISTORICO, MODO
casos = []
for n in [int(x) for x in sys.argv[1].split(",")]:
    for met in (ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS):
        for consumo in (0, 300, 900):
            for modo in (HISTORICO, MODO):
                wb = coleta_base(_dados(n)); _preencher(wb, n, met, consumo); wb["CONTROLE"]["G17"] = modo
                nome = RUNS / f"eq_n{n}_{met[:5]}_{consumo}_{'H' if modo==HISTORICO else 'U'}.xlsx"
                wb.save(nome); casos.append((nome, dict(n=n, metodo=met, consumo=consumo, modo=modo)))
recalcular([c for c, _ in casos])
res = []
for c, meta in casos:
    r = ler(c); r.update(meta); res.append(r)
    print(json.dumps({k: r.get(k) for k in ["n","metodo","consumo","modo","MEMORIA_RESULTADOS!B26","MEMORIA_RESULTADOS!B23","MEMORIA_RESULTADOS!D35","MEMORIA_RESULTADOS!T49","RESULTADOS!C9","RESULTADOS!F9","py.vta","py.retro","py.erro","py.status"]}, default=str, ensure_ascii=False))
json.dump(res, open(RUNS / f"eq_{sys.argv[1].replace(',','_')}.json", "w"), default=str, ensure_ascii=False, indent=1)
