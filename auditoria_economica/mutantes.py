"""Mutation testing dirigido: cada mutante é um erro econômico plausível.
Uso: python3 mutantes.py <repo_copia> <arquivos de teste...>"""
import subprocess, sys, json, time
from pathlib import Path
MUTANTES = [
 ("M01 fechamento HALF_UP->HALF_EVEN", "_reajuste_utils.py",
  "    pontos = (_decimal_exato(percentual_decimal) * 100).quantize(\n        _QUANTUM_PERCENTUAL_OFICIAL, rounding=ROUND_HALF_UP\n    )",
  "    pontos = (_decimal_exato(percentual_decimal) * 100).quantize(\n        _QUANTUM_PERCENTUAL_OFICIAL, rounding='ROUND_HALF_EVEN'\n    )"),
 ("M02 fator acumulado = soma de percentuais", "_reajuste_utils.py",
  "        acumulado *= fator\n    return acumulado", "        acumulado += fator - 1\n    return acumulado"),
 ("M03 fator anterior inclui reajuste PRÓPRIO (sem limite do ciclo)", "_fator_anterior_preservado.py",
  "return fatores[max(1, min(_numero_ciclo(ciclo), max([0, *adquiridos]))) - 1]",
  "return fatores[max(1, max([0, *adquiridos])) - 1]"),
 ("M04 fator anterior volta a 1 (defeito da 12.32)", "_fator_anterior_preservado.py",
  "    if base is None:\n        return 1.0\n    d = _data(data_parcela)",
  "    return 1.0\n    d = _data(data_parcela)"),
 ("M05 Excel financeiro!E sem fator anterior (fórmula homologada antiga)", "_fator_anterior_preservado.py",
  "IF({anterior}=1,C{r},ROUND(C{r}*{anterior},2)))))')", "C{r})))')"),
 ("M06 Excel: limite do ciclo removido na expressão do fator anterior", "_fator_anterior_preservado.py",
  'return f"INDEX(parametros!$E$11:$E$15,MAX(1,MIN({limite},MAX({termos}))))"',
  'return f"INDEX(parametros!$E$11:$E$15,MAX(1,MAX({termos})))"'),
 ("M07 oráculo do repo: último VTA soma retroativo de novo", "tools/vta_referencia_economica.py",
  "    return dinheiro(base + sum(map(dinheiro, parcelas), Decimal(0))\n                    + dinheiro(movimentos))",
  "    return dinheiro(base + 2 * sum(map(dinheiro, parcelas), Decimal(0))\n                    + dinheiro(movimentos))"),
 ("M08 valor_com_fator_anterior sem arredondar a centavo", "_fator_anterior_preservado.py",
  "    return (Decimal(str(numero)) * Decimal(str(fator))).quantize(\n        Decimal(\".01\"), rounding=ROUND_HALF_UP)",
  "    return (Decimal(str(numero)) * Decimal(str(fator)))"),
]
def rodar(repo, testes):
    t = time.time()
    p = subprocess.run([sys.executable, "-m", "pytest", "-q", "-x", "-p", "no:cacheprovider", *testes],
                       cwd=repo, capture_output=True, text=True, timeout=1800)
    return p.returncode, p.stdout.strip().splitlines()[-1] if p.stdout.strip() else p.stderr[-200:], round(time.time() - t)
ALVO = {"M01":"P","M02":"P","M07":"V"}
ARQ = {"P":["tests/test_percentual_oficial_duas_casas.py"],"F":["tests/test_preclusao_fator_anterior_1214.py"],"V":["tests/test_vta_referencia_economica.py"]}
def main():
    repo = Path(sys.argv[1])
    res = []
    for nome, arq, antigo, novo in MUTANTES:
        f = repo / arq; orig = f.read_text()
        if orig.count(antigo) != 1:
            res.append(dict(mutante=nome, status="NAO_APLICADO")); print(nome, "NAO_APLICADO", flush=True); continue
        f.write_text(orig.replace(antigo, novo))
        try:
            rc, ult, seg = rodar(repo, ARQ[ALVO.get(nome[:3],"F")])
        finally:
            f.write_text(orig)
        st = "MORTO" if rc != 0 else "SOBREVIVEU"
        res.append(dict(mutante=nome, status=st, resumo=ult, segundos=seg)); print(nome, st, ult, seg, flush=True)
    json.dump(res, open("/home/user/audit/mutantes_resultado.json", "w"), ensure_ascii=False, indent=1)
main()
