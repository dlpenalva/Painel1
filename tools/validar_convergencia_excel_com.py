"""Convergência Excel nativo × Python × documentos sobre os 40 gate_*.xlsx do oráculo.

Mesmas asserções do passo "Convergência documental" de
.github/workflows/gate-economico-cl8us.yml, só que sobre arquivos recalculados no
Excel nativo (RUN_AUDITORIA_EXCEL=1). Uso: AUD_TMP=<dir> python tools/validar_convergencia_excel_com.py <saida.json>
Sai com código 1 em qualquer divergência.
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "tools" / "auditoria_economica"))


def main() -> int:
    from convergencia import avaliar

    saida_json = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("convergencia-economica.json")
    caminhos = sorted((Path(os.environ["AUD_TMP"]) / "runs").glob("gate_*.xlsx"))
    saida = [avaliar(p) for p in caminhos]
    saida_json.write_text(json.dumps(saida, default=str, ensure_ascii=False, indent=2), encoding="utf-8")
    inesperados = [(s["arquivo"], a) for s in saida for a in s["achados"]]
    erros_docs = [(s["arquivo"], e) for s in saida for e in s["erros_docs"]]
    a3n = [s for s in saida if s["arquivo"].startswith("gate_A3N_")]
    problemas = []
    if len(caminhos) != 40:
        problemas.append(f"esperados 40 gate_*.xlsx, encontrados {len(caminhos)}")
    if inesperados:
        problemas.append(f"achados: {inesperados}")
    if erros_docs:
        problemas.append(f"erros_docs: {erros_docs}")
    if not (len(a3n) == 3 and all(s["python"]["a3n"] for s in a3n)):
        problemas.append(f"A3N: esperados 3 casos bloqueados, obtidos {len(a3n)}")
    print(f"convergencia: arquivos={len(caminhos)} achados={len(inesperados)} "
          f"erros_docs={len(erros_docs)} a3n={len(a3n)}")
    for p in problemas:
        print("FALHA:", p)
    return 1 if problemas else 0


if __name__ == "__main__":
    raise SystemExit(main())
