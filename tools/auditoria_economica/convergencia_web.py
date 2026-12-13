"""Convergência WEB (página Valor Global) × Excel × Python para planilhas recalculadas.

Uso: python tools/auditoria_economica/convergencia_web.py <saida.json> <gate_*.xlsx ...>
Os arquivos precisam estar recalculados (Excel nativo ou LibreOffice).

Para cada arquivo, a sessão do Streamlit é semeada exatamente como o botão
"Processar" de pages/03_Valor_Global.py (processar_coleta_oficial_runtime) e a
página é executada no runtime real (streamlit.testing.v1.AppTest). Regras:
  - VTA emitido no Excel (MEMORIA_RESULTADOS!B26): o mesmo valor, formatado em
    moeda brasileira, aparece na página e coincide com o Python;
  - VTA fechado: nenhuma linha "Valor Total Atualizado do Contrato" com valor
    monetário é exibida e o Python não emite VTA;
  - saldo: com VTA emitido, o saldo do Excel (MEMORIA_RESULTADOS!D35) aparece em
    moeda na página (composição do VTA). Exceção homologada (12.34, C4): na
    apresentação "VTA pela referência compatível", execução e saldo vêm
    consolidados na mesma referência e o saldo não é exibido em separado;
  - a página não pode lançar exceção.
Achados são listados por arquivo; a ferramenta não corrige nada.
"""
from __future__ import annotations

import json
import re
import sys
import warnings
from pathlib import Path

REPO = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO))
warnings.filterwarnings("ignore")

_VALOR_TOTAL = re.compile(r"Valor Total Atualizado do Contrato[^\n]*?\d{1,3}(?:\.\d{3})*,\d{2}")


def _moeda(v: float) -> str:
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _texto(at) -> str:
    partes = []
    for nome in ("markdown", "caption", "info", "warning", "error", "success", "text",
                 "header", "subheader", "title"):
        for e in getattr(at, nome, []):
            partes.append(str(getattr(e, "value", "") or getattr(e, "body", "") or ""))
    partes += [f"{m.label}: {m.value}" for m in at.metric]
    for d in list(at.dataframe) + list(getattr(at, "table", [])):
        try:
            partes.append(d.value.to_string())
        except Exception:  # noqa: BLE001 — elemento sem tabela legível
            pass
    return "\n".join(partes)


def avaliar(caminho: Path) -> dict:
    from openpyxl import load_workbook
    from streamlit.testing.v1 import AppTest
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime

    wb = load_workbook(caminho, read_only=True, data_only=True)
    b26 = wb["MEMORIA_RESULTADOS"]["B26"].value
    d35 = wb["MEMORIA_RESULTADOS"]["D35"].value
    wb.close()
    resultado, diagnostico = processar_coleta_oficial_runtime(caminho.read_bytes())
    resultado["assinatura_origem_xlsx"] = "convergencia-web"
    resultado["id_apuracao"] = "convergencia-web"
    at = AppTest.from_file(str(REPO / "pages" / "03_Valor_Global.py"), default_timeout=240)
    at.session_state["assinatura_processada_upload_docs"] = "convergencia-web"
    at.session_state["assinatura_upload_docs"] = "convergencia-web"
    at.session_state["resultado_valor_global"] = resultado
    at.session_state["diagnostico_coleta_v2"] = diagnostico
    at.run()
    texto = _texto(at)
    consolidado = any(m.label == "VTA pela referência compatível" for m in at.metric)
    vta_py = resultado.get("valor_atualizado_contrato")
    achados = []
    if at.exception:
        achados.append(f"exceção na página: {str(at.exception)[:200]}")
    if isinstance(b26, (int, float)):
        if vta_py is None or abs(float(vta_py) - float(b26)) > 0.005:
            achados.append(f"VTA Excel {b26} != Python {vta_py}")
        if _moeda(float(b26)) not in texto:
            achados.append(f"VTA {_moeda(float(b26))} ausente da página")
        if isinstance(d35, (int, float)) and not consolidado and _moeda(float(d35)) not in texto:
            achados.append(f"saldo D35 {_moeda(float(d35))} ausente da página")
    else:
        if vta_py is not None:
            achados.append(f"Excel fechado, Python emite {vta_py}")
        if _VALOR_TOTAL.search(texto):
            achados.append("página exibe Valor Total Atualizado com VTA fechado")
    return {"arquivo": caminho.name, "b26": b26, "py_vta": vta_py, "d35": d35,
            "saldo_exibido": (True if isinstance(d35, (int, float)) and _moeda(float(d35)) in texto
                              else "consolidado na referência compatível" if consolidado else False),
            "achados": achados}


if __name__ == "__main__":
    saida = Path(sys.argv[1])
    resultados = []
    for a in sys.argv[2:]:
        r = avaliar(Path(a))
        resultados.append(r)
        print(json.dumps(r, ensure_ascii=False, default=str), flush=True)
    saida.write_text(json.dumps(resultados, ensure_ascii=False, default=str, indent=1), encoding="utf-8")
    print("TOTAL", len(resultados), "COM_ACHADOS", sum(1 for r in resultados if r["achados"]))
