"""Prova diferencial da Coleta 12.24: desfaz, em cópia ou em texto, SOMENTE o que
a 12.43 mudou, para que as provas homologadas anteriores continuem íntegras."""
from __future__ import annotations

import re


def sem_precisao(formula):
    """Neutraliza casas de quantidade e folga física (2/4 -> 10; 0.005 -> 0.0000001).

    Aplicar nos DOIS lados. Os valores exatos são provados em
    ``test_precisao_alertas_1243.py``."""
    if not isinstance(formula, str):
        return formula
    return re.sub(r"(?<![\d.])0\.(?:005|0000001)(?!\d)", "TOL", re.sub(r",(?:2|4|10)\)", ",N)", formula))


def controle_1242(formula):
    """CONTROLE!G29/G30 (12.24) -> G28/G29 (12.23)."""
    if not isinstance(formula, str):
        return formula
    return re.sub(r"(CONTROLE!\$G\$)(29|30)(?!\d)", lambda m: m[1] + str(int(m[2]) - 1), formula)


def sem_envoltorio(formula, prefixo, sufixo=")"):
    """Retira o IF externo acrescentado pela 12.43, exigindo o texto exato."""
    assert formula.startswith(prefixo) and formula.endswith(sufixo), formula[:200]
    return "=" + formula[len(prefixo):len(formula) - len(sufixo)]


def desfazer_ciclo(ws):
    """CICLO_EM_EXECUCAO: A9:G10 em um bloco, sem texto A10, quantidades a 2 casas."""
    ws.unmerge_cells("A9:G9")
    ws.unmerge_cells("A10:G10")
    ws["A10"] = None
    ws.merge_cells("A9:G10")
    ws["A8"] = ws["A8"].value.replace("Data da posição física", "Data da posicao fisica")

    for linha in range(13, 212):
        for col in (2, 3, 4, 9, 10, 11, 13, 16):
            v = ws.cell(linha, col).value
            if isinstance(v, str) and v.startswith("="):
                if col == 11:
                    v = v.replace(f"IF(C{linha}>ROUND(B{linha}+I{linha},10),", f"IF(C{linha}>B{linha}+I{linha},")
                ws.cell(linha, col).value = v.replace(",10)", ",2)").replace("0.0000001", "0.005")
    for dv in ws.data_validations.dataValidation:
        if str(dv.sqref) == "C13:C211":
            dv.formula1 = dv.formula1.replace(",10)", ",2)")
    return ws
