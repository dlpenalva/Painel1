"""Convergência WEB 12.36: associação semântica campo × célula e diferencial produção × candidata.

Sem Streamlit: exercita a lógica sobre mapas sintéticos da página (rótulo → valor).
"""
from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools" / "auditoria_economica"))

import convergencia_web as cw  # noqa: E402

COLS = "tabela|Parcela|Ciclo ou marco|Base|Fator|Valor atualizado|Origem"


def _excel(**kw):
    x = {"B26": 10858.35, "D35": 4500.0, "B9": 10858.35, "C9": 358.11, "F9": 4500.0, "C17": 6358.35,
         "E6": "IST", "F6": 0.12476, "B16": 358.11, "metodo": "PCs", "computa": ["C1", "C2", "C3", "C4"],
         "fator": {"C0": 1, "C1": 1.05, "C2": 1.05, "C3": 1.0815, "C4": 1.12476}}
    x.update(kw)
    return x


def _campos(vta="R$ 10.858,35", retro="R$ 358,11", linhas=None, percentual="12,48%"):
    linhas = linhas if linhas is not None else [
        ["C0 executado (PC)", "C0", "R$ 1.200,00", "1", "R$ 1.200,00", "pc"],
        ["C1 executado atualizado (PC)", "C1", "R$ 1.200,00", "1,05", "R$ 1.260,00", "pc"],
        ["C2 executado atualizado (PC)", "C2", "R$ 1.200,00", "1,05", "R$ 1.260,00", "pc"],
        ["C3 executado atualizado (PC)", "C3", "R$ 1.200,00", "1,0815", "R$ 1.288,35", "pc"],
        ["C4 executado", "C4", "R$ 1.350,00", "1,12476", "R$ 1.350,00", "pc"],
        ["Saldo remanescente atualizado no corte", "C4", "R$ 4.000,00", "1,125", "R$ 4.500,00", "saldo"]]
    return {f"cartao|{cw.ROT_VTA}": [vta], f"cartao|{cw.ROT_RETRO}": [retro],
            f"metrica|{cw.ROT_RETRO}": [retro], "metrica|Percentual acumulado": [percentual],
            "metrica|Índice": ["IST"], "metrica|Ciclos analisados": ["C1, C2, C3, C4"], COLS: [linhas]}


def _sem(campos, x, emitido=True, consolidado=False, texto="R$ 4.500,00"):
    anteriores: list[str] = []
    return cw._semantica(campos, x, emitido, consolidado, texto, anteriores, cw.ROT_VTA), anteriores


def test_campos_associados_pelo_rotulo_convergem():
    assert _sem(_campos(), _excel()) == ([], [])


def test_vta_em_outro_campo_nao_basta():
    achados, _ = _sem(_campos(vta="R$ 10.858,34"), _excel(), texto="R$ 10.858,35 R$ 4.500,00")
    assert any("cartão VTA" in a for a in achados)


def test_vta_fechado_nao_pode_ter_valor_no_cartao():
    achados, _ = _sem(_campos(), _excel(B26=None), emitido=False)
    assert any("VTA fechado" in a for a in achados)


def test_parcelas_compensadas_sao_achado_mesmo_com_total_igual():
    linhas = _campos()[COLS][0]
    linhas[1][4], linhas[2][4] = "R$ 1.300,00", "R$ 1.220,00"  # +40 / −40: total e Σ execução iguais
    linhas[3][3] = "1,09"                                       # fator de C3 errado
    achados, _ = _sem(_campos(linhas=linhas), _excel())
    assert any("fator C3" in a for a in achados)
    linhas = _campos()[COLS][0]
    linhas[4][4], linhas[5][4] = "R$ 1.400,00", "R$ 4.450,00"   # execução ↔ saldo trocados
    achados, _ = _sem(_campos(linhas=linhas), _excel())
    assert any("C17" in a for a in achados) and any("D35" in a for a in achados)


def test_percentual_e_ciclos_conferidos_contra_o_excel():
    achados, _ = _sem(_campos(percentual="12,47%"), _excel())
    assert any("percentual acumulado" in a for a in achados)
    achados, _ = _sem(_campos(), _excel(computa=["C1", "C3", "C4"]))
    assert any("ciclos analisados" in a for a in achados)


def test_retroativo_itens_anterior_e_registrado_sem_mascarar_outro_valor():
    x = _excel(C9="—", metodo="Itens", B16=103.32)
    achados, anteriores = _sem(_campos(retro="R$ 103,32"), x)
    assert not [a for a in achados if "retroativo" in a] and len(anteriores) == 2
    achados, _ = _sem(_campos(retro="R$ 103,33"), x)
    assert any("retroativo" in a for a in achados)
    achados, _ = _sem(_campos(retro="R$ 103,32"), _excel(C9="—", metodo="PCs", B16=103.32))
    assert any("retroativo" in a for a in achados)


def _linha(arquivo, b26, **campos):
    return {"arquivo": arquivo, "b26": b26, "mapa": campos}


def test_diferencial_classifica_cada_diferenca():
    base = [_linha("a", 1.0, **{"metrica|Percentual acumulado": ["5,00%"]}),
            _linha("b", None, **{f"cartao|{cw.ROT_VTA}": ["—"], "metrica|Índice": ["IST"]}),
            _linha("c", 1.0, **{"metrica|Percentual acumulado": ["5,00%"]}),
            _linha("d", None, **{"metrica|Percentual acumulado": ["5,00%"]})]
    cand = [_linha("a", 1.0, **{"metrica|Percentual acumulado": ["5,00%"]}),
            _linha("b", 2.0, **{f"cartao|{cw.ROT_VTA}": ["R$ 2,00"], "metrica|Índice": ["IST"]}),
            _linha("c", 1.0, **{"metrica|Percentual acumulado": ["5,01%"]}),
            _linha("d", 2.0, **{"metrica|Percentual acumulado": ["5,01%"]})]
    classes = {r["arquivo"]: r["classe"] for r in cw.comparar(base, cand)}
    assert classes == {"a": "identico", "b": "liberado_vta", "c": "divergencia_nao_classificada",
                       "d": "divergencia_nao_classificada"}


def test_saldo_de_pcs_e_de_itens_tem_relacoes_proprias():
    linhas = _campos()[COLS][0]
    linhas[5] = ["C4 quantitativo restante atual (por item)", "C4", "R$ 4.500,00", "1,12476", "R$ 4.500,00", "pc"]
    assert _sem(_campos(linhas=linhas), _excel())[0] == []   # PCs: fator = índice
    linhas[5][0] = "C4 remanescente na abertura (por item)"   # PCs pela abertura
    assert _sem(_campos(linhas=linhas), _excel())[0] == []
    linhas[5][3] = "1,2"                                      # nem índice nem valor/base
    achados, _ = _sem(_campos(linhas=linhas), _excel())
    assert any(a.startswith("saldo C4 remanescente na abertura") for a in achados)


def test_retroativo_e6_bloqueado_e_anterior_registrado_e_restrito():
    x = _excel(B26=None, C9="—", BF9="BLOQUEADO")
    achados, anteriores = _sem(_campos(vta="—", retro="R$ 612,09"), x, emitido=False)
    assert not [a for a in achados if "retroativo" in a] and len(anteriores) == 2
    achados, _ = _sem(_campos(vta="—", retro="R$ 612,09"), _excel(B26=None, C9="—", BF9="OK"),
                      emitido=False)
    assert any("retroativo" in a for a in achados)


def test_mesmo_vta_so_formalizacao_tem_classe_propria():
    base = [_linha("a", 1.0, **{"cartao|Formalização": ["EM CONFERÊNCIA"]})]
    cand = [_linha("a", 1.0, **{"cartao|Formalização": ["AGUARDA CONFIRMAÇÃO"]})]
    assert cw.comparar(base, cand)[0]["classe"] == "so_formalizacao"


def test_financeiro_confere_parcelas_mesmo_na_apresentacao_consolidada():
    linhas = [["Executado apurado", "C4", "R$ 4.338,60", "1", "R$ 4.338,60", "financeiro"],
              ["Ajustes ainda devidos", "C4", "R$ 346,68", "1", "R$ 346,68", "retroativo"],
              ["Remanescente atualizado", "C4", "R$ 5.991,40", "1,119071", "R$ 6.704,80", "potencial_futuro"]]
    x = _excel(B26=11390.08, B9=11390.08, D35=6704.80, F9=6704.80, C17=4338.60, C18=346.68,
               fator={"C4": 1.1190617717760})
    campos = _campos(vta="R$ 11.390,08", retro="R$ 346,68", linhas=linhas)
    x["C9"], x["B16"] = 346.68, 346.68
    assert _sem(campos, x, consolidado=True, texto="")[0] == []
    linhas[0][4], linhas[1][4] = "R$ 4.300,00", "R$ 385,28"   # total igual, parcelas trocadas
    achados, _ = _sem(_campos(vta="R$ 11.390,08", retro="R$ 346,68", linhas=linhas), x,
                      consolidado=True, texto="")
    assert any("C17" in a for a in achados) and any("C18" in a for a in achados)


def test_saldo_sem_fator_numerico_nao_quebra_a_conferencia():
    linhas = _campos()[COLS][0]
    linhas[5][3] = "—"
    assert _sem(_campos(linhas=linhas), _excel())[0] == []


def test_parcela_potencial_adicional_de_pcs_e_conferida_contra_c18():
    """12.36 (RP-1): a linha POTENCIAL é parcela própria (= RESULTADOS!C18), não execução."""
    linhas = _campos()[COLS][0] + [
        ["Retroativo potencial de PCs em analise (POTENCIAL)", "C3", "R$ 0,00", "—", "R$ 110,00",
         "potencial"]]
    campos = _campos(vta="R$ 10.968,35", linhas=linhas)
    x = _excel(B26=10968.35, B9=10968.35, C18=110.0)
    assert _sem(campos, x)[0] == []
    achados, _ = _sem(campos, _excel(B26=10968.35, B9=10968.35, C18=0.0))
    assert any("C18" in a for a in achados)
