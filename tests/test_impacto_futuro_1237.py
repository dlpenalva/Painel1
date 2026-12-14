"""Cl8us 12.37 — R10: natureza dos valores da adequação orçamentária.

Cinco naturezas separadas: obrigação retroativa reconhecida; estimativa de
impacto futuro com base no histórico; simulação indicativa com histórico
limitado; limite máximo do impacto futuro; cenário com potencial adicional
sujeito a confirmação. Mesmos quatro limiares (12/6/12/2) para PCs e
Financeiro; o saldo elegível limita a projeção, não prova recorrência.
"""
from __future__ import annotations

from datetime import date

import pytest

from _adequacao_orcamentaria import (
    MIN_PC_CICLOS_COMPLETOS_ESTIMATIVA, MIN_PC_MESES_HISTORICO_ESTIMATIVA,
    MIN_PC_MESES_MOVIMENTO_ESTIMATIVA, MIN_PC_PEDIDOS_ESTIMATIVA,
)
from _impacto_futuro_1237 import (
    NATUREZA_ESTIMATIVA, NATUREZA_LIMITE, NATUREZA_POTENCIAL, NATUREZA_RETROATIVO,
    NATUREZA_SIMULACAO, avaliar_evidencia, classificar_impacto_futuro,
    cobertura_financeiro, linhas_texto, texto_cobertura,
)


def _moeda(v):
    return f"R$ {v:.2f}"


def _itens(c):
    return {it["natureza"]: it for it in c["itens"]}


def test_limiares_preservados():
    assert (MIN_PC_MESES_HISTORICO_ESTIMATIVA, MIN_PC_MESES_MOVIMENTO_ESTIMATIVA,
            MIN_PC_PEDIDOS_ESTIMATIVA, MIN_PC_CICLOS_COMPLETOS_ESTIMATIVA) == (12, 6, 12, 2)


def test_zero_declarado_nao_e_mes_sem_informacao():
    c = cobertura_financeiro([(date(2026, 1, 1), 100.0), (date(2026, 2, 1), 0.0),
                              (date(2026, 3, 1), None), (date(2026, 4, 1), 200.0)])
    assert c["meses_historico"] == 3          # só competências informadas
    assert c["meses_com_execucao"] == 2
    assert c["zeros_declarados"] == 1
    assert c["meses_sem_informacao"] == 1
    assert c["concentracao_maior_mes"] == pytest.approx(0.6667)
    assert c["media_mensal"] == pytest.approx(100.0)
    texto = texto_cobertura(c, "Financeiro")
    assert "zero declarado" in texto and "sem informação (não tratados como zero)" in texto


def test_financeiro_usa_os_mesmos_quatro_criterios_com_motivos_proprios():
    c = cobertura_financeiro([(date(2026, m, 1), 50.0) for m in range(1, 4)])
    ev = avaliar_evidencia("Financeiro", c, {"ciclos_base": ["C1"], "usa_c0": False}, 1000.0, 6)
    assert ev["apta"] is False and ev["origem"] == "Financeiro"
    assert any("competências com pagamento" in m for m in ev["motivos"])
    assert any("meses com pagamento" in m for m in ev["motivos"])
    assert not any("PCs" in m or "compras" in m for m in ev["motivos"])


def _classificar(**kw):
    base = dict(origem="Financeiro", evidencia={"apta": False, "motivos": ["histórico curto"]},
                cobertura=cobertura_financeiro([(date(2026, 1, 1), 100.0), (date(2026, 2, 1), 300.0)]),
                saldo_elegivel=1000.0, qtd_meses_futuros=6, fator_reajuste=1.05,
                retroativo_reconhecido=40.0, potencial_positivo=25.0, futuro_determinado=False,
                diferenca_futura=None, base_futuro="média histórica")
    base.update(kw)
    return classificar_impacto_futuro(**base)


def test_cinco_naturezas_separadas():
    c = _classificar()
    assert [it["natureza"] for it in c["itens"]] == [
        NATUREZA_RETROATIVO, NATUREZA_ESTIMATIVA, NATUREZA_SIMULACAO, NATUREZA_LIMITE,
        NATUREZA_POTENCIAL]
    assert len({it["rotulo"] for it in c["itens"]}) == 5


def test_historico_limitado_gera_simulacao_indicativa_limitada_ao_saldo():
    it = _itens(_classificar())
    assert it[NATUREZA_ESTIMATIVA]["disponivel"] is False
    # média 200 × 6 meses = 1200, limitada ao saldo 1000; × 5%.
    assert it[NATUREZA_SIMULACAO]["valor"] == pytest.approx(50.0)
    assert "não integra o total" in it[NATUREZA_SIMULACAO]["observacao"]
    assert it[NATUREZA_LIMITE]["valor"] == pytest.approx(50.0)
    assert it[NATUREZA_RETROATIVO]["valor"] == 40.0
    assert it[NATUREZA_POTENCIAL]["disponivel"] and "confirmação" in it[NATUREZA_POTENCIAL]["observacao"]


def test_ocorrencia_isolada_nao_vira_recomendacao():
    c = _classificar(cobertura=cobertura_financeiro([(date(2026, 1, 1), 900.0), (date(2026, 2, 1), 0.0)]))
    it = _itens(c)
    assert c["ocorrencia_isolada"] is True
    assert it[NATUREZA_SIMULACAO]["disponivel"] is False
    assert "isolada" in it[NATUREZA_SIMULACAO]["observacao"]


def test_sem_saldo_comprovado_nao_ha_projecao_nem_limite():
    it = _itens(_classificar(saldo_elegivel=None))
    assert it[NATUREZA_SIMULACAO]["disponivel"] is False
    assert it[NATUREZA_LIMITE]["disponivel"] is False
    assert "nunca derivado do VTA" in it[NATUREZA_LIMITE]["observacao"]


def test_vigencia_invalida_nao_simula():
    assert _itens(_classificar(vigencia_valida=False))[NATUREZA_SIMULACAO]["disponivel"] is False


def test_estimativa_determinada_preserva_o_resultado_normativo():
    it = _itens(_classificar(futuro_determinado=True, diferenca_futura=123.45,
                             evidencia={"apta": True, "motivos": []}))
    assert it[NATUREZA_ESTIMATIVA]["valor"] == 123.45
    assert it[NATUREZA_SIMULACAO]["disponivel"] is False


def test_texto_siga_declara_cada_natureza():
    linhas = linhas_texto(_classificar(saldo_elegivel=None), _moeda)
    assert len(linhas) == 5
    assert linhas[0].startswith("Obrigação retroativa reconhecida: R$ 40.00")
    assert "não apresentado" in linhas[2] and "não apresentado" in linhas[3]
