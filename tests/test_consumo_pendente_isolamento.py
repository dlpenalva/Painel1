"""Gate diferencial da Solucao 2: compara o legado com a baseline homologada.

Execucao dedicada do PR, sem alterar ou substituir os testes existentes.
CL8US_BASELINE_REGRESSAO aponta para o commit de restauracao, disponivel
no checkout do CI. Nenhum resultado esperado e estimado ou inventado.
"""
from copy import deepcopy
import os
import subprocess
import types

import pytest

from _objeto_processo_reajuste import _montar_memoria_por_ciclo
from test_consumo_pendente_integracao import leitura


@pytest.fixture(scope="module")
def memoria_baseline():
    ref = os.environ.get("CL8US_BASELINE_REGRESSAO")
    if not ref:
        pytest.skip("Gate diferencial dedicado requer CL8US_BASELINE_REGRESSAO.")
    fonte = subprocess.check_output(
        ["git", "show", f"{ref}:_objeto_processo_reajuste.py"],
        text=True, encoding="utf-8",
    )
    modulo = types.ModuleType("_objeto_processo_reajuste_baseline")
    exec(compile(fonte, f"{ref}:_objeto_processo_reajuste.py", "exec"), modulo.__dict__)
    return modulo._montar_memoria_por_ciclo


@pytest.mark.parametrize("modo", ["principal", "pc", "d"])
@pytest.mark.parametrize("taxa", [.08, 0, -.05])
@pytest.mark.parametrize("residual", [False, True])
@pytest.mark.parametrize("ajuste,tipo,valor", [
    (False, "Valor pago", None),
    (True, "Valor pago", 90000),
    (True, "Glosa", 10000),
    (True, "Valor pago", 0),
    (True, "Glosa", 0),
    (True, "Glosa", 100001),
    (True, "Valor pago", "90000"),
    (True, "Valor pago", None),
])
def test_memoria_legada_identica_a_baseline(memoria_baseline, modo, taxa,
                                           residual, ajuste, tipo, valor):
    dados = leitura(pago=valor, tipo=tipo, taxa=taxa, ajuste=ajuste)
    dados["controle"]["modo"] = modo
    if residual:
        dados["vta_sombra"] = {"parcelas_computadas": [{
            "fonte_parcela": "Financeiro", "ciclo": "C1",
            "valor": 5000, "valor_atualizado": 5400,
        }]}
        dados["composicao_vta"] = {
            "metodo": "pc", "disponivel": True, "vta_composicao": 162000,
            "total_execucao_atualizada": 108000,
            "saldo_remanescente": {"valor_atualizado": 54000},
        }
    antigo, novo = deepcopy(dados), deepcopy(dados)
    esperado = memoria_baseline(antigo, {}, [], {})
    obtido = _montar_memoria_por_ciclo(novo, {}, [], {})
    assert obtido == esperado
    assert novo == antigo
