# -*- coding: utf-8 -*-
"""Regressão com duas Coletas reais (anonimizadas) que motivaram a 12.33/12.14.

Ambas são Coletas 12.13 (geradas pelo Cl8us 12.32), método Financeiro, IPCA:

* ``coleta_1213_financeiro_c1_c2_erro_c4.xlsx``: o defeito de não levar os
  reajustes anteriores para parcelas sem reajuste próprio (o caso "C4 sem o
  reajuste"). O runtime atual precisa recusá-la com a mensagem do fator
  anterior preservado, sem publicar VTA.
* ``coleta_1213_financeiro_c4_sem_historico.xlsx``: apuração de C4 sem como
  trazer o histórico de C1/C2/C3 no modelo antigo. O runtime atual precisa
  recusá-la por estrutura (fórmulas da 12.14 ausentes), sem publicar VTA.

Os dois arquivos ficam como prova de que as Coletas defeituosas reais nunca
voltam a produzir valor. Anonimização: metadados de autoria removidos; as
planilhas não têm nome de empresa, CNPJ nem número de contrato (itens "1"/"2").
"""
from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import load_workbook

from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
from _fator_anterior_preservado import MENSAGEM_COLETA_SEM_FATOR_ANTERIOR

PASTA = Path(__file__).resolve().parent / "fixtures_reais"
ERRO_C4 = PASTA / "coleta_1213_financeiro_c1_c2_erro_c4.xlsx"
SEM_HISTORICO = PASTA / "coleta_1213_financeiro_c4_sem_historico.xlsx"


@pytest.mark.parametrize("arquivo", [ERRO_C4, SEM_HISTORICO])
def test_coletas_reais_sao_1213_financeiro_e_anonimas(arquivo):
    wb = load_workbook(arquivo, read_only=True)
    controle = wb["CONTROLE"]
    assert controle["B16"].value == "12.13"
    assert str(controle["B1"].value).startswith("Financeiro")
    assert wb.properties.creator == "anonimo"
    assert wb.properties.lastModifiedBy == "anonimo"
    wb.close()


def test_coleta_com_erro_c4_e_recusada_pelo_fator_anterior():
    with pytest.raises(ValueError) as erro:
        processar_coleta_oficial_runtime(ERRO_C4.read_bytes())
    assert MENSAGEM_COLETA_SEM_FATOR_ANTERIOR in str(erro.value)


def test_coleta_c4_sem_historico_nao_publica_vta():
    with pytest.raises(ValueError) as erro:
        processar_coleta_oficial_runtime(SEM_HISTORICO.read_bytes())
    assert "Fórmula estrutural ausente" in str(erro.value)
