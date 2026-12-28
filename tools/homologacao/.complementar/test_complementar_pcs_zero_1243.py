"""Complementar, fora do repositório: consumo zero declarado no método PCs com posição física
divergente (2.300 no corte; 2.400 elegíveis). Reusa, sem alterar, a conferência
Excel x Python x Web de tests/test_integracao_vta_1243.py."""
import os
import sys
from datetime import datetime
from pathlib import Path

import pytest

RAIZ = Path(os.environ["HOMOLOGACAO_RAIZ"])
for pasta in (RAIZ, RAIZ / "tests"):
    if str(pasta) not in sys.path:
        sys.path.insert(0, str(pasta))

import test_integracao_vta_1243 as base  # noqa: E402
from conftest import _ist_offline_por_padrao  # noqa: E402,F401  (testes sem rede)

CONFERIDO = datetime(2027, 12, 31)
CASOS = {
    # RP-13: "Zero com posição física diferente da quantidade elegível é divergência
    # e permanece preliminar".
    "c4_pcs_zero_posicao_diverge": (
        lambda: base._pcs(vigente=0, cobertura_temporal__B15=CONFERIDO, CICLO_EM_EXECUCAO__C13=2300),
        base.PRELIMINAR, 1095000, False, ""),
    # Sem nenhum PC na aba, vale também a trava anterior de aba vazia.
    "c4_pcs_zero_posicao_diverge_aba_vazia": (
        lambda: base._pcs(historico=False, vigente=0, cobertura_temporal__B15=CONFERIDO, CICLO_EM_EXECUCAO__C13=2300),
        base.INDISPONIVEL, None, False, ""),
}


@base.nativo
@pytest.mark.parametrize("nome", CASOS)
def test_pcs_zero_com_posicao_divergente(tmp_path, monkeypatch, nome):
    monkeypatch.setitem(base.CENARIOS, nome, CASOS[nome])
    base.test_excel_python_e_web_dizem_a_mesma_situacao(tmp_path, nome)
