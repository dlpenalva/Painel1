"""Confronto Cl8us x oráculo independente (opt-in: RUN_AUDITORIA_LO=1; exige LibreOffice).

Critério (sem flexibilização): para cada método, o VTA emitido (Excel B26 E upload Python)
deve coincidir, a R$ 0,01, com o oráculo na política de valorização própria do método,
OU o sistema deve falhar fechado (B26 vazio E VTA Python ausente ou formalização bloqueada).
Políticas aceitas (explícitas, ver relatório):
  Financeiro: round(pago x fator aplicável) por competência + saldo no corte (M5/M7/M8)
  PCs:        ciclos anteriores pela execução financeira + ciclo vigente físico ao VU APLICÁVEL
  Itens:      round(qtd x VU0 x fator aplicável) por ciclo/fator + saldo no corte (M3')
Retroativo (Financeiro/PCs): soma(atualizado - pago) com fator aplicável (M4/M6).
"""
import os, pytest
from decimal import Decimal as D
pytestmark = pytest.mark.skipif(os.environ.get("RUN_AUDITORIA_LO") != "1", reason="opt-in: LibreOffice")
from harness import coleta_base, recalcular, ler, RUNS
from cenarios import CENARIOS, mundo, dados_calculadora, preencher
from oraculo import vta_fisico_vu_nao_arredondado, vta_hibrido_ciclo_vigente_fisico

def _rotulos():
    from _metodo_apuracao import ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS
    return ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS

def _esperado(w, idx):
    return [w.vta_reconstrucao_financeiro(), vta_hibrido_ciclo_vigente_fisico(w), vta_fisico_vu_nao_arredondado(w)][idx]

def _falhou_fechado(r):
    return r["MEMORIA_RESULTADOS!B26"] in (None, "") and (r.get("py.vta") is None or r.get("py.bloq") or r.get("py.erro"))

def _rodar(nome, idx, ajuste=None, sufixo=""):
    rot = _rotulos(); w = mundo(nome)
    wb = coleta_base(dados_calculadora(w)); preencher(wb, w, rot[idx], rot)
    if ajuste: ajuste(wb)
    arq = RUNS / f"t_{nome}_{idx}{sufixo}.xlsx"; wb.save(arq); recalcular([arq])
    return w, ler(arq)

@pytest.mark.parametrize("idx", [0, 1, 2], ids=["Financeiro", "PCs", "Itens"])
@pytest.mark.parametrize("nome", list(CENARIOS))
def test_vta_igual_ao_oraculo_ou_falha_fechada(nome, idx):
    w, r = _rodar(nome, idx)
    if _falhou_fechado(r):
        pytest.skip("falha fechada (sem VTA emitido) — perda funcional registrada no relatório")
    esp = _esperado(w, idx)
    assert abs(D(str(r["MEMORIA_RESULTADOS!B26"])) - esp) <= D("0.01"), (r["MEMORIA_RESULTADOS!B26"], esp)
    assert r.get("py.vta") is not None and abs(D(str(r["py.vta"])) - esp) <= D("0.01"), (r.get("py.vta"), esp)

@pytest.mark.parametrize("idx", [0, 1], ids=["Financeiro", "PCs"])
@pytest.mark.parametrize("nome", list(CENARIOS))
def test_retroativo_igual_ao_oraculo(nome, idx):
    w, r = _rodar(nome, idx)
    assert abs(D(str(r["RESULTADOS!C9"])) - w.retro_financeiro()) <= D("0.01")
    assert abs(D(str(r["py.retro"])) - w.retro_financeiro()) <= D("0.01")

def _sem_abertura_vigente_nem_posicao(wb):
    wb["itens_Remanesc"].cell(2, 2 * 4 + 3).value = None
    wb["CICLO_EM_EXECUCAO"]["D5"] = None; wb["CICLO_EM_EXECUCAO"]["C13"] = None

@pytest.mark.parametrize("idx", [0, 1], ids=["Financeiro", "PCs"])
def test_saldo_sem_fonte_nunca_vira_zero(idx):
    """E1: sem abertura do ciclo vigente e sem posição, o VTA não pode ser emitido."""
    w, r = _rodar("S1_c4_vu_quebrado_negativo", idx, _sem_abertura_vigente_nem_posicao, "_semsaldo")
    assert _falhou_fechado(r), r
