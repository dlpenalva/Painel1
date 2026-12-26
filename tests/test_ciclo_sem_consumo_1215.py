# -*- coding: utf-8 -*-
"""Coleta 12.15 — declaracao "Houve consumo no ciclo em execucao?" (D6).

"Nao" preenche CICLO_EM_EXECUCAO!C13:C211 com B+I (remanescente no inicio do
ciclo + alteracoes liquidas de aditivos ate a data da posicao), somente para
itens cuja referencia fisica e a abertura do ciclo atual (coluna R). Sem valor
padrao: D6 vazio mantem o comportamento anterior (digitar C). Se o fiscal
declarar "Nao" e digitar uma quantidade diferente, o item vira ERRO.
"""
from __future__ import annotations

import io
import os
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

from _ciclo_em_execucao import (
    ABA_CICLO_EM_EXECUCAO,
    CELULA_SEM_CONSUMO,
    OPCOES_SEM_CONSUMO,
    PRIMEIRA_LINHA_ITEM,
    ULTIMA_LINHA_ITEM,
    formula_qtd_sem_consumo,
    garantir_aba_ciclo_em_execucao,
    ler_ciclo_em_execucao,
)
from _coleta_oficial import obter_coleta_oficial_bytes


@pytest.fixture(scope="module")
def ws():
    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    return wb[ABA_CICLO_EM_EXECUCAO]


def test_d6_pergunta_com_lista_sim_nao_sem_valor_padrao(ws):
    assert ws["A6"].value.startswith("HOUVE CONSUMO NO CICLO EM EXECUÇÃO")
    assert ws[CELULA_SEM_CONSUMO].value is None
    assert ws[CELULA_SEM_CONSUMO].protection.locked is False
    assert {"A6:C6", "D6:G6"} <= {str(m) for m in ws.merged_cells.ranges}
    listas = [dv for dv in ws.data_validations.dataValidation
              if CELULA_SEM_CONSUMO in str(dv.sqref)]
    assert len(listas) == 1
    assert listas[0].type == "list"
    assert listas[0].formula1 == '"Sim,Não"'
    assert OPCOES_SEM_CONSUMO == ("Sim", "Não")


def test_c_copia_b_mais_i_so_com_nao_e_referencia_do_ciclo_atual(ws):
    for linha in range(PRIMEIRA_LINHA_ITEM, ULTIMA_LINHA_ITEM + 1):
        assert ws.cell(linha, 3).value == formula_qtd_sem_consumo(linha)
        assert ws.cell(linha, 3).protection.locked is False
    assert formula_qtd_sem_consumo(13) == (
        '=IF(AND(OR($D$6="Não",$D$6="Nao"),A13<>"",R13=TRUE,'
        'ISNUMBER(B13),ISNUMBER(I13)),ROUND(B13+I13,10),"")'
    )


def test_status_acusa_nao_declarado_com_quantidade_divergente(ws):
    for linha in (PRIMEIRA_LINHA_ITEM, ULTIMA_LINHA_ITEM):
        k = ws.cell(linha, 11).value
        assert (f'IF(AND(OR($D$6="Não",$D$6="Nao"),R{linha}=TRUE,ABS(D{linha})>0.0000001),'
                '"ERRO: DECLARADO SEM CONSUMO, MAS A QTD DIFERE DA REFERENCIA"') in k
        # As travas anteriores continuam todas presentes.
        for trecho in ("ERRO: DATA FORA DO CICLO", "INCOMPLETO: QTD ATUAL",
                       "ERRO: REMANESCENTE SUPERA DISPONIVEL", "ERRO: CHECK FISICO"):
            assert trecho in k


def test_limpar_entradas_restaura_formula_e_esvazia_a_declaracao():
    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    aba = wb[ABA_CICLO_EM_EXECUCAO]
    aba[CELULA_SEM_CONSUMO] = "Não"
    aba["C13"] = 5
    garantir_aba_ciclo_em_execucao(wb, limpar_entradas=True)
    assert aba[CELULA_SEM_CONSUMO].value is None
    assert aba["C13"].value == formula_qtd_sem_consumo(13)


def test_formula_sem_cache_nao_conta_como_quantidade_informada():
    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()), data_only=False)
    leitura = ler_ciclo_em_execucao(wb)
    assert leitura["utilizado"] is False
    assert leitura["erros"] == []


# --------------------------------------------------------------------------- #
# Prova numerica (opt-in, LibreOffice): "Nao" == digitar B+I, no XLS e no Python
# --------------------------------------------------------------------------- #
_LO = os.environ.get("RUN_AUDITORIA_LO") == "1" or os.environ.get("RUN_AUDITORIA_EXCEL") == "1"


@pytest.mark.skipif(not _LO, reason="Gate opt-in: LibreOffice (RUN_AUDITORIA_LO=1).")
@pytest.mark.parametrize("nome,idx", [
    ("S1_c4_vu_quebrado_negativo", 1), ("S1_c4_vu_quebrado_negativo", 2),
    ("AD_acrescimo_C3", 1), ("AD_supressao_C4", 1),
])
def test_lo_declarar_nao_equivale_a_digitar_a_referencia(tmp_path, nome, idx):
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools" / "auditoria_economica"))
    from harness import coleta_base, ler, recalcular
    from cenarios import dados_calculadora, mundo, preencher
    from tests._vta_1243 import com_regra_das_casas
    from _metodo_apuracao import ROTULO_CONSUMIDOS, ROTULO_PC, ROTULO_PRINCIPAL
    rot = (ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS)

    def montar():
        w = mundo(nome)
        # O universo de entrada deve realmente ter consumo zero no ciclo
        # atual. Não usar um caso contraditório de Itens como positivo.
        vigente = w.ciclo_da_data(w.corte)
        w.consumo = {(i,m): q for (i,m),q in w.consumo.items()
                     if w.ciclo_da_data(m) != vigente}
        wb = coleta_base(dados_calculadora(w))
        preencher(wb, w, rot[idx], rot)
        com_regra_das_casas(wb, itens=idx == 2)
        return wb

    wb = montar()
    aba = wb[ABA_CICLO_EM_EXECUCAO]
    for linha in range(PRIMEIRA_LINHA_ITEM, ULTIMA_LINHA_ITEM + 1):
        aba.cell(linha, 3).value = formula_qtd_sem_consumo(linha)
    aba[CELULA_SEM_CONSUMO] = "Não"
    nao = tmp_path / "nao.xlsx"
    wb.save(nao)
    recalcular([nao])
    cache = load_workbook(nao, data_only=True)[ABA_CICLO_EM_EXECUCAO]
    quantidades = {l: cache.cell(l, 3).value for l in range(PRIMEIRA_LINHA_ITEM, ULTIMA_LINHA_ITEM + 1)}
    assert any(isinstance(v, (int, float)) for v in quantidades.values())

    wb = montar()
    aba = wb[ABA_CICLO_EM_EXECUCAO]
    for linha, valor in quantidades.items():
        aba.cell(linha, 3).value = valor if isinstance(valor, (int, float)) else None
    digitado = tmp_path / "digitado.xlsx"
    wb.save(digitado)
    recalcular([digitado])

    a, b = ler(nao), ler(digitado)
    assert a == b
    assert a["MEMORIA_RESULTADOS!B26"] not in (None, "")
    # RP-13 (12.43): o valor continua exato, mas sem execução no C4 o retroativo do ciclo não
    # tem base (H14 = REVISE, como na produção). "Não" só comprova zero na modalidade do último
    # VTA formalizado; aqui o VTA é preliminar, em campo próprio, e não libera documentos.
    assert a["py.vta_preliminar"] == pytest.approx(a["MEMORIA_RESULTADOS!B26"], abs=0.005)
    assert a["py.vta"] is None and a["py.composicao"] is None
    assert a["RESULTADOS_DETALHE!B3"] == "REVISE" and "REVISE" in a["py.motivo"]
    assert (a["MEMORIA_RESULTADOS!CH5"], a["py.situacao"]) == ("PRELIMINAR", "preliminar")
    assert a["RESULTADOS!B8"] == a["py.rotulo"]
    assert a["py.gerador_recusa"] is True and a["py.formaliza"] is False
    assert a["py.formalizacao_habilitada"] == []


def test_sem_consumo_python_independente_de_status_xls():
    from datetime import date
    from _ciclo_em_execucao import validar_posicao_ciclo_lida
    ini=date(2027,1,1); fim=date(2027,12,31)
    item=dict(item="I1", remanescente_inicio=100, remanescente_atual=90,
              alteracoes_liquidas_periodo=0, quantidade_consumida=10,
              vu_atualizado=10, check_fisico=0, status_xls="OK",
              ciclo_referencia="C4",data_referencia=ini)
    def validar(x):
        return validar_posicao_ciclo_lida(ciclo="C4", data_inicio=ini,
            data_fim=fim, data_posicao=fim, itens=[x],sem_consumo=True)
    r=validar(item)
    assert not r["valido"] and any("DECLARADO_SEM_CONSUMO" in e for e in r["erros"])
    r=validar(dict(item,remanescente_atual=100,quantidade_consumida=0))
    assert r["valido"]
    # Consumo acumulado desde referência anterior não contradiz, por si
    # só, uma declaração sobre o ciclo vigente.
    r=validar(dict(item,ciclo_referencia="C3",data_referencia=date(2026,1,1)))
    assert not any("DECLARADO_SEM_CONSUMO" in e for e in r["erros"])
