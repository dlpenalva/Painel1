"""Posição física como prova da execução do ciclo vigente (RP-13, 12.43)."""
from datetime import date

import pytest
from openpyxl import Workbook

from _posicao_fisica_1243 import (DIFERENCA, INATIVO, OK, SEM_ABERTURA, SEM_BASE, conferir_posicao_fisica,
                                  situar_posicao_fisica)

CORTE = date(2023, 12, 31)


def _coleta(metodo):
    """C2 vigente (2022 é C1; 2023, C2): 100 un. a R$ 10,00, 2 por mês, saldo 28 no corte."""
    w = Workbook()
    w.remove(w.active)
    for nome in ("CONTROLE", "parametros", "financeiro", "itens_PC", "itens_Remanesc", "aditivos",
                 "CICLO_EM_EXECUCAO", "MEMORIA_RESULTADOS"):
        w.create_sheet(nome)
    m, c, p, ce, ir = (w[n] for n in ("MEMORIA_RESULTADOS", "CONTROLE", "parametros", "CICLO_EM_EXECUCAO",
                                      "itens_Remanesc"))
    m["B4"], m["BT3"], m["CH13"] = metodo, 720, "MESMA_BASE_DE_PRECO"
    c["B2"], c["B3"] = "C2", CORTE
    ce["C3"], ce["D5"], ce["A9"], ce["A13"], ce["C13"] = "C2", CORTE, 280, "I1", 28
    for k in range(3):
        p.cell(k + 2, 1, "Sim")
        p.cell(k + 2, 5, 0.05)
        p.cell(k + 2, 8, date(2021 + k, 1, 1))
        p.cell(k + 2, 9, date(2021 + k, 1, 1))
    ir["A2"], ir["B2"], ir["C2"], ir["E2"], ir["G2"] = "I1", 100, 10, 76, 52
    for n in range(36):
        quando = date(2021 + n // 12, n % 12 + 1, 1)
        if metodo == "Financeiro":
            w["financeiro"].cell(n + 2, 1, quando)
            w["financeiro"].cell(n + 2, 3, 20)
        else:
            for col, v in ((1, f"PC{n}"), (2, quando), (4, 20)):
                w["itens_PC"].cell(n + 2, col, v)
    return w


@pytest.fixture
def pcs():
    return _coleta("PCs")


@pytest.fixture
def fin():
    w = _coleta("Financeiro")
    w["itens_Remanesc"]["G2"] = None
    return w


def _aditivo(w, item, quando, delta, r=2):
    w["aditivos"][f"A{r}"], w["aditivos"][f"B{r}"], w["aditivos"][f"N{r}"] = item, quando, delta


def test_pcs_iguais_ao_consumo_fisico(pcs):
    assert conferir_posicao_fisica(pcs)["pcs"] == OK


@pytest.mark.parametrize("posicao,diferenca", [(27, -10), (29, 10)])
def test_uma_unidade_de_diferenca_na_posicao_impede(pcs, posicao, diferenca):
    pcs["CICLO_EM_EXECUCAO"]["C13"] = posicao
    r = conferir_posicao_fisica(pcs)
    assert (r["pcs"], r["diferenca"]) == (DIFERENCA, diferenca)


def test_pc_emitido_e_nao_executado_nao_e_presumido_consumo(pcs):
    for col, v in ((1, "PC99"), (2, date(2023, 12, 20)), (4, 50)):
        pcs["itens_PC"].cell(38, col, v)
    assert conferir_posicao_fisica(pcs)["pcs"] == DIFERENCA
    pcs["itens_PC"]["B38"] = date(2024, 1, 5)            # emitido depois da posição: outro período
    assert conferir_posicao_fisica(pcs)["pcs"] == OK


def test_pc_de_um_ciclo_consumido_no_outro_contaria_duas_vezes(pcs):
    pcs["itens_PC"]["B26"] = date(2022, 12, 28)          # pedido em C1, consumo em C2
    r = conferir_posicao_fisica(pcs)
    assert (r["pcs"], r["diferenca"]) == (DIFERENCA, -20)


def test_pcs_sem_abertura_nunca_e_oficial(pcs):
    pcs["itens_Remanesc"]["G2"] = None
    assert conferir_posicao_fisica(pcs)["pcs"] == SEM_ABERTURA
    pcs["CICLO_EM_EXECUCAO"]["C13"] = 27
    assert conferir_posicao_fisica(pcs)["pcs"] == DIFERENCA


def test_aditivo_do_periodo_integra_o_consumo(pcs):
    _aditivo(pcs, "I1", date(2023, 6, 1), 30)
    assert conferir_posicao_fisica(pcs)["pcs"] == DIFERENCA
    pcs["CICLO_EM_EXECUCAO"]["C13"] = 58
    assert conferir_posicao_fisica(pcs)["pcs"] == OK
    _aditivo(pcs, "I1", date(2023, 6, 1), -10)
    pcs["CICLO_EM_EXECUCAO"]["C13"] = 18
    assert conferir_posicao_fisica(pcs)["pcs"] == OK


def test_reajuste_ja_concedido_usa_o_preco_pago(pcs):
    pcs["parametros"]["A3"] = "Nao"
    for r in range(26, 38):
        pcs["itens_PC"].cell(r, 4, 21)
    assert conferir_posicao_fisica(pcs)["pcs"] == OK
    pcs["itens_Remanesc"]["G2"] = None                   # sem abertura não há como separar os preços
    assert conferir_posicao_fisica(pcs)["pcs"] == SEM_ABERTURA


def test_pcs_consumo_zero_e_ausencia_de_posicao(pcs):
    for r in range(26, 38):
        for col in (1, 2, 4):
            pcs["itens_PC"].cell(r, col).value = None
    pcs["CICLO_EM_EXECUCAO"]["C13"] = 52
    assert conferir_posicao_fisica(pcs)["pcs"] == OK
    pcs["CICLO_EM_EXECUCAO"]["C13"] = 50
    assert conferir_posicao_fisica(pcs)["pcs"] == DIFERENCA
    pcs["CICLO_EM_EXECUCAO"]["D5"] = None
    assert conferir_posicao_fisica(pcs)["pcs"] == INATIVO


def test_financeiro_sem_abertura_fecha_em_conjunto(fin):
    assert conferir_posicao_fisica(fin)["conjunto"] == OK
    fin["itens_Remanesc"]["G2"] = 52
    assert conferir_posicao_fisica(fin)["conjunto"] == INATIVO   # com a abertura, vale a prova de cada ciclo


def test_financeiro_um_centavo_impede(fin):
    fin["financeiro"]["C30"] = 20.01
    assert conferir_posicao_fisica(fin)["conjunto"] == DIFERENCA


@pytest.mark.parametrize("caso", ["concedido", "aditivo", "posicao_antes", "sem_preco", "sem_cobertura"])
def test_financeiro_abertura_indispensavel(fin, caso):
    if caso == "concedido":
        fin["parametros"]["A3"] = "Nao"
    elif caso == "aditivo":
        _aditivo(fin, "I1", date(2023, 6, 1), 30)
        fin["CICLO_EM_EXECUCAO"]["C13"] = 58
    elif caso == "posicao_antes":
        fin["CICLO_EM_EXECUCAO"]["D5"] = date(2023, 11, 30)
    elif caso == "sem_preco":
        fin["itens_Remanesc"]["C2"] = None
    else:
        fin["MEMORIA_RESULTADOS"]["BT3"] = None
    assert conferir_posicao_fisica(fin)["conjunto"] == SEM_BASE


@pytest.mark.parametrize("gravado,posicao,impede", [(OK, 28, None), (OK, 27, True), (DIFERENCA, 28, True)])
def test_excel_e_python_precisam_concordar(pcs, gravado, posicao, impede):
    m = pcs["MEMORIA_RESULTADOS"]
    m["CH14"], m["CH19"], pcs["CICLO_EM_EXECUCAO"]["C13"] = INATIVO, gravado, posicao
    leitura = {"conferencia_economica": {"status": "VALIDADO"}}
    situar_posicao_fisica(pcs, leitura)
    assert leitura["conferencia_economica"].get("impede_formalizacao") is impede


def test_formulas_da_coleta_gerada():
    from io import BytesIO
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from openpyxl import load_workbook
    w = load_workbook(BytesIO(gerar_coleta_oficial_preenchida({})))
    m, d = w["MEMORIA_RESULTADOS"], w["RESULTADOS_DETALHE"]
    assert 'MEMORIA_RESULTADOS!$CH$19="DIFERENCA")' in d["B3"].value
    assert w["RESULTADOS"]["D32"].value.endswith("&MEMORIA_RESULTADOS!$CH$20")
    assert w["RESULTADOS"]["C13"].value.startswith("=MEMORIA_RESULTADOS!$CH$22&(")
    # 12.44: G15 pergunta até qual ciclo o VTA já incorpora; a exclusão do ciclo em apuração segue
    # escrita na orientação da própria resposta.
    c = w["CONTROLE"]
    assert c["D15"].value == "Até qual ciclo o último VTA formalizado já incorpora os reajustes concedidos?"
    dv = next(v for v in c.data_validations.dataValidation if "G15" in v.sqref)
    assert "Não informe o ciclo em apuração" in dv.prompt
    for celula in [m[f"CH{r}"] for r in range(14, 23)] + [d["B3"]] + [d[f"E{r}"] for r in range(74, 78)]:
        assert len(celula.value) <= 8192 and celula.value.count("(") == celula.value.count(")"), celula.coordinate
