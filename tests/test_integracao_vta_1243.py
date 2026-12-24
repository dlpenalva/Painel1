"""Cl8us 12.43 — três situações do VTA, preço ausente e quadros comparativos (dados sintéticos).

A mesma decisão vale no Excel (MEMORIA_RESULTADOS!CH5 e RESULTADOS!B8), no Python
(``situacao_vta``) e na Web (``rotulo_situacao_vta``)."""
from io import BytesIO
import os
from pathlib import Path
import re

import pytest
from openpyxl import load_workbook

from _conferencia_fiscal_1243 import (
    VTA_INDISPONIVEL_BASE as INDISPONIVEL, VTA_OFICIAL_VALIDADO as OFICIAL,
    VTA_PRELIMINAR_NAO_VALIDADO as PRELIMINAR,
)
from _politica_entrega_segura import CATEGORIA_HOMOLOGACAO, MENSAGEM_FINANCEIRO_PENDENTE
from _seguranca_documental import rotulo_situacao_vta, rotulo_vta, situacao_vta, vta_para_exibicao
from _travas_economicas_1233 import MOTIVO_PRECO, itens_sem_preco

RAIZ = Path(__file__).resolve().parents[1]
nativo = pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION") != "1", reason="Requer Excel nativo")


@pytest.fixture(scope="module")
def gerada():
    from _coleta_oficial import obter_coleta_oficial_bytes
    return obter_coleta_oficial_bytes()


def _abrir(gerada):
    return load_workbook(BytesIO(gerada))


# --------------------------------------------------------------- três situações
def test_b8_c14_b20_e_d27_leem_a_mesma_situacao(gerada):
    wb = _abrir(gerada)
    rs, m = wb["RESULTADOS"], wb["MEMORIA_RESULTADOS"]
    for celula in ("B8", "C14", "B20", "D27"):
        assert rs[celula].value.startswith('=IF(MEMORIA_RESULTADOS!$CH$5="OFICIAL",'), celula
    assert all(nome in rs["B8"].value for nome in (OFICIAL, PRELIMINAR, INDISPONIVEL))
    # CONFERIR, ESTIMADO e PENDENTE não constam da lista que valida.
    assert not re.search("CONFERIR|ESTIMADO|PENDENTE DE", m["CH5"].value)


def test_c13_nao_diz_que_conferir_ou_base_insuficiente_liberam_formalizacao(gerada):
    texto = _abrir(gerada)["RESULTADOS"]["C13"].value
    assert "nem bloqueia a formalização" not in texto
    assert texto.count("a formalização permanece bloqueada") == 3


def _oficial(**extra):
    base = {
        "resultado_consolidado": {
            "vta": 100.0, "status_confiabilidade": "VALIDADO",
            "status_apuracao": {"codigo": "VALIDADO", "disponivel": True, "conclusivo": True,
                                "origem": "resultados_xls"}},
        "suficiencia_resultados": {"formalizacao_possivel": True, "resultados": {"vta": {"valido": True}}},
        "status_resultados": {"status": "VALIDADO", "vta_status": "VALIDADO"},
    }
    return {**base, **extra}


def test_homologacao_bloqueia_documentos_sem_desqualificar_o_vta(monkeypatch):
    import _sumario_executivo
    monkeypatch.setattr(_sumario_executivo, "_selo_vta_validado", lambda _: True)
    assert situacao_vta(_oficial())["formaliza"]
    msg = MENSAGEM_FINANCEIRO_PENDENTE
    bloqueio = {"mensagem": msg, "categoria": CATEGORIA_HOMOLOGACAO, "afeta": ["vta"], "escopo": "resultado"}
    em_homologacao = _oficial(
        formalizacao_bloqueada=True, bloqueios_formalizacao=[msg], bloqueios_documentais_classificados=[bloqueio],
        suficiencia_resultados={"formalizacao_possivel": False,
                                "resultados": {"vta": {"valido": False, "motivos": [msg]}}})
    decisao = situacao_vta(em_homologacao)
    assert decisao["oficial"] and not decisao["formaliza"] and decisao["motivo"] == msg
    # Qualquer outro bloqueio, sozinho ou junto, continua desqualificando o valor.
    outro = {**em_homologacao, "bloqueios_formalizacao": [msg, "Divergência relevante"]}
    assert not situacao_vta(outro)["oficial"]
    sem_classificacao = {**em_homologacao, "bloqueios_documentais_classificados": []}
    assert not situacao_vta(sem_classificacao)["oficial"]


@pytest.mark.parametrize("vta, preliminar, rotulo, exibido", [
    (None, 374.68, PRELIMINAR, 374.68), (None, None, INDISPONIVEL, None), (None, 0.0, PRELIMINAR, 0.0)])
def test_preliminar_tem_campo_proprio_e_nunca_formaliza(vta, preliminar, rotulo, exibido):
    res = {"resultado_consolidado": {"vta": vta}, "vta_preliminar": preliminar}
    assert rotulo_situacao_vta(res) == rotulo and vta_para_exibicao(res) == exibido
    decisao = situacao_vta(res)
    assert not decisao["oficial"] and not decisao["formaliza"]
    assert "VTA (" in rotulo_vta(res, "VTA")


def test_quadros_ficam_so_no_excel(gerada):
    rs = _abrir(gerada)["RESULTADOS"]
    assert rs["B94"].value == "QUADRO 1 — VALORES SEM ATUALIZAÇÃO"
    assert rs["B104"].value == "QUADRO 2 — VALORES COM ATUALIZAÇÃO"
    for topo in (95, 105):
        assert [rs[f"{c}{topo}"].value for c in "BCDE"] == [
            "Composição", "Base financeira", "Base física monetizada", "Diferença"]
        assert [rs[f"B{topo + i}"].value for i in (1, 2, 3)] == [
            "Executado / consumido", "Saldo / remanescente", "Total"]
    assert "CALCULADO" in rs["G97"].value and "Não é saldo informado" in rs["G97"].value
    for arquivo in [*(RAIZ / "pages").glob("*.py"), RAIZ / "_sumario_executivo.py", RAIZ / "_templates_documentos.py"]:
        fonte = arquivo.read_text(encoding="utf-8")
        assert "VALORES SEM ATUALIZAÇÃO" not in fonte and "Base física monetizada" not in fonte, arquivo.name


def test_quadros_nao_alimentam_nenhum_calculo(gerada):
    wb = _abrir(gerada)
    alvo = re.compile(r"RESULTADOS!\$?[B-G]\$?(9[4-9]|10\d|11[0-3])\b")
    for ws in wb:
        for linha in ws.iter_rows():
            for c in linha:
                if isinstance(c.value, str) and c.value.startswith("="):
                    assert not alvo.search(c.value), f"{ws.title}!{c.coordinate}"
                    assert len(c.value) <= 8192


# --------------------------------------------------------------- preço ausente
@pytest.mark.parametrize("preco, falta", [
    (None, True), ("", True), ("dez", True), (-1, True), (0, False), (0.45, False), (10, False)])
def test_ausente_invalido_zero_e_positivo_sao_distintos(gerada, preco, falta):
    wb = _abrir(gerada)
    ir = wb["itens_Remanesc"]
    ir["A2"], ir["B2"], ir["C2"], ir["E2"] = "I1", 100, preco, 80
    for metodo in ("Financeiro", "PCs"):
        assert itens_sem_preco(wb, metodo, 1) == (["I1"] if falta else [])
    it = wb["itens_Consumidos"]
    it["A2"], it["B2"], it["C2"] = "I1", 100, preco
    assert itens_sem_preco(wb, "Itens", 1) == (["I1"] if falta else [])


def test_item_sem_quantidade_no_ciclo_nao_exige_preco(gerada):
    wb = _abrir(gerada)
    ir = wb["itens_Remanesc"]
    ir["A2"], ir["B2"], ir["E2"] = "I1", 100, 0
    assert itens_sem_preco(wb, "Financeiro", 1) == []


def test_trava_de_preco_fecha_o_vta_pela_mesma_porta_das_demais(gerada):
    wb = _abrir(gerada)
    m = wb["MEMORIA_RESULTADOS"]
    assert m["BF5"].value.startswith('=IF($CH$4=TRUE,"BLOQUEADO",') and MOTIVO_PRECO in m["BF6"].value
    assert m["B26"].value.startswith('=IF($BF$5="BLOQUEADO","",')


def test_meio_centavo_segue_o_arredondamento_do_excel():
    from _objeto_processo_reajuste import _produto_em_centavos
    assert _produto_em_centavos(899.915, 11) == 9899.07  # round() binário devolve 9899,06
    assert _produto_em_centavos(0.085, 10) == 0.85


# --------------------------------------------------------------- Excel nativo
def _sem_preco(preco, metodo=None, segundo=False):
    from test_cenarios_fiscal_1243 import _livro
    wb = _livro()
    ir = wb["itens_Remanesc"]
    if segundo:
        ir["A3"], ir["B3"], ir["C3"], ir["E3"] = "I2", 50, preco, 50
    else:
        ir["C2"] = preco
    if metodo:
        wb["CONTROLE"]["B1"] = metodo
    if metodo == "PCs":
        from datetime import datetime
        pc = wb["itens_PC"]
        pc["A2"], pc["B2"], pc["D2"] = "PC1", datetime(2023, 12, 5), 1000
    return wb


def _mr(**k):
    from test_conferencia_mr_1243 import _cenario
    return _cenario(**k)


def _c4_incremental():
    """Último VTA formalizado de R$ 1.100.000,00 e impacto elegível de R$ 15.000,00."""
    from datetime import date
    from _previa_vta_formalizado import MODO
    wb = _mr(n=4)
    c, ir, f, p = (wb[n] for n in ("CONTROLE", "itens_Remanesc", "financeiro", "parametros"))
    c["G8"], c["G17"], ir["B2"], ir["C2"], ir["BJ2"] = 1100000, MODO, 8800, 100, 2400
    p["E3"], p["E6"] = .25, .05
    for r in range(2, 74):
        d = f.cell(r, 1).value
        if isinstance(d, date):
            f.cell(r, 3).value = (12500 if r == 61 else 0) if d.year == 2027 else None
    for k in range(1, 5):
        ir.cell(2, 2 * k + 3).value = None
    wb["CICLO_EM_EXECUCAO"]["C13"] = 2300
    return wb


CENARIOS = {
    # nome: (Coleta, situação, valor exibido, formaliza, trecho do motivo)
    "mr_validado": (lambda: _mr(M=1000, P=1000), OFICIAL, 10900, False, "homologação"),
    "mr_divergente": (lambda: _mr(pago=2900, M=0), PRELIMINAR, 10790, False, "não fecham"),
    "mr_conferir": (lambda: _mr(pago=1500, M=1000, O=500), PRELIMINAR, 10350, False, "CONFERIR"),
    "c4_incremental": (_c4_incremental, PRELIMINAR, 1115000, False, "não é preciso reconstruir"),
    "preco_ausente": (lambda: _sem_preco(None), INDISPONIVEL, None, False, "sem preço unitário"),
    "preco_em_texto": (lambda: _sem_preco("dez"), INDISPONIVEL, None, False, "sem preço unitário"),
    "preco_zero_digitado": (lambda: _sem_preco(0), PRELIMINAR, 1000, False, "diferença"),
    "segundo_item_sem_preco": (lambda: _sem_preco(None, segundo=True), INDISPONIVEL, None, False, "sem preço"),
    "segundo_item_preco_zero": (lambda: _sem_preco(0, segundo=True), OFICIAL, 10900, True, ""),
    "pcs_sem_preco": (lambda: _sem_preco(None, "PCs"), INDISPONIVEL, None, False, "sem preço"),
}


@nativo
@pytest.mark.parametrize("nome", CENARIOS)
def test_excel_python_e_web_dizem_a_mesma_situacao(tmp_path, nome):
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _excel_com import recalcular
    fabrica, rotulo, valor, formaliza, trecho = CENARIOS[nome]
    destino = tmp_path / f"{nome}.xlsx"
    fabrica().save(destino)
    recalcular(destino)
    r = load_workbook(destino, data_only=True)["RESULTADOS"]
    assert r["B8"].value == rotulo, (r["G6"].value, r["C13"].value)
    assert r["B9"].value == (valor if valor is not None else "—")
    assert not [c.coordinate for linha in r for c in linha if isinstance(c.value, str) and c.value.startswith("#")]
    # O total do Quadro 2 é o próprio VTA exibido, nunca um segundo resultado.
    assert r["C108"].value == (valor if valor is not None else "—")
    resultado, _ = processar_coleta_oficial_runtime(destino.read_bytes())
    decisao = situacao_vta(resultado)
    assert rotulo_situacao_vta(resultado) == rotulo, decisao["motivo"]
    assert vta_para_exibicao(resultado) == (pytest.approx(valor) if valor is not None else None)
    assert decisao["formaliza"] is formaliza and trecho in decisao["motivo"]
    oficial = valor if rotulo == OFICIAL else None
    assert resultado["valor_atualizado_contrato"] == resultado["resultado_consolidado"]["vta"] == oficial


@pytest.mark.parametrize("situacao,metodo,trecho", [
    ("INDISPONIVEL", "SELECIONE AQUI", "Selecione o método"),
    ("INDISPONIVEL", "Financeiro (Mensalidade)", "não reúne as informações"),
    ("PRELIMINAR", "Financeiro (Mensalidade)", None),
    (None, "SELECIONE AQUI", None),  # Coleta anterior, sem a célula de situação
])
def test_web_nao_mostra_valor_que_o_excel_declara_indisponivel(situacao, metodo, trecho):
    from types import SimpleNamespace
    from openpyxl import Workbook
    from _coleta_reajuste_documentos import _motivo_indisponivel_na_coleta
    wb = Workbook()
    wb.create_sheet("CONTROLE")["B1"] = metodo
    wb.create_sheet("MEMORIA_RESULTADOS")["CH5"] = situacao
    motivo = _motivo_indisponivel_na_coleta(SimpleNamespace(workbook_valores=wb))
    assert motivo is None if trecho is None else trecho in motivo
