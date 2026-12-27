"""Cl8us 12.43 — três situações do VTA, preço ausente e quadros comparativos (dados sintéticos).

A mesma decisão vale no Excel (MEMORIA_RESULTADOS!CH5 e RESULTADOS!B8), no Python
(``situacao_vta``) e na Web (``rotulo_situacao_vta``)."""
from datetime import datetime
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
    from tests._camada_1244 import sem_continuidade
    wb = _abrir(gerada)
    rs, m = wb["RESULTADOS"], wb["MEMORIA_RESULTADOS"]
    for celula in ("B8", "C14", "B20", "D27"):
        # 12.44: com ajuste histórico na composição, B20 mostra a parcela própria (camada exata).
        assert sem_continuidade(celula, rs[celula].value).startswith('=IF(MEMORIA_RESULTADOS!$CH$5="OFICIAL",'), celula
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


@pytest.mark.parametrize("casas, trecho", [
    ({"vta_sem_regra": True}, "CONTROLE!B20"), ({"vta_com_outra_regra": True, "regra": "Cortar em 2 casas"}, "historico_VU"),
    ({"vta_sem_regra": True, "preco_anterior_sem_prova": True}, "itens_Remanesc!BQ"),
    ({"efeito_sem_posicao": True}, "anterior ao efeito"), ({"aditivo_repetido": True}, "aba aditivos")])
def test_casas_do_preco_limitam_o_vta_sem_depender_do_metodo(monkeypatch, casas, trecho):
    """Financeiro e PCs não têm avaliação própria do retroativo de Itens: o limite vem da Coleta."""
    import _sumario_executivo
    monkeypatch.setattr(_sumario_executivo, "_selo_vta_validado", lambda _: True)
    assert situacao_vta(_oficial(consolidacao_1245={}))["oficial"]
    decisao = situacao_vta(_oficial(consolidacao_1245=casas))
    assert not decisao["oficial"] and not decisao["formaliza"] and trecho in decisao["motivo"]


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


def _c4_incremental(*, historico=None, **celulas):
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
            f.cell(r, 3).value = (12500 if r == 61 else 0) if d.year == 2027 else (
                None if historico is None else historico if r == 49 else 0)
    for k in range(1, 5):
        ir.cell(2, 2 * k + 3).value = None if historico is None else (8800 if k < 4 else 2400)
    # 12.44: há reajuste anterior formalizado (C1). Nada foi consumido antes do efeito, então o
    # contrato inteiro x 1,25 é legítimo: o remanescente de C1 demonstra isso. Só entradas.
    c["G11"], ir["E2"] = "Não", 8800
    wb["CICLO_EM_EXECUCAO"]["C13"] = 2300
    for nome, conteudo in celulas.items():
        aba, celula = nome.split("__")
        wb[aba][celula] = conteudo
    return wb


def _c4_por_ciclo(metodo, *, historico, vigente, c3=1600, **celulas):
    """Itens ou PCs: último VTA formalizado de R$ 1.080.000,00 e impacto de R$ 15.000,00.

    C0 a C3: 800 x 100,00 + (2.000 + 2.000 + 1.600) x 125,00 = 780.000,00.
    Abertura de C4: 2.400 x 125,00 = 300.000,00, que passa a 315.000,00 (131,25).
    VTA = 1.080.000,00 + 15.000,00 = 780.000,00 + 315.000,00 = 1.095.000,00.
    ``vigente`` é a quantidade consumida em C4, já contida nas 2.400.
    """
    wb = _c4_incremental(CONTROLE__B1=metodo, CONTROLE__G8=1080000, itens_Remanesc__K2=2400,
                         itens_Remanesc__E2=8000)  # 800 consumidas em C0 (12.44)
    if historico:
        for coluna, saldo in zip("EGI", (8000, 6000, 4000)):
            wb["itens_Remanesc"][f"{coluna}2"] = saldo
    for r in range(2, 74):
        wb["financeiro"].cell(r, 3).value = None
    quantidades = [800, 2000, 2000, c3] if historico else [None] * 4
    if metodo.startswith("Itens"):
        ic = wb["itens_Consumidos"]
        ic["A2"], ic["B2"], ic["C2"] = "I1", 8800, 100
        for coluna, quantidade in zip("EGIKM", [*quantidades, vigente]):
            ic[f"{coluna}2"] = quantidade
    else:
        linha = 2
        for k, quantidade in enumerate([*quantidades, vigente]):
            if quantidade:
                pago = quantidade * (125 if k else 100)
                for coluna, valor in zip("ABDG", (f"PC{k}", datetime(2023 + k, 3, 1), pago, "Sim")):
                    wb["itens_PC"][f"{coluna}{linha}"] = valor
                linha += 1
    wb["CICLO_EM_EXECUCAO"]["C13"] = max(0, 2400 - vigente)
    for nome, conteudo in celulas.items():
        aba, celula = nome.split("__")
        wb[aba][celula] = conteudo
    return wb


def _itens(**k):
    return _c4_por_ciclo("Itens Consumidos", **{"historico": False, "vigente": 100, **k})


def _pcs(**k):
    return _c4_por_ciclo("PC (Pedidos de Compra)", **{"historico": True, "vigente": 100, **k})


CENARIOS = {
    # nome: (Coleta, situação, valor exibido, formaliza, trecho do motivo)
    "mr_validado": (lambda: _mr(M=1000, P=1000), OFICIAL, 10900, False, "homologação"),
    "mr_divergente": (lambda: _mr(pago=2900, M=0), PRELIMINAR, 10790, False, "não fecham"),
    "mr_conferir": (lambda: _mr(pago=1500, M=1000, O=500), PRELIMINAR, 10350, False, "CONFERIR"),
    "c4_incremental": (_c4_incremental, OFICIAL, 1115000, True, ""),
    "c4_historico_igual": (lambda: _c4_incremental(historico=800000), OFICIAL, 1115000, True, ""),
    "c4_historico_e_mes_da_abertura_pago": (
        lambda: _c4_incremental(historico=800000, financeiro__C50=5000), OFICIAL, 1115000, True, ""),
    "c4_historico_diverge": (lambda: _c4_incremental(historico=799000), PRELIMINAR, 1115000, False, "histórico completo"),
    "c4_base_menor_que_saldo": (lambda: _c4_incremental(CONTROLE__G8=290000), PRELIMINAR, 305000, False, "supera o último"),
    "c4_pagou_mais_que_elegivel": (lambda: _c4_incremental(financeiro__C61=300001), PRELIMINAR, 1115000, False, "supera o valor elegível"),
    "c4_supressao": (lambda: _c4_incremental(CONTROLE__G19=-1000.25), OFICIAL, 1113999.75, True, ""),
    "c4_pcs": (lambda: _c4_incremental(CONTROLE__B1="PCs", itens_PC__A2="PC1", itens_PC__B2=datetime(2027, 3, 1),
                                       itens_PC__D2=12500, itens_PC__G2="Sim"), OFICIAL, 1115000, True, ""),
    "c4_sem_data": (lambda: _c4_incremental(CONTROLE__G14=None), INDISPONIVEL, None, False, ""),
    "c4_sem_conferencia_de_itens": (lambda: _c4_incremental(CONTROLE__G16="Não"), INDISPONIVEL, None, False, ""),
    "c4_quantidade_fracionada": (lambda: _c4_incremental(itens_Remanesc__BJ2=2400.33), OFICIAL, 1115002.06, True, ""),
    "c4_itens_sem_historico": (_itens, OFICIAL, 1095000, True, ""),
    "c4_itens_historico_igual": (lambda: _itens(historico=True), OFICIAL, 1095000, True, ""),
    "c4_itens_historico_diverge": (lambda: _itens(historico=True, c3=1590), PRELIMINAR, 1095000, False, ""),
    # Sem consumo no ciclo, o retroativo de Itens fica sem base (regra anterior à modalidade).
    "c4_itens_zero_digitado": (lambda: _itens(vigente=0), OFICIAL, 1095000, True, ""),
    "c4_itens_zero_declarado": (
        lambda: _itens(vigente=0, itens_Consumidos__M2=None, CICLO_EM_EXECUCAO__D6="Não"), OFICIAL, 1095000, True, ""),
    "c4_itens_consumo_nao_informado": (
        lambda: _itens(historico=True, vigente=0, itens_Consumidos__M2=None), PRELIMINAR, 1095000, False, ""),
    "c4_itens_aba_vazia": (
        lambda: _itens(vigente=0, itens_Consumidos__M2=None), INDISPONIVEL, None, False, ""),
    "c4_itens_zero_posicao_diverge": (
        lambda: _itens(vigente=0, CICLO_EM_EXECUCAO__C13=2300), PRELIMINAR, 1095000, False, "posição física"),
    "c4_fin_zero_digitado": (
        lambda: _c4_incremental(financeiro__C61=0, CICLO_EM_EXECUCAO__C13=2400), OFICIAL, 1115000, True, ""),
    "c4_fin_mes_vazio": (
        lambda: _c4_incremental(financeiro__C61=None, CICLO_EM_EXECUCAO__C13=2400), PRELIMINAR, 1115000, False, ""),
    "c4_fin_zero_posicao_diverge": (lambda: _c4_incremental(financeiro__C61=0), PRELIMINAR, 1115000, False, "posição física"),
    "c4_pcs_zero_declarado": (
        lambda: _pcs(historico=False, vigente=0, cobertura_temporal__B15=datetime(2027, 12, 31)),
        OFICIAL, 1095000, True, ""),
    "c4_pcs_zero_nao_declarado": (
        lambda: _pcs(vigente=0), PRELIMINAR, 1095000, False, ""),
    # Os PCs anteriores e a data de conferência não explicam os 100 que faltam na posição física.
    "c4_pcs_zero_posicao_diverge": (
        lambda: _pcs(vigente=0, cobertura_temporal__B15=datetime(2027, 12, 31), CICLO_EM_EXECUCAO__C13=2300),
        PRELIMINAR, 1095000, False, "posição física"),
    "c4_pcs_aba_vazia": (lambda: _pcs(historico=False, vigente=0), INDISPONIVEL, None, False, ""),
    "c4_itens_consumo_maior_que_elegivel": (lambda: _itens(vigente=2500), PRELIMINAR, 1095000, False, "posição física"),
    "c4_itens_posicao_diverge": (lambda: _itens(CICLO_EM_EXECUCAO__C13=2250), PRELIMINAR, 1095000, False, "posição física"),
    "c4_itens_supressao": (lambda: _itens(CONTROLE__G19=-1000.25), OFICIAL, 1093999.75, True, ""),
    "c4_pcs_historico_igual": (_pcs, OFICIAL, 1095000, True, ""),
    "c4_pcs_historico_diverge": (lambda: _pcs(c3=1592), PRELIMINAR, 1095000, False, "histórico completo"),
    # PD-5: a base informada já contém o reajuste em apuração (R$ 15.000,00 seriam somados de novo).
    "c4_dup_teto": (lambda: _c4_incremental(CONTROLE__G8=1115000), PRELIMINAR, 1130000, False, "duplicidade"),
    "c4_dup_pcs_historico": (lambda: _pcs(CONTROLE__G8=1095000), PRELIMINAR, 1110000, False, "duplicidade"),
    "c4_itens_dup_historico": (
        lambda: _itens(historico=True, CONTROLE__G8=1095000), PRELIMINAR, 1110000, False, "duplicidade"),
    "c4_dup_declarada": (
        lambda: _pcs(historico=False, CONTROLE__G8=1095000, CONTROLE__G15="Não"), INDISPONIVEL, None, False, ""),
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
    # No método Itens a base é física, e o total fica na coluna correspondente.
    assert r["D108" if "itens" in nome else "C108"].value == (valor if valor is not None else "—")
    resultado, _ = processar_coleta_oficial_runtime(destino.read_bytes())
    if nome.startswith("c4_itens") and rotulo == OFICIAL:
        # O remanescente oficial é a posição medida, nunca o contratado menos só o consumo de C4.
        m = load_workbook(destino, data_only=True)["MEMORIA_RESULTADOS"]
        esperado = (2400, 240000, 315000) if "zero" in nome else (2300, 230000, 301875)
        assert (m["B35"].value, m["C35"].value, m["D35"].value) == esperado
        # Consumo zero comprovado: retroativo zero (e não vazio) no Excel.
        assert not ("zero" in nome) or (m["D14"].value, m["B16"].value) == (0, 0)
        assert resultado["reconciliacao_xls_python"]["status_geral"] == "CONCILIADO"
    decisao = situacao_vta(resultado)
    assert rotulo_situacao_vta(resultado) == rotulo, decisao["motivo"]
    assert vta_para_exibicao(resultado) == (pytest.approx(valor) if valor is not None else None)
    assert decisao["formaliza"] is formaliza and trecho in decisao["motivo"]
    oficial = valor if rotulo == OFICIAL else None
    assert resultado["valor_atualizado_contrato"] == resultado["resultado_consolidado"]["vta"] == oficial
    if "zero" in nome and rotulo == OFICIAL and "itens" not in nome:
        assert r["C9"].value == 0 and resultado["valor_represado_a_pagar"] == 0
    if nome.startswith("c4_") and formaliza:
        # No Termo, as parcelas do Quadro 3 têm de somar o VTA oficial.
        from docx import Document
        from _templates_documentos import gerar_termo_apostila
        quadro = next(t for t in Document(BytesIO(gerar_termo_apostila(resultado))).tables
                      if t.rows[-1].cells[0].text.startswith("Total (A + B"))
        numeros = [float(re.sub(r"[^0-9,-]", "", linha.cells[2].text.replace("−", "-")).replace(",", ".")) for linha in quadro.rows[1:]]
        assert round(sum(numeros[:-1]), 2) == numeros[-1] == valor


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
