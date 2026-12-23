"""RP-13: só VTA validado chega a documento de formalização (Termo, minuta e DOU).

As Coletas são as fixtures sintéticas do repositório. A trava é provada nos
geradores reais e nas páginas, inclusive com arquivo de uma análise anterior.
"""
from __future__ import annotations

import ast
import io
from copy import deepcopy
from functools import lru_cache
from pathlib import Path

import pytest
import streamlit as st
from docx import Document
from streamlit.testing.v1 import AppTest

from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
from _estado_apuracao_upload import (
    CHAVE_ASSINATURA_UPLOAD, descartar_documentos_gerados, invalidar_estado_caso,
)
from _seguranca_documental import (
    CHAVE_VTA_EM_PREVIA, DOCUMENTOS_FORMALIZACAO, VtaNaoOficialError, documento_formalizacao_liberado,
    aplicar_trava_documental, exigir_vta_oficial, rotulo_vta, situacao_vta,
)
from _sumario_executivo import gerar_sumario_executivo, montar_dados_sumario_executivo
from _templates_documentos import gerar_despacho_saneador, gerar_termo_apostila

ROOT = Path(__file__).resolve().parents[1]
VALIDADA = "pre11_l1_consumidos_item_unico"      # VTA 2.602,40, VALIDADO
EM_REVISAO = "pre11_l1_financeiro"               # calculado, RESULTADOS = REVISE, sem bloqueio
DIVERGENTE = "coleta_11_pc"                      # VALIDADO no XLS, divergência Excel x Python
NAO_OFICIAIS = (EM_REVISAO, DIVERGENTE)
OBSOLETO = b"PK-documento-de-outra-analise"


@lru_cache(maxsize=None)
def _resultado(nome):
    conteudo = (ROOT / "tests/fixtures/coletas_compat" / f"{nome}.xlsx").read_bytes()
    return processar_coleta_oficial_runtime(conteudo)[0]


def _funcao(pagina, nome):
    """Função real da página, sem executar a interface."""
    arvore = ast.parse((ROOT / "pages" / pagina).read_text(encoding="utf-8"))
    # Só o que antecede a interface: imports, funções e constantes literais.
    corpo = [n for n in arvore.body if isinstance(n, (ast.Import, ast.ImportFrom, ast.FunctionDef))
             or (isinstance(n, ast.Try) and isinstance(n.body[0], ast.ImportFrom))
             or (isinstance(n, ast.Assign) and not any(isinstance(x, (ast.Name, ast.Call))
                 for x in ast.walk(n.value)))]
    ns = {"__name__": "pagina"}
    exec(compile(ast.Module(corpo, []), pagina, "exec"), ns)
    return ns[nome]


def _termo(res):
    return gerar_termo_apostila(res)


def _minuta(res):
    return _funcao("04_Relatorio_Global.py", "gerar_minuta_apostilamento_docx")({}, res)


def _dou(res):
    return _funcao("13_DOU.py", "gerar_docx_dou")("Valor Total Atualizado: R$ 2.602,40", res)


def _texto(docx):
    d = Document(io.BytesIO(docx))
    return " ".join([p.text for p in d.paragraphs]
                    + [c.text for t in d.tables for l in t.rows for c in l.cells])


def _pagina(nome, res, monkeypatch, **estado):
    monkeypatch.setattr(st, "page_link", lambda *a, **k: None)  # sem o app multipágina
    at = AppTest.from_file(str(ROOT / "pages" / nome), default_timeout=60)
    if res is not None:
        at.session_state["resultado_valor_global"] = res
        at.session_state["dados_admissibilidade"] = {}
    for chave, valor in estado.items():
        at.session_state[chave] = valor
    at.run()
    assert not at.exception
    return at


# ------------------------------------------------------------------ geradores
@pytest.mark.parametrize("gerador", [_termo, _minuta, _dou])
@pytest.mark.parametrize("nome", NAO_OFICIAIS)
def test_gerador_recusa_vta_nao_oficial(gerador, nome):
    assert _resultado(nome)["valor_atualizado_contrato"] is not None  # há valor calculado
    with pytest.raises(VtaNaoOficialError, match="Emissão bloqueada"):
        gerador(_resultado(nome))


@pytest.mark.parametrize("gerador", [_termo, _minuta, _dou])
def test_gerador_recusa_vta_indisponivel(gerador):
    res = _resultado(VALIDADA)
    res = {**res, "valor_atualizado_contrato": None,
           "resultado_consolidado": {**res["resultado_consolidado"], "vta": None}}
    with pytest.raises(VtaNaoOficialError, match="não está disponível"):
        gerador(res)


@pytest.mark.parametrize("gerador", [_termo, _minuta, _dou])
def test_vta_validado_continua_gerando(gerador):
    res = _resultado(VALIDADA)
    assert situacao_vta(res)["oficial"] is True
    texto = _texto(gerador(res))
    assert "2.602,40" in texto
    assert "PRÉVIA" not in texto and "não validado" not in texto


@pytest.mark.parametrize("mudanca", [
    {"formalizacao_bloqueada": True},
    {"bloqueios_formalizacao": ["pendência"]},
    {CHAVE_VTA_EM_PREVIA: True},
    {"suficiencia_resultados": {"resultados": {"vta": {"valido": False, "motivos": ["x"]}}}},
])
def test_cada_sinal_isolado_basta_para_bloquear(mudanca):
    base = {"resultado_consolidado": {"vta": 10.0, "status_confiabilidade": "VALIDADO"}}
    exigir_vta_oficial(base)
    with pytest.raises(VtaNaoOficialError):
        exigir_vta_oficial({**base, **mudanca})


def test_valor_preliminar_separado_nao_libera_formalizacao():
    """Compatível com a frente do VTA preliminar: ele pode existir, mas não formaliza."""
    res = {**_resultado(EM_REVISAO), "vta_preliminar": {"valor": 1.0}}
    assert not situacao_vta(res)["oficial"]
    with pytest.raises(VtaNaoOficialError):
        gerar_termo_apostila(res)


def test_selo_que_so_rebaixa_a_previa_fecha_os_tres_geradores(monkeypatch):
    import _sumario_executivo as sumario
    res = deepcopy(_resultado(VALIDADA))
    assert situacao_vta(res)["oficial"]
    monkeypatch.setattr(sumario, "montar_dados_sumario_executivo",
                        lambda *a, **k: {"sintese": {"vta": None, "vta_previa": 2602.40}})
    aplicar_trava_documental(res)
    monkeypatch.undo()
    assert not any(documento_formalizacao_liberado(res, c) for c in DOCUMENTOS_FORMALIZACAO)
    for gerador in (_termo, _minuta, _dou):
        with pytest.raises(VtaNaoOficialError):
            gerador(res)


# ----------------------------------------------------------------- interface
@pytest.mark.parametrize("nome", NAO_OFICIAIS)
def test_capacidades_fecham_so_os_documentos_de_formalizacao(nome):
    documentos = _resultado(nome)["capacidades"]["documentos"]
    assert not any(documentos[c]["habilitado"] for c in DOCUMENTOS_FORMALIZACAO)
    assert documentos["sumario_executivo"]["habilitado"]
    assert documentos["despacho_saneador"]["habilitado"]


@pytest.mark.parametrize("nome", NAO_OFICIAIS)
def test_pagina_dou_bloqueia_e_descarta_extrato_antigo(nome, monkeypatch):
    at = _pagina("13_DOU.py", _resultado(nome), monkeypatch,
                 arquivo_dou_docx=OBSOLETO, previa_dou="Valor antigo")
    assert "arquivo_dou_docx" not in at.session_state
    assert not at.text_area
    assert any("Extrato bloqueado" in w.value for w in at.warning)


def test_pagina_dou_gera_com_vta_oficial_e_sem_apuracao(monkeypatch):
    at = _pagina("13_DOU.py", _resultado(VALIDADA), monkeypatch)
    assert "2.602,40" in _texto(at.session_state["arquivo_dou_docx"])
    vazio = _pagina("13_DOU.py", None, monkeypatch)
    assert "[preencher campo]" in _texto(vazio.session_state["arquivo_dou_docx"])


def test_pagina_relatorio_bloqueia_minuta_e_rotula_o_valor(monkeypatch):
    at = _pagina("04_Relatorio_Global.py", _resultado(EM_REVISAO), monkeypatch,
                 arquivo_minuta_apostilamento_docx=OBSOLETO)
    assert "arquivo_minuta_apostilamento_docx" not in at.session_state
    assert any("Emissão bloqueada" in w.value for w in at.warning)
    assert "não validado" in " ".join(m.value for m in at.markdown)
    ok = _pagina("04_Relatorio_Global.py", _resultado(VALIDADA), monkeypatch)
    assert "2.602,40" in _texto(ok.session_state["arquivo_minuta_apostilamento_docx"])


def _downloads(at):
    return {e.proto.label for e in at.get("download_button")}, [b.label for b in at.button]


def test_central_nao_entrega_arquivo_de_formalizacao_sem_vta_oficial(monkeypatch):
    arquivos = dict(arquivo_termo_apostila_docx=OBSOLETO, arquivo_dou_docx=OBSOLETO)
    at = _pagina("06_Central_Arquivos.py", _resultado(EM_REVISAO), monkeypatch, **arquivos)
    baixar, botoes = _downloads(at)
    assert not baixar
    assert botoes.count("Bloqueado: VTA não validado") == 2
    ok = _pagina("06_Central_Arquivos.py", _resultado(VALIDADA), monkeypatch, **arquivos)
    assert len(ok.get("download_button")) == 2
    # Termo sem apuração atual (reprocessamento que falhou) também não é entregue.
    sem = _pagina("06_Central_Arquivos.py", None, monkeypatch, arquivo_termo_apostila_docx=OBSOLETO)
    assert not sem.get("download_button")


def test_troca_de_arquivo_e_reprocessamento_descartam_documentos():
    antigos = {c: OBSOLETO for c in ("arquivo_termo_apostila_docx", "arquivo_dou_docx",
               "arquivo_minuta_apostilamento_docx", "arquivo_despacho_saneador_docx",
               "arquivo_sumario_executivo_pdf")}
    estado = {CHAVE_ASSINATURA_UPLOAD: "a", "previa_dou": "texto", "resultado_valor_global": {}, **antigos}
    assert invalidar_estado_caso(estado, "b") is True
    assert estado == {CHAVE_ASSINATURA_UPLOAD: "b"}
    estado = {CHAVE_ASSINATURA_UPLOAD: "a", "previa_dou": "texto", **antigos}
    descartar_documentos_gerados(estado)
    assert estado == {CHAVE_ASSINATURA_UPLOAD: "a"}
    pagina = (ROOT / "pages/03_Valor_Global.py").read_text(encoding="utf-8")
    clique = pagina[pagina.index('key="processar_coleta_upload_docs"'):]
    assert clique.index("descartar_documentos_gerados(st.session_state)") < clique.index(
        "processar_coleta_oficial_runtime(conteudo_upload)")


# ------------------------------------------------------ documentos de análise
def _com_conferencia_pendente():
    """Apuração calculada cuja conferência econômica ficou pendente."""
    res = _resultado(VALIDADA)
    motivo = "Conferência econômica — diferença não esclarecida."
    vta = {"rotulo": "Valor Total Atualizado (VTA)", "estado_rotulo": "Pendente de confirmação",
           "valido": False, "motivos": [motivo]}
    return {**res, "formalizacao_bloqueada": True, "bloqueios_formalizacao": [motivo],
            "suficiencia_resultados": {"resultados": {"vta": vta}, "bloqueados": ["vta"]}}


def test_saneador_e_sumario_identificam_o_valor_nao_validado():
    res = _com_conferencia_pendente()
    texto = _texto(gerar_despacho_saneador(res))
    assert "Não existem pendências" not in texto and "SANEADO PARA FORMALIZAÇÃO" not in texto
    assert "Valor Total Atualizado do Contrato (em análise, não validado)" in texto
    assert "R$ 2.602,40 — PRÉVIA" in texto and "diferença não esclarecida" in texto
    sintese = montar_dados_sumario_executivo(res)["sintese"]
    assert sintese["vta"] is None and sintese["vta_previa"] == 2602.40
    assert gerar_sumario_executivo(res)[:5] == b"%PDF-"


def test_documentos_de_analise_validados_nao_ganham_ressalva():
    res = _resultado(VALIDADA)
    texto = _texto(gerar_despacho_saneador(res))
    assert "Valor Total Atualizado do Contrato R$ 2.602,40" in texto
    assert "não validado" not in texto and "PRÉVIA" not in texto
    assert rotulo_vta(res, "VTA") == "VTA"
    assert all(documento_formalizacao_liberado(res, c) for c in DOCUMENTOS_FORMALIZACAO)
