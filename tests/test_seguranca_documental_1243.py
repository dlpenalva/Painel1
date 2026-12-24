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
from _capacidades_apuracao import avaliar_suficiencia_resultados
from _resultado_consolidado import montar_resultado_consolidado
from _seguranca_documental import (
    CHAVE_VTA_EM_PREVIA, DOCUMENTOS_FORMALIZACAO, VtaNaoOficialError, documento_formalizacao_liberado,
    STATUS_VALIDADOS, aplicar_trava_documental, exigir_vta_oficial, rotulo_vta, situacao_vta,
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
    assert _resultado(nome)["vta_preliminar"] is not None
    assert _resultado(nome)["valor_atualizado_contrato"] is None
    assert _resultado(nome)["resultado_consolidado"]["vta"] is None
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


CORTE = "2026-12-18"
IDENTIDADE = {"status": "VALIDADO", "impede_formalizacao": False, "quadro_fiscal": True,
              "base_original": 100.0, "execucao": 60.0, "saldo_original": 40.0, "diferenca": 0.0,
              "corte": CORTE, "cobertura": CORTE}


def _apuracao(status="VALIDADO", **mudancas):
    """Apuração mínima com todas as evidências positivas, montada pelo consolidado real."""
    selos = {"geral": status, "vta": "CALCULADO — CONFERIR", "valores": {"retroativo_oficial": 5.0}}
    res = {
        "diagnostico_coleta": {"metadados": {
            "status_resultados": selos, "formula_status_resultados_presente": True}},
        "status_resultados": selos, "valor_atualizado_contrato": 105.0, "valor_represado_a_pagar": 5.0,
        "controle": {"modo": "financeiro", "ciclo_vigente": "C1"},
        "memoria_por_ciclo": {"vta": {"metodo": "financeiro"}},
        "politica_entrega_segura": {"status": "PRONTO_PARA_VALIDACAO_FISCAL", "pode_confirmar": True,
            "pendencias": [], "bloqueios": [], "ciclos_apuracao": ["C1"],
            "indices": [{"ciclo": "C1", "completo": True, "indice_acumulado": 0.05}]},
        "reconciliacao_xls_python": {"status_geral": "CONCILIADO"},
        "formalizacao_bloqueada": False, "bloqueios_formalizacao": [], **mudancas,
    }
    res["resultado_consolidado"] = montar_resultado_consolidado(res)
    res["suficiencia_resultados"] = avaliar_suficiencia_resultados(res)
    return res


def _aninhar(res, caminho, valor):
    res = deepcopy(res)
    alvo = res
    *pais, ultimo = caminho.split(".")
    for p in pais:
        alvo = alvo[p]
    if valor is AUSENTE:
        alvo.pop(ultimo, None)
    else:
        alvo[ultimo] = valor
    return res


AUSENTE = object()


@pytest.mark.parametrize("status", STATUS_VALIDADOS)
def test_status_validado_com_todas_as_evidencias_autoriza(status):
    s = situacao_vta(_apuracao(status))
    assert s["oficial"] and s["formaliza"] and s["motivo"] == ""


@pytest.mark.parametrize("status", [
    "CONFERIR", "ESTIMADO", "BASE INSUFICIENTE", "PENDENTE DE CONFIRMAÇÃO", "REVISE",
    "PRÉVIA", "EM ANÁLISE", "PRELIMINAR", "INDISPONÍVEL", "HOMOLOGADO", "OK", "", None,
])
def test_status_nao_validado_desconhecido_ou_ausente_nao_autoriza(status):
    res = _apuracao(status)
    assert res["resultado_consolidado"]["vta"] == 105.0       # o valor existe e continua visível
    s = situacao_vta(res)
    assert not s["oficial"] and not s["formaliza"] and s["motivo"]
    for gerador in (_termo, _minuta, _dou):
        with pytest.raises(VtaNaoOficialError):
            gerador(res)


def test_vocabulario_canonico_inteiro_esta_classificado():
    """Status novo no consolidado precisa de decisão expressa aqui."""
    from _resultado_consolidado import _STATUS_OFICIAL_PARA_PAINEL
    autoriza = {s for s in _STATUS_OFICIAL_PARA_PAINEL if situacao_vta(_apuracao(s))["oficial"]}
    assert autoriza == set(STATUS_VALIDADOS)
    assert set(_STATUS_OFICIAL_PARA_PAINEL) - autoriza == {
        "ESTIMADO", "REVISE", "CONFERIR", "BASE INSUFICIENTE", "PENDENTE DE CONFIRMAÇÃO"}


@pytest.mark.parametrize("caminho, valor", [
    ("formalizacao_bloqueada", True),
    ("bloqueios_formalizacao", ["pendência"]),
    ("campos_nao_confiaveis_documentos", ["VTA_FINAL"]),
    ("conferencia_economica", {"status": "PENDENTE"}),
    ("conferencia_economica", {"status": "NAO_CONFERIVEL", "impede_formalizacao": True}),
    (CHAVE_VTA_EM_PREVIA, True),
    ("status_resultados.vta", "INCOMPLETO — CÁLCULO MANUAL REQUERIDO"),
    ("status_resultados.vta", AUSENTE),
    ("suficiencia_resultados", AUSENTE),
    ("suficiencia_resultados.resultados.vta.valido", AUSENTE),
    ("suficiencia_resultados.resultados.vta.valido", False),
    ("resultado_consolidado.status_apuracao", AUSENTE),
    ("resultado_consolidado.status_apuracao.conclusivo", False),
    ("resultado_consolidado.status_apuracao.codigo", "ESTIMADO"),
    ("resultado_consolidado.status_apuracao.origem", "motor_canonico_python"),
    ("resultado_consolidado.status_apuracao.origem", "origem_nova"),
    ("resultado_consolidado.status_confiabilidade", AUSENTE),
    ("resultado_consolidado.vta", None),
    ("resultado_consolidado.vta", "105,00"),
    ("resultado_consolidado", AUSENTE),
])
def test_basta_faltar_uma_evidencia_positiva(caminho, valor):
    base = _apuracao()
    exigir_vta_oficial(base)
    with pytest.raises(VtaNaoOficialError):
        exigir_vta_oficial(_aninhar(base, caminho, valor))


def test_requisito_obrigatorio_ausente_impede_o_documento_sem_desqualificar_o_vta():
    res = _aninhar(_apuracao(), "suficiencia_resultados.formalizacao_possivel", False)
    s = situacao_vta(res)
    assert s["oficial"] is True and s["formaliza"] is False
    assert rotulo_vta(res, "VTA") == "VTA"


def test_pendencia_complementar_preserva_o_vta_validado():
    res = _apuracao(conferencia_economica={"status": "NAO_CONFERIVEL", "impede_formalizacao": False},
                    campos_nao_confiaveis_documentos=["RETRO_PC"])
    res["politica_entrega_segura"]["pendencias"] = ["Informação complementar não aplicável."]
    res["resultado_consolidado"] = montar_resultado_consolidado(res)
    assert res["resultado_consolidado"]["ressalvas"]
    exigir_vta_oficial(res)


def test_base_insuficiente_so_e_complementar_com_o_contrato_integralmente_conferido():
    exigir_vta_oficial(_apuracao("BASE INSUFICIENTE", conferencia_economica=IDENTIDADE))
    for falha in ({"diferenca": 0.01}, {"saldo_original": 39.99}, {"cobertura": None},
                  {"cobertura": "2026-11-30"}, {"quadro_fiscal": None}, {"execucao": None},
                  {"impede_formalizacao": True}):
        with pytest.raises(VtaNaoOficialError):
            exigir_vta_oficial(_apuracao(
                "BASE INSUFICIENTE", conferencia_economica={**IDENTIDADE, **falha}))
    # Diferença encontrada (CONFERIR) e saldo estimado atingem o próprio VTA.
    for status in ("CONFERIR", "ESTIMADO"):
        assert not situacao_vta(_apuracao(status, conferencia_economica=IDENTIDADE))["oficial"]


def test_trava_alinha_o_painel_quando_a_situacao_nao_autoriza():
    res = _apuracao("CONFERIR")
    assert res["resultado_consolidado"]["formalizacao"]["status"] == "SEM BLOQUEIO"
    res["capacidades"] = {"documentos": {
        c: {"habilitado": True} for c in (*DOCUMENTOS_FORMALIZACAO, "sumario_executivo")}}
    aplicar_trava_documental(res)
    formalizacao = res["resultado_consolidado"]["formalizacao"]
    assert formalizacao["status"] == "AGUARDA CONFIRMAÇÃO" and "CONFERIR" in formalizacao["mensagem"]
    documentos = res["capacidades"]["documentos"]
    assert not any(documentos[c]["habilitado"] for c in DOCUMENTOS_FORMALIZACAO)
    assert documentos["sumario_executivo"]["habilitado"]


@pytest.mark.parametrize("campo", ["vta_preliminar", "vta_calculado", "vta_oficial"])
def test_campo_preliminar_em_qualquer_lugar_nunca_autoriza(campo):
    """Contrato com a frente do VTA preliminar: campos novos não são evidência."""
    res = _apuracao("PRELIMINAR")
    res[campo] = 105.0
    res["resultado_consolidado"][campo] = {"valor": 105.0, "status": "VALIDADO"}
    assert not situacao_vta(res)["formaliza"]


def test_valor_preliminar_separado_nao_libera_formalizacao():
    """Compatível com a frente do VTA preliminar: ele pode existir, mas não formaliza."""
    res = {**_resultado(EM_REVISAO), "vta_preliminar": {"valor": 1.0}}
    assert not situacao_vta(res)["oficial"]
    with pytest.raises(VtaNaoOficialError):
        gerar_termo_apostila(res)


@pytest.mark.parametrize("previa", [None, 0.0, 374.68])
def test_campo_preliminar_isolado_nunca_autoriza_documento(previa):
    resultado = {"resultado_consolidado": {"vta": None}, "vta_preliminar": previa}
    decisao = situacao_vta(resultado)
    assert decisao["situacao"] == ("indisponível" if previa is None else "preliminar")
    assert not decisao["oficial"]
    with pytest.raises(VtaNaoOficialError):
        exigir_vta_oficial(resultado)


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
    assert "Valor Total Atualizado do Contrato (preliminar, não validado)" in texto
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
