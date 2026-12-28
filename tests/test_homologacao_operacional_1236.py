"""Homologação operacional 12.36 / Coleta 12.17 como teste permanente.

Parte 1 (sempre): os construtores portados para
``tools/auditoria_economica/homologacao_1236.py`` reproduzem, célula a célula, as
entradas das seis Coletas entregues na homologação (registro de preenchimento
copiado em ``tests/data/homologacao_1236``) — os dados de entrada são preservados.

Parte 2 (opt-in, ``RUN_AUDITORIA_EXCEL=1`` ou ``RUN_AUDITORIA_LO=1``): gera, recalcula
no Excel nativo/LibreOffice e confere as seis Coletas e as variantes dirigidas da
RP-1 (docs/REGRAS_PRIMARIAS_CL8US.md). Derivação manual do cenário 02 (VU A = 100,
B = 200; fatores C1..C3 = 1,10, C4 = 1,32 com efeito em 01/04/2026):

* execução C0..C3 = 2.000 + 2.200 + 2.200 + 2.200 (PCs ao valor + reconhecido);
* execução C4 pela E3 = (5 A + 2 B) x VU C3 + (10 A + 3 B) x VU C4 = 990 + 2.112;
* saldo = 45 x 132 + 35 x 264 = 15.180;
* VTA = 26.882,00. PC-011 (700 x 0,32 = 224) está dentro da execução física de C4:
  potencial apurado 224, já contemplado 224, parcela adicional 0.
* V2 (sem posição): saldo pela abertura E3 = 5 x 110 + 55 x 132 + 2 x 220 + 38 x 264
  = 18.282; execução C0..C3 = 8.600; VTA 26.882 (o PC-011 está na abertura).
* V3 (PC-007, C3, não pago): T22 perde o reconhecido 110 e o potencial 110 entra como
  parcela adicional — VTA 26.882; reconhecido 978 - 110 = 868.
* V1/V4 (PC-011 pago): o reajuste 224 vira reconhecido; VTA 26.882.
Antes da correção (checkpoint f9c591c): 02, V2 e V3 davam 27.106,00 (dupla contagem).
"""
from __future__ import annotations

import json
import os
import sys
from pathlib import Path

import pytest

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "tools" / "auditoria_economica"))
REGISTRO = RAIZ / "tests" / "data" / "homologacao_1236" / "registro_preenchimento.json"
OPT_IN = os.environ.get("RUN_AUDITORIA_LO") == "1" or os.environ.get("RUN_AUDITORIA_EXCEL") == "1"


@pytest.fixture(scope="module")
def hm():
    import homologacao_1236
    return homologacao_1236


@pytest.mark.parametrize("nome", [
    "01_Financeiro_Valido.xlsx", "02_PCs_Valido.xlsx", "03_Itens_Valido.xlsx",
    "04_Financeiro_Bloqueio.xlsx", "05_PCs_Bloqueio.xlsx", "06_Itens_Bloqueio.xlsx",
])
def test_construtores_preservam_as_entradas_homologadas(hm, nome):
    registro = json.loads(REGISTRO.read_text(encoding="utf-8"))["arquivos"][nome]
    log = hm.construir(nome).log
    assert [(e["aba"], e["celula"], e["valor"]) for e in log] == [
        (e["aba"], e["celula"], e["valor"]) for e in registro]


def test_variantes_so_mudam_as_entradas_declaradas(hm):
    base = {(e["aba"], e["celula"]): e["valor"] for e in hm.construir("02_PCs_Valido.xlsx").log}
    v3 = {(e["aba"], e["celula"]): e["valor"] for e in hm.construir(
        "V3_PC007_ciclo_anterior_nao_pago.xlsx").log}
    assert {k for k in base.keys() | v3.keys() if base.get(k) != v3.get(k)} == {("itens_PC", "G8")}
    v2 = {(e["aba"], e["celula"]): e["valor"] for e in hm.construir("V2_abertura_sem_posicao.xlsx").log}
    assert set(base) - set(v2) == {("CICLO_EM_EXECUCAO", c) for c in ("D5", "D6", "C13", "C14")}
    assert all(base[k] == v for k, v in v2.items())


# ------------------------------------------------------------ opt-in (recálculo)
@pytest.fixture(scope="module")
def lidos(hm):
    if not OPT_IN:
        pytest.skip("Opt-in: RUN_AUDITORIA_EXCEL=1 (Excel nativo) ou RUN_AUDITORIA_LO=1.")
    caminhos = hm.gerar_e_recalcular([*hm.ARQUIVOS, *hm.VARIANTES])
    return {nome: hm.ler_completo(cam) for nome, cam in caminhos.items()}


def _igual(a, b):
    return isinstance(a, (int, float)) and abs(float(a) - b) <= 0.005


NOMES = [
    "01_Financeiro_Valido.xlsx", "02_PCs_Valido.xlsx", "03_Itens_Valido.xlsx",
    "04_Financeiro_Bloqueio.xlsx", "05_PCs_Bloqueio.xlsx", "06_Itens_Bloqueio.xlsx",
    "V1_PC011_pago.xlsx", "V2_abertura_sem_posicao.xlsx",
    "V3_PC007_ciclo_anterior_nao_pago.xlsx", "V4_PC007_nao_pago_PC011_pago.xlsx",
]


@pytest.mark.parametrize("nome", NOMES)
def test_coleta_homologada(hm, lidos, nome, tmp_path):
    r, esp = lidos[nome], hm.ESPERADOS[nome]
    if nome.startswith(("02_", "V2_")):
        # Mesma posição e teto nas duas rotas: 45 × 100 + 35 × 200.
        assert _igual(r["py.saldo_elegivel"], 11500), r["py.saldo_elegivel"]
    erros = [k for k, v in r.items() if isinstance(v, str) and v.startswith("#")]
    assert not erros, erros
    assert "py.erro" not in r and "py.erro2" not in r, r.get("py.erro") or r.get("py.erro2")
    if nome == "06_Itens_Bloqueio.xlsx":
        _conferir_pendencia_nos_dois_lados(r)
    else:
        assert r["py.status"] == "CONCILIADO"
    indisponivel = r["MEMORIA_RESULTADOS!AG2"]
    if esp["vta"] is None:
        # VTA oficialmente bloqueado: nenhuma parcela intermediária vira resultado.
        assert r["MEMORIA_RESULTADOS!B26"] in (None, "")
        assert r["py.vta"] is None and r["py.bloq"] is True
        assert r["py.vta_preliminar"] is None and r["py.cons_vta"] is None
        for c in ("C17", "C18", "C19", "C20", "C21"):
            assert r[f"RESULTADOS!{c}"] == indisponivel, c
    else:
        # RP-13: o mesmo valor homologado, no campo próprio da situação esperada.
        preliminar = "preliminar" in esp
        for chave in ("MEMORIA_RESULTADOS!B26", "RESULTADOS!B9", "RESULTADOS!C20",
                      *(("py.vta_preliminar",) if preliminar else ("py.vta", "py.cons_vta"))):
            assert _igual(r[chave], esp["vta"]), (chave, r[chave])
        if preliminar:
            assert r["py.vta"] is None and r["py.cons_vta"] is None, (r["py.vta"], r["py.cons_vta"])
        assert r["py.bloq"] is False
    _conferir_situacao_rp13(r, esp)
    if "retro" in esp:
        assert _igual(r["py.retro"], esp["retro"]) and _igual(r["RESULTADOS!C9"], esp["retro"])
    if "pos" in esp:
        positivo, contemplado, adicional = esp["pos"]
        assert _igual(r["MEMORIA_RESULTADOS!BP2"], positivo)
        # Potencial sempre destacado: o card mostra o positivo APURADO.
        assert _igual(r["RESULTADOS!D9"], positivo)
        if contemplado is not None:
            assert _igual(r["MEMORIA_RESULTADOS!BP4"], contemplado)
            assert _igual(r["MEMORIA_RESULTADOS!BP5"], adicional)
            assert _igual(r["MEMORIA_RESULTADOS!T39"], adicional)
            assert _igual(r["py.pot_positivo"], positivo)
            assert _igual(r["py.pot_contemplado"], contemplado)
            assert _igual(r["py.pot_vta"], adicional)
            # Cada parcela uma única vez: T25 = execução + saldo + adicional.
            t = {k: r[f"MEMORIA_RESULTADOS!{k}"] for k in ("T21", "T22", "T50", "T23", "T39")}
            assert _igual(round(sum(t.values()), 2), esp["vta"]), t
    # Rodam dentro destes casos para seguir no gate obrigatório, que confere o número de casos do arquivo.
    if nome in EFEITO_ALTERADO:
        _conferir_data_do_efeito_alterada(hm, tmp_path, nome, esp)
    if nome == "03_Itens_Valido.xlsx":
        for caso in CASAS_COM_ITEM_NOVO:
            _conferir_casas_do_preco_com_item_criado_por_aditivo(hm, tmp_path, caso)


def _conferir_pendencia_nos_dois_lados(r):
    """Itens com saldo contraditório e retroativo pendente (12.44): não há valor a comparar.

    Declarar CONCILIADO sem nenhum valor comparado seria aprovação indevida. Exige-se que a planilha e o
    Python retenham todos os valores e que o motivo da pendência seja explícito.
    """
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    import harness
    lido, _ = processar_coleta_oficial_runtime((harness.RUNS / "homolog_06_Itens_Bloqueio.xlsx").read_bytes())
    conferencia = lido["reconciliacao_xls_python"]
    assert r["py.status"] is None and conferencia["disponivel"] and not conferencia["sem_cache"]
    assert conferencia["divergencias_relevantes"] == [] and conferencia["campos"]
    assert [c for c in conferencia["campos"] if c["xls"] is not None or c["python"] is not None] == []
    assert lido["retroativo_itens"]["situacao"] == "PENDENTE" and lido["retroativo_itens"]["mensagem"]


def _conferir_situacao_rp13(r, esp):
    """Uma única situação por Coleta, declarada em ESPERADOS; fora do oficial, sem documentos."""
    if esp["vta"] is None:
        situacao, excel, rotulo = "indisponível", "INDISPONIVEL", "VTA INDISPONÍVEL — BASE INSUFICIENTE"
    elif "preliminar" in esp:
        situacao, excel, rotulo = "preliminar", "PRELIMINAR", "VTA PRELIMINAR — NÃO VALIDADO"
        assert r["RESULTADOS_DETALHE!B3"] == esp["preliminar"] and esp["preliminar"] in r["py.motivo"]
    else:
        situacao, excel, rotulo = "oficial", "OFICIAL", "VTA OFICIAL VALIDADO"
    assert (r["MEMORIA_RESULTADOS!CH5"], r["py.situacao"]) == (excel, situacao), r["py.motivo"]
    assert r["RESULTADOS!B8"] == r["py.rotulo"] == rotulo
    assert r["py.gerador_recusa"] is (not r["py.formaliza"])
    if situacao != "oficial":
        assert r["py.motivo"] and r["py.formaliza"] is False and r["py.formalizacao_habilitada"] == []


def _precos(co, linha, vu):
    for aba in ("itens_Remanesc", "itens_Consumidos"):
        co.wb[aba][f"C{linha}"] = vu


# Item criado por aditivo (N001, em C2) não tem preço original: a precisão dele é medida pelo preço de ingresso.
CASAS_COM_ITEM_NOVO = {
    "novo_quebrado": (lambda co: _precos(co, 3, 200.33), 23245.90),
    "antigo_quebrado": (lambda co: _precos(co, 2, 100.07), 23242.26),
    "novo_digitado": (lambda co: co.wb["historico_VU"].__setitem__("G3", 230), 23432.00),
}


def _conferir_casas_do_preco_com_item_criado_por_aditivo(hm, tmp_path, nome):
    mudar, vta = CASAS_COM_ITEM_NOVO[nome]
    co, arquivo = hm.construir("03_Itens_Valido.xlsx"), tmp_path / f"{nome}.xlsx"
    mudar(co)
    co.wb.save(arquivo)
    hm.recalcular([arquivo])
    r = hm.ler_completo(arquivo)
    assert r["MEMORIA_RESULTADOS!CH5"] == "PRELIMINAR" and r["py.vta"] is None, nome
    assert _igual(r["MEMORIA_RESULTADOS!B26"], vta) and _igual(r["py.vta_preliminar"], vta), nome


# Célula de parametros com o início do efeito do ciclo em apuração, e a de um ciclo que a geração deixou vazia.
EFEITO_ALTERADO = {"01_Financeiro_Valido.xlsx": ("H3", "H4"), "02_PCs_Valido.xlsx": ("H6", None),
                   "03_Itens_Valido.xlsx": ("H6", None)}


def _conferir_data_do_efeito_alterada(hm, tmp_path, nome, esp):
    """Trocar ou apagar a data que veio da geração derruba a validação; preencher a que veio vazia, não."""
    from datetime import date
    from openpyxl import load_workbook
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _retroativo_itens import MOTIVO_VTA_DATA_ALTERADA
    from _seguranca_documental import situacao_vta
    cel, vazia = EFEITO_ALTERADO[nome]
    variantes = {"trocada": (cel, date(2023, 7, 10) if cel == "H3" else date(2026, 6, 1))}
    if vazia:
        variantes |= {"apagada": (cel, None), "preenchida": (vazia, date(2024, 1, 1))}
    arquivos = {}
    for variante, (c, valor) in variantes.items():
        co, arquivos[variante] = hm.construir(nome), tmp_path / f"efeito_{variante}.xlsx"
        assert (co.wb["parametros"][c].value is None) is (variante == "preenchida")
        co.wb["parametros"][c] = valor
        co.wb.save(arquivos[variante])
    hm.recalcular([*arquivos.values()])
    for variante, arquivo in arquivos.items():
        wb = load_workbook(arquivo, data_only=True)
        s, m = wb["RESULTADOS"], wb["MEMORIA_RESULTADOS"]
        lido, _ = processar_coleta_oficial_runtime(arquivo.read_bytes())
        situacao = situacao_vta(lido)
        if variante == "preenchida":
            assert m["F339"].value is False and m["CH5"].value == "OFICIAL" and s["G6"].value == "VALIDADO"
            assert _igual(s["B9"].value, esp["vta"]) and situacao["formaliza"] is True, situacao
            continue
        assert m["F339"].value is True and m["CH5"].value != "OFICIAL", variante
        assert not str(s["G6"].value).startswith("VALIDADO") and s["C12"].value != "APURAÇÃO CONCLUÍDA", variante
        assert "foi alterada depois de gerada a Coleta" in s["C13"].value, variante
        assert situacao["formaliza"] is False and situacao["oficial"] is False, variante
        assert MOTIVO_VTA_DATA_ALTERADA in situacao["motivo"], (variante, situacao)


def test_pago_e_nao_pago_mesmo_vta(lidos):
    vtas = {n: lidos[n]["MEMORIA_RESULTADOS!B26"] for n in NOMES if n[:2] in ("02", "V1", "V2", "V3", "V4")}
    assert len(set(vtas.values())) == 1, vtas
