"""Correção emergencial: retroativo do método Itens no Termo, na minuta e na trava documental.

Defeito: o Termo somava (valor atualizado − valor original) de todos os ciclos com consumo e
reapresentava reajustes já concedidos (R$ 143.125,00 em vez de R$ 625,00), com VTA correto.
Os dados são sintéticos e os valores são lidos do DOCX gerado.
"""
from __future__ import annotations

import ast
import io
from copy import deepcopy
from decimal import Decimal
from pathlib import Path

import pytest
from docx import Document
from openpyxl import Workbook

import _retroativo_itens as ri
from _leitor_masterfile_v10 import _ler_itens_consumidos_v10
from _objeto_processo_reajuste import CHAVE_OBJETO_PROCESSO, montar_objeto_processo_reajuste
from _seguranca_documental import (
    DOCUMENTOS_FORMALIZACAO, VtaNaoOficialError, aplicar_trava_documental, documento_formalizacao_liberado,
    situacao_vta, vta_para_exibicao,
)
from _templates_documentos import ROTULO_RETROATIVO_ITENS, _renderizar_termo_apostila, gerar_despacho_saneador, gerar_termo_apostila
from test_seguranca_documental_1243 import VALIDADA, _dou, _minuta, _resultado

ROOT = Path(__file__).resolve().parents[1]
CORTE = "2027-12-31"


def _leitura(percentuais, consumo, *, em_apuracao, vu=100.0, antes=None, efeitos=None, ajustes=None, corte=CORTE,
             precos=True):
    """percentuais e consumo: {"C1": ...}; consumo ausente = célula vazia."""
    por_ciclo, fator, vus = {}, Decimal(1), {"VU_C0": vu}
    for n in range(5):
        c, inicio = f"C{n}", f"{2023 + n}-01-01"
        pct = percentuais.get(c)
        fator *= 1 + Decimal(str(pct or 0))
        por_ciclo[c] = dict(percentual_reajuste=0 if n == 0 else pct,
                            fator_acumulado=float(fator) if n == 0 or pct is not None else None,
                            computar_nesta_apuracao="Sim" if c in em_apuracao else "Nao", data_inicio=inicio,
                            situacao="❌ PRECLUSO" if n and pct == 0 and c not in em_apuracao else "TEMPESTIVO",
                            inicio_efeito_financeiro=(efeitos or {}).get(c, inicio if n else None))
        if n and pct is not None:
            # Como o ROUND da planilha: 55,495 é 55,50, e não 55,49 do arredondamento binário.
            vus[f"VU_{c}"] = float((Decimal(str(vu)) * fator).quantize(Decimal("0.01"), "ROUND_HALF_UP"))
    consumos = {f"C{n}": dict(qtd=consumo.get(f"C{n}"), valor=None) for n in range(5)}
    item = dict(item="I1", qtd_contratada=100000, vu_original=vu, consumos=consumos, **(
        {"antes_do_efeito": antes} if antes else {}))
    leitura = dict(
        ok=True, controle=dict(modo="d", ciclo_vigente=max(em_apuracao, default="C1"), data_corte=corte),
        parametros_v10=dict(por_ciclo=por_ciclo),
        itens_consumidos_v10=dict(itens=[item], **({"ajustes_execucao": ajustes} if ajustes else {})),
        historico_vu=dict(itens=[dict(item="I1", vu_original=vu, vu_ciclos=vus)] if precos else []),
        status_resultados=dict(vta="CALCULADO"))
    leitura[CHAVE_OBJETO_PROCESSO] = montar_objeto_processo_reajuste(leitura)
    return leitura


def _avaliacao(leitura):
    return leitura[CHAVE_OBJETO_PROCESSO]["memoria_por_ciclo"]["retroativo_itens"]


def _paragrafo(docx, inicio):
    return next(p.text for p in Document(io.BytesIO(docx)).paragraphs if p.text.startswith(inicio))


def _termo_23(leitura):
    return _paragrafo(_renderizar_termo_apostila(leitura), "2.3.")


FORMALIZADO = dict(percentuais={"C1": .25, "C2": 0, "C3": 0, "C4": .05},
                   consumo={"C0": 800, "C1": 2000, "C2": 2000, "C3": 1600, "C4": 100}, em_apuracao={"C4"})


def test_caso_1_reajuste_formalizado_nao_volta_no_termo():
    leitura = _leitura(**FORMALIZADO)
    assert _termo_23(leitura) == (
        "2.3. O retroativo resultante da atualização do consumo declarado corresponde a R$ 625,00.")
    texto = "\n".join(p.text for p in Document(io.BytesIO(_renderizar_termo_apostila(leitura))).paragraphs)
    assert "143.125" not in texto
    avaliacao = _avaliacao(leitura)
    assert (avaliacao["situacao"], avaliacao["valor"]) == (ri.VALIDADO, 625.0)
    assert avaliacao["por_ciclo"] == {"C1": 0, "C2": 0, "C3": 0, "C4": 625.0} and avaliacao["conferido_por_precos"]
    # A base do VTA não muda: só o retroativo deixa de reapresentar reajustes concedidos.
    ciclos = leitura[CHAVE_OBJETO_PROCESSO]["memoria_por_ciclo"]["ciclos"]
    blocos = [c["retroativo"]["consumidos"] for c in ciclos]
    assert [b["valor_atualizado"] for b in blocos] == [80000, 250000, 250000, 200000, 13125]
    assert [b["retroativo"] for b in blocos] == [0, 0, 0, 0, 625]


def test_caso_2_primeiro_reajuste_sem_consumo_anterior_ao_efeito():
    leitura = _leitura({"C1": .1}, {"C0": 50, "C1": 100}, em_apuracao={"C1"})
    assert "R$ 1.000,00" in _termo_23(leitura)
    # Coleta real do repositório, do upload ao DOCX: mesmo valor publicado antes da correção.
    resultado = _resultado(VALIDADA)
    assert resultado["retroativo_itens"]["situacao"] == ri.VALIDADO
    assert "corresponde a R$ 51,20." in _paragrafo(gerar_termo_apostila(resultado), "2.3.")


ANTES = dict(percentuais={"C1": .1, "C2": .1, "C3": .1}, consumo={"C0": 200, "C1": 150, "C2": 150, "C3": 100},
             em_apuracao={"C3"}, efeitos={"C3": "2026-04-01"})


def test_caso_3_consumo_anterior_ao_efeito():
    assert "R$ 726,00" in _termo_23(_leitura(**ANTES, antes={"C3": 40}))  # 60 × (133,10 − 121,00)
    sem_prova = _leitura(**ANTES)
    assert _avaliacao(sem_prova)["situacao"] == ri.PENDENTE and _avaliacao(sem_prova)["valor"] is None
    texto = _termo_23(sem_prova)
    assert "itens_Consumidos!AS" in texto and "R$" not in texto and "Não há" not in texto
    # Zero digitado é resposta; vazio não é.
    assert _avaliacao(_leitura(**ANTES, antes={"C3": 0}))["valor"] == 1210.0


@pytest.mark.parametrize("antes", [101, -1, "40"])
def test_quantidade_anterior_ao_efeito_invalida(antes):
    assert _avaliacao(_leitura(**ANTES, antes={"C3": antes}))["situacao"] == ri.PENDENTE


def test_efeito_no_meio_do_mes_e_efeito_posterior_ao_corte():
    dados = {**ANTES, "efeitos": {"C3": "2026-01-15"}}
    assert _avaliacao(_leitura(**dados))["situacao"] == ri.PENDENTE
    dados = {**ANTES, "efeitos": {"C3": "2026-04-01"}, "corte": "2026-03-31"}
    assert (_avaliacao(_leitura(**dados))["situacao"], _avaliacao(_leitura(**dados))["valor"]) == (ri.ZERO, 0)


CONJUNTO = dict(percentuais={"C1": .1, "C2": .1}, em_apuracao={"C1", "C2"})


def test_caso_4_dois_ciclos_em_apuracao_sem_sobreposicao():
    # C1: 50 × (110 − 100); C2: 100 × (121 − 100). Nada pago dos dois reajustes.
    leitura = _leitura(consumo={"C0": 10, "C1": 50, "C2": 100}, **CONJUNTO)
    assert _avaliacao(leitura)["por_ciclo"] == {"C1": 500, "C2": 2100, "C3": 0, "C4": 0}
    assert "R$ 2.600,00" in _termo_23(leitura)
    # Antes do efeito de C2, o consumo já deve o reajuste de C1: 40 × (110 − 100) + 60 × (121 − 100).
    parcial = _leitura(consumo={"C1": 50, "C2": 100}, antes={"C2": 40}, efeitos={"C2": "2025-04-01"}, **CONJUNTO)
    assert _avaliacao(parcial)["por_ciclo"]["C2"] == 400 + 1260
    # Efeito de C1 depois do início de C2: os dados não separam as parcelas.
    sobreposto = _leitura(consumo={"C1": 0, "C2": 100}, efeitos={"C1": "2025-02-01"}, antes={"C1": 0}, **CONJUNTO)
    assert _avaliacao(sobreposto)["situacao"] == ri.PENDENTE


def test_caso_5_ciclo_intermediario_precluso():
    # C2 precluso (0%): em apuração ou não, só C3 gera retroativo, sobre o preço de C1.
    for em_apuracao in ({"C3"}, {"C2", "C3"}):
        leitura = _leitura({"C1": .1, "C2": 0, "C3": .1}, {"C1": 50, "C2": 70, "C3": 100}, em_apuracao=em_apuracao)
        assert _avaliacao(leitura)["por_ciclo"] == {"C1": 0, "C2": 0, "C3": 1100, "C4": 0}
        assert "R$ 1.100,00" in _termo_23(leitura)
    # Precluso entre dois em apuração: o consumo dele deve só o reajuste de C1.
    leitura = _leitura({"C1": .1, "C2": 0, "C3": .1}, {"C1": 0, "C2": 70, "C3": 0}, em_apuracao={"C1", "C2", "C3"},
                       efeitos={"C2": None})
    assert _avaliacao(leitura)["por_ciclo"]["C2"] == 700


def test_caso_6_zero_comprovado_e_desconhecido_sao_distintos():
    zero = _leitura({"C1": .1}, {"C0": 50, "C1": 0}, em_apuracao={"C1"})
    assert (_avaliacao(zero)["situacao"], _avaliacao(zero)["valor"]) == (ri.ZERO, 0)
    assert "corresponde a R$ 0,00." in _termo_23(zero)
    vazio = _leitura({"C1": .1}, {"C0": 50}, em_apuracao={"C1"})
    assert (_avaliacao(vazio)["situacao"], _avaliacao(vazio)["valor"]) == (ri.PENDENTE, None)
    texto = _termo_23(vazio)
    assert "digite 0" in texto and "R$" not in texto
    # Só preclusos: nada devido, com ou sem consumo informado.
    assert _avaliacao(_leitura({"C1": 0}, {"C0": 50}, em_apuracao={"C1"}))["situacao"] == ri.ZERO


def test_ciclo_posterior_fora_da_apuracao_com_consumo_fica_pendente():
    leitura = _leitura({"C1": .1, "C2": .1}, {"C1": 50, "C2": 30}, em_apuracao={"C1"})
    assert _avaliacao(leitura)["situacao"] == ri.PENDENTE


def test_preco_do_item_fora_da_cadeia_de_fatores_fica_pendente():
    """Item incluído com preço já reajustado: aplicar o fator integral reajustaria de novo."""
    leitura = _leitura(**FORMALIZADO)
    dados = {k: v for k, v in leitura.items() if k != CHAVE_OBJETO_PROCESSO}
    dados["historico_vu"]["itens"][0]["vu_ciclos"] = {"VU_C2": 100.0, "VU_C3": 100.0, "VU_C4": 105.0}
    assert _avaliacao({CHAVE_OBJETO_PROCESSO: montar_objeto_processo_reajuste(dados)})["situacao"] == ri.PENDENTE


def test_deducao_no_ciclo_em_apuracao():
    ajuste = {"C4": dict(ciclo="C4", tipo="Glosa", tipo_bruto="Dedução definitiva", valor_bruto=2500.0,
                         valor_vazio=False)}
    assert _avaliacao(_leitura(**FORMALIZADO, ajustes=ajuste))["valor"] == 500.0  # (12.500 − 2.500) × 5%
    ajuste = {"C2": dict(ajuste["C4"], ciclo="C2", valor_bruto=100.0)}
    conjunto = _leitura(consumo={"C1": 50, "C2": 100}, ajustes=ajuste, **CONJUNTO)
    assert _avaliacao(conjunto)["situacao"] == ri.PENDENTE


def test_caso_7_financeiro_e_pcs_nao_passam_pela_nova_regra():
    for modo in ("principal", "pc"):
        leitura = _leitura(**FORMALIZADO)
        dados = {k: v for k, v in leitura.items() if k != CHAVE_OBJETO_PROCESSO}
        dados["controle"]["modo"] = modo
        memoria = montar_objeto_processo_reajuste(dados)["memoria_por_ciclo"]
        assert "retroativo_itens" not in memoria
        # Consumo residual permanece como estava e não serve de fonte a outro método.
        assert memoria["ciclos"][4]["retroativo"]["consumidos"]["retroativo"] == 3125.0
    for metodo in ("financeiro", "pc"):
        assert ri.pendencia_para_formalizar(
            {"resultado_consolidado": {"metodo": {"codigo": metodo}}, "retroativo_itens": None}) is None


def _pendente(avaliacao):
    resultado = deepcopy(_resultado(VALIDADA))
    if avaliacao is None:
        resultado.pop("retroativo_itens")
    else:
        resultado["retroativo_itens"] = avaliacao
    return resultado


@pytest.mark.parametrize("avaliacao", [
    None, ri._saida(ri.PENDENTE, ["C1: consumo a confirmar."]), ri._saida(ri.INDISPONIVEL, [ri.MOTIVO_SEM_CONSUMO]),
    {"situacao": "DESCONHECIDA"},
])
def test_vta_correto_nao_comprova_o_retroativo(avaliacao):
    """Sem retroativo validado, os três documentos de formalização param e o VTA continua oficial."""
    resultado = _pendente(avaliacao)
    situacao = situacao_vta(resultado)
    assert situacao["oficial"] and not situacao["formaliza"] and situacao["retroativo_pendente"]
    assert "retroativo" in situacao["motivo"]
    assert vta_para_exibicao(resultado) == vta_para_exibicao(_resultado(VALIDADA)) == 2602.40
    aplicar_trava_documental(resultado)
    assert not any(documento_formalizacao_liberado(resultado, d) for d in DOCUMENTOS_FORMALIZACAO)
    for gerar in (gerar_termo_apostila, _minuta, _dou):
        with pytest.raises(VtaNaoOficialError, match="retroativo"):
            gerar(resultado)
    assert gerar_despacho_saneador(resultado)  # documento de análise continua disponível


def test_adequacao_orcamentaria_nao_publica_zero_fabricado():
    from _adequacao_ui import extrair_contexto_valores
    validado = extrair_contexto_valores(_resultado(VALIDADA))
    assert validado["valor_represado"] == 51.20 and not validado["retroativo_incompleto"]
    for avaliacao in (None, ri._saida(ri.PENDENTE, ["C1: consumo a confirmar."])):
        contexto = extrair_contexto_valores(_pendente(avaliacao))
        assert contexto["valor_represado"] == 0 and contexto["retroativo_incompleto"]
    pagina = (ROOT / "pages/12_Adequacao_Orcamentaria.py").read_text(encoding="utf-8")
    assert '"não determinado" if ctx.get("retroativo_incompleto") and not retroativo' in pagina


def test_modo_vazio_em_contrato_financeiro_nao_e_travado_pela_regra_de_itens():
    resultado = {"resultado_consolidado": {"metodo": {"codigo": "financeiro"}},
                 "retroativo_itens": ri._saida(ri.INDISPONIVEL, [ri.MOTIVO_SEM_CONSUMO])}
    assert ri.pendencia_para_formalizar(resultado) is None


def test_termo_sem_avaliacao_nao_volta_a_soma_antiga():
    leitura = _leitura(**FORMALIZADO)
    leitura[CHAVE_OBJETO_PROCESSO]["memoria_por_ciclo"].pop("retroativo_itens")
    assert "R$" not in _termo_23(leitura) and "não foi validado" in _termo_23(leitura)


def _com(leitura, muda):
    dados = {k: v for k, v in leitura.items() if k != CHAVE_OBJETO_PROCESSO}
    muda(dados)
    return _avaliacao({CHAVE_OBJETO_PROCESSO: montar_objeto_processo_reajuste(dados)})


def test_item_sem_consumo_informado_nao_vira_zero():
    def incluir(qtd):
        def muda(d):
            novo = deepcopy(d["itens_consumidos_v10"]["itens"][0])
            novo["item"], novo["consumos"]["C4"]["qtd"] = "I2", qtd
            d["itens_consumidos_v10"]["itens"].append(novo)
            d["historico_vu"]["itens"].append(dict(d["historico_vu"]["itens"][0], item="I2"))
        return muda
    vazio = _com(_leitura(**FORMALIZADO), incluir(None))
    assert vazio["situacao"] == ri.PENDENTE and "I2" in vazio["mensagem"] and "digite 0" in vazio["mensagem"]
    assert _com(_leitura(**FORMALIZADO), incluir(0))["valor"] == 625.0


def test_data_de_efeito_contestada_ou_anterior_ao_ciclo_fica_pendente():
    def conflito(d):
        d["parametros_v10"]["por_ciclo"]["C4"].update(
            inicio_efeito_financeiro=None, inicio_efeito_financeiro_parametros="2027-01-01")
    assert _com(_leitura(**FORMALIZADO), conflito)["situacao"] == ri.PENDENTE
    assert _avaliacao(_leitura(**FORMALIZADO, efeitos={"C4": "2026-12-01"}))["situacao"] == ri.PENDENTE


def test_coleta_antiga_divergente_fica_pendente_com_o_mesmo_calculo():
    """Percentual não arredondado na planilha antiga: R$ 6.673,77 gravados, R$ 6.668,80 devidos."""
    antiga, atual = (_resultado(n)["retroativo_itens"] for n in ("pre11_l1_consumidos", "coleta_11_consumidos"))
    assert (antiga["situacao"], antiga["valor"], antiga["motivos"]) == (ri.PENDENTE, None, [ri.MOTIVO_DIVERGENTE])
    assert (atual["situacao"], atual["valor"]) == (ri.VALIDADO, 6668.8)
    assert antiga["por_ciclo"] == pytest.approx(atual["por_ciclo"], abs=.005)


def _informar(leitura, **vus):
    """Digita preços em historico_VU, como o leitor os marca, e recalcula."""
    dados = {k: v for k, v in leitura.items() if k != CHAVE_OBJETO_PROCESSO}
    reg = dados["historico_vu"]["itens"][0]
    reg["vu_ciclos"].update(vus)
    reg["vu_informados"] = list(vus)
    dados[CHAVE_OBJETO_PROCESSO] = montar_objeto_processo_reajuste(dados)
    return dados


BAIXO = dict(percentuais={"C1": .05}, consumo={"C1": 1_000_000}, em_apuracao={"C1"}, vu=0.37)


def test_preco_baixo_com_grande_quantidade_demonstra_os_dois_valores():
    """1.000.000 × R$ 0,37 a 5%: R$ 18.500,00 pelo fator, R$ 20.000,00 pelo preço de R$ 0,39."""
    leitura = _leitura(**BAIXO)
    avaliacao = _avaliacao(leitura)
    assert (avaliacao["situacao"], avaliacao["valor"]) == (ri.PENDENTE, None)
    for trecho in ("R$ 18.500,00", "R$ 20.000,00", "R$ 1.500,00", "R$ 0,3885", "R$ 0,39", "regra do contrato"):
        assert trecho in avaliacao["mensagem"]
    # Não manda sobrescrever fórmula nem recalcular a Coleta: nada disso comprova a regra.
    assert "recalcule" not in avaliacao["mensagem"] and "no lugar da fórmula" not in avaliacao["mensagem"]
    assert _termo_23(leitura).startswith("2.3. O retroativo do método Itens está pendente")


@pytest.mark.parametrize("preco, valor", [
    (0.39, None), (0.3885, None), (0.38, "R$ 10.000,00"), (0.389, "R$ 19.000,00")])
def test_preco_digitado_e_informado_e_nao_comprova_a_regra(preco, valor):
    """Arredondar (0,39), cortar (0,38) ou não arredondar (0,3885) são regras distintas do contrato."""
    avaliacao = _avaliacao(_informar(_leitura(**BAIXO), VU_C1=preco))
    assert (avaliacao["situacao"], avaliacao["valor"]) == (ri.PENDENTE, None)
    assert "R$ 18.500,00" in avaliacao["mensagem"] and "R$ 20.000,00" in avaliacao["mensagem"]
    if valor:
        assert f"{valor} (informado, sem comprovação documental)" in avaliacao["mensagem"]


def test_preco_digitado_diferente_reabre_a_pendencia_mesmo_com_reajuste_exato():
    assert _avaliacao(_leitura(**FORMALIZADO))["valor"] == 625.0
    assert _avaliacao(_informar(_leitura(**FORMALIZADO), VU_C4=131.25))["valor"] == 625.0
    assert _avaliacao(_informar(_leitura(**FORMALIZADO), VU_C4=131.253))["situacao"] == ri.PENDENTE


@pytest.mark.parametrize("preco", [0.45, 0.40, 0.37])
def test_preco_digitado_incoerente_e_recusado(preco):
    avaliacao = _avaliacao(_informar(_leitura(**BAIXO), VU_C1=preco))
    assert avaliacao["motivos"] == [ri.MOTIVO_PRECO.format(c="C1", item="I1")]


def test_preco_com_tres_casas():
    # 0,375 → 0,4125 → 0,45375: a precisão altera o valor.
    dados = dict(percentuais={"C1": .1, "C2": .1}, consumo={"C1": 10, "C2": 1000}, em_apuracao={"C2"}, vu=0.375)
    assert _avaliacao(_leitura(**dados))["situacao"] == ri.PENDENTE
    # Preço original com três casas e reajuste que fecha em duas: nada a confirmar.
    assert _avaliacao(_leitura({"C1": .2}, {"C1": 1000}, em_apuracao={"C1"}, vu=0.125))["valor"] == 25.0


def test_ciclos_conjuntos_com_preco_impreciso():
    dados = dict(percentuais={"C1": .05, "C2": .05}, em_apuracao={"C1", "C2"}, vu=0.37,
                 consumo={"C1": 0, "C2": 1_000_000}, antes={"C2": 400_000}, efeitos={"C2": "2025-04-01"})
    avaliacao = _avaliacao(_leitura(**dados))
    # 400 mil antes do efeito de C2 devem só C1 (0,39 − 0,37); 600 mil devem os dois (0,41 − 0,37).
    assert avaliacao["situacao"] == ri.PENDENTE and "R$ 32.000,00" in avaliacao["mensagem"]


def test_desvios_opostos_entre_itens_nao_se_compensam():
    def segundo(d):
        novo = deepcopy(d["itens_consumidos_v10"]["itens"][0])
        novo.update(item="I2", vu_original=0.43)  # 0,4515 → 0,45: −R$ 1.500,00
        d["itens_consumidos_v10"]["itens"].append(novo)
    assert _com(_leitura(**BAIXO), segundo)["situacao"] == ri.PENDENTE


def test_tabela_de_pagamento_pendente_nao_mostra_valor_nao_validado():
    composicao = {"retroativo_sobre_pago_novas_modalidades": 900.0, "linhas": [{"ciclo": "C1", "retroativo": 900.0}]}
    pendente = ri.sem_retroativo_nao_validado(composicao, ri._saida(ri.PENDENTE, ["x"]))
    assert pendente["linhas"][0]["retroativo"] is None and composicao["linhas"][0]["retroativo"] == 900.0
    assert ri.sem_retroativo_nao_validado(composicao, ri._saida(ri.VALIDADO, [])) == composicao
    from _templates_documentos import _quadro_pagamento_pendente_docx
    linha = dict(ciclo="C1", valor_calculado_execucao=1.0, valor_pago_considerado=1.0, glosa=0.0,
                 principal_pendente=0.0, retroativo_potencial_apurado=0.0, retroativo=None)
    documento = Document()
    _quadro_pagamento_pendente_docx(documento, {"pagamento_pendente_documental": {"linhas": [linha]}})
    celulas = [[c.text for c in r.cells] for r in documento.tables[0].rows]
    assert ["Retroativo sobre valor pago", "Pendente de confirmação"] in celulas


def test_deducao_com_preco_impreciso_nao_e_validada():
    ajuste = {"C1": dict(ciclo="C1", tipo="Glosa", tipo_bruto="Dedução definitiva", valor_bruto=1000.0,
                         valor_vazio=False)}
    assert _avaliacao(_leitura(**BAIXO, ajustes=ajuste))["situacao"] == ri.PENDENTE


def test_leitor_distingue_preco_digitado_de_formula():
    from _leitor_masterfile_v10 import _ler_historico_vu, _marcar_vu_informados
    wb = Workbook()
    ws = wb.active
    ws.title = "historico_VU"
    ws.append(["ITEM", "QTD_C0", "VU_C0", "VU_C1"])
    ws.append(["I1", 10, "=itens_Remanesc!C2", 0.389])
    ws.append(["I2", 10, "=itens_Remanesc!C3", "=ROUND(C3*1.05,2)"])
    historico = _ler_historico_vu(wb)
    historico["itens"][0]["vu_ciclos"]["VU_C1"] = 0.39  # leitura adaptada de Coleta anterior
    _marcar_vu_informados(historico, wb)
    assert [i.get("vu_informados") for i in historico["itens"]] == [["VU_C1"], None]
    assert historico["itens"][0]["vu_ciclos"]["VU_C1"] == 0.389


def test_divergencia_com_a_planilha_retira_a_validacao():
    valida = ri._saida(ri.VALIDADO, [], {"C1": 10.0}, 10.0)
    assert ri.com_divergencia(valida, ["RETRO_ITENS"])["situacao"] == ri.PENDENTE
    assert ri.com_divergencia(valida, ["VTA_FINAL"]) == valida


def test_saneador_traz_a_ressalva_e_nunca_o_valor_de_outro_metodo():
    linhas = lambda leitura: [
        [c.text for c in linha.cells] for t in Document(io.BytesIO(gerar_despacho_saneador(leitura))).tables
        for linha in t.rows if linha.cells[0].text in ("Retroativo a pagar", ROTULO_RETROATIVO_ITENS)]
    assert "pendente de confirmação" in linhas(_leitura(**ANTES))[0][1]
    # 12.45: o valor validado chega ao Saneador, identificado como apurado e não como devido.
    assert linhas(_leitura(**FORMALIZADO))[0] == [ROTULO_RETROATIVO_ITENS, "R$ 625,00"]


def test_minuta_usa_o_retroativo_validado_e_nao_zero():
    resultado = _resultado(VALIDADA)
    texto = _paragrafo(_minuta(resultado), "2.1.")
    esperado = f"{resultado['retroativo_itens']['valor']:.2f}".replace(".", ",")
    assert f"R$ {esperado}" in texto and "valor pago efetivo" not in texto
    documento = Document(io.BytesIO(_minuta(resultado)))
    assert not any("Diferença/retroativo" in c.text for t in documento.tables for c in t.rows[0].cells)


def test_comunicado_nao_transforma_ausencia_em_zero():
    arvore = ast.parse((ROOT / "pages/03_Valor_Global.py").read_text(encoding="utf-8"))
    funcao = next(n for n in arvore.body if isinstance(n, ast.FunctionDef)
                  and n.name == "_retroativo_por_ciclo_para_validacao_contratada")
    import pandas as pd
    ns = {"pd": pd}
    exec(compile(ast.Module([funcao], []), "03", "exec"), ns)
    resultado = {"df_financeiro_por_ciclo": pd.DataFrame([{"Ciclo": "C1", "Delta do ciclo": 0.0}])}
    assert ns[funcao.name](resultado, {"metodo": {"codigo": "consumidos"}}) == {}
    assert ns[funcao.name](resultado, {"metodo": {"codigo": "financeiro"}})["C1"]["retroativo_reconhecido"] == 0.0


def test_leitor_traz_o_consumo_anterior_ao_efeito_sem_preencher_vazio():
    wb = Workbook()
    ws = wb.active
    ws.title = "itens_Consumidos"
    ws.append(["ITEM", "QTD_CONTRATADA", "VU_ORIGINAL", "QTD_CONS_C3", "QTD_CONS_C3_ANTES_DO_EFEITO",
               "QTD_CONS_C4_ANTES_DO_EFEITO"])
    ws.append(["I1", 100, 10, 50, 0, None])
    ws.append(["I2", 100, 10, 50, None, None])
    primeiro, segundo = _ler_itens_consumidos_v10(wb)["itens"]
    assert primeiro["antes_do_efeito"] == {"C3": 0} and "antes_do_efeito" not in segundo


# ------------------------------------------------------------------ 12.45: precluso intermediário e regra do contrato
PRECLUSO = dict(percentuais={"C1": .10, "C2": 0, "C3": .10}, consumo={"C0": 100, "C1": 0, "C2": 70, "C3": 0},
                em_apuracao={"C1", "C3"})


def test_precluso_intermediario_recebe_o_reajuste_anterior_sem_ser_marcado_sim():
    a = _avaliacao(_leitura(**PRECLUSO))
    assert (a["situacao"], a["valor"], a["por_ciclo"]["C2"]) == ("VALIDADO", 700.0, 700.0)
    # C1 formalizado e pago a R$ 110,00: nenhuma nova diferença.
    a = _avaliacao(_leitura(**{**PRECLUSO, "em_apuracao": {"C3"}}))
    assert (a["situacao"], a["valor"]) == ("ZERO_COMPROVADO", 0.0)


def test_nao_nao_significa_precluso():
    for pct, trecho in ((.05, "já foi formalizado e sobre qual preço"), (None, "0 quando precluso")):
        a = _avaliacao(_leitura(**{**PRECLUSO, "percentuais": {"C1": .10, "C2": pct, "C3": .10}}))
        assert a["valor"] is None and trecho in a["mensagem"]
    a = _avaliacao(_leitura(**{**PRECLUSO, "consumo": {"C0": 100, "C1": 0, "C3": 0}}))
    assert a["valor"] is None and "C2: o consumo do ciclo não foi informado" in a["mensagem"]


def _precluso(qtd=70, qtd_c3=0, c1=None, c3=None, **c2):
    leitura = _leitura(**{**PRECLUSO, "consumo": {"C0": 0, "C1": 0, "C2": qtd, "C3": qtd_c3}})
    def mudar(d):
        for ciclo, dados in (("C1", c1), ("C2", c2), ("C3", c3)):
            d["parametros_v10"]["por_ciclo"][ciclo].update(dados or {})
    return _com(leitura, mudar)


@pytest.mark.parametrize("dados, trecho", [
    ({"situacao": ""}, "PRECLUSO em parametros!G"), ({"situacao": "NÃO PRECLUSO"}, "PRECLUSO em parametros!G"),
    ({"c1": {"situacao": "FORMALIZADO"}}, "duas vezes"), ({"fator_acumulado_bruto": 1.15}, "sequência"),
    ({"data_inicio": None}, "sequência"), ({"data_inicio": "2023-01-01"}, "sequência"),
    ({"data_inicio": "2027-01-01"}, "sequência"), ({"c1": {"data_fim": "2024-09-30"}}, "sequência"),
    ({"c1": {"inicio_efeito_financeiro": "2025-03-01"}}, "separam o consumo"),
    # Sem consumo próprio, o ciclo incerto ainda está dentro do preço de C3.
    ({"qtd": 0, "qtd_c3": 10, "situacao": ""}, "PRECLUSO em parametros!G")])
def test_intervalo_precluso_sem_prova_fica_pendente(dados, trecho):
    a = _precluso(**dados)
    assert a["valor"] is None and trecho in a["mensagem"], a["mensagem"]


def test_data_base_movel_nao_interrompe_a_sequencia():
    """RP-7: o efeito de C1 em 01/04/2024 leva o início do ciclo seguinte, precluso, a 01/04/2025."""
    tardio = {"data_fim": "2024-12-31", "inicio_efeito_financeiro": "2024-04-01"}
    c2 = dict(data_fim="2026-03-31", inicio_efeito_financeiro=None)
    assert _precluso(c1=tardio, data_inicio="2025-04-01", **c2)["valor"] == 700
    a = _precluso(c1=tardio, data_inicio="2025-05-01", **c2)
    assert a["valor"] is None and "sequência" in a["mensagem"]


def test_intervalo_precluso_comprovado():
    assert _precluso()["valor"] == 700 and _precluso(c1={"data_fim": "2024-12-31"})["valor"] == 700
    assert _precluso(qtd=0, qtd_c3=10)["valor"] == 210 and _precluso(qtd=0)["situacao"] == ri.ZERO
    # Resíduo binário do produto dos fatores não é divergência.
    assert _precluso(c3={"fator_acumulado": 1.1 * 1.1, "fator_acumulado_bruto": 1.21})["valor"] == 700


def test_desvio_menor_que_um_centavo_que_muda_o_centavo_devido():
    a = _avaliacao(_leitura(**{**BAIXO, "consumo": {"C1": .26}}))  # 0,00481 ou 0,0052
    assert a["valor"] is None and "Diferença de até R$ 0,01" in a["mensagem"]
    # Itens em lados opostos do meio centavo não se compensam.
    def incluir(d):
        novo = deepcopy(d["itens_consumidos_v10"]["itens"][0])
        novo.update(item="I2", vu_original=.43)
        novo["consumos"]["C1"]["qtd"] = .24
        d["itens_consumidos_v10"]["itens"].append(novo)
    assert _com(_leitura(**{**BAIXO, "consumo": {"C1": .26}}), incluir)["valor"] is None
    # A parcela anterior ao efeito é liquidada à parte.
    a = _avaliacao(_leitura({"C1": .05, "C2": .05}, {"C1": 0, "C2": .31}, em_apuracao={"C1", "C2"}, antes={"C2": .26},
                            efeitos={"C2": "2025-04-01"}, vu=.37))
    assert a["valor"] is None and "Diferença de até R$ 0,01" in a["mensagem"]


def test_casas_do_preco_que_mudam_so_o_vta_impedem_a_formalizacao():
    zero = _avaliacao(_leitura({"C1": .1}, {"C0": 50, "C1": 0}, em_apuracao={"C1"}))
    assert zero["situacao"] == ri.ZERO
    a = ri.conferir_com_planilha(zero, {"vta_sem_regra": True, "pendencias": {}})
    assert a["situacao"] == ri.ZERO and "CONTROLE!B20" in ri.pendencia_para_formalizar({"retroativo_itens": a, **METODO})
    assert ri.pendencia_para_formalizar({"retroativo_itens": zero, **METODO}) is None
    a = ri.conferir_com_planilha(zero, {"vta_com_outra_regra": True, "regra": "Cortar em 2 casas"})
    assert a["vta_com_outra_regra"] and a["regra"] == "Cortar em 2 casas"


METODO = {"resultado_consolidado": {"metodo": {"codigo": "consumidos"}}}


def _com_regra(regra, documento="Cláusula 8.3 (sintética)", bq=None, **k):
    leitura = _leitura({"C1": .10}, {"C0": 0, "C1": 1000}, em_apuracao={"C1"}, vu=10.06, **k)
    leitura["consolidacao_1245"] = dict(aceita_regra=True, regra=regra, documento=documento, vu_formalizado=bq or {})
    leitura.pop(CHAVE_OBJETO_PROCESSO)
    leitura[CHAVE_OBJETO_PROCESSO] = montar_objeto_processo_reajuste(leitura)
    return _avaliacao(leitura)


@pytest.mark.parametrize("regra,valor", [
    ("Arredondar em 2 casas", 1010.0), ("Cortar em 2 casas", 1000.0),
    ("Arredondar em 3 casas", 1006.0), ("Sem arredondar", 1006.0)])
def test_regra_do_contrato_com_documento_resolve_a_precisao(regra, valor):
    # O VTA usa a mesma regra desde historico_VU; a divergência só vem da conferência dos preços da planilha.
    a = _com_regra(regra)
    assert (a["situacao"], a["valor"]) == ("VALIDADO", valor) and not a.get("vta_com_outra_regra")
    assert _com_regra(regra, documento="  ")["valor"] is None
    assert "CONTROLE!G20" in _com_regra(regra, documento=None)["mensagem"]


def test_sem_regra_ou_com_texto_desconhecido_continua_pendente():
    for regra in (None, "Arredondar em 7 casas"):
        a = _com_regra(regra)
        assert a["valor"] is None and "CONTROLE!B20" in a["mensagem"] and "R$ 1.006,00" in a["mensagem"]


def test_criterios_de_casas_com_preco_original_empate_e_corte():
    def valor(vu, pct, q, regra, formalizado=None):
        base = {"C1": formalizado, "C2": pct} if formalizado else {"C1": pct}
        ciclo = max(base)
        leitura = _leitura(base, {"C0": 0, "C1": 0, ciclo: q}, em_apuracao={ciclo}, vu=vu)
        leitura["consolidacao_1245"] = dict(aceita_regra=True, regra=regra, documento="Cláusula sintética")
        leitura.pop(CHAVE_OBJETO_PROCESSO)
        return _avaliacao({**leitura, CHAVE_OBJETO_PROCESSO: montar_objeto_processo_reajuste(leitura)})["valor"]
    assert valor(.389, .10, 1000, "Cortar em 2 casas") == 31.0      # o preço original não é cortado
    assert valor(.389, .10, 1000, "Arredondar em 2 casas") == 41.0
    assert valor(50, .009, 1000, "Arredondar em 2 casas", formalizado=.10) == 500.0  # 55,495 -> 55,50
    assert valor(10.01, .0989, 500, "Cortar em 2 casas") == 490.0   # 10,999989 -> 10,99
    assert valor(10.01, .0989, 500, None) is None


def test_efeito_anterior_ao_ciclo_exige_zero_digitado_no_ciclo_anterior():
    base = dict(percentuais={"C1": 0, "C2": .10}, em_apuracao={"C2"}, efeitos={"C2": "2024-12-01"})
    assert _avaliacao(_leitura(consumo={"C0": 0, "C1": None, "C2": 100}, **base))["valor"] is None
    assert _avaliacao(_leitura(consumo={"C0": 0, "C1": 0, "C2": 100}, **base))["valor"] == 1000.0


def test_consumo_apos_o_ciclo_vigente_fica_pendente():
    a = _avaliacao(_leitura({"C1": .10, "C2": 0}, {"C0": 0, "C1": 10, "C2": 70}, em_apuracao={"C1"}))
    assert a["valor"] is None and "posterior ao vigente (C1)" in a["mensagem"]
