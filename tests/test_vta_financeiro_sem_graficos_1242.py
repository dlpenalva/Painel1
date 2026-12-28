"""Cl8us 12.42 — VTA oficial do Financeiro independente da prévia de GRAFICOS.

Estáticos (sempre): nenhuma fórmula fora de GRAFICOS lê GRAFICOS; BD7, BH4 e
BH5 leem o espelho MEMORIA_RESULTADOS!BV:BZ com a mesma prova homologada; o
espelho reproduz só o ramo do Financeiro (sem dependência circular); a AT2 e
a quantidade elegível por item (itens_Remanesc!BK/BL) não mudam.

Excel nativo (RUN_EXCEL_INTEGRATION=1): cenários do oráculo independente
(tools/auditoria_economica, que não importa o Cl8us) em C2, C3, C4, com
preclusão, aditivos e pagamento divergente (A1), cada um com a prévia de
GRAFICOS íntegra e apagada; e o último VTA formalizado com quantidade
elegível comprovada, não comprovada e informada como zero. Os esperados vêm
do oráculo ou de conta manual, nunca das fórmulas alteradas.
"""
from __future__ import annotations

from _precisao_literal_1243 import conferir
import os
import re
import sys
from datetime import date
from decimal import Decimal as D
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from _coleta_oficial import obter_coleta_oficial_bytes
from _vta_financeiro_sem_graficos import (
    COLUNAS, MARCADOR, SUBSTITUICOES, instalar_referencia_sem_graficos, redirecionar)

C = D("0.01")


@pytest.fixture(scope="module")
def coleta():
    return load_workbook(BytesIO(obter_coleta_oficial_bytes()))


# ------------------------------------------------------------ estáticos
def test_nenhuma_formula_fora_de_graficos_le_graficos(coleta):
    achados = [f"{ws.title}!{c.coordinate}" for ws in coleta.worksheets if ws.title != "GRAFICOS"
               for row in ws.iter_rows() for c in row
               if isinstance(c.value, str) and "GRAFICOS!" in c.value]
    assert achados == []


def test_prova_oficial_le_o_espelho_com_a_prova_homologada(coleta):
    import _financeiro_aditivos_1236 as fa
    m = coleta["MEMORIA_RESULTADOS"]
    assert m["BV1"].value == MARCADOR and all(m.column_dimensions[c].hidden for c in COLUNAS)
    bd7 = m["BD7"].value
    # Ramo direto do C1 (5ffe929) e prova dos aditivos (12.36) preservados.
    # 12.43 (RP-12): antes dele, só o contrato inteiro com abertura no meio do mês.
    rp12 = "=IF($CG$2,IFERROR(AND(ISNUMBER($BT$3),$CG$5=0,ROUND($D$20+$B$21-$BT$3,2)=0),FALSE),"
    assert bd7.startswith(rp12 + "IF($BT$2,IFERROR(AND(ISNUMBER($BT$3),$BT$5=0,")
    # Núcleo 12.35 idêntico, só com as referências da prévia redirecionadas.
    assert "IF($BH$3,$BH$4," + redirecionar(fa._PREFIXO_BD7)[1:] in bd7
    assert "ABS(ROUND($BX$7-$D$20-$B$21,2))<0.005" in bd7  # execução = D20 + B21
    assert "ABS(ROUND(SUM($BE$2:$BE$200)-SUMIFS(financeiro!$C$2:$C$73" in bd7  # identidade A1
    assert "ABS(ROUND($BX$7-$D$20-$B$21,2))<0.005" in m["BH4"].value
    assert m["BH5"].value == '=IF(AND($BH$3,ISNUMBER($BX$7),ISNUMBER($BY$7)),ROUND($BX$7+$BY$7,2),"")'


_PROIBIDAS = ("$T$49", "$T$23", "$D$35", "$T$50", "$BB$2", "$F$20", "$T$21", "$T$39",
              "$BP$8", "$W$46", "$BD$", "$BH$", "$B$26", "GRAFICOS!")


def test_espelho_so_ramo_financeiro_sem_dependencia_circular(coleta):
    m = coleta["MEMORIA_RESULTADOS"]
    for col in COLUNAS[1:]:
        for linha in range(2, 9):
            f = m[f"{col}{linha}"].value
            if f is None:
                continue
            achadas = [r for r in _PROIBIDAS
                       if re.search(re.escape(r) + (r"(?![0-9])" if r[-1].isdigit() else ""), f)]
            assert not achadas, (f"{col}{linha}", achadas)


def test_espelho_e_o_ramo_financeiro_da_previa_formula_a_formula(coleta):
    """Sem segundo motor: cada fórmula do espelho, com as referências locais
    traduzidas para a prévia, aparece literalmente na célula correspondente de
    GRAFICOS (que só acrescenta os ramos PCs/Itens). Mudar a regra de um lado
    sem o outro quebra aqui, no CI, sem depender do Excel nativo."""
    m, g = coleta["MEMORIA_RESULTADOS"], coleta["GRAFICOS"]
    for linha in range(2, 8):
        r = linha + 58
        trocas = ((f"$BW{linha}", f"$D{r}"), (f"BX{linha}", f"F{r}"), (f"BY{linha}", f"H{r}"))
        for col, col_previa in (("BX", "F"), ("BY", "H"), ("BZ", "J")):
            corpo = m[f"{col}{linha}"].value[1:]
            for de, para in trocas:
                corpo = re.sub(re.escape(de) + r"(?![0-9])", para, corpo)
            assert corpo in g[f"{col_previa}{r}"].value, (f"{col}{linha}", f"{col_previa}{r}")
        assert m[f"BW{linha}"].value[1:] in g[f"D{r}"].value, f"BW{linha}"
    preferencial = m["BZ8"].value[1:].replace("$BZ$7", "J65").replace("$BZ$2:$BZ$6", "$J$60:$J$64")
    assert preferencial == g["G66"].value[1:]


def test_ultimo_vta_formalizado_e_quantidade_elegivel_inalterados(coleta):
    from _previa_vta_formalizado import formula_previa, formulas_por_item
    m, ir = coleta["MEMORIA_RESULTADOS"], coleta["itens_Remanesc"]
    assert m["AT2"].value == formula_previa()
    for r in (2, 101, 200):
        # 12.43: mesma regra, com a quantidade sem arredondamento a 2 casas.
        for col, anterior in zip(("BK", "BL"), formulas_por_item(r)):
            conferir("itens_Remanesc", f"{col}{r}", ir[f"{col}{r}"].value, anterior)
    # Prova da quantidade na mudança de preço: fotografia na data do efeito, contagem
    # confirmada ou movimentos informados; célula vazia não vale como zero.
    qtd = formulas_por_item(2)[0]
    assert "=INDEX(parametros!$H$1:$H$6" in qtd and "ISNUMBER($BM2)" in qtd
    assert "GRAFICOS!" not in m["AT2"].value + qtd


def test_instalacao_idempotente_e_recusa_referencia_desconhecida(coleta):
    m = coleta["MEMORIA_RESULTADOS"]
    antes = {a: m[a].value for a in ("BD7", "BH4", "BH5", "BZ8")}
    instalar_referencia_sem_graficos(coleta)
    assert {a: m[a].value for a in antes} == antes
    with pytest.raises(ValueError):
        redirecionar("=GRAFICOS!$G$66")
    assert all(antigo.startswith("GRAFICOS!") and "GRAFICOS" not in novo for antigo, novo in SUBSTITUICOES)


# --------------------------------------------------------- Excel nativo
excel = pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION") != "1",
                           reason="Excel COM nativo: defina RUN_EXCEL_INTEGRATION=1 no Windows.")
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools" / "auditoria_economica"))


def _confirma_movimentos(wb, w):
    wb["financeiro"]["R77"] = "Sim"


def _pago_a_maior_no_ciclo(wb, w):
    """A1 divergente: pagamento sem consumo correspondente no ciclo vigente."""
    f = wb["financeiro"]
    for r in range(2, 74):
        d = f.cell(r, 1).value
        if d is not None and d.year == 2027 and d.month == 6:
            f.cell(r, 3).value = f.cell(r, 3).value + 50


# id: (cenário do oráculo, ajuste, expectativa)
CASOS_FIN = {
    "C2_S4": ("S4_c2_consumo_integral_ultimo_mes", None, "oraculo"),
    "C2_S6_negativo": ("S6_c2_negativo_aplicado_c1", None, "oraculo"),
    "C3_S3_efeito_parcial": ("S3_c3_corte_no_meio_efeito_parcial", None, "oraculo"),
    "C4_S1": ("S1_c4_vu_quebrado_negativo", None, "oraculo"),
    "C4_S2_precluso": ("S2_c4_precluso_intercalado_efeito_parcial", None, "oraculo"),
    "AD_acrescimo_C3": ("AD_acrescimo_C3", _confirma_movimentos, "oraculo"),
    "AD_supressao_C4": ("AD_supressao_C4", _confirma_movimentos, "oraculo"),
    "A1_pago_a_maior": ("S2_c4_precluso_intercalado_efeito_parcial", _pago_a_maior_no_ciclo, "fechado"),
}
from tests._vta_1243 import vta_conferido

CELULAS = ("B26", "BD2", "BD7", "T49", "D20", "B21", "D35")


def _apagar_previa(wb):
    """Remove a prévia de GRAFICOS (D/F/H/J 60:65 e G66)."""
    g = wb["GRAFICOS"]
    for r in range(60, 66):
        for col in "DFHJ":
            g[f"{col}{r}"] = None
    g["G66"] = None


def _recalcular(caminho):
    from test_coleta_oficial_runtime_excel import _recalcular_excel
    _recalcular_excel(caminho)


def _ler(caminho):
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    wb = load_workbook(caminho, data_only=True)
    m, g = wb["MEMORIA_RESULTADOS"], wb["GRAFICOS"]
    out = {c: m[c].value for c in CELULAS}
    out["RESULTADOS!C23"] = wb["RESULTADOS"]["C23"].value
    out["espelho"] = {f"{c}{r}": m[f"{c}{r}"].value for c in COLUNAS[1:] for r in range(2, 8)}
    out["espelho"]["BZ8"] = m["BZ8"].value
    out["previa"] = {f"{c}{r}": g[f"{c}{r}"].value for c in "DFHJ" for r in range(60, 66)}
    out["previa"]["G66"] = g["G66"].value
    situacao = m["CH5"].value
    wb.close()
    try:
        res, _ = processar_coleta_oficial_runtime(Path(caminho).read_bytes())
        out["py.vta"] = vta_conferido(res, situacao)
        out["py.res"] = res
    except ValueError as exc:
        out["py.vta"], out["py.res"], out["py.erro"] = None, None, str(exc)
    return out


@pytest.fixture(scope="module")
def financeiro(tmp_path_factory):
    from tests._vta_1243 import com_regra_das_casas
    from cenarios import dados_calculadora, mundo, preencher
    from harness import coleta_base
    from _metodo_apuracao import ROTULO_CONSUMIDOS, ROTULO_PC, ROTULO_PRINCIPAL
    rot = (ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS)
    pasta = tmp_path_factory.mktemp("fin_sem_graficos")
    saida = {}
    for cid, (nome, ajuste, _) in CASOS_FIN.items():
        w = mundo(nome)
        for variante in ("integra", "sem_previa"):
            wb = coleta_base(dados_calculadora(w))
            preencher(wb, w, ROTULO_PRINCIPAL, rot)
            com_regra_das_casas(wb, itens=False)
            if ajuste:
                ajuste(wb, w)
            if variante == "sem_previa":
                _apagar_previa(wb)
            arq = pasta / f"{cid}_{variante}.xlsx"
            wb.save(arq)
            _recalcular(arq)
            saida[(cid, variante)] = _ler(arq)
        saida[(cid, "oraculo")] = w.vta_reconstrucao_financeiro()
    return saida


def _igual(v, esperado):
    return v not in (None, "") and abs(D(str(v)) - esperado) <= C


def _texto_docx(conteudo):
    from docx import Document
    return "\n".join(p.text for p in Document(BytesIO(conteudo)).paragraphs)


def _brl(v):
    return f"{D(str(v)).quantize(C):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


@excel
@pytest.mark.parametrize("cid", list(CASOS_FIN))
def test_vta_financeiro_igual_ao_oraculo_com_ou_sem_previa(financeiro, cid):
    esperado, expectativa = financeiro[(cid, "oraculo")], CASOS_FIN[cid][2]
    for variante in ("integra", "sem_previa"):
        r = financeiro[(cid, variante)]
        assert "py.erro" not in r, (cid, variante, r.get("py.erro"))
        if expectativa == "fechado":
            # A1 divergente: a prova falha fechada nas duas variantes.
            assert r["B26"] in (None, "") and r["py.vta"] is None, (cid, variante, r["B26"])
            assert r["BD2"] == "BLOQUEADO", (cid, variante, r["BD2"])
            continue
        assert r["BD2"] == "ATUAL" and r["T49"] == 1, (cid, variante, r["BD2"], r["T49"])
        assert _igual(r["B26"], esperado), (cid, variante, esperado, r["B26"])
        assert _igual(r["py.vta"], esperado), (cid, variante, esperado, r["py.vta"])
        # Uma única contagem: VTA = execução paga + retroativo + saldo na posição.
        assert _igual(r["B26"], D(str(r["D20"])) + D(str(r["B21"])) + D(str(r["D35"])))
        assert r["RESULTADOS!C23"] in (0, 0.0), (cid, variante, r["RESULTADOS!C23"])


@excel
@pytest.mark.parametrize("cid", list(CASOS_FIN))
def test_apagar_a_previa_nao_altera_a_prova_oficial(financeiro, cid):
    integra, sem = financeiro[(cid, "integra")], financeiro[(cid, "sem_previa")]
    assert all(v in (None, "") for v in sem["previa"].values())
    assert {c: sem[c] for c in CELULAS} == {c: integra[c] for c in CELULAS}, cid
    assert sem["py.vta"] == integra["py.vta"] and sem["espelho"] == integra["espelho"], cid


@excel
@pytest.mark.parametrize("cid", list(CASOS_FIN))
def test_espelho_reproduz_a_previa_do_financeiro(financeiro, cid):
    r = financeiro[(cid, "integra")]
    pares = {f"{e}{r_m}": f"{g}{r_m + 58}" for e, g in zip(COLUNAS[1:], "DFHJ") for r_m in range(2, 8)}
    pares["BZ8"] = "G66"
    for espelho, previa in pares.items():
        a, b = r["espelho"][espelho], r["previa"][previa]
        assert (a in (None, "") and b in (None, "")) or a == b, (cid, espelho, a, previa, b)


@excel
def test_documentos_reproduzem_o_vta_oficial(financeiro):
    from _seguranca_documental import VtaNaoOficialError, situacao_vta
    from _templates_documentos import gerar_termo_apostila
    for cid in ("C2_S4", "C3_S3_efeito_parcial", "AD_supressao_C4"):
        r = financeiro[(cid, "sem_previa")]
        if not situacao_vta(r["py.res"])["formaliza"]:
            # Diferença nas conferências (CONFERIR): valor preliminar não vai ao Termo.
            with pytest.raises(VtaNaoOficialError):
                gerar_termo_apostila(r["py.res"])
            continue
        texto = _texto_docx(gerar_termo_apostila(r["py.res"]))
        assert _brl(r["B26"]) in texto, (cid, _brl(r["B26"]))


# ---------------------------- último VTA formalizado: quantidade elegível
def _dados_ultimo_vta(foto):
    n = 2
    return dict(origem="Gate 12.42 sintético", indice="IST", data_base_original="01/01/2023",
                data_corte=date(2023 + n, 12, 31),
                ciclos=[dict(ciclo=f"C{k}", data_inicio=date(2023 + k, 1, 1), data_fim=date(2023 + k, 12, 31),
                             data_pedido=date(2023 + k, 1, 1), financeiro_inicio=date(2023 + k, 1, 1),
                             data_abertura_fisica_exata=foto if k == n else date(2023 + k, 1, 1),
                             percentual_aplicado=.10 if k == n else 0., ciclo_ja_concedido=k != n,
                             objeto_analise_atual=k == n, situacao="TEMPESTIVO") for k in range(1, n + 1)])


# id: (fotografia de C2, quantidade elegível informada em BJ2, VTA esperado ou None)
# Base: VTA formalizado 10.000,00; 900 unidades elegíveis; VU 10,00 -> 11,00.
CASOS_ULTIMO_VTA = {
    "foto_na_data_do_efeito": (date(2025, 1, 1), None, D("10900.00")),
    "foto_intermediaria_sem_prova": (date(2025, 1, 15), None, None),
    "quantidade_informada_zero": (date(2025, 1, 15), 0, D("10000.00")),
    "quantidade_informada": (date(2025, 1, 15), 900, D("10900.00")),
}


@pytest.fixture(scope="module")
def ultimo_vta(tmp_path_factory):
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _metodo_apuracao import ROTULO_PRINCIPAL
    from test_vta_equivalencia_excel_real import _preencher
    pasta = tmp_path_factory.mktemp("ultimo_vta")
    saida = {}
    for cid, (foto, bj, _) in CASOS_ULTIMO_VTA.items():
        for variante in ("integra", "sem_previa"):
            if variante == "sem_previa" and cid != "foto_na_data_do_efeito":
                continue
            wb = load_workbook(BytesIO(gerar_coleta_oficial_preenchida(_dados_ultimo_vta(foto))))
            _preencher(wb, 2, ROTULO_PRINCIPAL, 300)
            if bj is not None:
                wb["itens_Remanesc"]["BJ2"] = bj
            if variante == "sem_previa":
                _apagar_previa(wb)
            arq = pasta / f"{cid}_{variante}.xlsx"
            wb.save(arq)
            _recalcular(arq)
            c = load_workbook(arq, data_only=True)
            m = c["MEMORIA_RESULTADOS"]
            leitura = {a: m[a].value for a in ("AT2", "AT4", "B26", "BD2")}
            situacao = m["CH5"].value
            leitura["BK2"] = c["itens_Remanesc"]["BK2"].value
            c.close()
            try:
                res, _ = processar_coleta_oficial_runtime(arq.read_bytes())
                leitura["py.vta"] = vta_conferido(res, situacao)
            except ValueError:
                leitura["py.vta"] = None
            saida[(cid, variante)] = leitura
    return saida


@excel
@pytest.mark.parametrize("cid", list(CASOS_ULTIMO_VTA))
def test_ultimo_vta_exige_quantidade_elegivel_na_mudanca_de_preco(ultimo_vta, cid):
    _, bj, esperado = CASOS_ULTIMO_VTA[cid]
    r = ultimo_vta[(cid, "integra")]
    assert r["BD2"] == "INATIVO", r  # a referência financeira segura não participa deste modo
    if esperado is None:
        # Sem prova da quantidade na data do efeito: vazio, nunca zero; VTA não emitido.
        assert r["BK2"] in (None, "") and r["AT2"] in (None, "") and r["AT4"] != "OK", r
        assert r["B26"] in (None, "") and r["py.vta"] is None, r
        return
    if bj == 0:
        assert r["BK2"] == 0, r  # zero informado é quantidade, não ausência
    assert r["AT4"] == "OK" and _igual(r["AT2"], esperado), (cid, esperado, r)
    assert _igual(r["B26"], esperado) and _igual(r["py.vta"], esperado), (cid, esperado, r)


@excel
def test_ultimo_vta_independe_da_previa(ultimo_vta):
    integra = ultimo_vta[("foto_na_data_do_efeito", "integra")]
    assert ultimo_vta[("foto_na_data_do_efeito", "sem_previa")] == integra
