"""Cl8us 12.45 / Coleta 12.26 — retroativo de Itens único em Excel, Python, Web e documentos.

Dados sintéticos; valores esperados calculados à mão, um item, reajustes anuais, corte em 31/12/2026 (C3).
"""
from __future__ import annotations

import io
import re
from datetime import datetime as D

import pytest
from docx import Document
from openpyxl import load_workbook

from test_continuidade_1244 import _calcular, _dados, eq, nativo, IN, O, PR

E2, E3, E4 = ({("parametros", c): 0} for c in ("E3", "E4", "E5"))
C1, C2, C3 = ("parametros", "A3"), ("parametros", "A4"), ("parametros", "A5")
G4 = ("parametros", "G4")
B20, G20, BQ = ("CONTROLE", "B20"), ("CONTROLE", "G20"), ("itens_Remanesc", "BQ2")
DOC = {G20: "Cláusula 8.3 (sintética)"}


def caso(g8, abertas, consumo, **alt):
    """VU 100 e três ciclos. ``abertas``: remanescente na abertura de cada ciclo."""
    n, g8, d = eq(3, g8, (), {})
    d.update({("itens_Remanesc", f"{'EGI'[k - 1]}2"): q for k, q in abertas.items()})
    d.update({("itens_Consumidos", f"{'EGIK'[k]}2"): q for k, q in consumo.items()})
    fim = abertas[3] - (consumo.get(3) or 0)
    d.update({("CICLO_EM_EXECUCAO", "C13"): fim})
    # Campos que algum cenário altera: nenhum herda o anterior.
    d.update({B20: None, G20: None, BQ: None, C1: "Nao", G4: "❌ PRECLUSO", ("itens_Consumidos", "AR2"): None,
              ("itens_Consumidos", "AS2"): None, ("itens_Remanesc", "BJ2"): None})
    d.update({("CONTROLE", k): v for k, v in alt.items()})
    return n, g8, d


def com(base, *trocas):
    n, g8, d = base
    for t in trocas:
        d = {**d, **t}
    return n, g8, d


# Ciclo precluso intermediário. VU 100 / 110 / 110 / 121. C1: 0; C2: 70 un.; C3: 30 un.
# C1 em apuração: 70 x 10 = 700 (devido por C1, durante C2) e 30 x 21 = 630. VTA: 100.000 + 800 x 10 + 730 x 11.
PRECLUSO = com(caso(100000, {1: 800, 2: 800, 3: 730}, {1: 0, 2: 70, 3: 30}, G15="Nenhum"), E3, {C1: "Sim"})
# C1 já formalizado e pago a R$ 110,00: nada por C1; só C3, 30 x 11 = 330. VTA: 108.000 + 730 x 11.
FORMALIZADO = com(caso(108000, {3: 730}, {2: 70, 3: 30}, G15="C2"), E3)
# C2 e C3 em apuração, com efeito de C3 em abril; 40 das 100 un. de C3 antes dele.
# C2: 150 x 11 = 1.650. C3: 60 x 23,10 + 40 x 11 (só o reajuste de C2) = 1.826. Total 3.476.
CONJUNTO = com(caso(108000, {2: 650, 3: 500}, {2: 150, 3: 100}, G15="C1"),
               {C2: "Sim", G4: "TEMPESTIVO", ("parametros", "H5"): D(2026, 4, 1), ("itens_Consumidos", "AS2"): 40, ("itens_Remanesc", "BJ2"): 460})
# Só C3, 10%, 1.000 un. a R$ 10,06 -> 11,066: exato 1.006; a duas casas 1.010; corte em duas casas 1.000.
_VU = {("itens_Remanesc", "C2"): 10.06, ("itens_Consumidos", "C2"): 10.06, ("itens_Remanesc", "B2"): 5000,
       ("itens_Consumidos", "B2"): 5000}
# Nenhum consumo em C3, saldo de 4.000 un.: retroativo zero, mas o VTA muda (4.000 x 1,01 ou 1,006).
SO_SALDO = lambda: com(PRECISAO, {("itens_Consumidos", "K2"): 0, ("CICLO_EM_EXECUCAO", "C13"): 4000})
# 0,26 un. a R$ 0,37 e 5%: 0,00481 pelo fator (R$ 0,00) ou 0,0052 pelo preço de R$ 0,39 (R$ 0,01).
CENTAVO = lambda: com(PRECISAO, {("itens_Remanesc", "C2"): .37, ("itens_Consumidos", "C2"): .37, ("CONTROLE", "G8"): .0962,
                                 ("parametros", "E5"): .05, ("itens_Remanesc", "I2"): .26, ("itens_Consumidos", "K2"): .26,
                                 ("CICLO_EM_EXECUCAO", "C13"): 0})
PRECISAO = com(caso(50300, {3: 4000}, {3: 1000}, G15="C2"), E2, E3, _VU)
# C2 e C3 em apuração, preço formalizado de R$ 110,00 (121,00 e 133,10). C3: 500 na abertura, consumo de 100.
# Efeitos na mesma data, 01/04 (460 un.): 40 antes, sem reajuste; 60 x 23,10 = 1.386.
COINCIDENTES = com(CONJUNTO, {("parametros", "H4"): D(2026, 4, 1), ("parametros", "I4"): D(2025, 1, 1),
                               # A geração começa C3 doze meses depois do efeito de C2; aqui, as datas são as do contrato.
                               ("parametros", "C5"): D(2026, 1, 1), ("parametros", "D5"): D(2026, 12, 31)})
# C2 em 01/04 (460 un.) e C3 em 01/07 (430 un.): 40 x 0 + 30 x 11 + 30 x 23,10 = 1.023.
_JULHO = {("parametros", "H5"): D(2026, 7, 1), ("itens_Consumidos", "AS2"): 70, ("itens_Remanesc", "BJ2"): 430}
SUCESSIVOS = com(COINCIDENTES, _JULHO, {("parametros", "I5"): D(2026, 4, 1), ("itens_Remanesc", "I2"): 460})
# Acréscimo de 25 un.: depois da contagem de 01/04, soma-se; antes dela, não se sabe se já foi contado.
_ADITIVO = lambda quando: {**{("aditivos", c + "2"): v for c, v in zip("ABDEH", ("I1", quando, "Acrescimo", 25, "Sim"))},
                           ("CICLO_EM_EXECUCAO", "C13"): 425, ("itens_Remanesc", "BJ2"): 455}
# nome: (cenário, rótulo do VTA, códigos de pendência, retroativo, pede a regra)
CASOS = {
    "precluso_alcancado_por_c1": (PRECLUSO, O, {}, 1330, False),
    "precluso_c1_formalizado": (FORMALIZADO, O, {}, 330, False),
    "precluso_sem_consumo_informado": (com(PRECLUSO, {("itens_Consumidos", "I2"): None}), None, {2: "CONSUMO"}, None, False),
    "fora_da_apuracao_com_percentual": (com(PRECLUSO, {("parametros", "E4"): .05}), None, {2: "POSTERIOR", 3: "PRECO"}, None, False),
    "conjunto_efeitos_diferentes": (CONJUNTO, None, {}, 3476, False),
    "conjunto_sem_consumo_anterior": (com(CONJUNTO, {("itens_Consumidos", "AS2"): None}), None, {3: "ANTES"}, None, False),
    "tardio_mesma_data": (COINCIDENTES, None, {}, 1386, False),
    "tardio_posicoes_divergentes": (com(COINCIDENTES, {("itens_Remanesc", "BJ2"): 455}), None, {3: "DIVERGENTE"}, None, False),
    "tardio_datas_diferentes": (SUCESSIVOS, None, {}, 1023, False),
    "tardio_aditivo_posterior": (com(SUCESSIVOS, _ADITIVO(D(2026, 5, 15))), None, {}, 1023, False),
    "tardio_aditivo_ambiguo": (com(SUCESSIVOS, _ADITIVO(D(2026, 2, 15)), {("itens_Remanesc", "I2"): 485}), None,
                               {3: "POSICAO"}, None, False),
    "tardio_sem_posicao": (com(COINCIDENTES, _JULHO), None, {3: "ANTERIOR"}, None, False),
    "nao_sem_indicacao_de_preclusao": (com(PRECLUSO, {G4: "TEMPESTIVO"}), None, {2: "NEUTRO"}, None, False),
    "so_saldo_sem_regra": (SO_SALDO(), PR, {}, 0, True),
    "so_saldo_duas_casas": (com(SO_SALDO(), {B20: "Arredondar em 2 casas"}, DOC), O, {}, 0, True),
    "so_saldo_corte": (com(SO_SALDO(), {B20: "Cortar em 2 casas"}, DOC), O, {}, 0, True),
    "um_centavo": (CENTAVO(), None, {3: "PRECISAO"}, None, True),
    "precisao_sem_regra": (PRECISAO, PR, {3: "PRECISAO"}, None, True),
    "precisao_sem_documento": (com(PRECISAO, {B20: "Arredondar em 2 casas"}), PR, {3: "DOCUMENTO"}, None, True),
    "precisao_duas_casas": (com(PRECISAO, {B20: "Arredondar em 2 casas"}, DOC), O, {}, 1010, True),
    "precisao_corte": (com(PRECISAO, {B20: "Cortar em 2 casas"}, DOC), O, {}, 1000, True),
    "precisao_tres_casas": (com(PRECISAO, {B20: "Arredondar em 3 casas"}, DOC), O, {}, 1006, True),
    # VU 0,389 (três casas, original): 0,4279 -> 0,42. (0,42 - 0,389) x 1.000 = 31,00, e não 40,00.
    "corte_preserva_preco_original": (com(PRECISAO, {("itens_Remanesc", "C2"): .389, ("itens_Consumidos", "C2"): .389,
        ("CONTROLE", "G8"): 1945, ("CONTROLE", "G15"): "Nenhum", B20: "Cortar em 2 casas"}, DOC), None, {}, 31, True),
    # 10,01 x 1,0989 = 10,999989: arredondar é indiferente, cortar não. 500 x (10,99 - 10,01) = 490,00.
    "corte_quase_exato": (com(PRECISAO, {("itens_Remanesc", "C2"): 10.01, ("itens_Consumidos", "C2"): 10.01,
        ("CONTROLE", "G8"): 50050, ("parametros", "E5"): .0989, ("itens_Consumidos", "K2"): 500,
        ("CICLO_EM_EXECUCAO", "C13"): 3500, B20: "Cortar em 2 casas"}, DOC), O, {}, 490, True),
    # Preço comprovado de C2 a 122,00: C3 = 134,20; 100 x 12,20.
    "preco_comprovado": (com(caso(115800, {3: 500}, {3: 100}, G15="C2"), {BQ: 122}), O, {}, 1220, False),
}


SEM_REGRA_NO_VTA = ("precisao_sem_regra", "precisao_sem_documento", "so_saldo_sem_regra", "um_centavo")
# VTA pela regra do contrato: 50.300 + 4.000 (ou 5.000) unidades x diferença do preço.
VTA = {"so_saldo_duas_casas": 54340, "so_saldo_corte": 54300, "precisao_duas_casas": 54340, "precisao_corte": 54300,
       "precisao_tres_casas": 54324}


def grupo(nome):
    if nome.startswith("tardio"):
        return "julho" if CASOS[nome][0][2].get(("parametros", "H5")) == D(2026, 7, 1) else "abril"
    return "conjunto" if nome.startswith("conjunto") else "regular"


def dados_da_coleta(parte):
    """A data do efeito vem da geração: alterá-la só na planilha é divergência, e não informação."""
    dados, c2, c3 = _dados(3), dict(abril=4, julho=4).get(parte), dict(conjunto=4, abril=4, julho=7).get(parte)
    for ciclo, mes in ((1, c2), (2, c3)):
        if mes:
            dados["ciclos"][ciclo]["financeiro_inicio"] = D(2026, mes, 1).date()
            if ciclo == 2:  # o pedido de C2 em 2026 deslocaria o próprio início de C3
                dados["ciclos"][ciclo]["data_pedido"] = D(2026, mes, 1).date()
    return dados


def conferir(nome, arquivo):
    """None quando planilha, Python e documentos dizem o mesmo; senão, o que foi lido."""
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _seguranca_documental import rotulo_situacao_vta, situacao_vta
    from _templates_documentos import gerar_despacho_saneador, gerar_termo_apostila
    _, rotulo, codigos, valor, pede = CASOS[nome]
    wb = load_workbook(io.BytesIO(arquivo), data_only=True)
    m, s, d, c = (wb[a] for a in ("MEMORIA_RESULTADOS", "RESULTADOS", "RESULTADOS_DETALHE", "CONTROLE"))
    r, _ = processar_coleta_oficial_runtime(arquivo)
    a, sit = r["retroativo_itens"], situacao_vta(r)
    xls = m["D15"].value if m["D15"].value not in ("", None) else None
    lidos = {j: m[f"{x}312"].value for j, x in enumerate("BCDE", 1) if m[f"{x}312"].value}
    try:
        doc = Document(io.BytesIO(gerar_despacho_saneador(r)))
        saneador = " | ".join(l.cells[1].text for t in doc.tables for l in t.rows if "etroativo" in l.cells[0].text)
        if not saneador:  # sem VTA calculável, o retroativo aparece em texto
            saneador = " | ".join(p.text for p in doc.paragraphs if "etroativo" in p.text)
    except ValueError as recusa:
        # Limite conhecido: a partir do último VTA, sem VTA calculável, o gerador ainda recusa o Saneador.
        assert s["B8"].value.startswith("VTA INDISPONÍVEL") and valor is None, str(recusa)
        saneador = "pendente de confirmação"
    try:
        gerar_termo_apostila(r)
        termo = True
    except ValueError:
        termo = False
    reais = None if valor is None else f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    ok = (lidos == codigos and xls == valor and a["valor"] == valor and bool(c["A20"].value) is pede
          and (nome not in VTA or s["B9"].value == VTA[nome])
          and (rotulo is None or rotulo == s["B8"].value) and s["B8"].value == rotulo_situacao_vta(r)
          and d["H14"].value == ("VALIDADO" if valor is not None else d["H14"].value) and (valor is not None or d["H14"].value != "VALIDADO")
          and ((reais in saneador) if reais else "pendente de confirmação" in saneador)
          and termo == (valor is not None and s["B8"].value == O and m["B326"].value is not True) == sit["formaliza"]
          and m["B326"].value is (nome in SEM_REGRA_NO_VTA)
          and (valor is not None or "etroativo pendente" in s["C13"].value))
    return None if ok else (
        nome, lidos, xls, a["situacao"], a["valor"], a["mensagem"][:260], s["B8"].value, rotulo_situacao_vta(r),
        d["H14"].value, s["G6"].value, c["A20"].value, saneador[:90], termo, sit["motivo"][:200], str(s["C13"].value)[:200])


@nativo
@pytest.mark.parametrize("parte", ["regular", "conjunto", "abril", "julho"])
def test_excel_python_e_documentos_coincidem(tmp_path, parte):
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from tests._excel_com import excel_privado
    casos = {k: v[0] for k, v in CASOS.items() if grupo(k) == parte}
    origem = tmp_path / "origem.xlsx"
    origem.write_bytes(gerar_coleta_oficial_preenchida(dados_da_coleta(parte)))
    with excel_privado() as sessao:
        _calcular(sessao.app, origem, tmp_path, casos)
    erros = [e for k in casos if (e := conferir(k, (tmp_path / f"{k}.xlsx").read_bytes()))]
    assert not erros, "\n\n".join(map(str, erros))


def _fluxo_real(efeitos, em_apuracao):
    """Datas decididas pela geração: só o pedido e o efeito são informados, como faz a Calculadora."""
    dados = _dados(3)
    dados["contexto_contratual_anterior"] = {"ultimo_ciclo_concedido": f"C{min(em_apuracao) - 1}"}
    for n, ciclo in enumerate(dados["ciclos"], 1):
        ciclo.update(percentual_aplicado=.10, ciclo_ja_concedido=n not in em_apuracao, objeto_analise_atual=n in em_apuracao)
        if n in efeitos:
            ciclo.update({k: efeitos[n].date() for k in ("data_pedido", "financeiro_inicio", "data_abertura_fisica_exata")})
    return dados


# Efeito tardio pelo fluxo normal, com VTA calculável. A partir do último VTA e pela reconstrução:
# C3 em 01/04/2026: 115.150 + 460 x 12,10 = 20.000 + 16.500 + 18.150 + 40 x 121 + 460 x 133,10 = 120.716; retroativo 60 x 12,10.
# C2 em 01/04/2025, que leva C3 a 01/04/2026: 108.000 + 610 x 11 + 490 x 12,10 = 20.000 + 16.500 + 40 x 110 + 120 x 121
# + 490 x 133,10 = 120.639; retroativo 120 x 11 + 100 x 23,10.
FLUXO_REAL = {
    "c3_tardio": ({3: D(2026, 4, 1)}, (3,), D(2026, 1, 1), 115150, (650, 460, 150, 400), {("itens_Consumidos", "AS2"): 40}, 120716, 726),
    "c2_tardio_desloca_c3": ({2: D(2025, 4, 1), 3: D(2026, 4, 1)}, (2, 3), D(2026, 4, 1), 108000, (610, 490, 160, 390),
                             {("itens_Consumidos", "AR2"): 40}, 120639, 3630),
}


@nativo
@pytest.mark.parametrize("nome", list(FLUXO_REAL))
def test_efeito_tardio_pelo_fluxo_real_tem_vta_pelos_dois_caminhos(tmp_path, nome):
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from tests._excel_com import excel_privado
    efeitos, apurados, inicio_c3, g8, (q2, q3, consumo_c2, posicao), antes, vta, retro = FLUXO_REAL[nome]
    origem = tmp_path / "origem.xlsx"
    origem.write_bytes(gerar_coleta_oficial_preenchida(_fluxo_real(efeitos, apurados)))
    assert load_workbook(origem, read_only=True)["parametros"]["C5"].value == inicio_c3
    n, _, d = eq(3, g8, (), {})
    d.update({("itens_Remanesc", c): q for c, q in (("E2", 800), ("G2", q2), ("I2", q3))})
    d.update({("itens_Consumidos", c): q for c, q in (("E2", 200), ("G2", 150), ("I2", consumo_c2), ("K2", 100))})
    d.update({("parametros", f"A{k + 2}"): "Sim" if k in apurados else "Nao" for k in (1, 2, 3)})
    d.update({("CICLO_EM_EXECUCAO", "C13"): posicao, ("CONTROLE", "G14"): D(2024, 6, 1),
              ("CONTROLE", "G15"): f"C{min(apurados) - 1}", **antes})
    d.update({("parametros", c): v for c, v in (("H5", D(2026, 4, 1)),)})  # valor da própria geração
    casos = {"base": (n, g8, d), "reconstrucao": (n, g8, {**d, ("CONTROLE", "G17"): "Reconstrução histórica"})}
    with excel_privado() as sessao:
        _calcular(sessao.app, origem, tmp_path, casos)
    for caso_ in casos:
        wb = load_workbook(tmp_path / f"{caso_}.xlsx", data_only=True)
        assert (wb["RESULTADOS"]["B8"].value, wb["RESULTADOS"]["B9"].value, wb["MEMORIA_RESULTADOS"]["D15"].value) == (O, vta, retro), caso_


@pytest.fixture(scope="module")
def coleta():
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    return load_workbook(io.BytesIO(gerar_coleta_oficial_preenchida(_dados(3))))


def test_campos_condicionais_editaveis_e_vazios(coleta):
    c = coleta["CONTROLE"]
    assert c["B16"].value == "12.26" and c["A21"].value.startswith("ORIENTADOR")
    for cel in ("B20", "G20"):
        assert c[cel].value is None and not c[cel].protection.locked
    for cel in ("A20", "D20"):
        assert c[cel].value.startswith("=IF(MEMORIA_RESULTADOS!$B$321,") and c[cel].protection.locked
    lista = next(v for v in c.data_validations.dataValidation if "B20" in v.sqref)
    assert len(lista.formula1) <= 255 and "Sem arredondar" in lista.formula1


def test_formulas_novas_respeitam_os_limites_do_excel(coleta):
    for aba in coleta.worksheets:
        for linha in aba.iter_rows():
            for cel in linha:
                if isinstance(cel.value, str) and cel.value.startswith("="):
                    assert len(cel.value) <= 8192, cel.coordinate
                    if aba.title == "MEMORIA_RESULTADOS" and cel.row > 300:
                        assert cel.value.count("(") == cel.value.count(")")
                        assert all(len(t) <= 255 for t in re.findall(r'"([^"]*)"', cel.value)), cel.coordinate


def test_outros_metodos_mantem_a_formula_anterior(coleta):
    m = coleta["MEMORIA_RESULTADOS"]
    for j, c in enumerate("BCDE", 11):
        assert m[f"D{j}"].value.startswith(f'=IF($B$4="Itens",{c}$314,IF(')


def _acao_do_saneador():
    """Executa só o card do Saneador, com as funções reais da página."""
    import ast
    import streamlit as st
    from pathlib import Path
    from _templates_documentos import gerar_despacho_saneador
    fonte = Path(st.session_state["pagina"]).read_text(encoding="utf-8")
    alvos = ("_render_pendencia_documento", "_render_acao_documento_upload")
    espaco = {"st": st, "gerar_despacho_saneador": gerar_despacho_saneador}
    for no in ast.parse(fonte).body:
        if isinstance(no, ast.FunctionDef) and no.name in alvos:
            exec(ast.unparse(no), espaco)
    espaco[alvos[1]]("despacho_saneador", {"habilitado": True, "rotulo": "Disponível"}, st.session_state["resultado"])


def test_saneador_na_web_entrega_o_arquivo_ou_diz_por_que_recusou():
    from pathlib import Path
    from streamlit.testing.v1 import AppTest
    from _objeto_processo_reajuste import CHAVE_OBJETO_PROCESSO
    from test_retroativo_itens_1244 import _leitura
    leitura = _leitura({"C1": .1}, {"C0": 50, "C1": 100}, em_apuracao={"C1"})
    pagina = str(Path(__file__).resolve().parents[1] / "pages" / "03_Valor_Global.py")

    def card(resultado):
        at = AppTest.from_function(_acao_do_saneador, default_timeout=60)
        at.session_state["pagina"], at.session_state["resultado"] = pagina, resultado
        at.run()
        assert not at.exception
        return [e.proto.label for e in at.get("download_button")], [b.label for b in at.button], [c.value for c in at.caption]
    baixar, botoes, _ = card(leitura)
    assert baixar == ["Baixar DOCX"] and not botoes
    leitura[CHAVE_OBJETO_PROCESSO].setdefault("dados_operacionais", {})["saldo_temporal_comum"] = {"ativo": True}
    baixar, botoes, avisos = card(leitura)
    assert baixar == ["Baixar DOCX"] and not botoes and not avisos  # sai com ressalvas
    # Sem ciclo com percentual e sem valor calculado não há o que analisar: recusa com o motivo.
    leitura = _leitura({}, {"C0": 50, "C1": 100}, em_apuracao={"C1"})
    leitura[CHAVE_OBJETO_PROCESSO].setdefault("dados_operacionais", {})["saldo_temporal_comum"] = {"ativo": True}
    baixar, botoes, avisos = card(leitura)
    assert not baixar and botoes == ["Indisponível nesta Coleta"] and "nenhum ciclo com percentual" in avisos[0]
