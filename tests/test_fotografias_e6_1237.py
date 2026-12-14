"""Cl8us 12.37 — R2 (fotografias econômicas por referência) e E6 Financeiro.

R2: o bloco 8 da GRAFICOS passa a demonstrar, para os três métodos, data,
quantidade remanescente, execução acumulada, saldo e VTA de cada referência.
É demonstrativo: o VTA oficial continua em MEMORIA_RESULTADOS!B26.

Sem dependência circular: no Financeiro, BD2/BD7/BH4/BH5 leem GRAFICOS
D/F/H/J 60–65, e T49/T23/D35 dependem de BD2. O ramo do Financeiro dessas
células avalia só a fórmula 12.36 (o Excel avalia todos os argumentos de AND).

E6 Financeiro: item nascido depois da fotografia do ciclo vigente entra na
referência segura (BD6) só com abertura zero comprovada; sem prova, fecha.
Cenário independente: tools/auditoria_economica/cenarios.py
(AD_novo_item_C4_apos_fotografia), gate E6_AD_novo_pos_fotografia_fin.
"""
from __future__ import annotations

import io
import re
from datetime import date

import pytest
from openpyxl import Workbook, load_workbook

from _coleta_oficial import obter_coleta_oficial_bytes
from _fotografias_economicas import (
    LINHA_POSICAO, LINHAS_ABERTURA, ROTULO_QTD, TITULO, ler_fotografias_economicas,
)
from _vta_referencia_financeiro_segura import _nascido_apos_foto

M = "MEMORIA_RESULTADOS!"


@pytest.fixture(scope="module")
def coleta():
    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    yield wb
    wb.close()


# ------------------------------------------------------------------ R2

def test_r2_bloco_de_fotografias_por_referencia(coleta):
    g = coleta["GRAFICOS"]
    assert g["A58"].value == TITULO
    assert g["D59"].value == "Data"
    assert g["E59"].value == ROTULO_QTD
    assert g["F59"].value == "Execução acumulada atualizada"
    assert g["J59"].value == "VTA demonstrativo"
    for faixa in g.merged_cells.ranges:
        assert not (faixa.min_row <= LINHA_POSICAO and faixa.max_row >= LINHAS_ABERTURA[0]
                    and faixa.min_col <= 5 and faixa.max_col >= 4), str(faixa)
    for r in (*LINHAS_ABERTURA, LINHA_POSICAO):
        for col in ("E", "F", "H", "J"):
            assert str(g[f"{col}{r}"].value).startswith(("=IF", "=IFERROR")), (col, r)
    # Natureza declarada no texto: demonstrativo, B26 permanece o oficial.
    assert "B26" in g["A67"].value


def _sem_ramos_de_outro_metodo(formula: str) -> str:
    """Remove o ramo THEN de cada IF(MEMORIA_RESULTADOS!$B$4="PCs"|"Itens",...)."""
    padrao = re.compile(r'IF\(MEMORIA_RESULTADOS!\$B\$4="(?:PCs|Itens)",')
    while True:
        achado = padrao.search(formula)
        if not achado:
            return formula
        i, prof, aspas = achado.end(), 0, False
        while i < len(formula):
            ch = formula[i]
            if ch == '"':
                aspas = not aspas
            elif not aspas and ch == "(":
                prof += 1
            elif not aspas and ch == ")":
                prof -= 1
            elif not aspas and ch == "," and prof == 0:
                break
            i += 1
        formula = formula[:achado.start()] + "IF(FALSE," + formula[i:]


# Referências que dependem de BD2 (ou específicas de PCs/Itens): proibidas no
# caminho de cálculo do Financeiro das células lidas por BD7/BH4/BH5.
_PROIBIDAS_NO_FINANCEIRO = ("$T$49", "$T$23", "$D$35", "$T$50", "$BB$2", "$F$20",
                            "$T$21", "$T$39", "$BP$8", "$W$46", "$BD$", "$BH$", "$B$26")


def test_r2_ramo_financeiro_sem_dependencia_circular(coleta):
    g = coleta["GRAFICOS"]
    for r in (*LINHAS_ABERTURA, LINHA_POSICAO):
        for col in ("D", "F", "H", "J"):
            formula = g[f"{col}{r}"].value
            if not (isinstance(formula, str) and formula.startswith("=")):
                continue
            restante = _sem_ramos_de_outro_metodo(formula)
            achadas = [ref for ref in _PROIBIDAS_NO_FINANCEIRO
                       if re.search(re.escape("MEMORIA_RESULTADOS!" + ref)
                                    + (r"(?![0-9])" if ref[-1].isdigit() else ""), restante)]
            assert not achadas, (f"{col}{r}", achadas)


def _literais(formula: str) -> list[str]:
    return [m.replace('""', '"') for m in re.findall(r'"((?:[^"]|"")*)"', formula)]


# Pré-existente na 12.36 (MEMORIA_RESULTADOS!BF6, motivos das travas): o Excel
# nativo calcula a célula (valor em cache comprovado na homologação). Nenhuma
# fórmula nova pode somar-se a esta lista.
_LITERAIS_LONGOS_PREEXISTENTES = {("MEMORIA_RESULTADOS", "BF6")}


def test_nenhum_literal_de_formula_excede_o_limite_do_excel(coleta):
    """Literal > 255 vira _xlfn._LONGTEXT no Excel e o resultado se perde."""
    excedentes = []
    for ws in coleta.worksheets:
        for linha in ws.iter_rows():
            for cel in linha:
                v = cel.value
                if isinstance(v, str) and v.startswith("="):
                    assert "_LONGTEXT" not in v, (ws.title, cel.coordinate)
                    assert len(v) <= 8192, (ws.title, cel.coordinate)
                    if (any(len(t) > 255 for t in _literais(v))
                            and (ws.title, cel.coordinate) not in _LITERAIS_LONGOS_PREEXISTENTES):
                        excedentes.append((ws.title, cel.coordinate))
    assert not excedentes, excedentes


def test_r2_coleta_em_branco_nao_apresenta_fotografias(coleta):
    leitura = ler_fotografias_economicas(coleta)
    assert not (leitura or {}).get("disponivel")


# ------------------------------------------------------------------ E6 Financeiro

def test_e6_bd6_aceita_somente_nascimento_comprovado(coleta):
    bd6 = coleta["MEMORIA_RESULTADOS"]["BD6"].value
    # Caminho 12.14 preservado: linha referida à fotografia do ciclo vigente.
    assert "=CONTROLE!$B$2)*(" in bd6
    # Abertura zero só com todas as provas.
    for prova in ("CICLO_EM_EXECUCAO!$B$13:$B$211=0",
                  "posicao_contratual!$Y$2:$Y$200=$T$20",
                  "INDEX(posicao_contratual!$AG$2:$AK$200,0,$T$20+1)=0",
                  "posicao_contratual!$AA$2:$AA$200>",
                  "posicao_contratual!$AA$2:$AA$200<=",
                  "CICLO_EM_EXECUCAO!$I$13:$I$211=INDEX(posicao_contratual!$AB$2:$AF$200,0,$T$20+1)"):
        assert prova in bd6, prova
    assert bd6.count("(") == bd6.count(")")


FOTO, CORTE = date(2027, 1, 1), date(2027, 12, 31)


def _mundo_item_novo(**ajustes):
    """posicao_contratual linha 3 ↔ CICLO_EM_EXECUCAO linha 14 (item I2, C4)."""
    wb = Workbook()
    pos, cic = wb.create_sheet("posicao_contratual"), wb.create_sheet("CICLO_EM_EXECUCAO")
    valores = {
        "item_pos": "I2", "item_cic": "I2", "qtd_ref": 0, "ciclo_nasc": 4,
        "inclusao": date(2027, 3, 15), "delta_posterior": 200, "abertura_contratual": 0,
        "movimentos": 200,
    }
    valores.update(ajustes)
    pos.cell(3, 1).value = valores["item_pos"]
    pos.cell(3, 25).value = valores["ciclo_nasc"]          # Y  CICLO_NASCIMENTO
    pos.cell(3, 27).value = valores["inclusao"]            # AA DATA_EFEITO_INICIAL
    pos.cell(3, 32).value = valores["delta_posterior"]     # AF DELTA_POSTERIOR_ABERTURA_C4
    pos.cell(3, 37).value = valores["abertura_contratual"]  # AK QTD_CONTRATUAL_ABERTURA_C4
    cic.cell(14, 1).value = valores["item_cic"]
    cic.cell(14, 2).value = valores["qtd_ref"]             # B quantidade na referência
    cic.cell(14, 9).value = valores["movimentos"]          # I aditivos do período
    return wb


def test_e6_python_aceita_item_nascido_apos_a_fotografia_com_provas():
    assert _nascido_apos_foto(_mundo_item_novo(), 3, 14, 4, FOTO, CORTE) is True


@pytest.mark.parametrize("ajuste", [
    {"qtd_ref": 5},                       # existia na fotografia
    {"qtd_ref": None},                    # quantidade na referência não comprovada
    {"ciclo_nasc": 3},                    # nasceu antes do ciclo vigente
    {"abertura_contratual": 10},          # havia quantidade contratual na abertura
    {"abertura_contratual": None},
    {"inclusao": date(2026, 12, 1)},      # inclusão anterior à fotografia
    {"inclusao": FOTO},                   # na própria data: segue a regra da fotografia
    {"inclusao": date(2028, 1, 10)},      # inclusão posterior ao corte
    {"inclusao": None},                   # data de inclusão ausente
    {"movimentos": 150},                  # movimentos ≠ aditivos posteriores à abertura
    {"movimentos": None},
    {"item_pos": "I9"},                   # linhas de itens diferentes
], ids=lambda a: "-".join(f"{k}={v}" for k, v in a.items()))
def test_e6_python_sem_prova_continua_fechado(ajuste):
    assert _nascido_apos_foto(_mundo_item_novo(**ajuste), 3, 14, 4, FOTO, CORTE) is False


# ------------------------------------------------------------------ R2 documentos

_FOTO_OK = {
    "disponivel": True, "metodo": "PCs", "vta_oficial": 12546.08, "referencia_oficial": "atual",
    "referencias": [
        {"referencia": "C3", "rotulo": "Abertura C3", "data": "2026-01-01", "disponivel": True,
         "oficial": False, "execucao_acumulada": 5000.0, "saldo": 6509.96, "vta_demonstrativo": 11509.96},
        {"referencia": "atual", "rotulo": "Posição atual", "data": "2027-12-31", "disponivel": True,
         "oficial": True, "execucao_acumulada": 6000.0, "saldo": 6546.08, "vta_demonstrativo": 12546.08},
        {"referencia": "C4", "rotulo": "Abertura C4", "data": None, "disponivel": False,
         "oficial": False, "execucao_acumulada": None, "saldo": None, "vta_demonstrativo": None},
    ],
}


def test_r2_sumario_anexo_separado_do_vta_oficial():
    from _sumario_executivo import (
        TITULO_FOTOGRAFIAS, _bloco_fotografias_economicas, _estilos_pdf,
    )
    historia = []
    _bloco_fotografias_economicas(historia, {"fotografias_economicas": _FOTO_OK}, _estilos_pdf())
    assert len(historia) == 3
    assert "não oficial" in TITULO_FOTOGRAFIAS and "Anexo" in TITULO_FOTOGRAFIAS
    # Indisponível ou ausente: nada é apresentado.
    for fot in ({}, {**_FOTO_OK, "disponivel": False}):
        vazio = []
        _bloco_fotografias_economicas(vazio, {"fotografias_economicas": fot}, _estilos_pdf())
        assert vazio == []


def test_r2_sumario_anexo_vem_depois_da_sintese():
    import inspect
    import _sumario_executivo as se
    fonte = inspect.getsource(se.gerar_sumario_executivo_pdf) if hasattr(se, "gerar_sumario_executivo_pdf") \
        else inspect.getsource(se)
    assert fonte.index("_bloco_sintese(historia") < fonte.index("_bloco_fotografias_economicas(historia")


def test_r2_despacho_so_remete_ao_anexo_sem_segundo_vta():
    import inspect
    import _templates_documentos as td
    assert "R$" not in td.TEXTO_FOTOGRAFIAS_DESPACHO
    assert "não oficial" in td.TEXTO_FOTOGRAFIAS_DESPACHO
    assert "TEXTO_FOTOGRAFIAS_DESPACHO" in inspect.getsource(td._ds_secao3_resultado)
