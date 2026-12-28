"""Coleta 12.1 — RESULTADOS: card RETRO. RECONHECIDO + POTENCIAL e situacao.

Somente apresentacao. Dois blocos:

* ESTRUTURA (CI): ordem dos cards, fontes do card novo (as MESMAS dos cards
  RETROATIVO RECONHECIDO e RETROATIVO POTENCIAL), soma sem nome definido e sem
  leitores, faixa da situacao com tres estados e formatacao condicional que so
  le a propria aba.
* EXCEL REAL (RUN_EXCEL_INTEGRATION=1): o caso de uso da 11.8/12.0 (PCs C0..C2,
  um PC nao pago), com PC_PAGO e a lista de PCs variados, gera por calculo real
  os casos reconhecido/potencial > 0 ou = 0, o bloqueio REVISE e os tres
  estados da situacao; VTA, reconhecido e potencial sao comparados com o
  template da Coleta 12.0 (A/B) e o arquivo abre, salva e reabre sem reparo.
"""
from __future__ import annotations

import io
import os
import re
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "tools"))

import aplicar_resultados_retro_reconhecido_potencial as novo  # noqa: E402
from _resultados_abas import ABA_RESULTADOS  # noqa: E402

TEMPLATE = RAIZ / "templates" / "COLETA_REAJUSTE_OFICIAL.xlsx"
# Merge do PR #188 (ultima Coleta 12.0): base do A/B no Excel real.
COMMIT_BASE_120 = "7c124052384a92b013b35bfe2d7026f4ed3e780e"

# Cl8us 12.33 / Coleta 12.14 (PR #217, 42eaf29; preclusao em a91f105): PC de
# ciclo precluso ("Nao" = sem reajuste proprio) preserva o fator ACUMULADO
# ANTERIOR. O PC-C2 (200,00 em C2 precluso) carrega o C1 (3,81%) e entra no
# retroativo reconhecido: 200 x 3,81% = 7,62. E o mesmo valor que
# tests/test_coleta_118_excel_real.py ja fixa em EXEC_C2 = 200.0 + 7.62.
RECONHECIDO_PC_C2_FATOR_ANTERIOR = 7.62

# Cl8us 12.33 / Coleta 12.14 (PR #217): RESULTADOS!C13 = mensagem da 12.1 +
# aviso do VTA quando as duas decomposicoes divergem, isto e,
# ISNUMBER(MEMORIA_RESULTADOS!W51) e ABS(W51) > MEMORIA_RESULTADOS!D4
# (_guia_visual_vta.formula_alerta_vta; contrato exato em
# tests/_extensoes_coleta_1214.py e tests/test_guia_visual_vta.py).
# Oraculo independente: o texto homologado do aviso, escrito aqui por extenso
# (nao extraido da implementacao). test_aviso_vta_literal_e_o_da_formula
# confere que a formula do produto usa exatamente este texto.
SUFIXO_ALERTA_VTA = (" VTA: as referências temporais divergem; confira execução e "
                     "saldo na mesma data antes da formalização. Ver GRAFICOS.")
TOLERANCIA_D4 = 0.005   # MEMORIA_RESULTADOS!D4 (Tolerância) no template


def _alerta_vta(r: dict) -> str:
    """Sufixo que a 12.14 acrescenta a C13, lido das MESMAS celulas da formula."""
    mem = r["valores"]["MEMORIA_RESULTADOS"]
    w51, d4 = mem[50][22], mem[3][3]          # MEMORIA_RESULTADOS!W51 e D4
    diverge = (isinstance(w51, (int, float)) and not isinstance(w51, bool)
               and abs(w51) > d4)
    return SUFIXO_ALERTA_VTA if diverge else ""

_CACHE: dict[str, object] = {}


def _template():
    if "template" not in _CACHE:
        _CACHE["template"] = load_workbook(TEMPLATE)
    return _CACHE["template"]


def _gerado():
    if "gerado" not in _CACHE:
        from _coleta_oficial import obter_coleta_oficial_bytes

        _CACHE["gerado"] = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    return _CACHE["gerado"]


# =========================================================================== #
# ESTRUTURA
# =========================================================================== #
def test_cards_na_ordem_pedida():
    from tests._extensoes_coleta_1214 import B8_1243, _referencia_1237
    saldo = "SALDO REMANESCENTE"
    for wb in (_template(), _gerado()):
        ws = wb[ABA_RESULTADOS]
        assert [ws[f"{c}8"].value for c in "BCDEFG"] == [
            B8_1243 if "GRAFICOS" in wb.sheetnames else "VTA OFICIAL",
            "RETROATIVO RECONHECIDO",
            "RETROATIVO POTENCIAL",
            "RETRO. RECONHECIDO + POTENCIAL",
            _referencia_1237("F8", saldo) if "GRAFICOS" in wb.sheetnames else saldo,
            "ÍNDICE ACUMULADO",
        ]


def test_cards_existentes_mantem_as_mesmas_fontes():
    ws = _template()[ABA_RESULTADOS]
    assert ws["B9"].value == "=IF(ISNUMBER(VTA_FINAL),VTA_FINAL,MEMORIA_RESULTADOS!$AG$2)"
    assert ws["C9"].value == (
        "=IF(ISNUMBER(RESULTADOS_DETALHE!$D$22),RESULTADOS_DETALHE!$D$22,"
        "MEMORIA_RESULTADOS!$AG$2)"
    )
    assert ws["D9"].value == (
        '=IF(NOT(METODO_RETROATIVO="PCs"),MEMORIA_RESULTADOS!$AG$2,'
        "IF(ISNUMBER(RETROATIVO_POTENCIAL_VTA),RETROATIVO_POTENCIAL_VTA,"
        "MEMORIA_RESULTADOS!$AG$2))"
    )
    assert "SALDO_REMANESCENTE_ATUAL" in ws["F9"].value
    assert ws["G9"].value == "=F6"


def test_card_novo_espelha_a_soma_da_camada_tecnica():
    ws = _template()[ABA_RESULTADOS]
    assert ws["E9"].value == (
        "=IF(ISNUMBER(MEMORIA_RESULTADOS!$T$66),MEMORIA_RESULTADOS!$T$66,"
        "MEMORIA_RESULTADOS!$AG$2)"
    )
    mem = _template()["MEMORIA_RESULTADOS"]
    assert mem["T66"].value == novo.FORMULAS_MEMORIA["T66"]
    assert mem["AG65"].value == "Soma do retroativo reconhecido com a parcela potencial."


def test_soma_usa_somente_as_fontes_dos_dois_cards():
    """reconhecido + potencial: nenhuma outra aba, nenhum recalculo."""
    t66 = _template()["MEMORIA_RESULTADOS"]["T66"].value
    assert set(re.findall(r"[A-Za-z_]+!\$?[A-Z]+\$?\d+", t66)) == {
        "RESULTADOS_DETALHE!$D$22"}
    nomes = set(re.findall(r"\b[A-Z][A-Z_]{4,}\b", re.sub(r'"[^"]*"', "", t66)))
    assert nomes - {"RESULTADOS_DETALHE", "ISNUMBER", "ROUND"} == {
        "METODO_RETROATIVO", "RETROATIVO_POTENCIAL_VTA"}
    assert "ROUND(RESULTADOS_DETALHE!$D$22+RETROATIVO_POTENCIAL_VTA,2)" in t66
    for aba in ("itens_PC", "financeiro", "itens_Consumidos", "itens_Remanesc",
                "CICLO_EM_EXECUCAO", "aditivos", "historico_VU"):
        assert aba not in t66


def test_soma_nao_tem_nome_nem_leitores():
    """A soma-resumo nao vira parcela: nenhum nome definido, nenhuma formula
    alem do card E9 e nenhum leitor Python apontam para T66."""
    wb = _template()
    for nome, definicao in wb.defined_names.items():
        assert "$T$66" not in definicao.attr_text, nome
    leitores = [
        (ws.title, c.coordinate)
        for ws in wb.worksheets for linha in ws.iter_rows() for c in linha
        if isinstance(c.value, str) and c.value.startswith("=") and (
            "$T$66" in c.value
            or (ws.title == "MEMORIA_RESULTADOS" and re.search(r"\$?T\$?66\b", c.value)))
    ]
    assert leitores == [(ABA_RESULTADOS, "E9")]
    for arquivo in RAIZ.glob("*.py"):
        texto = arquivo.read_text(encoding="utf-8", errors="ignore")
        # A extensão candidata escreve a célula de apresentação, não a lê
        # como fonte econômica. Os demais módulos continuam proibidos.
        if arquivo.name=="_financeiro_pendente_1214.py":
            assert 'envolver(m,"T66",' in texto
            assert not re.search(r"""\[["']T66["']\]""", texto)
        elif arquivo.name == "_potencial_pc_cobertura_1236.py":
            # RP-1 (12.36): a camada ESCREVE T66 — um termo a mais na soma do
            # card E9 (o potencial já contemplado) — e nunca o lê como fonte.
            assert ('("MEMORIA_RESULTADOS", "T66", '
                    '"ROUND(RESULTADOS_DETALHE!$D$22+RETROATIVO_POTENCIAL_VTA,2)",\n'
                    '     "ROUND(RESULTADOS_DETALHE!$D$22+RETROATIVO_POTENCIAL_VTA+N($BP$4),2)")'
                    ) in texto
            assert len(re.findall(r"""["']T66["']""", texto)) == 1
            assert not re.search(r"""\[["']T66["']\]""", texto)
        else:
            assert not re.search(r"""["']T66["']""", texto), arquivo.name


def test_faixa_da_situacao_tem_tres_estados():
    ws = _template()[ABA_RESULTADOS]
    assert ws["B12"].value == "SITUAÇÃO DA APURAÇÃO"
    assert ws["C12"].value == (
        '=IF(LEFT(RESULTADOS_DETALHE!$A$7,4)="APUR",RESULTADOS_DETALHE!$A$7,'
        "MEMORIA_RESULTADOS!$AG$67)"
    )
    # Coleta 12.8: C13 so troca o texto com status CONFERIR/BASE INSUFICIENTE;
    # fora disso continua sendo T67 (test_status_conferir_base_insuficiente).
    from _conferencias_execucao import FORMULAS_MENSAGENS_RESULTADOS
    assert ws["C13"].value == FORMULAS_MENSAGENS_RESULTADOS["C13"]
    assert ws["C13"].value.endswith(",MEMORIA_RESULTADOS!$T$67)")
    mem = _template()["MEMORIA_RESULTADOS"]
    assert mem["AG67"].value == "REVISE A APURAÇÃO"
    assert mem["AG68"].value == (
        "Existem pendências que precisam ser corrigidas antes da conclusão.")
    assert mem["AG69"].value + "R$ 119,20" + mem["AG70"].value == (
        "Nenhuma pendência impeditiva identificada. Há R$ 119,20 de retroativo "
        "potencial, sujeito à confirmação."
    )
    t67 = mem["T67"].value
    # A regra de pendencia continua sendo a do detalhe (A7: $J$5 = 0).
    assert 'LEFT(RESULTADOS_DETALHE!$A$7,4)<>"APUR"' in t67
    assert "FIXED(RETROATIVO_POTENCIAL_VTA,2)" in t67 and "TEXT(" not in t67
    assert t67.count("RESULTADOS_DETALHE!$B$7") == 4
    assert {"C12:G12", "C13:G13"} <= {str(m) for m in ws.merged_cells.ranges}


def test_cores_da_situacao_so_leem_a_propria_aba():
    from tests._extensoes_coleta_1214 import AMBAR_1243
    for wb in (_template(), _gerado()):
        ws = wb[ABA_RESULTADOS]
        regras = {
            regra.formula[0]: regra.dxf.fill.bgColor.rgb
            for faixa in ws.conditional_formatting if str(faixa.sqref) == "B12:G13"
            for regra in faixa.rules
        }
        assert regras == {
            'LEFT($C$12,4)="REVI"': "FFFFC7CE",
            # Coleta 12.8: CONFERIR/BASE INSUFICIENTE em ambar, nao no verde.
            # 12.43: na Coleta gerada C12 mostra o próprio status.
            (AMBAR_1243 if "GRAFICOS" in wb.sheetnames else
             'AND(LEFT($C$12,4)="APUR",OR(STATUS_RESULTADOS="CONFERIR",'
             'STATUS_RESULTADOS="BASE INSUFICIENTE"))'): "FFFFEB9C",
            'AND(LEFT($C$12,4)="APUR",N($D$9)>0)': "FFEEF3CF",
            'AND(LEFT($C$12,4)="APUR",N($D$9)<=0)': "FFC6EFCE",
        }
        assert "G8:G10" not in {str(f.sqref) for f in ws.conditional_formatting}


def test_descritor_bate_com_template_e_coleta_gerada():
    # Coleta 12.4: + tabela SALDO REMANESCENTE — EVOLUCAO (so espelhos).
    # Coleta 12.5: saldo em B65:G72 e o bloco PCs desce para B74:G83.
    import aplicar_coleta_125_saldo_posicao as c125
    from _conferencias_execucao import FORMULAS_MENSAGENS_RESULTADOS
    legado = {**c125.formulas_executivo(), **c125.formulas_saldo()}
    # Coleta 12.7: mensagens condicionais nas mesmas celulas, sem mudar abas.
    esperado = {**legado, **FORMULAS_MENSAGENS_RESULTADOS}
    for wb in (_template(), _gerado()):
        ws = wb[ABA_RESULTADOS]
        formulas = {
            c.coordinate: c.value for linha in ws.iter_rows() for c in linha
            if isinstance(c.value, str) and c.value.startswith("=")
        }
        if "GRAFICOS" in wb.sheetnames:
            from _guia_visual_vta import formula_alerta_vta, formula_observacao_vta
            from _conferencias_execucao import FORMULAS_MENSAGENS_1243
            esperado_gerado = dict(esperado, C13=formula_alerta_vta(FORMULAS_MENSAGENS_1243["C13"]),
                                   D32=FORMULAS_MENSAGENS_1243["D32"],
                                   D20=formula_observacao_vta())
        else:
            esperado_gerado = esperado
        if "GRAFICOS" in wb.sheetnames:
            alteradas={"C9","D9","D10","E10","C21","D21","C22","D22","D17","D18"}
            # 12.33: travas econômicas (A2/A4/E1-E4) como envoltório externo exato.
            from tests._extensoes_coleta_1214 import TRAVAS_1233, envolver_1233
            for (aba, k) in TRAVAS_1233:
                if aba == "RESULTADOS" and k not in alteradas:
                    esperado_gerado[k] = envolver_1233(aba, k, esperado_gerado[k])
            # 12.36 (RP-1): textos do potencial já contemplado, como envoltório
            # externo exato (a fórmula homologada segue intacta por dentro).
            import _potencial_pc_cobertura_1236 as rp1
            for (aba, k) in rp1.ENVOLTORIOS:
                if aba == "RESULTADOS" and k not in alteradas:
                    esperado_gerado[k] = rp1.envolver(aba, k, esperado_gerado[k])
            # 12.36: com o VTA fechado a composição exibe "—" (envoltório externo).
            import _apresentacao_bloqueio_1236 as ab
            for (_aba, k) in ab.CELULAS_DECLARADAS:
                if k not in alteradas:
                    esperado_gerado[k] = ab.envolver(esperado_gerado[k])
            # 12.37 identifica a referência do saldo apenas na Coleta gerada.
            from tests._extensoes_coleta_1214 import _referencia_1237, formula_esperada_1233
            esperado_gerado["F8"] = _referencia_1237("F8", "SALDO REMANESCENTE")
            for k in ("F9", "F10", "B19", "D19"):
                esperado_gerado[k] = formula_esperada_1233(ABA_RESULTADOS, k, esperado[k])
            # 12.38: fotografia física x abertura (B68:B71, E68:E71), alerta da
            # conferência econômica (C13) e datas independentes do idioma (D20).
            import _apresentacao_1238 as a1238
            from _conferencias_execucao import PREFIXO_ALERTA_C13
            from tests._extensoes_coleta_1214 import c13_corte_mensal
            for ciclo in range(1, 5):
                esperado_gerado[f"B{67 + ciclo}"] = a1238.formula_rotulo_referencia(ciclo)
                esperado_gerado[f"E{67 + ciclo}"] = a1238.formula_situacao_referencia(ciclo)
            esperado_gerado["C13"] = c13_corte_mensal(PREFIXO_ALERTA_C13 + esperado_gerado["C13"][1:])
            esperado_gerado["D20"] = a1238.formula_data_neutra(esperado_gerado["D20"])
            from tests._camada_1244 import NOVAS_1244, sem_continuidade, titulo_do_quadro
            from tests._extensoes_coleta_1214 import B8_1243, C14_1243, COMPARATIVO_1243, QUADRO_1243, situacao_1243
            esperado_gerado = {k: situacao_1243(k, v) for k, v in esperado_gerado.items()}
            esperado_gerado["B8"], esperado_gerado["C14"] = B8_1243, C14_1243
            formulas = {k: v for k, v in formulas.items() if k not in QUADRO_1243 | COMPARATIVO_1243}
            # 12.44: quadro da conferência (B13) e títulos dos Resultados A e B, antes textos fixos.
            assert not set(NOVAS_1244) & set(esperado_gerado)
            esperado_gerado.update(NOVAS_1244)
            esperado_gerado.update({k: titulo_do_quadro(k, _template()[ABA_RESULTADOS][k].value)
                                    for k in ("B16", "C16", "D16")})
            assert set(formulas)==set(esperado_gerado)
            for k in alteradas:
                # 12.44: o envoltório exato é conferido e retirado dos dois lados.
                assert sem_continuidade(k, esperado_gerado[k])[1:] in sem_continuidade(k, formulas[k]), k
                assert "AL$2" in formulas[k], k
            assert {k:v for k,v in formulas.items() if k not in alteradas}=={k:v for k,v in esperado_gerado.items() if k not in alteradas}
        else:
            assert formulas == esperado_gerado
    novo.validar_ascii_e_parenteses(legado)
    # Texto em portugues pode conter acentos; sintaxe e referencias continuam ASCII.
    novo.validar_ascii_e_parenteses({
        k: re.sub(r'"(?:[^" ]| |"")*"', '""', v)
        for k, v in FORMULAS_MENSAGENS_RESULTADOS.items()
    })
    novo.validar_ascii_e_parenteses(
        {k: v for k, v in novo.FORMULAS_MEMORIA.items() if v.startswith("=")})


def test_formatos_cor_e_area_de_impressao():
    ws = _template()[ABA_RESULTADOS]
    for endereco in ("B9", "C9", "D9", "E9", "F9"):
        assert "R$" in ws[endereco].number_format, endereco
    assert ws["G9"].number_format.startswith("0.00%")
    assert ws["E9"].fill.fgColor.rgb == "FFEDE7F6"      # lilas muito claro
    # Coleta 12.4/12.5: a area cobre o saldo (B65:G72) e o bloco PCs (B74:G83).
    assert str(ws.print_area).replace("'", "").endswith("RESULTADOS!$B$1:$G$83")


# =========================================================================== #
# EXCEL REAL
# =========================================================================== #
excel_real = pytest.mark.skipif(
    os.environ.get("RUN_EXCEL_INTEGRATION") != "1",
    reason="defina RUN_EXCEL_INTEGRATION=1 para executar o Excel COM",
)

VERDE, AMARELO_ESVERDEADO, ROSA = "C6EFCE", "EEF3CF", "FFC7CE"


def _cor(rgb: str) -> int:
    return int(rgb[4:6], 16) * 65536 + int(rgb[2:4], 16) * 256 + int(rgb[0:2], 16)


def _preencher(livro, metodo: str, pcs, financeiro: bool) -> None:
    """Caso de uso 11.8/12.0 (`test_coleta_120_excel_real._preencher`) com a
    lista de PCs variavel: (numero, data, valor, pago)."""
    from pywintypes import Time

    from test_coleta_118_excel_real import CORTE

    livro.Worksheets("CONTROLE").Range("B1").Value = metodo
    livro.Worksheets("CONTROLE").Range("B3").Value = Time(CORTE)
    itens = livro.Worksheets("itens_Remanesc")
    itens.Range("A2").Value = "1.1"
    itens.Range("B2").Value = 1000
    itens.Range("C2").Value = 10
    itens.Range("E2").Value = 950
    aba = livro.Worksheets("itens_PC")
    for linha, (numero, data_pc, valor, pago) in enumerate(pcs, start=2):
        aba.Range(f"A{linha}").Value = numero
        aba.Range(f"B{linha}").Value = Time(data_pc)
        aba.Range(f"D{linha}").Value = valor
        aba.Range(f"G{linha}").Value = pago
    if financeiro:
        fin = livro.Worksheets("financeiro")
        for linha in range(2, 74):
            competencia = fin.Range(f"A{linha}").Value
            if hasattr(competencia, "year") and competencia.replace(tzinfo=None) <= CORTE:
                fin.Range(f"C{linha}").Value = 50
    ciclo = livro.Worksheets("CICLO_EM_EXECUCAO")
    ciclo.Range("D5").Value2 = livro.Worksheets("CONTROLE").Range("B3").Value2
    livro.Application.CalculateFullRebuild()
    ciclo.Range("C13").Value = 800


def _pcs(pagos: dict[str, str] | None = None, *, so=None):
    """PCs do fixture 11.8 (PC-C0, PC-C1, PC-C1-NAO, PC-C2) com PC_PAGO trocado."""
    from test_coleta_118_excel_real import PCS

    pagos = pagos or {}
    return tuple(
        (numero, data_pc, valor, pagos.get(numero, pago))
        for numero, data_pc, valor, pago in PCS
        if so is None or numero in so
    )


def _rodar(tmp_path: Path, nome: str, metodo: str, *, pcs=(), financeiro=False,
           template: Path | None = None, monkeypatch=None) -> dict:
    import _coleta_oficial
    from test_coleta_118_excel_real import _dados
    from tests._excel_com import excel_privado

    if template is not None:
        monkeypatch.setattr(_coleta_oficial, "TEMPLATE_COLETA_OFICIAL", template)
    caminho = tmp_path / f"Coleta_{nome}.xlsx"
    try:
        caminho.write_bytes(_coleta_oficial.gerar_coleta_oficial_preenchida(_dados()))
    finally:
        if template is not None:
            monkeypatch.undo()
    with excel_privado() as sessao:
        resultado = _no_excel(sessao.app, caminho, metodo, pcs, financeiro)
    return resultado


def _ler(livro) -> dict:
    mem = livro.Worksheets("MEMORIA_RESULTADOS")
    det = livro.Worksheets("RESULTADOS_DETALHE")
    exe = livro.Worksheets("RESULTADOS")
    r = {c: mem.Range(c).Value2 for c in ("B16", "B26", "T39", "T40", "T66", "T67")}
    r.update({c: det.Range(c).Value2 for c in ("D22", "J5", "A7", "B7")})
    r.update({f"exe_{c}": exe.Range(c).Value2 for c in (
        "B9", "C9", "D9", "E9", "F9", "G9", "E10", "C12", "C13")})
    r["cor_faixa"] = int(exe.Range("B12").DisplayFormat.Interior.Color)
    r["valores"] = {
        aba: livro.Worksheets(aba).Range("A1:AG290").Value2
        for aba in ("MEMORIA_RESULTADOS", "RESULTADOS_DETALHE")
    }
    return r


def _no_excel(excel, caminho: Path, metodo: str, pcs, financeiro: bool) -> dict:
    """Todo proxy COM vive so aqui; ao retornar, o Excel pode encerrar."""
    from tests._excel_com import com_abrir, com_metodo

    livro = com_abrir(excel, caminho.resolve())
    _preencher(livro, metodo, pcs, financeiro)
    com_metodo(excel, "CalculateFullRebuild")
    resultado = _ler(livro)
    com_metodo(livro, "Save")
    com_metodo(livro, "Close", False)
    return resultado


def _pc():
    from test_coleta_118_excel_real import PC

    return PC


@excel_real
def test_1_reconhecido_e_potencial_positivos(tmp_path):
    r = _rodar(tmp_path, "rec_pot", _pc(), pcs=_pcs())
    assert r["exe_C9"] > 0 and r["exe_D9"] > 0
    assert r["exe_E9"] == round(r["exe_C9"] + r["exe_D9"], 2)
    assert r["exe_E10"] == "Soma do retroativo reconhecido com a parcela potencial."


@excel_real
def test_2_reconhecido_positivo_e_potencial_zero(tmp_path):
    r = _rodar(tmp_path, "so_rec", _pc(), pcs=_pcs({"PC-C1-NAO": "Sim"}))
    assert r["exe_C9"] > 0 and r["exe_D9"] == 0
    assert r["exe_E9"] == r["exe_C9"]


@excel_real
def test_3_reconhecido_zero_e_potencial_positivo(tmp_path):
    # PC-C1 nao pago: o reajuste do C1 vira potencial. Desde a 12.14 (a91f105)
    # o PC-C2 pago, em ciclo precluso, carrega o fator do C1 e e reconhecido.
    r = _rodar(tmp_path, "so_pot", _pc(), pcs=_pcs({"PC-C1": "Nao"}))
    assert r["exe_C9"] == RECONHECIDO_PC_C2_FATOR_ANTERIOR and r["exe_D9"] > 0
    assert r["exe_E9"] == round(r["exe_C9"] + r["exe_D9"], 2)


@excel_real
def test_4_reconhecido_e_potencial_zero(tmp_path):
    # So o PC do C0 (sem reajuste): nada a reconhecer nem potencial.
    r = _rodar(tmp_path, "zeros", _pc(), pcs=_pcs(so=("PC-C0",)))
    assert r["exe_C9"] == 0 and r["exe_D9"] == 0
    assert r["exe_E9"] == 0          # R$ 0,00, mesma semantica dos dois cards
    # C0 + C2 precluso: ate a 12.13 nada era reconhecido; desde a 12.14
    # (a91f105) o PC-C2 preserva o fator do C1 (200 x 3,81% = 7,62).
    r = _rodar(tmp_path, "c0_c2", _pc(), pcs=_pcs(so=("PC-C0", "PC-C2")))
    assert r["exe_C9"] == RECONHECIDO_PC_C2_FATOR_ANTERIOR and r["exe_D9"] == 0
    assert r["exe_E9"] == RECONHECIDO_PC_C2_FATOR_ANTERIOR


@excel_real
def test_5_e_8_bloqueio_revise_nao_inventa_valor(tmp_path):
    # Metodo PCs sem PCs (com financeiro): bloqueio de coerencia da 12.0.
    r = _rodar(tmp_path, "bloqueio", _pc(), financeiro=True)
    assert r["D22"] in (None, "") and r["T66"] in (None, "")
    assert r["exe_C9"] == "—" and r["exe_E9"] == "—"
    assert r["exe_C12"] == "REVISE A APURAÇÃO"
    assert r["exe_C13"] == (
        "Existem pendências que precisam ser corrigidas antes da conclusão. " + r["B7"]
        + _alerta_vta(r))
    assert r["cor_faixa"] == _cor(ROSA)


@excel_real
def test_6_e_7_situacao_concluida_sem_e_com_potencial(tmp_path):
    sem_pot = _rodar(tmp_path, "sit_sem", _pc(), pcs=_pcs({"PC-C1-NAO": "Sim"}))
    com_pot = _rodar(tmp_path, "sit_pot", _pc(), pcs=_pcs())
    assert sem_pot["J5"] == com_pot["J5"] == 0
    assert sem_pot["exe_C12"] == com_pot["exe_C12"] == "APURAÇÃO CONCLUÍDA"
    assert sem_pot["exe_C13"] == (
        "Nenhuma pendência registrada pelas validações desta apuração."
        + _alerta_vta(sem_pot))
    assert sem_pot["cor_faixa"] == _cor(VERDE)
    valor = f"{com_pot['exe_D9']:.2f}".replace(".", ",")
    assert com_pot["exe_C13"] == (
        f"Nenhuma pendência impeditiva identificada. Há R$ {valor} de retroativo "
        "potencial, sujeito à confirmação." + _alerta_vta(com_pot)
    )
    assert com_pot["cor_faixa"] == _cor(AMARELO_ESVERDEADO) != _cor(VERDE)


def test_9_10_11_template_da_coleta_120_e_recusado_sem_remendo(tmp_path, monkeypatch):
    """O A/B Excel real contra o template 12.0 (merge do PR #188) deixou de ser
    executavel por decisao do proprio PR #189.

    O commit 237082a (Cl8us 12.8 / Coleta 12.1, Pacote 3 do PR #189,
    "reorganizar fluxo e expor valor unitario atualizado") moveu as colunas de
    aditivos e definiu: "template fora da forma canonica falha explicitamente
    (sem remendo em runtime)". A prova de equivalencia daquela transicao ficou
    registrada no proprio commit (89.909 formulas identicas apos traducao de
    colunas; A/B no Excel real com VTA, retroativo reconhecido, potencial e
    saldo identicos). O contrato que vale desde entao, e que este teste trava,
    e a recusa explicita do template antigo, sem gerar Coleta remendada.
    """
    import _coleta_oficial

    historico = subprocess.run(
        ["git", "show", f"{COMMIT_BASE_120}:templates/COLETA_REAJUSTE_OFICIAL.xlsx"],
        cwd=RAIZ, capture_output=True)
    if historico.returncode != 0:
        # Mesmo criterio de test_resultados_sem_efeito_150: o CI clona com
        # fetch-depth 2 e nao tem o commit historico. A recusa em si roda
        # sempre em test_template_fora_da_forma_canonica_e_recusado (121).
        pytest.skip(f"template do commit {COMMIT_BASE_120[:7]} indisponivel (git)")
    base = tmp_path / "template_120.xlsx"
    base.write_bytes(historico.stdout)
    monkeypatch.setattr(_coleta_oficial, "TEMPLATE_COLETA_OFICIAL", base)
    with pytest.raises(ValueError, match=r"aditivos fora da forma canonica da Coleta 12\.1"):
        _coleta_oficial.obter_coleta_oficial_bytes()
    monkeypatch.undo()
    # O template atual continua na forma canonica e gera a Coleta normalmente.
    assert _coleta_oficial.obter_coleta_oficial_bytes()[:2] == b"PK"


def test_aviso_vta_literal_e_o_da_formula():
    """CI: a formula de RESULTADOS!C13 da Coleta GERADA (o aviso e aplicado na
    geracao, _guia_visual_vta.alertar_resultados) usa o texto homologado e a
    condicao ISNUMBER(W51) e ABS(W51) > D4, com D4 = 0,005."""
    from _coleta_oficial import obter_coleta_oficial_bytes

    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    formula = wb["RESULTADOS"]["C13"].value
    assert f'"{SUFIXO_ALERTA_VTA}"' in formula
    assert "ISNUMBER(MEMORIA_RESULTADOS!$W$51)" in formula
    assert "ABS(MEMORIA_RESULTADOS!$W$51)>MEMORIA_RESULTADOS!$D$4" in formula
    assert wb["MEMORIA_RESULTADOS"]["D4"].value == TOLERANCIA_D4


def _c13_com_w51(tmp_path: Path, valores) -> dict:
    """Mesmo caso de test_6_e_7 (sem potencial) com W51 forcado a cada valor."""
    import _coleta_oficial
    from test_coleta_118_excel_real import _dados
    from tests._excel_com import excel_privado

    caminho = tmp_path / "Coleta_aviso_vta.xlsx"
    caminho.write_bytes(_coleta_oficial.gerar_coleta_oficial_preenchida(_dados()))
    with excel_privado() as sessao:
        saida = _no_excel_w51(sessao.app, caminho, valores)
    return saida


def _no_excel_w51(excel, caminho: Path, valores) -> dict:
    """Todo proxy COM vive so aqui (regra do helper excel_privado)."""
    from tests._excel_com import com_abrir, com_metodo

    livro = com_abrir(excel, caminho.resolve())
    _preencher(livro, _pc(), _pcs({"PC-C1-NAO": "Sim"}), False)
    com_metodo(excel, "CalculateFullRebuild")
    mem = livro.Worksheets("MEMORIA_RESULTADOS")
    exe = livro.Worksheets("RESULTADOS")
    saida = {"D4": mem.Range("D4").Value2}
    for valor in valores:
        mem.Range("W51").Value = valor
        com_metodo(excel, "CalculateFullRebuild")
        saida[valor] = (exe.Range("C12").Value2, exe.Range("C13").Value2)
    com_metodo(livro, "Close", False)
    return saida


@excel_real
def test_aviso_vta_nos_dois_ramos_com_oraculo_independente(tmp_path):
    """W51 forcado: |W51| <= 0,005 ou vazio -> sem aviso; |W51| > 0,005 -> aviso.

    Valores esperados escritos por extenso (texto da 12.1 + texto homologado
    do aviso da 12.14), sem ler a formula do produto."""
    base = "Nenhuma pendência registrada pelas validações desta apuração."
    sem_aviso = (0, 0.005, -0.005, "")
    com_aviso = (0.0051, -0.0051, 1, -250.75)
    lido = _c13_com_w51(tmp_path, sem_aviso + com_aviso)
    assert lido["D4"] == TOLERANCIA_D4
    for valor in sem_aviso:
        assert lido[valor] == ("APURAÇÃO CONCLUÍDA", base), valor
    for valor in com_aviso:
        assert lido[valor] == ("APURAÇÃO CONCLUÍDA", base + SUFIXO_ALERTA_VTA), valor


@excel_real
def test_card_financeiro_total_coincide_com_reconhecido(tmp_path):
    """Cobertura que o A/B antigo (caso "fin") dava aos cards da RESULTADOS no
    metodo Financeiro, agora com valores esperados escritos por extenso."""
    from test_coleta_118_excel_real import FINANCEIRO

    r = _rodar(tmp_path, "fin_card", FINANCEIRO, financeiro=True)
    assert r["exe_E9"] == r["exe_C9"]
    assert r["exe_E10"] == (
        "Neste método, não há parcela potencial; o total coincide com o "
        "retroativo reconhecido."
    )
    if isinstance(r["D22"], float):
        assert r["exe_C9"] == r["D22"]          # card espelha RESULTADOS_DETALHE!D22


@excel_real
def test_12_abre_salva_e_reabre_no_excel_sem_reparo(tmp_path):
    from _coleta_oficial import obter_coleta_oficial_bytes
    from validar_visual_resultados_v3 import validar

    arquivo = tmp_path / "coleta_branco_121.xlsx"
    arquivo.write_bytes(obter_coleta_oficial_bytes())
    assert validar(arquivo, tmp_path / "saida", estresse=True) == []
