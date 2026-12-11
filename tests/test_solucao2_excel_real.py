"""Gate opt-in: Coleta 12.13 gerada, recalculada, salva e relida no Excel COM.

Executar no Windows, com Microsoft Excel e pywin32:
    set RUN_EXCEL_INTEGRATION=1
    py -m pytest -q tests/test_solucao2_excel_real.py

Usa exclusivamente arquivos sintéticos em tmp_path. Não altera produção.
"""
from datetime import date
from pathlib import Path
import gc
import os

import pytest
from openpyxl import load_workbook
from tests._excel_com import com_abrir, com_metodo, com_range
from _coleta_oficial import gerar_coleta_oficial_preenchida
from _leitor_masterfile_v10 import ler_masterfile_v10
from _metodo_apuracao import ROTULO_CONSUMIDOS

pytestmark = pytest.mark.skipif(
    os.environ.get("RUN_EXCEL_INTEGRATION") != "1",
    reason="Defina RUN_EXCEL_INTEGRATION=1 no Windows com Excel instalado.",
)

# B = 100000; D = 1,08; saldo físico = 500 x 100 = 50000.
# Valores esperados fixados na especificação da Solução 2, não no XLS.
# Campos: tipo, entrada, outros, taxa, pago, deducao, principal,
# retroativo sobre pago, potencial, execução atualizada, VTA.
CASOS = [
    pytest.param(None, None, None, .08, None, None, None, None, None, 108000, 162000, id="sem-ajuste"),
    pytest.param("Valor pago", 90000, None, .08, 90000, 10000, None, 7200, None, 97200, 151200, id="legado-pago"),
    pytest.param("Outros", 10000, None, .08, 90000, 10000, None, 7200, None, 97200, 151200, id="legado-outros"),
    pytest.param("Pago + pendência", 90000, None, .08, 90000, 0, 10000, 7200, 800, 108000, 162000, id="pendencia"),
    pytest.param("Pago + outros + pendência", 85000, 5000, .08, 85000, 5000, 10000, 6800, 800, 102600, 156600, id="misto"),
    pytest.param("Pago + pendência", 0, None, .08, 0, 0, 100000, 0, 8000, 108000, 162000, id="pago-zero"),
    pytest.param("Pago + outros + pendência", 90000, 0, .08, 90000, 0, 10000, 7200, 800, 108000, 162000, id="outros-zero"),
    pytest.param("Pago + outros + pendência", 95000, 10000, .08, None, None, None, None, None, None, None, id="invalido"),
    pytest.param("Pago + outros + pendência", 90000, None, .08, None, None, None, None, None, None, None, id="outros-ausentes"),
    pytest.param("Pago + pendência", 90000, None, -.05, 90000, 0, 10000, -4500, -500, None, None, id="potencial-negativo"),
]


def _dados(taxa):
    return {
        "origem": "Homologação sintética Solução 2",
        "indice": "IST",
        "data_base_original": "01/01/2023",
        "data_corte": date(2024, 12, 31),
        "ciclos": [{
            "ciclo": "C1",
            "data_inicio": date(2024, 1, 1),
            "data_fim": date(2024, 12, 31),
            "data_pedido": date(2024, 1, 1),
            "financeiro_inicio": date(2024, 1, 1),
            "percentual_aplicado": taxa,
            "situacao": "✅ TEMPESTIVO",
            "objeto_analise_atual": True,
        }],
    }


def _valor(real, esperado, nome):
    if esperado is None:
        assert real in (None, ""), (nome, real, esperado)
    else:
        assert isinstance(real, (int, float)) and not isinstance(real, bool), (nome, real)
        assert real == pytest.approx(esperado, abs=.005, rel=0), (nome, real, esperado)


def _excel(caminho: Path, tipo, entrada, outros):
    # Ausência de Excel numa execução explicitamente solicitada é falha,
    # nunca uma aprovação por skip.
    import pythoncom
    from win32com.client import DispatchEx
    from test_coleta_118_excel_real import _tentar

    pythoncom.CoInitialize()
    excel = livro = None
    try:
        excel = DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.AutomationSecurity = 3
        livro = com_abrir(excel,
                                        caminho.resolve())
        livro.Worksheets("CONTROLE").Range("B1").Value2 = ROTULO_CONSUMIDOS
        ws = livro.Worksheets("itens_Consumidos")
        for cel, valor in {"A2": "I1", "B2": 1500, "C2": 100,
                           "E2": 0, "G2": 1000, "Z3": tipo,
                           "AA3": entrada, "AM3": outros}.items():
            if valor is not None:
                ws.Range(cel).Value2 = valor
        # Cadastro físico de referência: a lista automática de itens da
        # posição atual deriva de itens_Remanesc, não de itens_Consumidos.
        # C1 abre com as 1500 unidades (C0 sem consumo); C1 consome 1000.
        # Não é fonte adicional de execução, apenas fotografia de abertura.
        rem = livro.Worksheets("itens_Remanesc")
        for cel, valor in {"A2": "I1", "B2": 1500, "C2": 100, "E2": 1500}.items():
            rem.Range(cel).Value2 = valor
        # A fotografia do ciclo vigente é exigida pela conclusão H33/B3.
        # Mesmo item I1: 1500 contratados - 1000 consumidos = 500 restantes.
        ciclo = livro.Worksheets("CICLO_EM_EXECUCAO")
        ciclo.Range("D5").Value2 = livro.Worksheets("CONTROLE").Range("B3").Value2
        com_metodo(excel, "CalculateFullRebuild")
        assert ciclo.Range("A13").Value2 == "I1"
        ciclo.Range("C13").Value2 = 500
        com_metodo(excel, "CalculateFullRebuild")
        if tipo == "Pago + pendência" and entrada == 90000 and outros is None:
            # Contraexemplos na mesma sessão: uma fotografia válida de outra
            # data ou quantidade inconsistente não pode liberar o saldo.
            rd = livro.Worksheets("RESULTADOS_DETALHE")
            corte = ciclo.Range("D5").Value2
            ciclo.Range("C13").Value2 = 501
            com_metodo(excel, "CalculateFullRebuild")
            assert com_range(rd, "H24").Value2 == "REVISE"
            ciclo.Range("C13").Value2 = 500
            ciclo.Range("D5").Value2 = corte - 1
            com_metodo(excel, "CalculateFullRebuild")
            assert com_range(rd, "H24").Value2 == "REVISE"
            ciclo.Range("D5").Value2 = corte
            com_metodo(excel, "CalculateFullRebuild")
        assert str(ws.Range("AN3").Formula).startswith("=")
        assert str(ws.Range("AO3").Formula).startswith("=")
        assert str(ws.Range("AP3").Formula).startswith("=")
        com_metodo(livro, "Save")
        _tentar(pythoncom, lambda: com_metodo(livro, "Close", False))
        livro = None
    finally:
        if livro is not None:
            _tentar(pythoncom, lambda: com_metodo(livro, "Close", False))
        if excel is not None:
            _tentar(pythoncom, lambda: com_metodo(excel, "Quit"))
        livro = excel = None
        gc.collect()
        pythoncom.CoUninitialize()


@pytest.mark.parametrize(
    "tipo,entrada,outros,taxa,pago,deducao,principal,retro,potencial,execucao,vta", CASOS
)
def test_excel_real_solucao2(tmp_path, tipo, entrada, outros, taxa, pago,
                            deducao, principal, retro, potencial, execucao, vta):
    caminho = tmp_path / "Coleta_Solucao2.xlsx"
    caminho.write_bytes(gerar_coleta_oficial_preenchida(_dados(taxa)))
    _excel(caminho, tipo, entrada, outros)
    wb = load_workbook(caminho, data_only=True)
    try:
        ws = wb["itens_Consumidos"]
        mem = wb["MEMORIA_RESULTADOS"]
        _valor(ws["Y3"].value, 100000, "base anterior")
        _valor(ws["AD3"].value, 1 + taxa, "fator novo")
        for cel, esperado in {"AB3": pago, "AC3": deducao,
                              "AE3": None if pago is None else pago + retro,
                              "AF3": retro, "AN3": principal,
                              "AO3": potencial,
                              "AP3": None if principal is None else principal + potencial}.items():
            _valor(ws[cel].value, esperado, cel)
        status = ws["AG3"].value
        if tipo is None:
            assert status in (None, "")
        elif pago is None:
            assert str(status).startswith("REVISAR")
        else:
            assert status == "AJUSTE APLICADO"
        _valor(mem["F20"].value, execucao, "execução econômica")
        _valor(mem["B26"].value, vta, "VTA XLS")
        detalhe = wb["RESULTADOS_DETALHE"]
        if tipo and tipo.startswith("Pago +"):
            if vta is None:
                assert detalhe["B3"].value == "REVISE"
            else:
                assert detalhe["H33"].value == "VALIDADO", (detalhe["B7"].value, [detalhe[f"B{i}"].value for i in range(35,39)])
                assert detalhe["B3"].value in ("VALIDADO", "VALIDADO COM RESSALVAS", "CONFERIR", "BASE INSUFICIENTE"), (detalhe["B3"].value, detalhe["B7"].value, mem["F36"].value, mem["AH2"].value, mem["AI2"].value)
    finally:
        wb.close()
    leitura = ler_masterfile_v10(caminho.read_bytes(), exigir_modelo_oficial=True)
    assert leitura["ok"], leitura.get("erro")
    memoria = leitura["objeto_processo"]["memoria_por_ciclo"]
    _valor(memoria["vta"]["valor_total_atualizado"], vta, "VTA Python")
    reg = memoria["ajustes_execucao_por_ciclo"]["C1"]
    if tipo:
        for chave, esperado in {"valor_pago_considerado": pago, "glosa": deducao,
                                "retroativo": retro, "principal_pendente": principal,
                                "retroativo_potencial_apurado": potencial}.items():
            _valor(reg.get(chave), esperado, chave)

    if tipo and tipo.startswith("Pago +"):
        prova = leitura["validacao_pagamento_pendente"]
        gate = leitura["liberacao_documental_pagamento_pendente"]
        if vta is None:
            assert not gate["liberada"]
        else:
            assert prova["valido"], prova["motivos"]
            assert gate["liberada"], gate["motivos"]
            from _templates_documentos import gerar_termo_apostila, gerar_despacho_saneador
            from _sumario_executivo import gerar_sumario_executivo
            from test_templates_documentos import CAMPOS_TERMO, CAMPOS_SANEADOR
            objeto = leitura["objeto_processo"]
            assert gerar_termo_apostila(objeto, campos_manuais=CAMPOS_TERMO).startswith(b"PK")
            assert gerar_despacho_saneador(objeto, campos_manuais=CAMPOS_SANEADOR).startswith(b"PK")
            assert gerar_sumario_executivo(objeto).startswith(b"%PDF")
