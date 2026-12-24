"""Cl8us 12.43 — quadro de conferência, status e avisos do financeiro no Excel nativo e no Python.

Dados sintéticos: contrato 1.000 x R$ 10,00, C1 com reajuste de 10% e efeito em 01/01/2024,
C0 pago R$ 1.000,00. ``foto`` é a única posição física, salvo quando ``posicao`` é informada."""
from datetime import date, datetime
import os

import pytest
from openpyxl import load_workbook

nativo = pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION") != "1", reason="Requer Excel nativo")


def _livro(dez=0, nov=0, out=0, resta=900, foto=date(2024, 12, 18), corte=date(2024, 12, 22), posicao=None, vazio=False):
    from test_conferencia_mr_1243 import _cenario
    wb = _cenario(pago=dez)
    c, f, ce = wb["CONTROLE"], wb["financeiro"], wb["CICLO_EM_EXECUCAO"]
    wb["parametros"]["I3"], c["B3"], wb["itens_Remanesc"]["E2"] = foto, corte, resta
    ce["D5"], ce["C13"] = (corte, posicao) if posicao is not None else (None, None)
    for r in range(2, 74):
        d = f.cell(r, 1).value
        if isinstance(d, (date, datetime)) and (d.year, d.month) == (2024, 10):
            f.cell(r, 3).value = out
        if isinstance(d, (date, datetime)) and (d.year, d.month) == (2024, 11):
            f.cell(r, 3).value = None if vazio else nov
    return wb


CASOS = {
    # nome: (entradas, status do Excel, diferença, status da conferência Python, trecho da mensagem)
    "consistente": (dict(), "VALIDADO", 0, "VALIDADO", "correspondem"),
    "um_centavo": (dict(nov=.01), "PENDENTE DE CONFIRMAÇÃO", .01, "PENDENTE", "R$ 0,01"),
    "itens_superam": (dict(resta=850), "PENDENTE DE CONFIRMAÇÃO", -500, "PENDENTE", "O consumo dos itens supera"),
    "financeiro_supera": (dict(nov=300), "PENDENTE DE CONFIRMAÇÃO", 300, "PENDENTE", "O financeiro supera"),
    "quantidade_0085": (dict(resta=899.915, nov=.85), "VALIDADO", 0, "VALIDADO", "correspondem"),
    "sem_cobertura": (dict(vazio=True, out=100, resta=890), "BASE INSUFICIENTE", 0, "NAO_CONFERIVEL", "11/2024"),
    "mes_da_foto_pago": (dict(dez=100, resta=890), "REVISE", 0, "PENDENTE", "CICLO_EM_EXECUCAO"),
    "mes_da_foto_com_posicao": (dict(dez=100, resta=895, posicao=890), "VALIDADO", 0, None, "correspondem"),
}


@nativo
@pytest.mark.parametrize("nome", CASOS)
def test_excel_e_python_coincidem(tmp_path, nome):
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _excel_com import recalcular
    entradas, status, dif, status_py, trecho = CASOS[nome]
    destino = tmp_path / f"{nome}.xlsx"
    _livro(**entradas).save(destino)
    recalcular(destino)
    w = load_workbook(destino, data_only=True)
    r, m = w["RESULTADOS"], w["MEMORIA_RESULTADOS"]
    erros = [f"{s.title}!{c.coordinate}" for s in (r, m, w["financeiro"]) for linha in s for c in linha
             if isinstance(c.value, str) and c.value.startswith("#")]
    assert not erros
    assert (r["G6"].value, r["G90"].value) == (status, pytest.approx(dif, abs=1e-9)), r["C13"].value
    assert trecho in f'{r["B92"].value} {r["G91"].value}'
    # O valor calculado continua à vista; só muda o que se diz dele. A exceção é a trava já
    # homologada: pagamento a partir do mês da fotografia sem posição física no corte.
    if status == "REVISE":
        assert r["B8"].value == "VTA INDISPONÍVEL — BASE INSUFICIENTE"
    else:
        assert isinstance(r["B9"].value, (int, float))
        assert r["B8"].value == (
            "VTA OFICIAL VALIDADO" if status == "VALIDADO" else "VTA PRELIMINAR — NÃO VALIDADO")
        assert (r["B20"].value == "(=) VTA Oficial") == (status == "VALIDADO")
    # As parcelas do quadro recompõem o contrato.
    assert round(r["D87"].value + r["D88"].value, 2) == r["D86"].value == 10000
    resultado, _ = processar_coleta_oficial_runtime(destino.read_bytes())
    conf = resultado["conferencia_economica"]
    assert conf["diferenca"] == pytest.approx(dif, abs=1e-9)
    assert (conf["fisico"], conf["saldo_original"]) == (r["D88"].value, r["D87"].value)
    if status_py:
        assert conf["status"] == status_py
    assert bool(conf.get("impede_formalizacao")) == (status != "VALIDADO")
    vta = resultado["valor_atualizado_contrato"]
    from _seguranca_documental import situacao_vta
    decisao = situacao_vta(resultado)
    if decisao["oficial"]:
        assert status == "VALIDADO" and vta == pytest.approx(r["B9"].value)
    else:
        assert vta is None and resultado["resultado_consolidado"]["vta"] is None
        previa = resultado.get("vta_preliminar")
        assert previa is None if status == "REVISE" else previa == pytest.approx(r["B9"].value)


@nativo
def test_avisos_por_linha_no_financeiro(tmp_path):
    from _excel_com import recalcular
    wb = _livro(foto=date(2024, 1, 1), dez=100)
    f = wb["financeiro"]
    linha = next(r for r in range(2, 74) if f.cell(r, 1).value and f.cell(r, 1).value.year == 2024
                 and f.cell(r, 1).value.month == 12)
    f[f"M{linha - 1}"], f[f"O{linha - 2}"], f[f"N{linha - 3}"] = 50, 10, "Sim"
    destino = tmp_path / "avisos.xlsx"
    wb.save(destino)
    recalcular(destino)
    v = load_workbook(destino, data_only=True)["financeiro"]
    assert f"N{linha - 1}" in v[f"L{linha - 1}"].value and "coluna G dos pagamentos indica Sim" in v[f"L{linha - 1}"].value
    assert "K11" in v[f"L{linha - 2}"].value
    assert "exige principal pendente" in v[f"L{linha - 3}"].value
    assert "CICLO_EM_EXECUCAO" in v[f"L{linha}"].value   # pago após a abertura, sem posição no corte
    assert not v[f"L{linha - 5}"].value


def test_pagamento_comum_nao_gera_aviso_nem_exige_mr():
    """O aviso de pagamento posterior depende de não haver posição física na data ou depois dela."""
    from io import BytesIO
    from _coleta_oficial import obter_coleta_oficial_bytes
    f = load_workbook(BytesIO(obter_coleta_oficial_bytes()))["financeiro"]
    assert "N(CICLO_EM_EXECUCAO!$D$5)<A2" in f["L2"].value
    # Entradas livres e fórmulas protegidas, sem senha.
    assert f.protection.sheet and not f.protection.password
    assert not any(f[a].protection.locked for a in ("A2", "C2", "G2", "M2", "N2", "O2", "P2", "J3", "K11", "R76", "R77", "R78"))
    assert all(f[a].protection.locked for a in ("B2", "D2", "E2", "F2", "L2", "Q2", "R2"))
    assert [f.cell(1, c).value for c in range(1, 8)] == [
        "COMPETENCIA", "CICLO", "VALOR_PAGO", "FATOR_APLICAVEL", "VALOR_ATUALIZADO", "DELTA", "EFEITO_FINANCEIRO"]
