"""Cl8us 12.43 — conferência econômica do bloco M:R, confirmação do histórico
financeiro e confirmação condicional das deduções.

Oráculo sintético, calculado à mão: contrato 1.000 x R$ 10,00; abertura do ciclo
com 900; C0 pago 1.000,00; saldo 600 no corte; reajuste vigente 10%."""
from __future__ import annotations

import io
import os
import re
from datetime import date, datetime
from functools import lru_cache

import pytest
from openpyxl import load_workbook

import _confirmacao_cobertura_1243 as cc
import _conferencia_mr_1243 as mr
import _confirmacao_deducao_1243 as cd
from _coleta_oficial import gerar_coleta_oficial_preenchida, obter_coleta_oficial_bytes
from _financeiro_pendente_1214 import ler_financeiro_pendente
from test_classificacao_economica import _cache_financeiro_sintetico

nativo = pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION") != "1",
                            reason="defina RUN_EXCEL_INTEGRATION=1 para executar o Excel COM")


@pytest.fixture(scope="module")
def coleta():
    return load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))


# ------------------------------------------------------------ estrutura
def test_al9_exige_a_conferencia_e_nada_a_dispensa(coleta):
    m = coleta["MEMORIA_RESULTADOS"]
    assert m["AL9"].value.startswith('=IF($AL$2=0,"INATIVO",IFERROR(IF(AND($CF$8="OK",$B$4="Financeiro",')
    assert m["CF8"].value.endswith('IF(OR($CF$7<>TRUE,$CF$12<>""),"INDISPONIVEL",IF($CF$6=0,"OK",'
                                   'IF(AND($CF$6<0,$CF$6+N($CF$11)>=0),"INDISPONIVEL","DIVERGENTE")))))')
    assert "0.005" not in "".join(mr._formulas().values())  # igualdade ao centavo
    # Marcador de texto não interpolado invalida a pasta inteira no Excel.
    assert not [c.coordinate for linha in m.iter_rows() for c in linha
                if isinstance(c.value, str) and c.value.startswith("=") and re.search(r"\{[A-Za-z_]", c.value)]
    # O comprometido (AL6) não é somado em nenhuma parcela da conferência.
    assert not any("AL$6" in m[f"CF{r}"].value for r in range(2, 14))
    assert m.column_dimensions["CF"].hidden and "$CF$9" in coleta["RESULTADOS"]["C13"].value


# ------------------------------------------------------------ Python
def _ler(**celulas):
    w, leitura = _cache_financeiro_sintetico()
    for k, v in celulas.items():
        w["financeiro"][k] = v
    return ler_financeiro_pendente(w, leitura)


def test_python_aceita_a_identidade_e_recusa_a_divergencia():
    ok = _ler()
    assert ok["disponivel"] and ok["conferencia_mr"]["modo"] == "CONTRATO" and ok["conferencia_mr"]["diferenca"] == 0
    r = _ler(C25=1900, E25=2090, F25=190)
    assert not r["disponivel"] and r["conferencia_mr"]["status"] == "DIVERGENTE"
    assert r["conferencia_mr"]["diferenca"] == -100 and "R$ -100,00" in r["motivo"].replace("-R$ 100,00", "R$ -100,00")
    assert r["retroativo_reconhecido"] == 190  # resultado independente preservado


def test_python_um_centavo_nao_e_tolerado():
    assert _ler(C25=1999.99, E25=2199.99, F25=200)["conferencia_mr"]["diferenca"] == -.01


@pytest.mark.parametrize("fonte,ciclo", [("Último VTA formalizado", "C2"), ("Reconstrução histórica", "C0")])
def test_escopo_igual_ao_do_caminho_principal(fonte, ciclo):
    w, _ = _cache_financeiro_sintetico()
    w["CONTROLE"]["G17"], w["CONTROLE"]["B2"] = fonte, ciclo
    assert mr.conferir_mr(w, {}, date(2024, 12, 31), [], {}, tem_aditivos=False)["modo"] == "NAO SE APLICA"


def test_sem_abertura_comprovada_fica_indisponivel_e_nao_presume():
    w, leitura = _cache_financeiro_sintetico()
    w["parametros"]["I3"] = None
    r = ler_financeiro_pendente(w, leitura)
    assert not r["disponivel"] and r["conferencia_mr"]["status"] == "INDISPONIVEL"


# ------------------------------------------- confirmação do histórico
def test_confirmacao_no_financeiro_e_fonte_unica(coleta):
    f, cob = coleta["financeiro"], coleta["cobertura_temporal"]
    assert f["H3"].value == cc.ROTULO and f["J3"].value is None and not f["J3"].protection.locked
    assert "competências deixadas em branco não possuem pagamentos" in f["H4"].value
    assert cob["B13"].value == '=IF(ISNUMBER(financeiro!$J$3),financeiro!$J$3,"")' and "J3" in cob["C13"].value
    assert f.max_column == 18 and f.max_row == 78
    # A declaração é data digitada: nenhuma fórmula a deriva do corte.
    assert "CONTROLE" not in cob["B13"].value
    for celula in ("C2", "C73"):
        assert f[celula].value is None  # nenhum mês é preenchido com zero


def test_python_nao_confirma_com_fontes_conflitantes_e_le_coleta_antiga(coleta):
    w, _ = _cache_financeiro_sintetico()
    assert cc.data_confirmada(w) == date(2024, 12, 31) and not cc.conflito_confirmacao(w)  # antiga: B13
    f, b = w["financeiro"], w["cobertura_temporal"]
    f["H3"], f["J3"] = cc.ROTULO, datetime(2024, 12, 31)
    assert cc.data_confirmada(w) == date(2024, 12, 31)
    b["B13"] = date(2025, 1, 31)
    assert cc.data_confirmada(w) is None and "J3" in cc.conflito_confirmacao(w)


# ------------------------------------------------ deduções (coluna O)
def _com_deducao(resposta=None, campo=True):
    w, leitura = _cache_financeiro_sintetico()
    f, m = w["financeiro"], w["MEMORIA_RESULTADOS"]
    f["O25"], f["C25"], f["E25"], f["F25"] = 100, 1900, 2090, 190
    for k, v in dict(AL3=3090, AL7=100, AL8=10790, AL10=2900, B26=10790).items():
        m[k] = v
    if campo:
        f["H10"], f["K11"] = cd.TITULO, resposta
    return ler_financeiro_pendente(w, leitura)


def test_deducao_so_explica_a_execucao_quando_confirmada():
    assert _com_deducao("Sim")["disponivel"]
    pendente, nao = _com_deducao(None), _com_deducao("Nao")
    assert not pendente["disponivel"] and "K11" in pendente["motivo"]
    assert not nao["disponivel"] and "continua no saldo" in nao["motivo"]
    assert _com_deducao(campo=False)["disponivel"]  # Coleta anterior: sem o campo


def test_coleta_anterior_com_deducao_recebe_aviso():
    w, _ = _cache_financeiro_sintetico()
    assert cd.aviso_coleta_anterior(w) == ""
    w["financeiro"]["O25"] = 100
    assert "não tem o campo" in cd.aviso_coleta_anterior(w)
    w["financeiro"]["H10"] = cd.TITULO
    assert cd.aviso_coleta_anterior(w) == ""


def test_sem_deducao_nada_e_pedido(coleta):
    assert _ler()["disponivel"]
    assert "NÃO SE APLICA" in coleta["financeiro"]["H14"].value and not coleta["financeiro"]["K11"].protection.locked


# -------------------------------------------------------- Excel real
def _dados(n, anterior):
    return dict(origem="Sintético", indice="IST", data_base_original="01/01/2023", data_corte=date(2023 + n, 12, 31), ciclos=[
        dict(ciclo=f"C{k}", data_inicio=date(2023 + k, 1, 1), data_fim=date(2023 + k, 12, 31), data_pedido=date(2023 + k, 1, 1),
             financeiro_inicio=date(2023 + k, 1, 1), data_abertura_fisica_exata=date(2023 + k, 1, 1),
             percentual_aplicado=.10 if k == n else anterior, ciclo_ja_concedido=k != n, objeto_analise_atual=k == n,
             situacao="TEMPESTIVO") for k in range(1, n + 1)])


@lru_cache(maxsize=1)
def _base_do_cenario(n, anterior):
    """Só os bytes gerados são compartilhados. Cada cenário abre um livro novo."""
    return gerar_coleta_oficial_preenchida(_dados(n, anterior))


def _cenario(n=1, anterior=0., pago=2000, M=None, O=None, P=None, confirmado=None, vazios=False):
    from _metodo_apuracao import ROTULO_PRINCIPAL
    from _previa_vta_formalizado import HISTORICO

    wb = load_workbook(io.BytesIO(_base_do_cenario(n, anterior)))
    c, ir, f = wb["CONTROLE"], wb["itens_Remanesc"], wb["financeiro"]
    c["B1"], c["G17"] = ROTULO_PRINCIPAL, HISTORICO
    if n > 1:
        for k, v in dict(G7="Sim", G8=10000, G9="Sintético", G14=date(2022 + n, 12, 31), G15="Sim", G16="Sim").items():
            c[k] = v
    ir["A2"], ir["B2"], ir["C2"] = "I1", 1000, 10
    for k in range(1, n + 1):
        ir.cell(2, 2 * k + 3, 900)
    wb["CICLO_EM_EXECUCAO"]["D5"], wb["CICLO_EM_EXECUCAO"]["C13"] = date(2023 + n, 12, 31), 600
    for r in range(2, 74):
        d = f.cell(r, 1).value
        if not isinstance(d, (date, datetime)) or d.year > 2023 + n:
            continue
        ultimo = (d.year, d.month) == (2023 + n, 12)
        valor = 1000 if (d.year, d.month) == (2023, 12) else pago if ultimo else 0
        f.cell(r, 3).value = None if vazios and not valor else valor
        f.cell(r, 7).value = "Sim" if d.year == 2023 + n else "Nao"
        if ultimo:
            for col, v in (("M", M), ("O", O), ("P", P)):
                if v is not None:
                    f[f"{col}{r}"] = v
            if M:
                f[f"N{r}"] = "Sim"
            if O:
                f["K11"] = "Sim"
    if (M, O, P) != (None, None, None):
        f["R76"] = "Sim"
    if confirmado:
        f["J3"] = confirmado
    return wb


@nativo
@pytest.mark.parametrize("nome,kw,vta,diferenca", [
    # antes: um zero em M liberava 10.790,00 com R$ 100,00 sem explicação
    ("zero", dict(pago=2900, M=0), None, -100),
    ("legitimo", dict(M=1000, P=1000), 1000 + 2200 + 1100 + 6600, 0),
    ("deducao", dict(pago=1500, M=1000, O=500), 1000 + 1650 + 1100 + 6600, 0),
    ("c2_base_reajustada", dict(n=2, anterior=.05, M=1150), 1000 + 2200 + 1265 + 6930, 0),
    ("c4_divergente", dict(n=4, M=700), None, -300),
    ("historico_confirmado", dict(pago=3000, vazios=True, confirmado=date(2024, 12, 31)), 1000 + 3300 + 6600, None),
    ("corte_depois_da_declaracao", dict(pago=3000, vazios=True, confirmado=date(2024, 11, 30)), None, None),
])
def test_excel_e_python(tmp_path, nome, kw, vta, diferenca):
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _excel_com import recalcular
    from _seguranca_documental import situacao_vta, vta_para_exibicao

    destino = tmp_path / f"{nome}.xlsx"
    _cenario(**kw).save(destino)
    recalcular(destino)
    m = load_workbook(destino, data_only=True)["MEMORIA_RESULTADOS"]
    assert m["B26"].value in ((None, "") if vta is None else (pytest.approx(vta, abs=.001),))
    if nome == "legitimo":
        assert m["W50"].value == 10900
        assert m["W51"].value == 0
        assert m["W52"].value == "VALORES CORRESPONDENTES"
    if diferenca is not None:
        assert m["CF6"].value == diferenca
    resultado, _ = processar_coleta_oficial_runtime(destino.read_bytes())
    # Mesmo valor e mesma situação no Excel e no Python; só o oficial ocupa o campo do contrato.
    situacao = situacao_vta(resultado)["situacao"]
    assert {"OFICIAL": "oficial", "PRELIMINAR": "preliminar", "INDISPONIVEL": "indisponível"}[m["CH5"].value] == situacao
    if vta is not None:
        assert vta_para_exibicao(resultado) == pytest.approx(vta, abs=.001)
    oficial = vta if situacao == "oficial" else None
    assert resultado["valor_atualizado_contrato"] == (None if oficial is None else pytest.approx(oficial, abs=.001))
