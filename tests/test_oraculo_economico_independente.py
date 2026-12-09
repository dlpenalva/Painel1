"""Propriedades matemáticas do oráculo econômico independente (sem Cl8us).

O oráculo (tools/auditoria_economica/oraculo.py) não importa nenhum módulo do
Cl8us; estas propriedades garantem que ele próprio é confiável antes de ser
usado como referência no gate LibreOffice/Excel."""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools" / "auditoria_economica"))
from datetime import date
from decimal import Decimal as D
import itertools, random
from oraculo import Mundo, Ciclo, q2, fechar_pct

def mundo(pcts, efeitos=None, vu=D("10.00"), q=1000, mensal=10, n_meses=None):
    efeitos = efeitos or [date(2023 + k, 1, 1) for k in range(1, len(pcts) + 1)]
    cic = [Ciclo(k, D(str(p)), date(2023 + k, 1, 1), e) for k, (p, e) in enumerate(zip(pcts, efeitos), 1)]
    corte = date(2023 + len(pcts), 12, 31)
    w = Mundo({"I1": vu}, {"I1": q}, cic, date(2023, 1, 1), corte)
    for a in range(2023, corte.year + 1):
        for m in range(1, 13):
            w.consumo[("I1", date(a, m, 1))] = mensal
    return w

def test_fechamento_percentual():
    assert fechar_pct("0.040525") == D("0.0405")
    assert fechar_pct("0.0392499") == D("0.0392")
    assert fechar_pct("0.03925") == D("0.0393")      # 3,92% != 3,93%
    assert fechar_pct("-0.01005") == D("-0.0101")    # HALF_UP simétrico (afasta do zero)

def test_sem_reajuste_vta_igual_contrato():
    w = mundo([0, 0, 0, 0])
    assert w.vta_reconstrucao_financeiro() == D("10000.00")
    assert w.retro_financeiro() == 0

def test_identidade_reconstrucao_vs_contrato_mais_reajustes():
    """VTA = original + retroativo + reajuste do saldo (identidade algébrica)."""
    w = mundo(["0.0512", "0.04", "0.0392", "-0.015"])
    original = D("10000.00")
    saldo_q = w.saldo_qtd_corte("I1")
    ajuste_saldo = w.saldo_corte() - q2(saldo_q * D("10.00"))
    assert w.vta_reconstrucao_financeiro() == original + w.retro_financeiro() + ajuste_saldo

def test_monotonicidade_percentual():
    base = mundo(["0.05", "0.04"]).vta_reconstrucao_financeiro()
    maior = mundo(["0.06", "0.04"]).vta_reconstrucao_financeiro()
    assert maior > base

def test_precluso_preserva_fator_anterior():
    w = mundo(["0.05", "0.04", "0", "0"], efeitos=[date(2024,1,1), date(2025,1,1), None, None])
    assert w.vu("I1", 4) == D("10.92")
    assert w.fator_aplicavel(date(2027, 6, 1)) == D("1.05") * D("1.04")

def test_efeito_parcial_antes_do_inicio_usa_anterior():
    w = mundo(["0.05", "0.04"], efeitos=[date(2024,4,1), date(2025,3,1)])
    assert w.fator_aplicavel(date(2024, 3, 1)) == 1
    assert w.fator_aplicavel(date(2025, 2, 1)) == D("1.05")
    assert w.fator_aplicavel(date(2025, 3, 1)) == D("1.05") * D("1.04")

def test_negativo_aplicado_reduz():
    w = mundo(["-0.02"])
    assert w.retro_financeiro() == D("-0.02") * 10 * 10 * 12

def test_equivalencia_financeiro_fisico_quando_vu_exato():
    """Com VU0 x fator exato em centavos, Financeiro == físico (mesma realidade)."""
    w = mundo(["0.05", "0.04"], vu=D("10.00"))
    assert w.vta_reconstrucao_financeiro() == w.vta_reconstrucao_fisico()

def test_sensibilidade_arredondamento_vu():
    """VU 10,33 x 1,0512 = 10,858896: físico (VU 10,86) != financeiro (round(pago x f))."""
    w = mundo(["0.0512"], vu=D("10.33"), mensal=7)
    fin, fis = w.vta_reconstrucao_financeiro(), w.vta_reconstrucao_fisico()
    assert fin != fis and abs(fin - fis) < D("1.00")

def test_aleatorio_identidade_e_nao_negatividade():
    rnd = random.Random(217)
    for _ in range(300):
        n = rnd.randint(1, 4)
        pcts = [D(rnd.randint(-300, 1200)) / 10000 for _ in range(n)]
        efeitos = [None if rnd.random() < .2 else date(2023 + k, rnd.randint(1, 12), 1) for k in range(1, n + 1)]
        w = mundo(pcts, efeitos, vu=D(rnd.randint(100, 99999)) / 100, q=rnd.randint(300, 5000), mensal=rnd.randint(0, 4))
        assert w.saldo_qtd_corte("I1") >= 0
        orig = q2(D(str(w.q0["I1"])) * w.vu0["I1"])
        aj = w.saldo_corte() - q2(w.saldo_qtd_corte("I1") * w.vu0["I1"])
        # identidade vale exceto pelo arredondamento por parcela (<= 1 centavo por parcela)
        assert abs(w.vta_reconstrucao_financeiro() - (orig + w.retro_financeiro() + aj)) <= D("0.01") * (len(w.meses()) + 1)
