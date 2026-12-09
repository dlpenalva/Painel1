"""Cenários independentes C1–C4: Mundo (oráculo) -> entradas da Coleta por método."""
from datetime import date
from decimal import Decimal as D
from oraculo import Mundo, Ciclo

def _mundo(pcts, efeitos, vu, q0, consumo_fn, corte, inicio_c0=date(2023, 1, 1)):
    cic = [Ciclo(k, D(str(p)), date(2023 + k, 1, 1), e) for k, (p, e) in enumerate(zip(pcts, efeitos), 1)]
    w = Mundo({"I1": D(str(vu))}, {"I1": q0}, cic, inicio_c0, corte)
    m = inicio_c0
    while m <= corte:
        qt = consumo_fn(m)
        if qt:
            w.consumo[("I1", m)] = qt
        m = date(m.year + (m.month == 12), m.month % 12 + 1, 1)
    return w

CENARIOS = {
    # nome: (pcts, efeitos, VU0, Q0, consumo mensal, corte)
    "S1_c4_vu_quebrado_negativo": ([.0512, .04, .0392, -.015],
        [date(2024,1,1), date(2025,1,1), date(2026,1,1), date(2027,1,1)], "10.33", 1000, lambda m: 7, date(2027,12,31)),
    "S2_c4_precluso_intercalado_efeito_parcial": ([.05, 0, .03, .04],
        [date(2024,1,1), None, date(2026,4,1), date(2027,1,1)], "10.00", 1000, lambda m: 10, date(2027,12,31)),
    "S3_c3_corte_no_meio_efeito_parcial": ([.06, .045, .0317],
        [date(2024,1,1), date(2025,2,1), date(2026,3,1)], "25.47", 2000, lambda m: 13, date(2026,6,30)),
    "S5_c4_saldo_zero_explicito": ([.0512, .04, .0392, -.015],
        [date(2024,1,1), date(2025,1,1), date(2026,1,1), date(2027,1,1)], "10.33", 420, lambda m: 7, date(2027,12,31)),
    "S6_c2_negativo_aplicado_c1": ([-.02, .03],
        [date(2024,1,1), date(2025,1,1)], "10.00", 1000, lambda m: 10, date(2025,12,31)),
    "S4_c2_consumo_integral_ultimo_mes": ([.0833, .0291],
        [date(2024,1,1), date(2025,1,1)], "3.17", 600, lambda m: 300 if m == date(2025,12,1) else (12 if m.year < 2025 else 0), date(2025,12,31)),
}

def mundo(nome):
    pcts, efeitos, vu, q0, fn, corte = CENARIOS[nome]
    return _mundo(pcts, efeitos, vu, q0, fn, corte)

def dados_calculadora(w: Mundo):
    ciclos = []
    for c in w.ciclos:
        prec = c.precluso
        ciclos.append(dict(ciclo=f"C{c.k}", data_inicio=c.inicio, data_fim=date(c.inicio.year, 12, 31),
            data_pedido=None if prec else min(c.efeito, date(c.inicio.year, 1, 10)) if c.efeito.month == 1 else (None if prec else c.efeito),
            financeiro_inicio=None if prec else c.efeito,
            data_abertura_fisica_exata=c.inicio,
            percentual_aplicado=0.0 if prec else float(c.pct),
            ciclo_ja_concedido=False, objeto_analise_atual=True,
            situacao="❌ PRECLUSO" if prec else "✅ TEMPESTIVO"))
    return dict(origem="auditoria", indice="IST", data_base_original="01/01/2023", data_corte=w.corte, ciclos=ciclos)

def preencher(wb, w: Mundo, metodo, rotulos):
    ROT_FIN, ROT_PC, ROT_ITENS = rotulos
    wb["CONTROLE"]["B1"] = metodo
    rem = wb["itens_Remanesc"]
    rem["A2"], rem["B2"], rem["C2"] = "I1", w.q0["I1"], float(w.vu0["I1"])
    for c in w.ciclos:  # fotografia de abertura de cada ciclo (qtd remanescente no início)
        rem.cell(2, 2 * c.k + 3, float(w.q0["I1"] - w.consumido_antes("I1", c.inicio)))
    cee = wb["CICLO_EM_EXECUCAO"]
    cee["D5"], cee["C13"] = w.corte, float(w.saldo_qtd_corte("I1"))
    if metodo == ROT_FIN:
        f = wb["financeiro"]
        for r in range(2, 74):
            d = f.cell(r, 1).value
            if d is None: continue
            d = d.date() if hasattr(d, "date") else d
            if d <= w.corte:
                f.cell(r, 3, float(w.pago_mes(d)))
    elif metodo == ROT_PC:
        pc = wb["itens_PC"]; r = 2
        for m in w.meses():
            v = w.pago_mes(m)
            if v:
                for col, x in ((1, f"PC-{m:%Y%m}"), (2, date(m.year, m.month, 15)), (4, float(v)), (7, "Sim")):
                    pc.cell(r, col, x)
                r += 1
    else:
        it = wb["itens_Consumidos"]
        it["A2"], it["B2"], it["C2"] = "I1", w.q0["I1"], float(w.vu0["I1"])
        for k in range(0, len(w.ciclos) + 1):
            qt = sum(q for (i, m), q in w.consumo.items() if m <= w.corte and w.ciclo_da_data(m) == k)
            it.cell(2, 5 + 2 * k, qt)
