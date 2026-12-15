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
    # 12.36 (E6 Financeiro/PCs): S1 com a execução encerrada em out/2026 — nenhum PC nem
    # pagamento depois de 31/10/2026 (competências seguintes com R$ 0,00 explícito).
    "S1Z_c4_execucao_ate_out2026": ([.0512, .04, .0392, -.015],
        [date(2024,1,1), date(2025,1,1), date(2026,1,1), date(2027,1,1)], "10.33", 1000,
        lambda m: 7 if m < date(2026, 11, 1) else 0, date(2027,12,31)),
    # 12.37 (E6 Financeiro, item nascido após a fotografia do ciclo vigente): S1 com a
    # execução encerrada em fev/2027 — pagamentos no ciclo vigente (C4, fotografia
    # 01/01/2027) até fev/2027 e R$ 0,00 explícito nas competências seguintes.
    "S1Y_c4_execucao_ate_fev2027": ([.0512, .04, .0392, -.015],
        [date(2024,1,1), date(2025,1,1), date(2026,1,1), date(2027,1,1)], "10.33", 1000,
        lambda m: 7 if m < date(2027, 3, 1) else 0, date(2027,12,31)),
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
    # 12.36 — índice negativo com efeito parcial no ciclo vigente (E3/E4).
    "S7_c2_negativo_efeito_parcial": ([.05, -.02],
        [date(2024,1,1), date(2025,3,1)], "12.37", 1000, lambda m: 11, date(2025,10,31)),
    # 12.36 — saldo zero no corte com efeito parcial (E3/E4): consumo integral.
    "S8_c2_saldo_zero_efeito_parcial": ([.04, .03],
        [date(2024,1,1), date(2025,5,1)], "8.15", 360, lambda m: 10, date(2025,12,31)),
    # 12.36 — efeito financeiro do ciclo vigente POSTERIOR ao corte: C3 pedido
    # tempestivo adiantado (mar/2026), efeito no marco da data-base móvel
    # (ago/2026 = 12 meses após o efeito de C2), corte jun/2026. Nada do ciclo
    # vigente está sob o novo preço; C2 tem efeito parcial na própria janela.
    "S9_c3_efeito_posterior_ao_corte": ([.06, .045, .0317],
        [date(2024,1,1), date(2025,8,1), date(2026,8,1)], "25.47", 2000, lambda m: 13, date(2026,6,30)),
    # Fronteira negativa: dois efeitos posteriores ao corte (C2 e C3) — fecha.
    "S9N_c2_c3_efeitos_posteriores_ao_corte": ([.06, .045, .0317],
        [date(2024,1,1), date(2026,7,1), date(2026,8,1)], "25.47", 2000, lambda m: 13, date(2026,6,30)),
}

# Entradas da calculadora que não alteram o mundo do oráculo: data do pedido e
# data da fotografia de abertura por ciclo (padrão: efeito e início da janela).
PEDIDOS = {
    "S9_c3_efeito_posterior_ao_corte": {3: date(2026, 3, 15)},
    "S9N_c2_c3_efeitos_posteriores_ao_corte": {2: date(2025, 1, 10), 3: date(2026, 3, 15)},
}
FOTOS = {
    # Fotografia de C4 medida em 01/03/2027 (dois meses após o início da janela).
    "S1F_c4_fotografia_deslocada": {4: date(2027, 3, 1)},
}

def _com_aditivos(base, aditivos, novos=None, consumo_novos=None):
    """Variante de um cenário com alterações contratuais (M12).

    aditivos: [(item, data, delta)]; novos: item -> (VU0, q0=0, ciclo-base);
    consumo_novos: item -> função(mês) -> qtd."""
    def f():
        w = mundo(base)
        for item, (vu, kb) in (novos or {}).items():
            w.vu0[item], w.q0[item], w.base_vu[item] = D(vu), 0, kb
        w.aditivos = list(aditivos)
        for item, fn in (consumo_novos or {}).items():
            m = w.inicio_c0
            while m <= w.corte:
                qt = fn(m)
                if qt:
                    w.consumo[(item, m)] = qt
                m = date(m.year + (m.month == 12), m.month % 12 + 1, 1)
        return w
    return f


# Alterações contratuais sobre S1 (C4 vigente, efeitos no início de cada ciclo).
ADITIVOS = {
    "AD_acrescimo_C3": _com_aditivos("S1_c4_vu_quebrado_negativo", [("I1", date(2026, 6, 15), 100)]),
    "AD_supressao_C4": _com_aditivos("S1_c4_vu_quebrado_negativo", [("I1", date(2027, 6, 15), -50)]),
    "AD_novo_item_C3": _com_aditivos(
        "S1_c4_vu_quebrado_negativo", [("I2", date(2026, 3, 15), 200)], {"I2": ("20.00", 3)},
        {"I2": lambda m: 5 if m >= date(2026, 4, 1) else 0}),
    # 12.36 — E6 em Financeiro/PCs demonstrável: novo item na base C3 sem nenhum
    # consumo até o corte (posição = contratada); só o saldo carrega o item.
    "AD_novo_item_C3_sem_consumo": _com_aditivos(
        "S1_c4_vu_quebrado_negativo", [("I2", date(2026, 3, 15), 200)], {"I2": ("20.00", 3)}),
    # 12.36 — E3 pela abertura com aditivos no ciclo vigente (S3: abertura 01/01/2026,
    # efeito 01/03/2026, corte 30/06/2026): acréscimo entre a abertura e o efeito e
    # supressão depois do efeito.
    "AD_S3_acrescimo_entre_abertura_e_efeito": _com_aditivos(
        "S3_c3_corte_no_meio_efeito_parcial", [("I1", date(2026, 2, 10), 300)]),
    "AD_S3_supressao_apos_efeito": _com_aditivos(
        "S3_c3_corte_no_meio_efeito_parcial", [("I1", date(2026, 4, 15), -200)]),
    # 12.36 — E6 demonstrável em Financeiro/PCs: o item novo (base C3) nasce em 15/11/2026,
    # depois do último PC/pagamento; nenhum valor de execução pode contê-lo.
    "AD_novo_item_C3_apos_ultima_execucao": _com_aditivos(
        "S1Z_c4_execucao_ate_out2026", [("I2", date(2026, 11, 15), 200)], {"I2": ("20.00", 3)}),
    # 12.37 — E6 Financeiro/PCs: o item novo (base C4) nasce em 15/03/2027, DEPOIS da
    # fotografia do ciclo vigente (01/01/2027) e depois do último pagamento (fev/2027).
    # Abertura zero comprovada: o item não existia na fotografia (q0 = 0, aditivo único).
    "AD_novo_item_C4_apos_fotografia": _com_aditivos(
        "S1Y_c4_execucao_ate_fev2027", [("I2", date(2027, 3, 15), 200)], {"I2": ("20.00", 4)}),
    # 12.36 — novo item em preço da base C0 (fator integral correto, sem E6).
    "AD_novo_item_C0": _com_aditivos(
        "S1_c4_vu_quebrado_negativo", [("I2", date(2026, 3, 15), 200)], {"I2": ("20.00", 0)},
        {"I2": lambda m: 5 if m >= date(2026, 4, 1) else 0}),
}


def mundo(nome):
    if nome in ADITIVOS:
        return ADITIVOS[nome]()
    base = "S1_c4_vu_quebrado_negativo" if nome == "S1F_c4_fotografia_deslocada" else nome
    pcts, efeitos, vu, q0, fn, corte = CENARIOS[base]
    w = _mundo(pcts, efeitos, vu, q0, fn, corte)
    w.pedidos, w.fotos = PEDIDOS.get(nome, {}), FOTOS.get(nome, {})
    return w


def _tipo(item, w, delta, primeiro):
    if primeiro and w.q0[item] == 0:
        return "Acréscimo - novo item"
    return "Acréscimo" if delta > 0 else "Supressão"

def dados_calculadora(w: Mundo):
    ciclos = []
    pedidos, fotos = getattr(w, "pedidos", {}), getattr(w, "fotos", {})
    for c in w.ciclos:
        prec = c.precluso
        pedido = None if prec else min(c.efeito, date(c.inicio.year, 1, 10)) if c.efeito.month == 1 else (None if prec else c.efeito)
        ciclos.append(dict(ciclo=f"C{c.k}", data_inicio=c.inicio, data_fim=date(c.inicio.year, 12, 31),
            data_pedido=pedidos.get(c.k, pedido) if not prec else None,
            financeiro_inicio=None if prec else c.efeito,
            data_abertura_fisica_exata=fotos.get(c.k, c.inicio),
            percentual_aplicado=0.0 if prec else float(c.pct),
            ciclo_ja_concedido=False, objeto_analise_atual=True,
            situacao="❌ PRECLUSO" if prec else "✅ TEMPESTIVO"))
    return dict(origem="auditoria", indice="IST", data_base_original="01/01/2023", data_corte=w.corte, ciclos=ciclos)

def preencher(wb, w: Mundo, metodo, rotulos):
    ROT_FIN, ROT_PC, ROT_ITENS = rotulos
    wb["CONTROLE"]["B1"] = metodo
    rem = wb["itens_Remanesc"]
    cee = wb["CICLO_EM_EXECUCAO"]
    cee["D5"] = w.corte
    itens = sorted(w.vu0)
    for n, item in enumerate(itens):
        r = 2 + n
        rem.cell(r, 1, item); rem.cell(r, 2, w.q0[item]); rem.cell(r, 3, float(w.vu0[item]))
        for c in w.ciclos:  # fotografia de abertura (qtd remanescente na data da fotografia)
            foto = getattr(w, "fotos", {}).get(c.k, c.inicio)
            contratado = w.contratado_ate(item, date.fromordinal(foto.toordinal() - 1))
            nascido = contratado > 0 or w.q0[item] > 0
            if nascido:
                rem.cell(r, 2 * c.k + 3, float(contratado - w.consumido_antes(item, foto)))
        cee.cell(13 + n, 3, float(w.saldo_qtd_corte(item)))
    ad = wb["aditivos"]
    vistos = set()
    for n, (item, d, delta) in enumerate(sorted(w.aditivos, key=lambda x: x[1])):
        r = 2 + n
        tipo = _tipo(item, w, delta, item not in vistos); vistos.add(item)
        ad.cell(r, 1, item); ad.cell(r, 2, d); ad.cell(r, 4, tipo); ad.cell(r, 5, abs(delta))
        if "novo" in tipo:
            ad.cell(r, 7, f"C{w.base_vu.get(item, 0)}")
        ad.cell(r, 8, "Sim")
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
        for n, item in enumerate(itens):
            r = 2 + n
            it.cell(r, 1, item); it.cell(r, 2, w.q0[item]); it.cell(r, 3, float(w.vu0[item]))
            for k in range(0, len(w.ciclos) + 1):
                qt = sum(q for (i, m), q in w.consumo.items()
                         if i == item and m <= w.corte and w.ciclo_da_data(m) == k)
                if qt or w.q0[item] > 0:
                    it.cell(r, 5 + 2 * k, qt)
