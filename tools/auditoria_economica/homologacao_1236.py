"""Coletas da homologação operacional 12.36 / 12.17 como teste permanente.

Porta, SEM alterar nenhuma entrada, os construtores das seis Coletas fictícias da
homologação operacional (``_scripts/construir.py`` da entrega de 13/12/2026): o
registro de preenchimento (``tests/data/homologacao_1236/registro_preenchimento.json``)
prova célula a célula que as entradas continuam as mesmas. Acrescenta variantes
dirigidas do cenário 02 (PCs) para a regra RP-1 (retroativo potencial uma única
vez): PC não pago do ciclo vigente, PC não pago de ciclo anterior, PC pago e
referência pela abertura (sem posição física).

Uso (relatório para registro técnico):
  <python> tools/auditoria_economica/homologacao_1236.py <saida.json> [nome.xlsx ...]
com ``RUN_AUDITORIA_EXCEL=1`` (Excel nativo) ou LibreOffice (padrão do harness).
``CL8US_REPO`` aponta outra árvore do Cl8us (p.ex. o checkpoint anterior à correção),
na mesma convenção do harness. Dados fictícios; índice não oficial.
"""
from __future__ import annotations

import json
import sys
import warnings
from datetime import date
from io import BytesIO
from pathlib import Path

warnings.filterwarnings("ignore")
sys.path.insert(0, str(Path(__file__).resolve().parent))
from harness import REPO, RUNS, ler, recalcular  # noqa: E402  (REPO já no sys.path)

from openpyxl import load_workbook  # noqa: E402

INDICE = "IFH - Índice fictício de homologação (não oficial)"
ENTRADA = "FFF2CC"
PADRAO_SUBSTITUIVEL = {("itens_Remanesc", "B"), ("CICLO_EM_EXECUCAO", "C")}


def _rotulos():
    from _metodo_apuracao import ROTULO_CONSUMIDOS, ROTULO_PC, ROTULO_PRINCIPAL
    return ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS


def _ciclo(k, pct, efeito):
    ini = date(2022 + k, 1, 1)
    prec = efeito is None
    return dict(ciclo=f"C{k}", data_inicio=ini, data_fim=date(ini.year, 12, 31),
                data_pedido=None if prec else ini, financeiro_inicio=efeito,
                data_abertura_fisica_exata=ini, percentual_aplicado=0.0 if prec else pct,
                ciclo_ja_concedido=False, objeto_analise_atual=True,
                situacao="❌ PRECLUSO" if prec else "✅ TEMPESTIVO")


def _dados(ciclos, corte):
    return dict(origem="homologacao_operacional", indice=INDICE, data_base_original="01/01/2022",
                data_corte=corte, ciclos=ciclos)


class Coleta:
    """Preenche SOMENTE células de entrada (fundo FFF2CC ou desbloqueadas)."""

    def __init__(self, dados):
        from _coleta_oficial import gerar_coleta_oficial_preenchida
        self.wb = load_workbook(BytesIO(gerar_coleta_oficial_preenchida(dados)))
        self.log = []

    def put(self, aba, ref, valor):
        c = self.wb[aba][ref]
        fill = (c.fill.fgColor.rgb or "")[-6:] if c.fill and c.fill.fill_type else ""
        if not (fill == ENTRADA or not c.protection.locked):
            raise AssertionError(f"{aba}!{ref} não é célula de entrada (fill={fill}, bloqueada)")
        anterior = c.value
        if isinstance(anterior, str) and anterior.startswith("="):
            if (aba, c.column_letter) not in PADRAO_SUBSTITUIVEL:
                raise AssertionError(f"{aba}!{ref} contém fórmula: {anterior[:80]}")
            anterior = "<fórmula-padrão de entrada>"
        c.value = valor
        self.log.append(dict(aba=aba, celula=ref, anterior=anterior,
                             valor=valor.isoformat() if isinstance(valor, date) else valor))

    def linha_financeiro(self, competencia):
        f = self.wb["financeiro"]
        for r in range(2, 74):
            d = f.cell(r, 1).value
            if d is not None and (d.date() if hasattr(d, "date") else d) == competencia:
                return r
        raise KeyError(competencia)

    def itens(self, itens, fotos):
        for n, (cod, qtd, vu) in enumerate(itens):
            r = 2 + n
            self.put("itens_Remanesc", f"A{r}", cod)
            if qtd is not None:
                self.put("itens_Remanesc", f"B{r}", qtd)
            self.put("itens_Remanesc", f"C{r}", vu)
            for k, por_item in sorted(fotos.items()):
                if cod in por_item:
                    self.put("itens_Remanesc", f"{'EGIK'[k - 1]}{r}", por_item[cod])

    def posicao(self, data, por_item, itens):
        self.put("CICLO_EM_EXECUCAO", "D5", data)
        self.put("CICLO_EM_EXECUCAO", "D6", "Sim")
        for n, (cod, _, _) in enumerate(itens):
            self.put("CICLO_EM_EXECUCAO", f"C{13 + n}", por_item[cod])

    def aditivos(self, regs):
        for n, (cod, d, tipo, qtd, base) in enumerate(regs):
            r = 2 + n
            self.put("aditivos", f"A{r}", cod)
            self.put("aditivos", f"B{r}", d)
            self.put("aditivos", f"D{r}", tipo)
            self.put("aditivos", f"E{r}", qtd)
            if base:
                self.put("aditivos", f"G{r}", base)
            self.put("aditivos", f"H{r}", "Sim")
            self.put("aditivos", f"M{r}", "Nao")


ITENS_AB = [("A", 100, 100.0), ("B", 60, 200.0)]


def cenario_1(bloqueio=False):
    """Financeiro com aditivos (F1). Bloqueio: sem a confirmação financeiro!R77."""
    co = Coleta(_dados([_ciclo(1, .10, date(2023, 1, 1))], date(2023, 6, 30)))
    co.put("CONTROLE", "B1", _rotulos()[0])
    co.itens(ITENS_AB, {1: {"A": 80, "B": 50}})
    co.aditivos([("A", date(2023, 3, 15), "Acrescimo", 20, None),
                 ("B", date(2023, 4, 14), "Supressao", 10, None)])
    pagos = {date(2022, 3, 1): 1100, date(2022, 6, 1): 900, date(2022, 9, 1): 1100,
             date(2022, 12, 1): 900, date(2023, 2, 1): 900, date(2023, 4, 1): 900,
             date(2023, 6, 1): 700}
    for n in range(18):
        comp = date(2022 + n // 12, n % 12 + 1, 1)
        co.put("financeiro", f"C{co.linha_financeiro(comp)}", pagos.get(comp, 0))
    co.posicao(date(2023, 6, 30), {"A": 85, "B": 35}, ITENS_AB)
    if not bloqueio:
        co.put("financeiro", "R77", "Sim")
    return co


PCS = [  # (número, data, valor ao preço original, pago à contratada?)
    ("PC-001", date(2022, 4, 15), 1100, "Sim"),
    ("PC-002", date(2022, 10, 14), 900, "Sim"),
    ("PC-003", date(2023, 4, 14), 1100, "Sim"),
    ("PC-004", date(2023, 10, 16), 900, "Sim"),
    ("PC-005", date(2024, 4, 15), 1100, "Sim"),
    ("PC-006", date(2024, 10, 15), 900, "Sim"),
    ("PC-007", date(2025, 4, 15), 1100, "Sim"),
    ("PC-008", date(2025, 10, 15), 900, "Sim"),
    ("PC-009", date(2026, 3, 16), 900, "Sim"),
    ("PC-010", date(2026, 5, 15), 900, "Sim"),
    ("PC-011", date(2026, 6, 15), 700, "Não"),
]


def cenario_2(bloqueio=False, *, pagos=None, com_posicao=True):
    """PCs com preclusão (C2, C3) e efeito parcial em C4 (E3). Bloqueio: BP > consumo do ciclo.

    Variantes (RP-1): ``pagos`` troca o "pago?" de PCs pelo número; ``com_posicao=False``
    valoriza o ciclo vigente pela abertura (sem CICLO_EM_EXECUCAO).
    """
    pagos = pagos or {}
    co = Coleta(_dados([_ciclo(1, .10, date(2023, 1, 1)), _ciclo(2, 0, None), _ciclo(3, 0, None),
                        _ciclo(4, .20, date(2026, 4, 1))], date(2026, 6, 30)))
    co.put("CONTROLE", "B1", _rotulos()[1])
    co.itens(ITENS_AB, {1: {"A": 90, "B": 55}, 2: {"A": 80, "B": 50}, 3: {"A": 70, "B": 45},
                        4: {"A": 60, "B": 40}})
    for n, (num, d, valor, pago) in enumerate(PCS):
        r = 2 + n
        co.put("itens_PC", f"A{r}", num)
        co.put("itens_PC", f"B{r}", d)
        co.put("itens_PC", f"D{r}", valor)
        co.put("itens_PC", f"G{r}", pagos.get(num, pago))
    if com_posicao:
        co.posicao(date(2026, 6, 30), {"A": 45, "B": 35}, ITENS_AB)
    co.put("itens_Remanesc", "BP2", 16 if bloqueio else 5)
    co.put("itens_Remanesc", "BP3", 2)
    return co


ITENS_3 = [("A", 100, 100.0), ("N001", None, 200.0)]


def cenario_3(bloqueio=False):
    """Itens Consumidos: E4, E6 e E7. Bloqueio: QTD_CONTRATADA contraditória (105)."""
    co = Coleta(_dados([_ciclo(1, .10, date(2023, 1, 1)), _ciclo(2, .20, date(2024, 1, 1)),
                        _ciclo(3, 0, None), _ciclo(4, .10, date(2026, 4, 1))], date(2026, 6, 30)))
    co.put("CONTROLE", "B1", _rotulos()[2])
    co.itens(ITENS_3, {1: {"A": 90}, 2: {"A": 80}, 3: {"A": 65, "N001": 30},
                       4: {"A": 75, "N001": 25}})
    co.aditivos([("N001", date(2024, 3, 1), "Acréscimo - novo item", 40, "C2"),
                 ("A", date(2025, 6, 16), "Acrescimo", 20, None),
                 ("A", date(2026, 5, 15), "Supressao", 10, None)])
    consumo = {
        "A": ([10, 10, 15, 10, 15], [0, 0, 0, 5]),
        "N001": ([None, None, 10, 5, 5], [0, 0, 0, 2]),
    }
    qtd_informada = {"A": 105 if bloqueio else 100, "N001": 40}
    for n, (cod, _, vu) in enumerate(ITENS_3):
        r = 2 + n
        co.put("itens_Consumidos", f"A{r}", cod)
        co.put("itens_Consumidos", f"B{r}", qtd_informada[cod])
        co.put("itens_Consumidos", f"C{r}", vu)
        por_ciclo, antes = consumo[cod]
        for col, q in zip("EGIKM", por_ciclo):
            if q is not None:
                co.put("itens_Consumidos", f"{col}{r}", q)
        for col, q in zip(("AQ", "AR", "AS", "AT"), antes):
            co.put("itens_Consumidos", f"{col}{r}", q)
    co.posicao(date(2026, 6, 30), {"A": 50, "N001": 20}, ITENS_3)
    return co


ARQUIVOS = {
    "01_Financeiro_Valido.xlsx": (cenario_1, {"bloqueio": False}),
    "02_PCs_Valido.xlsx": (cenario_2, {"bloqueio": False}),
    "03_Itens_Valido.xlsx": (cenario_3, {"bloqueio": False}),
    "04_Financeiro_Bloqueio.xlsx": (cenario_1, {"bloqueio": True}),
    "05_PCs_Bloqueio.xlsx": (cenario_2, {"bloqueio": True}),
    "06_Itens_Bloqueio.xlsx": (cenario_3, {"bloqueio": True}),
}

# Variantes dirigidas (RP-1). Todas valem R$ 26.882,00: o VTA não depende de o PC
# ter sido pago (reconhecido) ou não (potencial), nem da fonte de valorização do
# ciclo vigente — cada parcela entra uma única vez.
VARIANTES = {
    "V1_PC011_pago.xlsx": (cenario_2, {"pagos": {"PC-011": "Sim"}}),
    "V2_abertura_sem_posicao.xlsx": (cenario_2, {"com_posicao": False}),
    "V3_PC007_ciclo_anterior_nao_pago.xlsx": (cenario_2, {"pagos": {"PC-007": "Não"}}),
    "V4_PC007_nao_pago_PC011_pago.xlsx": (cenario_2, {"pagos": {"PC-007": "Não", "PC-011": "Sim"}}),
}

# Esperados (derivação manual na docstring do teste e em docs/REGRAS_PRIMARIAS_CL8US.md).
# pos: [positivo apurado BP2, já contemplado BP4, adicional BP5 = T39]; retro = reconhecido.
ESPERADOS = {
    "01_Financeiro_Valido.xlsx": dict(vta=23800.00, retro=250.00),
    "02_PCs_Valido.xlsx": dict(vta=26882.00, retro=978.00, pos=(224.00, 224.00, 0.00)),
    "03_Itens_Valido.xlsx": dict(vta=23232.00),
    "04_Financeiro_Bloqueio.xlsx": dict(vta=None),
    "05_PCs_Bloqueio.xlsx": dict(vta=None, pos=(224.00, None, None)),
    "06_Itens_Bloqueio.xlsx": dict(vta=None),
    "V1_PC011_pago.xlsx": dict(vta=26882.00, retro=1202.00, pos=(0.00, 0.00, 0.00)),
    # RP-13: sem posição física no corte, o saldo dentro do VTA é estimado; o valor é o mesmo.
    "V2_abertura_sem_posicao.xlsx": dict(vta=26882.00, retro=978.00, pos=(224.00, 224.00, 0.00),
                                         preliminar="ESTIMADO"),
    "V3_PC007_ciclo_anterior_nao_pago.xlsx": dict(vta=26882.00, retro=868.00,
                                                  pos=(334.00, 224.00, 110.00)),
    "V4_PC007_nao_pago_PC011_pago.xlsx": dict(vta=26882.00, retro=1092.00, pos=(110.00, 0.00, 110.00)),
}

CELULAS_EXTRA = {
    "MEMORIA_RESULTADOS": ["BP1", "BP2", "BP3", "BP4", "BP5", "BP6", "BP7", "T39", "T40", "T41", "T47",
                           "T21", "T22", "T23", "T50", "AG2"],
    "RESULTADOS": ["C21", "C22", "D10", "D18"],
    "itens_PC": ["S19"],
}


def construir(nome):
    fn, kw = {**ARQUIVOS, **VARIANTES}[nome]
    return fn(**kw)


def ler_completo(caminho):
    out = ler(caminho)
    wb = load_workbook(caminho, data_only=True, read_only=True)
    for aba, cels in CELULAS_EXTRA.items():
        for c in cels:
            out[f"{aba}!{c}"] = wb[aba][c].value
    wb.close()
    try:
        from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
        r, _ = processar_coleta_oficial_runtime(Path(caminho).read_bytes())
        comp = r.get("composicao_vta") or {}
        out["py.pot_positivo"] = comp.get("retroativo_potencial_positivo_apurado")
        out["py.pot_contemplado"] = comp.get("retroativo_potencial_contemplado")
        out["py.pot_vta"] = comp.get("retroativo_potencial_vta")
        out["py.pot_apurado"] = comp.get("retroativo_potencial_apurado")
        cons = r.get("resultado_consolidado") or {}
        out["py.cons_retro"] = cons.get("retroativo_reconhecido")
        out["py.cons_vta"] = cons.get("vta")
    except Exception as e:  # noqa: BLE001 — bloqueio do upload é resultado válido
        out["py.erro2"] = f"{type(e).__name__}: {str(e)[:200]}"
    return out


def gerar_e_recalcular(nomes, prefixo="homolog_"):
    caminhos = []
    for nome in nomes:
        co = construir(nome)
        destino = RUNS / f"{prefixo}{nome}"
        co.wb.save(destino)
        caminhos.append(destino)
    recalcular(caminhos)
    return dict(zip(nomes, caminhos))


def main():
    saida = Path(sys.argv[1])
    nomes = sys.argv[2:] or [*ARQUIVOS, *VARIANTES]
    caminhos = gerar_e_recalcular(nomes)
    rel = {"repo": str(REPO), "arquivos": {}}
    for nome, cam in caminhos.items():
        rel["arquivos"][nome] = {k: (v.isoformat() if hasattr(v, "isoformat") else v)
                                 for k, v in ler_completo(cam).items()}
        r = rel["arquivos"][nome]
        print(f"{nome}: B26={r['MEMORIA_RESULTADOS!B26']} py.vta={r.get('py.vta')} "
              f"BP2/BP4/BP5={r['MEMORIA_RESULTADOS!BP2']}/{r['MEMORIA_RESULTADOS!BP4']}/"
              f"{r['MEMORIA_RESULTADOS!BP5']} T39={r['MEMORIA_RESULTADOS!T39']} "
              f"retro={r.get('py.retro')} bloq={r.get('py.bloq')} status={r.get('py.status')}")
    saida.write_text(json.dumps(rel, ensure_ascii=False, indent=1, default=str), encoding="utf-8")


if __name__ == "__main__":
    main()
