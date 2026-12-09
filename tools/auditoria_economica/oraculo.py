"""Oráculo econômico INDEPENDENTE do Cl8us (Decimal, ROUND_HALF_UP).

Não importa nenhum módulo do Cl8us. Premissas explícitas (M1..M12 do relatório):
M1  percentual de cada ciclo fechado em 2 casas de pontos percentuais (dado de entrada);
M2  fator acumulado = produto dos fatores (1+p) dos ciclos ADQUIRIDOS (não preclusos);
M3  VU do ciclo k = round(VU0 x fator_acumulado(k), 2) — sempre a partir do VU original;
M4  parcela sem reajuste próprio (precluso/antes do início do efeito) conserva o fator do
    último ciclo ADQUIRIDO cujo início de efeito <= data da parcela, nunca o do próprio ciclo;
M5  Financeiro: valor atualizado da competência = round(pago x fator_aplicável, 2);
M6  retroativo reconhecido = soma(valor atualizado - pago) das parcelas pagas;
M7  saldo no corte = (quantidade contratada - consumida até o corte) x VU vigente no corte;
M8  VTA por reconstrução = execução valorizada (todas as parcelas) + saldo no corte;
    execução e saldo disjuntos na MESMA referência (sem dupla contagem);
M9  VTA pelo último formalizado = base formalizada + impactos (novo - anterior) das parcelas
    elegíveis + movimentos não incorporados; retroativo é parte do impacto;
M10 equivalência entre métodos só quando representam a mesma realidade (mesmo universo,
    preços, corte); pagamento != consumo não é presumido;
M11 variação negativa: aplicada ou neutralizada por decisão explícita (dado de entrada);
M12 aditivo de quantidade valorizado pelo VU vigente do ciclo em que entra.
"""
from __future__ import annotations
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal as D, ROUND_HALF_UP

C = D("0.01")

def q2(x) -> D:
    return D(str(x)).quantize(C, rounding=ROUND_HALF_UP)

def fechar_pct(p) -> D:
    """Percentual decimal -> fechado em 2 casas de pontos (0.040525 -> 0.0405)."""
    return (D(str(p)) * 100).quantize(C, rounding=ROUND_HALF_UP) / 100

@dataclass
class Ciclo:
    k: int
    pct: D            # já fechado (M1)
    inicio: date      # início da janela do ciclo
    efeito: date | None  # início do efeito financeiro; None = precluso
    @property
    def precluso(self):
        return self.efeito is None

@dataclass
class Mundo:
    vu0: dict            # item -> VU original
    q0: dict             # item -> quantidade contratada
    ciclos: list         # Ciclo C1..Cn (C0 implícito)
    inicio_c0: date
    corte: date
    consumo: dict = field(default_factory=dict)   # (item, date(ano,mes,1)) -> qtd
    # M12 — alterações contratuais: (item, data, delta_qtd); novo item tem q0 = 0
    aditivos: list = field(default_factory=list)
    base_vu: dict = field(default_factory=dict)   # item -> ciclo cujo reajuste já está no VU0

    def ciclo_da_data(self, d: date) -> int:
        k = 0
        for c in self.ciclos:
            if d >= c.inicio:
                k = c.k
        return k

    def fator_acumulado(self, k: int) -> D:
        f = D(1)
        for c in self.ciclos:
            if c.k <= k and not c.precluso:
                f *= 1 + c.pct
        return f

    def ciclo_adquirido_na_data(self, d: date, limite: int | None = None) -> int:
        """Último ciclo com efeito <= d (M4); `limite` impede o reajuste próprio."""
        k = 0
        for c in self.ciclos:
            if c.efeito is not None and c.efeito <= d and (limite is None or c.k <= limite):
                k = max(k, c.k)
        return k

    def fator_aplicavel(self, d: date) -> D:
        k = self.ciclo_da_data(d)
        return self.fator_acumulado(self.ciclo_adquirido_na_data(d, limite=k))

    def fator_item(self, item, k: int) -> D:
        """Fator do item: novo item nasce com o reajuste do ciclo-base já no VU0."""
        kb = self.base_vu.get(item, 0)
        return self.fator_acumulado(max(k, kb)) / self.fator_acumulado(kb)

    def vu(self, item, k: int) -> D:
        return q2(D(str(self.vu0[item])) * self.fator_item(item, k))  # M3/M12

    def vu_na_data(self, item, d: date) -> D:
        k = self.ciclo_da_data(d)
        return self.vu(item, self.ciclo_adquirido_na_data(d, limite=k))

    # ---- execução ----
    def meses(self):
        return sorted({m for (_, m) in self.consumo if m <= self.corte})

    def pago_mes(self, m: date) -> D:
        """Pago ao preço original (nenhum reajuste formalizado)."""
        return q2(sum((D(str(q)) * D(str(self.vu0[i])) for (i, mm), q in self.consumo.items() if mm == m), D(0)))

    def financeiro(self):
        linhas = []
        for m in self.meses():
            pago = self.pago_mes(m)
            k = self.ciclo_da_data(m); ka = self.ciclo_adquirido_na_data(m, limite=k)
            # M5 (+M12): cada item com o próprio fator; item nascido com VU já
            # reajustado não recebe de novo o reajuste do ciclo-base.
            bruto = sum((D(str(q)) * D(str(self.vu0[i])) * self.fator_item(i, ka)
                         for (i, mm), q in self.consumo.items() if mm == m), D(0))
            atual = q2(pago * self.fator_aplicavel(m)) if not self.base_vu else q2(bruto)
            linhas.append((m, k, pago, atual, atual - pago))
        return linhas

    def execucao_fisica_valorizada(self):
        """Mesma execução, valorizada item a item pelo VU arredondado (M3)."""
        tot = D(0)
        for (i, m), q in self.consumo.items():
            if m <= self.corte:
                tot += q2(D(str(q)) * self.vu_na_data(i, m))
        return tot

    def consumido_ate(self, item, d: date) -> D:
        return sum((D(str(q)) for (i, m), q in self.consumo.items() if i == item and m <= d), D(0))

    def consumido_antes(self, item, d: date) -> D:
        return sum((D(str(q)) for (i, m), q in self.consumo.items() if i == item and m < d), D(0))

    def contratado_ate(self, item, d: date) -> D:
        return D(str(self.q0[item])) + sum((D(str(x)) for i, dd, x in self.aditivos
                                             if i == item and dd <= d), D(0))

    def saldo_qtd_corte(self, item) -> D:
        return self.contratado_ate(item, self.corte) - self.consumido_ate(item, self.corte)

    def saldo_corte(self) -> D:
        return sum((q2(self.saldo_qtd_corte(i) * self.vu_na_data(i, self.corte)) for i in self.vu0), D(0))

    # ---- resultados ----
    def retro_financeiro(self) -> D:
        return sum((d for *_, d in self.financeiro()), D(0))

    def vta_reconstrucao_financeiro(self) -> D:
        return sum((a for _, _, _, a, _ in self.financeiro()), D(0)) + self.saldo_corte()

    def vta_reconstrucao_fisico(self) -> D:
        return self.execucao_fisica_valorizada() + self.saldo_corte()


# ---- variantes de política explícitas (para separar erro de escolha de arredondamento) ----
def _vta_fisico_por_grupo(w: "Mundo", meses_filtro=None) -> D:
    """M3': valor = round(qtd agregada x VU0 x fator, 2) por grupo (ciclo, fator) — VU não
    arredondado. Mantém o fator APLICÁVEL por mês (M4)."""
    grupos = {}
    for (i, m), q in w.consumo.items():
        if m <= w.corte and (meses_filtro is None or meses_filtro(m)):
            k = w.ciclo_da_data(m)
            f = w.fator_item(i, w.ciclo_adquirido_na_data(m, limite=k))
            chave = (i, k, f)
            grupos[chave] = grupos.get(chave, D(0)) + D(str(q))
    return sum((q2(q * D(str(w.vu0[i])) * f) for (i, _, f), q in grupos.items()), D(0))

def vta_fisico_vu_nao_arredondado(w: "Mundo") -> D:
    return _vta_fisico_por_grupo(w) + w.saldo_corte()

def vta_hibrido_ciclo_vigente_fisico(w: "Mundo") -> D:
    """Ciclos anteriores pela execução financeira; ciclo vigente pela posição física
    valorizada ao VU APLICÁVEL de cada mês (agregado por VU)."""
    kv = w.ciclo_da_data(w.corte)
    fin = sum((a for m, k, _, a, _ in w.financeiro() if k < kv), D(0))
    grupos = {}
    for (i, m), q in w.consumo.items():
        if m <= w.corte and w.ciclo_da_data(m) == kv:
            vu = w.vu_na_data(i, m); grupos[(i, vu)] = grupos.get((i, vu), D(0)) + D(str(q))
    fis = sum((q2(q * vu) for (_, vu), q in grupos.items()), D(0))
    return fin + fis + w.saldo_corte()


def vta_itens_saldo_derivado(w: "Mundo") -> D:
    """Itens sem posição oficial: saldo = round(qtd remanescente x VU0 x fator, 2)
    por item (VU não arredondado, política A6 do método), execução por M3'."""
    kc = w.ciclo_adquirido_na_data(w.corte, limite=w.ciclo_da_data(w.corte))
    saldo = sum((q2(w.saldo_qtd_corte(i) * D(str(w.vu0[i])) * w.fator_item(i, kc)) for i in w.vu0), D(0))
    return _vta_fisico_por_grupo(w) + saldo
