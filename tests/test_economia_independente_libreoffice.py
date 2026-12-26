"""Gate econômico independente — Coleta gerada x oráculo Decimal (opt-in).

Execução: RUN_AUDITORIA_LO=1 python -m pytest -q tests/test_economia_independente_libreoffice.py
Requer LibreOffice com python3-uno (UNO_PYTHON, padrão /usr/bin/python3). O
LibreOffice é proxy do Excel; não substitui o gate Excel nativo.

Esperados vêm de tools/auditoria_economica/oraculo.py (não importa o Cl8us).
Critério, sem tolerância além de R$ 0,01: o VTA emitido (Excel B26 E upload
Python) coincide com o oráculo na política de valorização do método, OU o
sistema falha fechado (B26 vazio e VTA Python ausente). Os casos E1/E3/E4
DEVEM falhar fechado; os casos de saldo zero informado NÃO podem ser
bloqueados pela trava de ausência. O retroativo (Financeiro/PCs) deve
coincidir com o oráculo (preserva E5) e nenhum VTA Financeiro emitido pode
divergir do oráculo (preserva E2).

12.43 (RP-13): quatro verificações separadas. O valor é sempre conferido com o mesmo
oráculo; a base, a classificação e a trava dos documentos têm testes próprios. Só os
casos de PRELIMINARES podem sair sem VTA oficial, e cada um pelo motivo declarado.
"""
from __future__ import annotations

import os
import sys
from datetime import date
from decimal import Decimal as D
from pathlib import Path

import pytest

pytestmark = pytest.mark.skipif(
    os.environ.get("RUN_AUDITORIA_LO") != "1" and os.environ.get("RUN_AUDITORIA_EXCEL") != "1",
    reason="Gate opt-in: LibreOffice ou Microsoft Excel nativo (RUN_AUDITORIA_LO/EXCEL=1).",
)
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tools" / "auditoria_economica"))

C = D("0.01")
FIN, PC, ITENS = 0, 1, 2


def _sem_abertura_vigente(wb, k=4):
    wb["itens_Remanesc"].cell(2, 2 * k + 3).value = None


def _sem_posicao(wb):
    wb["CICLO_EM_EXECUCAO"]["D5"] = None
    wb["CICLO_EM_EXECUCAO"]["C13"] = None


def _sem_fonte(wb):
    _sem_abertura_vigente(wb)
    _sem_posicao(wb)


def _itens_qtd_contratada_atual(wb):
    """Convenção correta: QTD_CONTRATADA = original + acréscimos - supressões até o corte."""
    ir, it, ad = wb["itens_Remanesc"], wb["itens_Consumidos"], wb["aditivos"]
    corte = wb["CONTROLE"]["B3"].value
    corte = corte.date() if hasattr(corte, "date") else corte
    for r in range(2, 201):
        item = it.cell(r, 1).value
        if not item:
            continue
        qtd = sum(ir.cell(i, 2).value or 0 for i in range(2, 201) if ir.cell(i, 1).value == item)
        for i in range(2, 201):
            d = ad.cell(i, 2).value
            d = d.date() if hasattr(d, "date") else d
            if ad.cell(i, 1).value == item and d and d <= corte:
                sinal = 1 if str(ad.cell(i, 4).value).upper().startswith("ACR") else -1
                qtd += sinal * ad.cell(i, 5).value
        it.cell(r, 2).value = qtd


def _pago_a_maior_no_ciclo(wb):
    """A1 negativo: pagamento do ciclo vigente sem consumo correspondente."""
    f = wb["financeiro"]
    for r in range(2, 74):
        d = f.cell(r, 1).value
        if d is not None and d.year == 2027 and d.month == 6:
            f.cell(r, 3).value = f.cell(r, 3).value + 50


def _pago_a_menor_no_ciclo(wb):
    """A1 negativo: consumo do ciclo vigente sem o pagamento correspondente."""
    f = wb["financeiro"]
    for r in range(2, 74):
        d = f.cell(r, 1).value
        if d is not None and d.year == 2027 and d.month == 6:
            f.cell(r, 3).value = round(f.cell(r, 3).value - 10.33, 2)


def _posicao_itens_divergente(wb):
    """A3 negativo: posição informada não fecha com o consumo declarado."""
    wb["CICLO_EM_EXECUCAO"]["C13"] = wb["CICLO_EM_EXECUCAO"]["C13"].value - 5


def _posicao_itens_divergente_mais(wb):
    wb["CICLO_EM_EXECUCAO"]["C13"].value += 5


def _posicoes_compensadas(wb):
    ws = wb["CICLO_EM_EXECUCAO"]
    ws["C13"].value -= 5
    ws["C14"].value += 5


# ---------------------------------------------------------------- 12.36
# Evidências das resoluções E3/E4/E7/F1. Quantidades derivadas do MUNDO do
# oráculo (consumo mensal declarado), nunca de células calculadas do Cl8us.
def _com_mundo(f):
    f.usa_mundo = True
    return f


def _antes_do_efeito(w, item, k):
    c = next(x for x in w.ciclos if x.k == k)
    if c.efeito is None:
        return 0
    return sum(q for (i, m), q in w.consumo.items()
               if i == item and c.inicio <= m < c.efeito and m <= w.corte)


@_com_mundo
def _e3_consumo_antes_do_efeito(wb, w):
    k = w.ciclo_da_data(w.corte)
    for n, item in enumerate(sorted(w.vu0)):
        wb["itens_Remanesc"].cell(2 + n, 68).value = float(_antes_do_efeito(w, item, k))


@_com_mundo
def _e3_consumo_antes_do_efeito_sem_posicao(wb, w):
    _e3_consumo_antes_do_efeito(wb, w)
    _sem_posicao(wb)


@_com_mundo
def _e3_consumo_excede_o_medido(wb, w):
    _e3_consumo_antes_do_efeito(wb, w)
    wb["itens_Remanesc"]["BP2"].value += 1000


@_com_mundo
def _e3_zero_contra_pc_anterior(wb, w):
    for n, _ in enumerate(sorted(w.vu0)):
        wb["itens_Remanesc"].cell(2 + n, 68).value = 0


@_com_mundo
def _e4_consumo_antes_do_efeito(wb, w):
    for n, item in enumerate(sorted(w.vu0)):
        for c in w.ciclos:
            wb["itens_Consumidos"].cell(2 + n, 42 + c.k).value = float(_antes_do_efeito(w, item, c.k))


@_com_mundo
def _e4_antes_excede_o_ciclo(wb, w):
    _e4_consumo_antes_do_efeito(wb, w)
    it = wb["itens_Consumidos"]
    it["AS2"].value = (it["K2"].value or 0) + 1


def _itens_qtd_contraditoria(wb):
    """E7 negativo: nem a original nem a vigente (original + aditivos)."""
    wb["itens_Consumidos"]["B2"].value += 7


def _confirma_movimentos(wb):
    wb["financeiro"]["R77"] = "Sim"


def _itens_atual_sem_posicao(wb):
    _itens_qtd_contratada_atual(wb)
    _sem_posicao(wb)


@_com_mundo
def _foto_deslocada_c4(wb, w):
    """Abertura de C4 medida na fotografia (01/03/2027): PCs de jan/fev de 2027
    (C4) são anteriores à fotografia e ficam fora da abertura valorizada (BP8)."""
    foto = w.fotos[4]
    for n, item in enumerate(sorted(w.vu0)):
        wb["itens_Remanesc"].cell(2 + n, 11).value = float(
            w.contratado_ate(item, date.fromordinal(foto.toordinal() - 1)) - w.consumido_antes(item, foto))


# id: (cenário, método, ajuste, expectativa) — expectativa: "oraculo", "fechado", "oraculo_ou_fechado"
CASOS = {
    "S1_fin": ("S1_c4_vu_quebrado_negativo", FIN, None, "oraculo"),
    "S1_pc": ("S1_c4_vu_quebrado_negativo", PC, None, "oraculo"),
    "S1_itens": ("S1_c4_vu_quebrado_negativo", ITENS, None, "oraculo"),
    "S2_fin": ("S2_c4_precluso_intercalado_efeito_parcial", FIN, None, "oraculo"),
    "S2_pc": ("S2_c4_precluso_intercalado_efeito_parcial", PC, None, "oraculo"),
    "E4_S2_itens": ("S2_c4_precluso_intercalado_efeito_parcial", ITENS, None, "fechado"),
    "S3_fin": ("S3_c3_corte_no_meio_efeito_parcial", FIN, None, "oraculo"),
    "E3_S3_pc": ("S3_c3_corte_no_meio_efeito_parcial", PC, None, "fechado"),
    "E4_S3_itens": ("S3_c3_corte_no_meio_efeito_parcial", ITENS, None, "fechado"),
    "S4_fin": ("S4_c2_consumo_integral_ultimo_mes", FIN, None, "oraculo"),
    "S4_pc": ("S4_c2_consumo_integral_ultimo_mes", PC, None, "oraculo"),
    "S4_itens": ("S4_c2_consumo_integral_ultimo_mes", ITENS, None, "oraculo"),
    "S6_neg_fin": ("S6_c2_negativo_aplicado_c1", FIN, None, "oraculo"),
    "S6_neg_pc": ("S6_c2_negativo_aplicado_c1", PC, None, "oraculo"),
    "E1_V3_fin": ("S1_c4_vu_quebrado_negativo", FIN, _sem_fonte, "fechado"),
    "E1_V3_pc": ("S1_c4_vu_quebrado_negativo", PC, _sem_fonte, "fechado"),
    "V1_fin_so_posicao": ("S1_c4_vu_quebrado_negativo", FIN, _sem_abertura_vigente, "oraculo"),
    "V2_pc_so_abertura": ("S1_c4_vu_quebrado_negativo", PC, _sem_posicao, "oraculo"),
    "Z1_fin_zero_na_posicao": ("S5_c4_saldo_zero_explicito", FIN, _sem_abertura_vigente, "oraculo"),
    "Z2_fin_zero_completo": ("S5_c4_saldo_zero_explicito", FIN, None, "oraculo"),
    "Z3_pc_zero_completo": ("S5_c4_saldo_zero_explicito", PC, None, "oraculo"),
    # Alterações contratuais (acréscimo, supressão, novo item) com as travas 12.33.
    # Financeiro com alteração contratual: composição sem validação específica (12.14) — fecha.
    "AD_acr_fin": ("AD_acrescimo_C3", FIN, None, "oraculo_ou_fechado"),
    "AD_acr_pc": ("AD_acrescimo_C3", PC, None, "oraculo"),
    # 12.36 (Issue #218, E7 — "Reconstrução das quantidades e saldos"): a quantidade
    # ORIGINAL com aditivos válidos passa a ser reconstruída (original + acréscimos −
    # supressões até o corte) em vez de bloqueada; ids históricos preservados.
    # A contradição real continua fechando (E7N_*). Ver docs/FINANCEIRO_ADITIVOS_TRAVAS_TEMPORAIS.md.
    "E7_AD_acr_itens_qtd_original": ("AD_acrescimo_C3", ITENS, None, "oraculo"),
    "AD_acr_itens_qtd_atual": ("AD_acrescimo_C3", ITENS, _itens_qtd_contratada_atual, "oraculo"),
    "AD_sup_fin": ("AD_supressao_C4", FIN, None, "oraculo_ou_fechado"),
    "AD_sup_pc": ("AD_supressao_C4", PC, None, "oraculo"),
    "E7_AD_sup_itens_qtd_original": ("AD_supressao_C4", ITENS, None, "oraculo"),
    "AD_sup_itens_qtd_atual": ("AD_supressao_C4", ITENS, _itens_qtd_contratada_atual, "oraculo"),
    "E6_AD_novo_fin": ("AD_novo_item_C3", FIN, None, "fechado"),
    "E6_AD_novo_pc": ("AD_novo_item_C3", PC, None, "fechado"),
    # 12.36 (Issue #218, E6 — "separar ... consumos de novos itens por base econômica"):
    # em Itens o consumo é itemizado e o novo item recebe só U_k/U_base; Financeiro e
    # PCs continuam fechados (sem dado por base). Retroativo reconhecido segue não publicado.
    "E6_AD_novo_itens": ("AD_novo_item_C3", ITENS, _itens_qtd_contratada_atual, "oraculo"),
    # 12.36 (fechamento, auditoria): a ausência de consumo físico do item novo NÃO prova a
    # ausência de PC/pagamento que o contenha (solicitação feita e não executada). Com PCs e
    # pagamentos depois do nascimento do item, a base não é demonstrável sem subdividir PCs:
    # fecha. Sem nenhum PC/pagamento desde o nascimento, a E6 cede e o VTA = oráculo.
    "E6_AD_novo_sem_consumo_fin": ("AD_novo_item_C3_sem_consumo", FIN, _confirma_movimentos, "fechado"),
    "E6_AD_novo_sem_consumo_pc": ("AD_novo_item_C3_sem_consumo", PC, None, "fechado"),
    "E6_AD_novo_sem_execucao_posterior_fin": ("AD_novo_item_C3_apos_ultima_execucao", FIN,
                                              _confirma_movimentos, "oraculo"),
    "E6_AD_novo_sem_execucao_posterior_pc": ("AD_novo_item_C3_apos_ultima_execucao", PC, None, "oraculo"),
    # 12.37 (E6 Financeiro): item nascido DEPOIS da fotografia do ciclo vigente, com
    # abertura zero comprovada (inexistente na fotografia, aditivo único, base C4) e
    # nenhum pagamento desde o nascimento. A referência segura (BD6) aceita a linha
    # referida à data de inclusão; sem essas provas continua fechando.
    "E6_AD_novo_pos_fotografia_fin": ("AD_novo_item_C4_apos_fotografia", FIN, _confirma_movimentos, "oraculo"),
    "E6_AD_novo_pos_fotografia_pc": ("AD_novo_item_C4_apos_fotografia", PC, None, "oraculo"),
    # A1/A3: os VTAs válidos emitem (acima); divergência real continua fechando.
    "A1N_pago_a_maior": ("S2_c4_precluso_intercalado_efeito_parcial", FIN, _pago_a_maior_no_ciclo, "fechado"),
    "A1N_pago_a_menor": ("S2_c4_precluso_intercalado_efeito_parcial", FIN, _pago_a_menor_no_ciclo, "fechado"),
    # A3N: conflito real não pode produzir VTA ou saldo oficial. Ausência,
    # em contraste, mantém o método independente de consumo declarado.
    "A3N_posicao_itens_divergente": ("S1_c4_vu_quebrado_negativo", ITENS, _posicao_itens_divergente, "fechado"),
    "A3N_posicao_itens_divergente_mais": ("S1_c4_vu_quebrado_negativo", ITENS, _posicao_itens_divergente_mais, "fechado"),
    "A3N_compensacao_entre_itens": ("S1_c4_vu_quebrado_negativo", ITENS, _posicoes_compensadas, "fechado"),
    "A3_sem_posicao": ("S1_c4_vu_quebrado_negativo", ITENS, _sem_posicao, "saldo_derivado"),
    "A3_duplo": ("S1_c4_vu_quebrado_negativo", ITENS, None, "oraculo"),
    "A3_zero": ("S5_c4_saldo_zero_explicito", ITENS, None, "oraculo"),
    # ------------------------------------------------------------ 12.36
    # E3 (PCs): consumo do ciclo vigente antes do efeito ao VU anterior.
    "E3R_S3_pc_posicao": ("S3_c3_corte_no_meio_efeito_parcial", PC, _e3_consumo_antes_do_efeito, "oraculo"),
    "E3R_S3_pc_abertura": ("S3_c3_corte_no_meio_efeito_parcial", PC, _e3_consumo_antes_do_efeito_sem_posicao, "oraculo"),
    # 12.36 (fechamento): aditivos entre a abertura e o corte já integram a abertura
    # ajustada (QTD_REM_AJUSTADA_Ck) usada por BK/T23; a componente própria das
    # alterações posteriores à abertura não é somada de novo.
    "E3R_S3_pc_abertura_acrescimo_antes_do_efeito": ("AD_S3_acrescimo_entre_abertura_e_efeito", PC,
                                                     _e3_consumo_antes_do_efeito_sem_posicao, "oraculo"),
    "E3R_S3_pc_abertura_supressao_apos_efeito": ("AD_S3_supressao_apos_efeito", PC,
                                                 _e3_consumo_antes_do_efeito_sem_posicao, "oraculo"),
    "E3N_S3_pc_excede_medido": ("S3_c3_corte_no_meio_efeito_parcial", PC, _e3_consumo_excede_o_medido, "fechado"),
    "E3N_S3_pc_zero_contraditorio": ("S3_c3_corte_no_meio_efeito_parcial", PC, _e3_zero_contra_pc_anterior, "fechado"),
    # E4 (Itens): consumo de cada ciclo antes do efeito ao fator anterior adquirido.
    "E4R_S3_itens": ("S3_c3_corte_no_meio_efeito_parcial", ITENS, _e4_consumo_antes_do_efeito, "oraculo"),
    "E4R_S2_itens_precluso": ("S2_c4_precluso_intercalado_efeito_parcial", ITENS, _e4_consumo_antes_do_efeito, "oraculo"),
    "E4N_S3_itens_antes_excede": ("S3_c3_corte_no_meio_efeito_parcial", ITENS, _e4_antes_excede_o_ciclo, "fechado"),
    # E6 (Itens) com E7 reconstruída; sem saldo medido no corte permanece fechado.
    "E6R_AD_novo_itens_qtd_original": ("AD_novo_item_C3", ITENS, None, "oraculo"),
    "E6N_AD_novo_itens_sem_posicao": ("AD_novo_item_C3", ITENS, _itens_atual_sem_posicao, "fechado"),
    # E7 negativo: quantidade contraditória.
    "E7N_AD_acr_itens_qtd_contraditoria": ("AD_acrescimo_C3", ITENS, _itens_qtd_contraditoria, "fechado"),
    # F1: Financeiro com acréscimo/supressão/novo item em base C0 e movimentos confirmados.
    "F1_AD_acr_fin": ("AD_acrescimo_C3", FIN, _confirma_movimentos, "oraculo"),
    "F1_AD_sup_fin": ("AD_supressao_C4", FIN, _confirma_movimentos, "oraculo"),
    "F1_AD_novo_c0_fin": ("AD_novo_item_C0", FIN, _confirma_movimentos, "oraculo"),
    "AD_novo_c0_pc": ("AD_novo_item_C0", PC, None, "oraculo"),
    "AD_novo_c0_itens_qtd_original": ("AD_novo_item_C0", ITENS, None, "oraculo"),
    # Índice negativo com efeito parcial (C2 vigente).
    "S7_neg_parcial_fin": ("S7_c2_negativo_efeito_parcial", FIN, None, "oraculo"),
    "E3_S7_pc": ("S7_c2_negativo_efeito_parcial", PC, None, "fechado"),
    "E3R_S7_pc": ("S7_c2_negativo_efeito_parcial", PC, _e3_consumo_antes_do_efeito, "oraculo"),
    "E4_S7_itens": ("S7_c2_negativo_efeito_parcial", ITENS, None, "fechado"),
    "E4R_S7_itens": ("S7_c2_negativo_efeito_parcial", ITENS, _e4_consumo_antes_do_efeito, "oraculo"),
    # Saldo zero no corte com efeito parcial.
    "S8_zero_parcial_fin": ("S8_c2_saldo_zero_efeito_parcial", FIN, None, "oraculo"),
    "E3R_S8_pc_zero": ("S8_c2_saldo_zero_efeito_parcial", PC, _e3_consumo_antes_do_efeito, "oraculo"),
    "E4R_S8_itens_zero": ("S8_c2_saldo_zero_efeito_parcial", ITENS, _e4_consumo_antes_do_efeito, "oraculo"),
    # 12.36 — efeito financeiro do ciclo vigente posterior ao corte: execução e
    # saldo aos preços vigentes no corte (VU de C2), sem antecipar C3.
    "PE_S9_fin": ("S9_c3_efeito_posterior_ao_corte", FIN, None, "oraculo"),
    "PE_S9_pc": ("S9_c3_efeito_posterior_ao_corte", PC, None, "oraculo"),
    "PE_S9_pc_abertura": ("S9_c3_efeito_posterior_ao_corte", PC, _sem_posicao, "oraculo"),
    "PE_S9_itens": ("S9_c3_efeito_posterior_ao_corte", ITENS, _e4_consumo_antes_do_efeito, "oraculo"),
    "E4_PE_S9_itens_sem_antes_c2": ("S9_c3_efeito_posterior_ao_corte", ITENS, None, "fechado"),
    "EPE_N_dois_pendentes_fin": ("S9N_c2_c3_efeitos_posteriores_ao_corte", FIN, None, "fechado"),
    "EPE_N_dois_pendentes_pc": ("S9N_c2_c3_efeitos_posteriores_ao_corte", PC, None, "fechado"),
    # 12.36 (RP-1/BP8) — PCs do ciclo vigente anteriores à fotografia de referência.
    "BP8_S1_pc_foto_deslocada": ("S1F_c4_fotografia_deslocada", PC, _foto_deslocada_c4, "oraculo"),
}


# RP-13: valor igual ao do oráculo, mas falta evidência para ser oficial.
# cid: (status em RESULTADOS!G6, regra que impede a validação)
_ESTIMADO = ("ESTIMADO", "RP-13, situações que não autorizam: o saldo dentro do VTA é estimado, sem "
                         "posição física na data de corte")
_RETROATIVO = ("REVISE", "RP-13, autorização expressa: item incluído por aditivo sem execução posterior, "
                         "retroativo sem validação (RESULTADOS_DETALHE!H14)")
PRELIMINARES = {
    "V2_pc_so_abertura": _ESTIMADO,
    "PE_S9_pc_abertura": _ESTIMADO,
    "E3R_S3_pc_abertura": _ESTIMADO,
    "E3R_S3_pc_abertura_acrescimo_antes_do_efeito": _ESTIMADO,
    "E3R_S3_pc_abertura_supressao_apos_efeito": _ESTIMADO,
    "A3_sem_posicao": ("REVISE", "RP-13, mesma base de comparação (Itens): sem posição física no corte, o "
                                 "saldo deriva do consumo declarado e não tem prova (RESULTADOS_DETALHE!H24)"),
    "E6_AD_novo_sem_execucao_posterior_fin": _RETROATIVO,
    "E6_AD_novo_sem_execucao_posterior_pc": _RETROATIVO,
}


@pytest.fixture(scope="module")
def resultados():
    from harness import RUNS, coleta_base, ler, recalcular
    from cenarios import dados_calculadora, mundo, preencher
    from tests._vta_1243 import com_regra_das_casas
    from _metodo_apuracao import ROTULO_CONSUMIDOS, ROTULO_PC, ROTULO_PRINCIPAL
    rot = (ROTULO_PRINCIPAL, ROTULO_PC, ROTULO_CONSUMIDOS)
    arquivos = {}
    for cid, (nome, idx, ajuste, _) in CASOS.items():
        w = mundo(nome)
        if cid in ("A3N_compensacao_entre_itens", "A3_duplo"):
            w.vu0["I2"] = w.vu0["I1"]
            w.q0["I2"] = w.q0["I1"]
            for (item, mes), quantidade in list(w.consumo.items()):
                if item == "I1":
                    w.consumo[("I2", mes)] = quantidade
        wb = coleta_base(dados_calculadora(w))
        preencher(wb, w, rot[idx], rot)
        com_regra_das_casas(wb, itens=idx == 2)
        if ajuste:
            ajuste(wb, w) if getattr(ajuste, "usa_mundo", False) else ajuste(wb)
        arq = RUNS / f"gate_{cid}.xlsx"
        wb.save(arq)
        arquivos[cid] = (arq, w)
    recalcular([a for a, _ in arquivos.values()])
    return {cid: (ler(arq), w) for cid, (arq, w) in arquivos.items()}


def _esperado(w, idx):
    from oraculo import vta_hibrido_ciclo_vigente_fisico, vta_itens_saldo_derivado
    return (w.vta_reconstrucao_financeiro(), vta_hibrido_ciclo_vigente_fisico(w),
            vta_itens_saldo_derivado(w))[idx]  # 12.26: regra informada em Itens, "Sem arredondar"


def _fechado(r):
    return r["MEMORIA_RESULTADOS!B26"] in (None, "") and r.get("py.vta") is None


def _vta_py(r, cid):
    """Valor calculado pelo Python. Só os casos de PRELIMINARES são lidos no campo preliminar."""
    if cid in PRELIMINARES:
        assert r.get("py.vta") is None, (cid, "preliminar em campo oficial", r.get("py.vta"))
        return r.get("py.vta_preliminar")
    return r.get("py.vta")


def _igual(v, esp):
    return v not in (None, "") and abs(D(str(v)) - esp) <= C


@pytest.mark.parametrize("cid", list(CASOS))
def test_fotografias_demonstrativas_convergem_ou_nao_sao_apresentadas(resultados, cid):
    """R2 (12.37): fotografias por referência são demonstrativas. Apresentadas só com
    VTA oficial emitido; então a da referência oficial reproduz B26 ao centavo e o
    Excel coincide com o recálculo Python em todas as referências."""
    r, _ = resultados[cid]
    f = r.get("py.fotografias") or {}
    if _fechado(r):
        assert not f.get("disponivel"), (cid, f.get("motivo"))
        return
    if not f.get("disponivel"):
        return
    assert f["converge_com_vta_oficial"] and not f["divergencias_excel_python"], (cid, f)
    b26 = D(str(r["MEMORIA_RESULTADOS!B26"]))
    vta = f["vta_oficial"]
    if cid in PRELIMINARES:  # a demonstração não apresenta como oficial o que não é
        assert vta is None, (cid, vta)
        vta = f["vta_preliminar"]
    assert abs(D(str(vta)) - b26) <= C, (cid, vta, b26)
    oficiais = [x for x in f["referencias"] if x.get("oficial")]
    assert len(oficiais) == 1 and abs(D(str(oficiais[0]["vta_demonstrativo"])) - b26) <= C, (cid, oficiais)


@pytest.mark.parametrize("cid", list(CASOS))
def test_vta_oraculo_ou_falha_fechada(resultados, cid):
    nome, idx, _, expectativa = CASOS[cid]
    r, w = resultados[cid]
    esp = _esperado(w, idx)
    emitido = _igual(r["MEMORIA_RESULTADOS!B26"], esp) and _igual(_vta_py(r, cid), esp)
    if expectativa == "fechado":
        assert _fechado(r), (cid, r["MEMORIA_RESULTADOS!B26"], r.get("py.vta"))
        if cid.startswith("E"):  # travas 12.33; A1N fecha pela prova BD2
            assert "BLOQUEADO" in str(r.get("MEMORIA_RESULTADOS!BF5")), r.get("MEMORIA_RESULTADOS!BF5")
    elif expectativa == "oraculo":
        assert emitido, (cid, esp, r["MEMORIA_RESULTADOS!B26"], r.get("py.vta"))
    elif expectativa == "saldo_derivado":
        from oraculo import vta_itens_saldo_derivado
        esp = vta_itens_saldo_derivado(w)
        derivado = _igual(r["MEMORIA_RESULTADOS!B26"], esp) and _igual(_vta_py(r, cid), esp)
        assert derivado, (cid, esp, r["MEMORIA_RESULTADOS!B26"], r.get("py.vta"))
    else:
        assert emitido or _fechado(r), (cid, esp, r["MEMORIA_RESULTADOS!B26"], r.get("py.vta"))
    # Saldo informado como zero nunca é tratado como ausência.
    if cid.startswith("Z"):
        assert r.get("MEMORIA_RESULTADOS!BF2") == "OK"


# ------------------------------------------- 12.43 (RP-13) — classificação e documentos
@pytest.mark.parametrize("cid", list(CASOS))
def test_classificacao_do_vta_conforme_a_rp13(resultados, cid):
    """Suficiência e classificação, sem olhar o valor: cada caso tem uma única situação válida."""
    r, _ = resultados[cid]
    excel, status = r["MEMORIA_RESULTADOS!CH5"], r["RESULTADOS_DETALHE!B3"]
    if cid in PRELIMINARES:
        esperado, regra = PRELIMINARES[cid]
        assert (excel, r["py.situacao"]) == ("PRELIMINAR", "preliminar"), (cid, excel, r["py.situacao"])
        assert status == esperado, (cid, status, regra)
        assert r["py.motivo"], cid
    elif _fechado(r):
        assert CASOS[cid][3] in ("fechado", "oraculo_ou_fechado"), cid
        assert excel != "OFICIAL" and r["py.situacao"] != "oficial", (cid, excel, r["py.situacao"])
    else:
        assert (excel, r["py.situacao"]) == ("OFICIAL", "oficial"), (cid, excel, status, r["py.motivo"])
    assert r["RESULTADOS!B8"] == r["py.rotulo"], (cid, r["RESULTADOS!B8"], r["py.rotulo"])


@pytest.mark.parametrize("cid", list(CASOS))
def test_documentos_de_formalizacao_exigem_vta_oficial(resultados, cid):
    """Termo de Apostila, minuta e extrato do DOU: a tela e o gerador recusam sem VTA oficial."""
    r, _ = resultados[cid]
    assert r["py.gerador_recusa"] is (not r["py.formaliza"]), cid
    if r["py.situacao"] != "oficial":
        assert r["py.formaliza"] is False and r["py.vta"] is None, cid
        assert r["py.formalizacao_habilitada"] == [], (cid, r["py.formalizacao_habilitada"])


@pytest.mark.parametrize("cid", [c for c, v in CASOS.items() if v[1] in (FIN, PC) and (v[3] != "fechado" or c.startswith("E1_"))])
def test_retroativo_igual_ao_oraculo(resultados, cid):
    r, w = resultados[cid]
    esp = w.retro_financeiro()
    assert _igual(r["RESULTADOS!C9"], esp), (cid, esp, r["RESULTADOS!C9"])
    assert _igual(r.get("py.retro"), esp), (cid, esp, r.get("py.retro"))


@pytest.mark.parametrize("cid", [c for c, v in CASOS.items() if v[1] == ITENS])
def test_itens_nao_rotula_decomposicao_como_reconhecido(resultados, cid):
    r, _ = resultados[cid]
    assert r["RESULTADOS!C9"] == "—" and r.get("py.retro") is None


@pytest.mark.parametrize("cid", [c for c, v in CASOS.items() if v[3] != "fechado" or c.startswith("A3N_")])
def test_composicao_resultados_fecha_com_vta(resultados, cid):
    r, _ = resultados[cid]
    if cid.startswith("A3N_"):
        assert _fechado(r) and r.get("py.composicao") is None
        return
    if r["MEMORIA_RESULTADOS!B26"] in (None, ""):
        pytest.skip("VTA não emitido")
    assert r["RESULTADOS!C23"] in (0, 0.0), (cid, r["RESULTADOS!C23"])


@pytest.mark.parametrize("cid", ["E6_AD_novo_fin", "E6_AD_novo_pc", "E6_AD_novo_itens"])
def test_e6_retroativo_reconhecido_nao_publicado(resultados, cid):
    r, _ = resultados[cid]
    # 12.36: em Itens a E6 é resolvida pela base econômica por item (BI4) — sem
    # retroativo reconhecido publicado; Financeiro/PCs continuam bloqueados.
    if cid.endswith("_itens"):
        assert r["MEMORIA_RESULTADOS!BF9"] == "OK" and r["MEMORIA_RESULTADOS!BI4"] is True
    else:
        assert r["MEMORIA_RESULTADOS!BF9"] == "BLOQUEADO"
    assert r["RESULTADOS!C9"] == "—"
    assert r["RESULTADOS!E9"] == "—"
    assert r.get("py.retro") is None


def test_a3n_divergencia_real_nao_libera_formalizacao(resultados):
    _assert_a3n(resultados, "A3N_posicao_itens_divergente")


@pytest.mark.parametrize("cid", ["A3N_posicao_itens_divergente_mais", "A3N_compensacao_entre_itens"])
def test_a3n_outras_contradicoes_nao_liberam_formalizacao(resultados, cid):
    _assert_a3n(resultados, cid)


def _assert_a3n(resultados, cid):
    r, _ = resultados[cid]
    assert "py.erro" not in r, r.get("py.erro")
    assert r["MEMORIA_RESULTADOS!BB2"] == 0
    assert r["MEMORIA_RESULTADOS!BF11"] == "BLOQUEADO"
    assert r["MEMORIA_RESULTADOS!BF5"] == "BLOQUEADO"
    assert _fechado(r)
    assert all(r["MEMORIA_RESULTADOS!"+a] in (None,"") for a in ("B35","C35","D35"))
    # 12.37: nem a aba executiva apresenta saldo de fonte contraditória.
    assert r["RESULTADOS!F9"] == "—", r["RESULTADOS!F9"]
    assert r.get("py.a3n") is True and r.get("py.bloq") is True
    assert r.get("py.saldo") is None and r.get("py.composicao") is None
    assert isinstance(r["MEMORIA_RESULTADOS!D33"], (int,float))
    assert isinstance(r["MEMORIA_RESULTADOS!AL11"], (int,float))
    if cid == "A3N_compensacao_entre_itens":
        assert r["MEMORIA_RESULTADOS!BA2"] == -5
        assert r["MEMORIA_RESULTADOS!BA3"] == 5


@pytest.mark.parametrize("cid", ["A3N_posicao_itens_divergente", "A3N_posicao_itens_divergente_mais",
                                 "A3N_compensacao_entre_itens", "E7N_AD_acr_itens_qtd_contraditoria"])
def test_a3n_saldo_executivo_f9_nao_publicado(resultados, cid):
    """12.37: com A3N (inclusive combinada com E7) o saldo canônico está bloqueado; F9 não
    pode apresentar o saldo de uma das fontes contraditórias."""
    r, _ = resultados[cid]
    assert r["MEMORIA_RESULTADOS!BF11"] == "BLOQUEADO"
    assert r["MEMORIA_RESULTADOS!D35"] in (None, "")
    assert not isinstance(r["RESULTADOS!F9"], (int, float)), r["RESULTADOS!F9"]
    assert r.get("py.saldo") is None


@pytest.mark.parametrize("cid", ["E3_S3_pc", "E4_S2_itens", "E6_AD_novo_pc"])
def test_saldo_legitimo_com_vta_indisponivel_segue_em_f9(resultados, cid):
    """Contraprova: VTA fechado por trava que não contradiz o saldo — F9 = D35 continua."""
    r, _ = resultados[cid]
    assert r["MEMORIA_RESULTADOS!BF11"] == "OK" and r["MEMORIA_RESULTADOS!B26"] in (None, "")
    assert isinstance(r["RESULTADOS!F9"], (int, float))
    assert abs(r["RESULTADOS!F9"] - r["MEMORIA_RESULTADOS!D35"]) <= 0.005


@pytest.mark.parametrize("cid", ["S1_itens","A3_sem_posicao","A3_duplo","A3_zero"])
def test_a3_fontes_validas_convergem_sem_bloqueio_a3n(resultados, cid):
    from oraculo import q2
    r,w = resultados[cid]
    derivado = cid == "A3_sem_posicao"
    k = w.ciclo_adquirido_na_data(w.corte, limite=w.ciclo_da_data(w.corte))
    # 12.26: com a regra "Sem arredondar", as duas fontes usam o mesmo preço.
    esperado = sum((q2(w.saldo_qtd_corte(i) * D(str(w.vu0[i])) * w.fator_item(i, k)) for i in w.vu0), D(0))
    assert r["MEMORIA_RESULTADOS!BB2"] == (0 if derivado else 1)
    assert r["MEMORIA_RESULTADOS!BF11"] == "OK" and not r.get("py.a3n")
    assert _igual(r["MEMORIA_RESULTADOS!D35"],esperado)
    assert _igual(r.get("py.saldo"),esperado)
    assert r.get("py.fonte_saldo") == ("consumo_declarado" if derivado else "posicao_medida")
    composicao = r.get("py.composicao")
    if cid in PRELIMINARES:
        assert composicao is None, (cid, composicao)
        composicao = r.get("py.composicao_preliminar")
    assert _igual(composicao,D(str(_vta_py(r, cid))))



@pytest.mark.parametrize("pago,esperado", [(1092,"ATUAL"),(100,"BLOQUEADO"),(1000,"BLOQUEADO")])
def test_c4_com_reajustes_formalizados_base_pagamento(tmp_path,pago,esperado):
    # Caso nativo previamente homologado: C1/C2 já concedidos; o pago
    # incorpora ambos. O VTA correto é 11.466, não um bloqueio.
    from harness import recalcular
    from tests.test_vta_referencia_financeiro_segura import _executar_financeiro_ref_e_c4_isolado
    _executar_financeiro_ref_e_c4_isolado(tmp_path,pago,esperado,lambda caminho: recalcular([caminho]))


# ------------------------------------------------- 12.36 — propriedades e metamórficos
# Esperados calculados somente a partir do mundo do oráculo (Decimal); nenhuma
# função do Cl8us participa do esperado.
def _ingenuo(w, k):
    """Mesmo mundo com o efeito de Ck antecipado para o início da janela: é o
    valor que o sistema emitiria se reajustasse o consumo anterior ao efeito."""
    import copy
    from oraculo import Ciclo
    v = copy.deepcopy(w)
    v.ciclos = [Ciclo(c.k, c.pct, c.inicio, c.inicio if c.k == k and c.efeito else c.efeito)
                for c in v.ciclos]
    return v


@pytest.mark.parametrize("cid", [c for c in CASOS if c.startswith("E3R_")])
def test_e3_resolvida_nao_reajusta_antes_do_efeito(resultados, cid):
    from oraculo import vta_hibrido_ciclo_vigente_fisico, q2
    r, w = resultados[cid]
    k = w.ciclo_da_data(w.corte)
    assert r["MEMORIA_RESULTADOS!BF3"] == "OK" and r["MEMORIA_RESULTADOS!BI2"] is True
    antes = {i: D(str(_antes_do_efeito(w, i, k))) for i in w.vu0}
    # Diferença exata para o VTA ingênuo = Σ q_antes × (VU_k − VU_anterior adquirido).
    c = next(x for x in w.ciclos if x.k == k)
    delta = sum((q2(antes[i] * w.vu(i, k)) - q2(antes[i] * w.vu_na_data(i, c.inicio))) for i in w.vu0)
    ingenuo = vta_hibrido_ciclo_vigente_fisico(_ingenuo(w, k))
    emitido = D(str(r["MEMORIA_RESULTADOS!B26"]))
    assert abs((ingenuo - emitido) - delta) <= C, (cid, ingenuo, emitido, delta)
    assert delta != 0 or all(q == 0 for q in antes.values())


def test_e3_posicao_e_abertura_convergem(resultados):
    """Metamórfico: duas fontes do ciclo vigente (posição × abertura) dão o mesmo VTA."""
    a, _ = resultados["E3R_S3_pc_posicao"]
    b, _ = resultados["E3R_S3_pc_abertura"]
    assert a["MEMORIA_RESULTADOS!B26"] == b["MEMORIA_RESULTADOS!B26"]
    # O valor é o mesmo; a prova não: sem posição no corte, a abertura só dá valor preliminar.
    assert a["py.vta"] == _vta_py(b, "E3R_S3_pc_abertura")


@pytest.mark.parametrize("cid", [c for c in CASOS if c.startswith("E3R_")])
def test_e3_saldo_documental_converge(resultados, cid):
    """O saldo publicado (Python/documentos) é o D35 do Excel; na abertura,
    o oráculo o recompõe do mundo: Σ VU_k·(A − q) + q·VU_anterior por item, com A =
    abertura mais os movimentos contratuais até o corte (QTD_REM_AJUSTADA_Ck). Aditivo
    posterior à abertura não altera a execução anterior: entra inteiro no saldo."""
    from oraculo import q2
    r, w = resultados[cid]
    assert _igual(r.get("py.saldo"), D(str(r["MEMORIA_RESULTADOS!D35"])))
    assert _igual(D(str(_vta_py(r, cid))) - D(str(r["py.saldo"])),
                  D(str(r["MEMORIA_RESULTADOS!B26"])) - D(str(r["MEMORIA_RESULTADOS!D35"])))
    if r["MEMORIA_RESULTADOS!T49"] == 1:
        return
    k = w.ciclo_da_data(w.corte)
    c = next(x for x in w.ciclos if x.k == k)
    esperado = D(0)
    for i in w.vu0:
        a = w.contratado_ate(i, w.corte) - w.consumido_antes(i, c.inicio)
        q = D(str(_antes_do_efeito(w, i, k)))
        esperado += q2(w.vu(i, k) * (a - q)) + q2(q * w.vu_na_data(i, c.inicio))
    assert _igual(r["MEMORIA_RESULTADOS!D35"], esperado), (cid, r["MEMORIA_RESULTADOS!D35"], esperado)


@pytest.mark.parametrize("cid", [c for c in CASOS if c.startswith("E4R_")])
def test_e4_resolvida_aplica_fator_anterior_antes_do_efeito(resultados, cid):
    from oraculo import vta_itens_saldo_derivado
    r, w = resultados[cid]
    assert r["MEMORIA_RESULTADOS!BF4"] == "OK" and r["MEMORIA_RESULTADOS!BI3"] is True
    riscos = [c.k for c in w.ciclos if c.efeito and c.efeito > c.inicio]
    ingenuo = w
    for k in riscos:
        ingenuo = _ingenuo(ingenuo, k)
    if any(_antes_do_efeito(w, i, k) for i in w.vu0 for k in riscos):
        assert not _igual(r["MEMORIA_RESULTADOS!B26"], vta_itens_saldo_derivado(ingenuo))


@pytest.mark.parametrize("cid", ["E7_AD_acr_itens_qtd_original", "E7_AD_sup_itens_qtd_original",
                                 "E6R_AD_novo_itens_qtd_original", "AD_novo_c0_itens_qtd_original"])
def test_e7_reconstrucao_conserva_quantidades(resultados, cid):
    """Contratado vigente − consumido = saldo do mundo, item a item, sem dupla contagem."""
    from oraculo import q2
    r, w = resultados[cid]
    assert r["MEMORIA_RESULTADOS!BI5"] >= 1 and r["MEMORIA_RESULTADOS!BF10"] == "OK"
    assert "RECONSTRUIDO" in (r["MEMORIA_RESULTADOS!BG2"], r["MEMORIA_RESULTADOS!BG3"])
    base = sum((q2(w.saldo_qtd_corte(i) * D(str(w.vu0[i]))) for i in w.vu0), D(0))
    assert _igual(r["MEMORIA_RESULTADOS!C33"], base), (cid, r["MEMORIA_RESULTADOS!C33"], base)
    assert r["MEMORIA_RESULTADOS!BA2"] in (0, 0.0)


@pytest.mark.parametrize("cid", ["E3R_S8_pc_zero", "E4R_S8_itens_zero", "S8_zero_parcial_fin"])
def test_saldo_zero_com_efeito_parcial_nao_e_ausencia(resultados, cid):
    r, w = resultados[cid]
    assert w.saldo_corte() == 0
    assert r["MEMORIA_RESULTADOS!BF2"] == "OK" and r["MEMORIA_RESULTADOS!BF5"] == "OK"
    assert _igual(r["MEMORIA_RESULTADOS!D35"], D(0))


@pytest.mark.parametrize("cid", ["F1_AD_acr_fin", "F1_AD_sup_fin", "F1_AD_novo_c0_fin"])
def test_f1_financeiro_aditivos_composicao_oficial(resultados, cid):
    r, w = resultados[cid]
    assert r["MEMORIA_RESULTADOS!T49"] == 1 and r["RESULTADOS!C23"] in (0, 0.0)
    assert _igual(r["MEMORIA_RESULTADOS!D35"], w.saldo_corte())


# ------------------------------------------- 12.36 — QTD_REM_OFICIAL com vários itens
@pytest.mark.parametrize("cid", [c for c, v in CASOS.items() if v[1] == ITENS and v[3] != "fechado"])
def test_qtd_remanescente_oficial_soma_todos_os_itens(resultados, cid):
    """B35 (Itens) = Σ saldo físico do mundo, item a item; reconciliação sem falso bloqueio.

    A 12.35 somava só o primeiro item (N(intervalo) em SUMPRODUCT) e bloqueava a
    formalização de todo Itens com mais de um item (QTD_REM_OFICIAL divergente).
    """
    r, w = resultados[cid]
    esperado = sum((w.saldo_qtd_corte(i) for i in w.vu0), D(0))  # A3_duplo: I2 já duplicado no mundo
    assert _igual(r["MEMORIA_RESULTADOS!B35"], esperado), (cid, r["MEMORIA_RESULTADOS!B35"], esperado)
    assert r.get("py.status") != "DIVERGENCIA_RELEVANTE", (cid, r.get("py.status"))


# ------------------------------------------- 12.36 — selo do VTA e fluxo oficial de upload
@pytest.mark.parametrize("cid", list(CASOS))
def test_selo_do_vta_coerente_com_a_emissao(resultados, cid):
    """Selo E26 nunca é erro; VTA emitido ⇔ selo de cálculo reconhecido (Excel e Python).

    Defeito anterior corrigido na 12.36: com W51 = "" (PCs sem posição atual), o AND do
    selo avaliava ROUND("") e E26 virava #VALUE!, rebaixando a prévia um VTA calculado
    (V2_pc_so_abertura, E3R_S3_pc_abertura). Toda Coleta 12.17 preenchida também passa
    pelo fluxo oficial de upload sem erro (py.erro), inclusive nos casos fechados.
    """
    from _sumario_executivo import _selo_vta_validado
    r, _ = resultados[cid]
    assert "py.erro" not in r, (cid, r.get("py.erro"))
    selo = r["MEMORIA_RESULTADOS!E26"]
    assert isinstance(selo, str) and selo and not selo.startswith("#"), (cid, selo)
    emitido = r["MEMORIA_RESULTADOS!B26"] not in (None, "")
    assert _selo_vta_validado({"vta": selo}) == emitido, (cid, selo, r["MEMORIA_RESULTADOS!B26"])
    assert r.get("py.selo") == selo, (cid, r.get("py.selo"), selo)
    h8 = r["RESULTADOS_DETALHE!H8"]
    pendente = r["MEMORIA_RESULTADOS!BQ16"] in ("PENDENTE", "BLOQUEADO")
    if emitido and pendente:
        assert h8 == "PENDENTE DE CONFIRMAÇÃO", (cid, h8)
        assert r["py.bloq"] is True, cid
    else:
        assert (h8 == "VALIDADO") == emitido, (cid, h8)


# ------------------------------------------- 12.37 — fechamento: saldo comprovado pela R11
@pytest.mark.parametrize("cid", list(CASOS))
def test_r11_saldo_comprovado_somente_canonico_e_adequacao_sem_teto_sem_ele(resultados, cid):
    """Fechamento 12.37 (auditoria de RESULTADOS!F9). A R11 só dá o saldo por comprovado
    (Sumário/Despacho parciais e teto da Adequação) quando o Python reproduz o saldo
    canônico da Coleta (D35); sem saldo comprovado, a Adequação fica indisponível e sem
    teto. Antes da correção eram dados por comprovados: E6N_AD_novo_itens_sem_posicao
    (Python 10.729,34 = abertura x D35 8.830,96; oráculo no corte 8.576,30) e
    EPE_N_dois_pendentes_pc (PE: 41.017,34 antecipa C2; oráculo 39.258,00)."""
    from _capacidades_apuracao import ESTADOS_SUFICIENCIA_VALIDOS
    r, _ = resultados[cid]
    assert "py.erro" not in r, (cid, r.get("py.erro"))
    estado = r.get("py.saldo_r11")
    if estado in ESTADOS_SUFICIENCIA_VALIDOS:
        d35 = r["MEMORIA_RESULTADOS!D35"]
        assert isinstance(d35, (int, float)), (cid, d35)
        assert abs(d35 - r["py.saldo"]) <= 0.005, (cid, d35, r["py.saldo"])
    else:
        assert r.get("py.saldo_elegivel") is None, (cid, estado, r.get("py.saldo_elegivel"))
        assert r.get("py.adequacao_habilitada") is False, (cid, estado)
    if cid in ("E6N_AD_novo_itens_sem_posicao", "EPE_N_dois_pendentes_pc"):
        assert estado not in ESTADOS_SUFICIENCIA_VALIDOS, (cid, estado)
    if cid in ("E1_V3_pc", "E1_V3_fin", "EPE_N_dois_pendentes_pc", "EPE_N_dois_pendentes_fin"):
        assert not isinstance(r["RESULTADOS!F9"], (int, float)), cid
    if cid in ("PE_S9_itens", "E4_PE_S9_itens_sem_antes_c2"):
        # 1.454 un. x 25,47 x 1,06 x 1,045, sem arredondar o preço (regra informada); a duas casas, 41.017,34.
        assert r["RESULTADOS!F9"] == r["MEMORIA_RESULTADOS!D35"] == 41021.88, cid
    if cid.startswith("E3R_S3_pc_abertura") or cid in ("V2_pc_so_abertura", "PE_S9_pc_abertura"):
        # Prova independente pela quantidade física, sem ler o saldo do motor.
        from oraculo import q2
        mundo = resultados[cid][1]
        esperado = sum(q2(mundo.saldo_qtd_corte(i) * D(str(v))) for i, v in mundo.vu0.items())
        assert r["py.saldo_elegivel"] == float(esperado), (cid, r["py.saldo_elegivel"], esperado)
    if cid == "PE_S9_pc_abertura":
        # Abertura em 01/01/2026, 1532 unidades ao VU vigente de 28,21.
        # O oráculo no corte tem 1454 unidades (78 já consumidas).
        w = resultados[cid][1]
        inicio = w.ciclos[-1].inicio
        esperado = sum((w.contratado_ate(i, w.corte) - w.consumido_antes(i, inicio))
                       * w.vu_na_data(i, w.corte) for i in w.vu0)
        assert r["RESULTADOS!F9"] == r["MEMORIA_RESULTADOS!D35"] == float(esperado)
        assert w.saldo_corte() == D("41017.34")


# --------------------------------- 12.37 — fechamento: data do rótulo do saldo (F8)
_ROTULOS_SALDO = {
    # cid: (rótulo esperado, data esperada pelo oráculo: "corte" | "inicio" | None)
    "A3_sem_posicao": ("Saldo estimado", "corte"),                  # antes: abertura 01/01/2027
    # 12.43 (RP-10): I2 tem quantidade atual, mas falta a data da posição. Posição pela
    # metade não é base para saldo; antes saía 8.576,30 com o Python em "não comprovado".
    "E6N_AD_novo_itens_sem_posicao": ("Saldo indisponível", None),
    "E4_S2_itens": ("Saldo estimado", "corte"),                     # Itens com posição no corte
    "E6_AD_novo_sem_execucao_posterior_fin": ("Saldo estimado", "corte"),  # posição; antes 01/12
    "S1_fin": ("Saldo físico", "corte"),
    "S1_pc": ("Saldo físico", "corte"),
    "PE_S9_itens": ("Saldo no corte", "corte"),
    "PE_S9_pc_abertura": ("Saldo na abertura", "inicio"),
    "V2_pc_so_abertura": ("Saldo estimado", None),   # PCs sem posição: cobertura dos PCs (B35)
    "E1_V3_pc": ("Sem abertura ou posição", None),
    "EPE_N_dois_pendentes_pc": ("Preço indeterminado", None),
}


@pytest.mark.parametrize("cid", list(_ROTULOS_SALDO))
def test_rotulo_do_saldo_datado_pelo_horizonte_do_valor(resultados, cid):
    """Fechamento 12.37. A data de RESULTADOS!F8 é o horizonte do valor de F9, não a data
    da posição de referência: em Itens sem posição, F9 (abertura menos o consumo declarado
    do ciclo) é o saldo no corte e era datado pela abertura do ciclo (01/01/2027).
    Valores monetários não mudam: F9 é conferido com o oráculo nos casos derivados."""
    from openpyxl import load_workbook
    from harness import RUNS

    r, w = resultados[cid]
    wb = load_workbook(RUNS / f"gate_{cid}.xlsx", data_only=True, read_only=True)
    try:
        f8 = wb["RESULTADOS"]["F8"].value
        det_b35 = wb["RESULTADOS_DETALHE"]["B35"].value
    finally:
        wb.close()
    titulo, base = _ROTULOS_SALDO[cid]
    datas = {"corte": w.corte, "inicio": w.ciclos[-1].inicio}
    if base is not None:
        assert f8 == f"{titulo} {datas[base].strftime('%d/%m/%Y')}", (cid, f8)
    elif titulo == "Saldo estimado":
        # PCs sem posição: execução filtrada até B35 (cobertura dos PCs informados).
        assert f8 == f"{titulo} {det_b35.strftime('%d/%m/%Y')}", (cid, f8, det_b35)
    else:
        assert f8 == titulo, (cid, f8)
    if cid == "E6N_AD_novo_itens_sem_posicao":
        assert not isinstance(r["RESULTADOS!F9"], (int, float)), r["RESULTADOS!F9"]
    if cid == "A3_sem_posicao":
        assert det_b35.date() == w.ciclos[-1].inicio < w.corte, (cid, det_b35)  # B35 intacta
        from oraculo import q2
        k = w.ciclo_adquirido_na_data(w.corte, limite=w.ciclo_da_data(w.corte))
        esperado = sum(q2(w.saldo_qtd_corte(i) * D(str(w.vu0[i])) * w.fator_item(i, k)) for i in w.vu0)
        assert _igual(r["RESULTADOS!F9"], esperado), (cid, r["RESULTADOS!F9"], esperado)
