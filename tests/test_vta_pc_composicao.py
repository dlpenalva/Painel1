"""Testes da composicao automatica do VTA pelo metodo Pedidos de Compra (PC).

Fixture sintetico reproduzindo apenas os dados indispensaveis do caso golden
CLEMAR (o arquivo real do usuario nunca e commitado). Golden aprovado:

    C0 executado (movimentacao fisica x VU_C0) = 1.687.868,00
    C1 executado por PC                        =   111.286,55
    C2 executado atualizado por PC             =   308.057,35
    C3 executado atualizado por PC             =   155.516,79
    C4 remanescente atualizado (item a item)   =   854.564,71
    VTA                                        = 3.117.293,40
"""
from __future__ import annotations

import _motor_composicao_vta as C

# (ITEM, VU_C0, VU_C4, QTD_REM_AJUSTADA_C0, _C1, _C4) — dados indispensaveis.
_ITENS = [
    (1, 15022, 17408.84, 95, 0, 0),
    (2, 2600, 3013.11, 95, 95, 45),
    (3, 6400, 7416.89, 95, 95, 54),
    (4, 2548, 2952.85, 18, 11, 0),
    (5, 2314, 2681.67, 8, 5, 0),
    (6, 4800, 5562.67, 40, 24, 10),
    (7, 2600, 3013.11, 16, 6, 0),
    (8, 3600, 4172, 108, 71, 63),
]

# itens_PC ja itemizados: usamos a soma de VALOR_ATUALIZADO por ciclo (regra
# itens_PC homologada). Uma linha sintetica por ciclo reproduz o golden.
_PC_POR_CICLO = {"C1": 111286.55, "C2": 308057.35, "C3": 155516.79}

GOLDEN = {
    "C0": 1687868.00,
    "C1": 111286.55,
    "C2": 308057.35,
    "C3": 155516.79,
    "C4_REM": 854564.71,
    "VTA": 3117293.40,
}


def _leitura(modo="pc", vigente="C4", pcs=None, posc=True, hist=True):
    posicao = [{
        "ITEM": it, "VU_ORIGINAL": vu0,
        "QTD_REM_AJUSTADA_C0": q0, "QTD_REM_AJUSTADA_C1": q1,
        "QTD_REM_AJUSTADA_C2": 0, "QTD_REM_AJUSTADA_C3": 0,
        "QTD_REM_AJUSTADA_C4": q4,
    } for (it, vu0, vu4, q0, q1, q4) in _ITENS]
    historico = [{
        "item": it,
        "vu_ciclos": {"VU_C0": vu0, "VU_C1": vu0, "VU_C2": vu0,
                      "VU_C3": vu0, "VU_C4": vu4},
    } for (it, vu0, vu4, q0, q1, q4) in _ITENS]
    itens_pc = []
    fonte = pcs if pcs is not None else _PC_POR_CICLO
    for ciclo, valor in fonte.items():
        itens_pc.append({
            "ciclo": ciclo, "valor_pc": valor, "valor_atualizado": valor,
            "entra_no_calculo": "Sim",
        })
    return {
        "controle": {"modo": modo, "ciclo_vigente": vigente},
        "parametros_v10": {"por_ciclo": {}},
        "posicao_contratual": {"itens": posicao if posc else []},
        "historico_vu": {"itens": historico if hist else []},
        "itens_pc_v10": {"itens": itens_pc},
    }


def _por_ciclo(comp):
    d = {l["ciclo"]: l["valor_atualizado"] for l in comp["execucao_por_ciclo"]}
    d["C4_REM"] = comp["saldo_remanescente"]["valor_atualizado"]
    return d


# ---- F. VTA-PC CLEMAR: R$ 3.117.293,40 -------------------------------------
def test_f_vta_pc_golden():
    comp = C.montar_composicao_vta(_leitura())
    assert comp["disponivel"] is True
    assert comp["metodo"] == "pc"
    assert comp["vta_composicao"] == GOLDEN["VTA"]


# ---- G. remanescente CLEMAR: R$ 854.564,71 ---------------------------------
def test_g_remanescente_golden():
    comp = C.montar_composicao_vta(_leitura())
    assert _por_ciclo(comp)["C4_REM"] == GOLDEN["C4_REM"]


# ---- H. C0 CLEMAR: R$ 1.687.868,00 -----------------------------------------
def test_h_c0_golden():
    comp = C.montar_composicao_vta(_leitura())
    assert _por_ciclo(comp)["C0"] == GOLDEN["C0"]


# ---- I/J/K. C1 / C2 / C3 ----------------------------------------------------
def test_ijk_ciclos_pc_golden():
    pc = _por_ciclo(C.montar_composicao_vta(_leitura()))
    assert pc["C1"] == GOLDEN["C1"]
    assert pc["C2"] == GOLDEN["C2"]
    assert pc["C3"] == GOLDEN["C3"]


# ---- L. PC nao cria quantidade fisica --------------------------------------
def test_l_pc_nao_cria_quantidade_fisica():
    """Um PC extra nao muda o remanescente: quantidade vem da posicao fisica."""
    base = C.montar_composicao_vta(_leitura())
    com_pc = _PC_POR_CICLO | {"C3": _PC_POR_CICLO["C3"] + 50000.0}
    alt = C.montar_composicao_vta(_leitura(pcs=com_pc))
    assert (_por_ciclo(alt)["C4_REM"]
            == _por_ciclo(base)["C4_REM"] == GOLDEN["C4_REM"])


# ---- M. PC posterior ao corte nao gera dupla contagem ----------------------
def test_m_pc_posterior_sem_dupla_contagem():
    """PC no ciclo vigente (C4) ou posterior nao entra na execucao do VTA."""
    com_posterior = _PC_POR_CICLO | {"C4": 999999.0}
    comp = C.montar_composicao_vta(_leitura(pcs=com_posterior))
    assert comp["vta_composicao"] == GOLDEN["VTA"]  # inalterado
    assert "C4" not in {l["ciclo"] for l in comp["execucao_por_ciclo"]}
    assert any("mesmo corte temporal" in a for a in comp["alertas"])


# ---- Fallback: base insuficiente -> CALCULO MANUAL REQUERIDO ---------------
def test_fallback_calculo_manual_requerido():
    comp = C.montar_composicao_vta(_leitura(posc=False))
    assert comp["disponivel"] is False
    assert "CALCULO MANUAL REQUERIDO" in comp["motivo"]
    assert comp["vta_composicao"] is None


# ---- 4.5. Outros metodos nao usam a composicao PC dedicada -----------------
def test_outros_metodos_nao_disparam_pc():
    comp = C.montar_composicao_vta(_leitura(modo="principal"))
    # Caminho legado por reconciliacao (sem reconciliacao no fixture => vazio),
    # nunca marca metodo == 'pc'.
    assert comp.get("metodo") != "pc"


def _wb_prova_pc():
    from datetime import date
    from openpyxl import Workbook
    w=Workbook()
    w.active.title="CONTROLE"
    for nome in ("MEMORIA_RESULTADOS","CICLO_EM_EXECUCAO","parametros","aditivos"):
        w.create_sheet(nome)
    c=w["CONTROLE"]
    c["B16"],c["B2"],c["B3"]="12.14","C4",date(2026,12,31)
    m=w["MEMORIA_RESULTADOS"]
    m["B4"],m["T26"],m["W49"]="PCs",0,1
    w["parametros"]["I6"]=date(2026,8,1)
    a=w["CICLO_EM_EXECUCAO"]
    a["C3"],a["D5"]="C4",date(2026,12,31)
    for cel,v in (("A13","1"),("F13",100),("G13",0),("P13","C4"),("Q13",date(2026,8,1))):
        a[cel]=v
    return w


def test_prova_pc_rejeita_referencia_incompativel_e_aceita_saldo_zero():
    from datetime import date
    from _pc_posicao_1214 import ler_prova_posicao_pc
    w=_wb_prova_pc()
    assert ler_prova_posicao_pc(w)["atual"]
    w["CICLO_EM_EXECUCAO"]["Q13"]=date(2026,7,1)
    assert not ler_prova_posicao_pc(w)["atual"]
    w["CICLO_EM_EXECUCAO"]["Q13"]=date(2026,8,1)
    w["CICLO_EM_EXECUCAO"]["F13"]=None
    assert not ler_prova_posicao_pc(w)["atual"]
    w["CONTROLE"]["B16"]="12.13"
    assert ler_prova_posicao_pc(w) is None


def test_motor_pc_posicao_atual_prioritaria_e_zero_explicito():
    leitura=_leitura()
    leitura["prova_posicao_pc_1214"]={"abertura_completa":True,"atual":True}
    leitura["ciclo_em_execucao"]={"disponivel":True,"valido":True,"completo":True,
                                 "total_valor_consumido":GOLDEN["C4_REM"],
                                 "total_valor_remanescente":0}
    comp=C.montar_composicao_vta(leitura)
    assert comp["vta_composicao"]==GOLDEN["VTA"]
    assert comp["saldo_remanescente"]["valor_atualizado"]==0
    assert comp["saldo_remanescente"]["fonte"]=="posicao_fisica"
    leitura["prova_posicao_pc_1214"]["atual"]=False
    comp=C.montar_composicao_vta(leitura)
    assert comp["vta_composicao"]==GOLDEN["VTA"]
    assert comp["saldo_remanescente"]["fonte"]=="remanescente"


def test_coleta_1214_instala_prioridade_pc_sem_alterar_template():
    from io import BytesIO
    from openpyxl import load_workbook
    from _coleta_oficial import obter_coleta_oficial_bytes,TEMPLATE_COLETA_OFICIAL
    wb=load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    m=wb["MEMORIA_RESULTADOS"]
    assert "CICLO_EM_EXECUCAO!$Q$13:$Q$211" in m["T49"].value
    assert "SUM(CICLO_EM_EXECUCAO!$F$13:$F$211)" in m["T50"].value
    legado=load_workbook(TEMPLATE_COLETA_OFICIAL)
    assert "CICLO_EM_EXECUCAO!$Q$13:$Q$211" not in legado["MEMORIA_RESULTADOS"]["T49"].value
    wb.close()
    legado.close()


def test_pc_temporal_mantem_historico_sem_duplicar_execucao():
    leitura=_leitura(pcs=_PC_POR_CICLO | {"C4":999999.0})
    leitura["saldo_temporal_comum"]={"ativo":True,"metodo":"pc","disponivel":True,"pc_aplicavel":True,
        "execucao_fisica_atualizada":1000,"saldo":GOLDEN["C4_REM"]-1000,"data_saldo":"2026-12-07"}
    comp=C.montar_composicao_vta(leitura)
    assert comp["disponivel"] and comp["vta_composicao"]==GOLDEN["VTA"]
    assert comp["saldo_remanescente"]["valor_atualizado"]==GOLDEN["C4_REM"]-1000
    leitura["saldo_temporal_comum"]["pc_aplicavel"]=False
    assert not C.montar_composicao_vta(leitura)["disponivel"]


def test_pc_1218_item_novo_exige_prova_e_preserva_composicao():
    from datetime import date
    from _pc_posicao_1214 import ler_prova_posicao_pc, formula_prova_pc

    wb = _wb_prova_pc()
    wb["CONTROLE"]["B16"] = "12.18"
    rem = wb.create_sheet("itens_Remanesc")
    rem["A2"], rem["A3"] = "1", "2"
    pos = wb.create_sheet("posicao_contratual")
    pos["A3"], pos["Y3"], pos["AA3"] = "2", 4, date(2026, 9, 1)
    pos["AK3"], pos["AF3"] = 0, 200
    ce = wb["CICLO_EM_EXECUCAO"]
    ce["K13"], ce["K14"] = "OK", "OK"
    ce["A14"], ce["B14"], ce["I14"] = "2", 0, 200
    ce["F14"], ce["G14"] = 0, 4000
    ce["P14"], ce["Q14"] = "C3", date(2025, 8, 1)
    wb["aditivos"]["A2"], wb["aditivos"]["B2"] = "2", pos["AA3"].value
    assert "$BD$6=" in formula_prova_pc()
    prova = ler_prova_posicao_pc(wb)
    assert prova["atual"] and prova["linhas_nascidas_apos_foto"] == [14]
    from _ciclo_em_execucao import validar_posicao_ciclo_lida
    item = dict(item="2", origem_linha=14, remanescente_inicio=0,
                alteracoes_liquidas_periodo=200, remanescente_atual=200,
                ciclo_referencia="C3", data_referencia=ce["Q14"].value,
                quantidade_consumida=0, vu_atualizado=20, check_fisico=0)
    dados = dict(ciclo="C4", data_inicio=date(2026, 1, 1), data_fim=date(2026, 12, 31),
                 data_posicao=ce["D5"].value, itens=[item])
    assert not validar_posicao_ciclo_lida(**dados)["valido"]
    linhas = frozenset(prova["linhas_nascidas_apos_foto"])
    validacao = validar_posicao_ciclo_lida(**dados, nascimentos_pc=linhas)
    assert validacao["valido"] and validacao["total_valor_remanescente"] == 4000
    assert validacao["total_valor_consumido"] == 0
    item["remanescente_atual"] = 201
    assert not validar_posicao_ciclo_lida(**dados, nascimentos_pc=linhas)["valido"]
    for ws, key, invalido in ((ce, "I14", 199), (pos, "AK3", None),
                              (ce, "G14", None), (ce, "K14", "ERRO"),
                              (wb["CONTROLE"], "B16", "12.17"),
                              (ce, "D5", date(2026, 8, 31))):
        original = ws[key].value
        ws[key] = invalido
        assert not ler_prova_posicao_pc(wb)["atual"], key
        ws[key] = original


def test_pc_aditivo_apos_foto_nao_e_execucao():
    leitura = _leitura(pcs={"C3": 3714.24})
    leitura["posicao_contratual"]["itens"] = [
        {"ITEM": 1, "VU_ORIGINAL": 10.33, "QTD_REM_ABERTURA_C4": 664},
        {"ITEM": 2, "VU_ORIGINAL": 20, "QTD_REM_ABERTURA_C4": 0,
         "ALTERACAO_POSTERIOR_ABERTURA_C4": 200, "QTD_REM_AJUSTADA_C4": 200},
    ]
    leitura["historico_vu"]["itens"] = [
        {"item": 1, "vu_ciclos": {"VU_C4": 11.56}},
        {"item": 2, "vu_ciclos": {"VU_C4": 20}},
    ]
    leitura["ciclo_em_execucao"] = dict(disponivel=True, valido=True, completo=True,
        total_valor_consumido=14*11.56, total_valor_remanescente=650*11.56+200*20)
    for atual, execucao, saldo in ((False, 3714.24, 11675.84), (True, 3876.08, 11514)):
        leitura["prova_posicao_pc_1214"] = dict(abertura_completa=True, atual=atual)
        comp = C.montar_composicao_vta(leitura)
        assert comp["total_execucao_atualizada"] == execucao
        assert comp["saldo_remanescente"]["valor_atualizado"] == saldo
        assert comp["vta_composicao"] == 15390.08
