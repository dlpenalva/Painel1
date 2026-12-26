"""Camada 12.36 — resoluções E3/E4/E6 (Itens)/E7: estrutura XLS e espelho Python.

Cenários numéricos completos (Excel nativo/LibreOffice × oráculo Decimal)
ficam em test_economia_independente_libreoffice.py. Aqui: a instalação não
altera o ramo homologado, é idempotente, e o espelho Python só reconhece uma
resolução quando entradas e cache do Excel concordam (fail-closed).
"""
from __future__ import annotations

from _precisao_literal_1243 import conferir
import io
from datetime import date

import pytest
from openpyxl import Workbook, load_workbook

import _travas_economicas_1233 as tv
import _travas_temporais_1236 as tt
from _coleta_oficial import obter_coleta_oficial_bytes


@pytest.fixture(scope="module")
def gerada():
    return load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))


# ------------------------------------------------------------ estrutura XLS
def test_camada_instalada_com_areas_ocultas_e_entradas(gerada):
    m, ir, it = gerada["MEMORIA_RESULTADOS"], gerada["itens_Remanesc"], gerada["itens_Consumidos"]
    assert m["BI1"].value == tt.MARCADOR
    for col in tt.COLUNAS_MEMORIA:
        assert m.column_dimensions[col].hidden
    assert "ANTES DO INÍCIO DO EFEITO" in ir["BP1"].value
    assert ir["BP2"].protection.locked is False
    for k, col in tt.COL_ANTES.items():
        assert it[f"{col}1"].value == f"QTD_CONS_C{k}_ANTES_DO_EFEITO"
        assert it[f"{col}2"].protection.locked is False
    dvs = {str(d.sqref): d for d in it.data_validations.dataValidation}
    assert {"AQ2:AQ200", "AT2:AT200"} <= set(dvs)
    # Orientação ao fiscal (Issue #218, E7): mensagem de entrada, sem restringir o valor.
    assert dvs["B2:B200"].prompt == tt.ORIENTACAO_QTD_VIGENTE and dvs["B2:B200"].type is None
    assert len(tt.ORIENTACAO_QTD_VIGENTE) <= 255


def test_ramo_homologado_preservado_quando_sem_prova(gerada):
    m, det, it = gerada["MEMORIA_RESULTADOS"], gerada["RESULTADOS_DETALHE"], gerada["itens_Consumidos"]
    assert m["T50"].value.startswith("=IF(AND($BI$2=TRUE,$T$49=1),ROUND(SUM($BJ$2:$BJ$200),2),")
    assert m["T23"].value == ("=IF(AND($BI$2=TRUE,$T$49<>1),ROUND(SUM($BK$2:$BK$200),2),"
                              "IF($T$49=1,$T$51,ROUND(SUM($Y$2:$Y$201),2)))")
    assert det["B36"].value.startswith("=IF(AND(MEMORIA_RESULTADOS!$BI$2=TRUE,")
    # Valor homologado do ciclo continua sendo o ramo final (sem E4/E6).
    from tests._camada_1244 import sem_preco_comprovado  # 12.44: ramo do preço comprovado (BQ)
    l2 = sem_preco_comprovado("L2", it["L2"].value)
    assert l2.endswith(',IF(OR(A2="",K2="",C2="",NOT(ISNUMBER($U$5))),"",ROUND(K2*C2*$U$5,2)))')
    # Fechamento 12.36 (tamanho do XML recalculado): a condição OR(E4 do ciclo, E6) é
    # avaliada uma vez por ciclo em BI16+k; BI19 > 0 se e somente se OR($BI$8,$BI$4).
    assert l2.startswith("=IF(MEMORIA_RESULTADOS!$BI$19>0,")
    assert m["BI19"].value.startswith("=IF(OR($BI$8=TRUE,$BI$4=TRUE),") and m["BI19"].value.endswith(",0)")


def test_travas_1233_so_cedem_com_a_prova_1236(gerada):
    m = gerada["MEMORIA_RESULTADOS"]
    assert '$BI$2<>TRUE),"BLOQUEADO"' in m["BF3"].value
    for k in range(1, 5):
        assert f"$BI${k + 5}<>TRUE)" in m["BF4"].value
    assert "$BI$4<>TRUE)" in m["BF9"].value
    assert m["BF10"].value.count("$BG$2:$BG$200") == 1  # E7 continua bloqueando ERRO
    conferir("MEMORIA_RESULTADOS", "BG2", m["BG2"].value, tt.formula_e7(2))
    assert '"RECONSTRUIDO","ERRO"' in m["BG2"].value


def test_consumidores_da_quantidade_contratada_usam_a_vigente(gerada):
    import re
    m, it = gerada["MEMORIA_RESULTADOS"], gerada["itens_Consumidos"]
    for ws in gerada.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("=") and re.search(r"itens_Consumidos!\$?B\$?\d", v):
                    assert ws.title == "MEMORIA_RESULTADOS" and c.column_letter in ("BG", "BN"), c.coordinate
    assert "MEMORIA_RESULTADOS!$BN2" in it["Q2"].value and "MEMORIA_RESULTADOS!$BN2" in it["V2"].value
    assert "$BN$2:$BN$200" in m["BA2"].value
    # QTD_REM_OFICIAL soma todos os itens (a forma 12.35 com N(intervalo) só lia o item 1).
    conferir("MEMORIA_RESULTADOS", "B33", m["B33"].value, tt.B33_1236)
    assert "N($BN" not in m["B33"].value
    assert m["BO2"].value == '=IF(itens_Consumidos!$A2="","",MAX(N($BN2)-N(itens_Consumidos!$O2),0))'
    assert m["BN2"].value.startswith('=IF(OR(itens_Consumidos!$A2="",itens_Consumidos!$B2=""),"",')


def test_instalacoes_idempotentes_e_area_reservada(gerada):
    antes = {c: gerada["MEMORIA_RESULTADOS"][c].value for c in ("T50", "T23", "BG2", "BI2")}
    h2 = gerada["itens_Consumidos"]["H2"].value
    tt.instalar_travas_temporais(gerada)
    tv.instalar_travas_economicas(gerada)  # não regride BG para a forma 12.33
    assert {c: gerada["MEMORIA_RESULTADOS"][c].value for c in antes} == antes
    assert gerada["itens_Consumidos"]["H2"].value == h2
    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    wb["MEMORIA_RESULTADOS"]["BI1"] = None
    wb["MEMORIA_RESULTADOS"]["BJ7"] = "ocupado"
    with pytest.raises(ValueError):
        tt.instalar_travas_temporais(wb)


def test_formato_homologado_divergente_nao_e_alterado():
    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    m = wb["MEMORIA_RESULTADOS"]
    for col in tt.COLUNAS_MEMORIA:
        for r in range(1, 201):
            m[f"{col}{r}"] = None
    m["B33"] = tt.B33_1235
    m["E26"] = m["E26"].value.replace(tt.SELO_W51_1236, tt.SELO_W51_1235)
    it = wb["itens_Consumidos"]
    for r in range(2, 201):
        m[f"BG{r}"] = tv._formula_e7(r)
        for k, col in tt.COL_VAL.items():  # volta ao formato homologado 12.35
            q = tt.COL_QTD[k]
            it[f"{col}{r}"] = (f'=IF(OR(A{r}="",{q}{r}="",C{r}="",NOT(ISNUMBER($U${k + 2}))),"",'
                               f'ROUND({q}{r}*C{r}*$U${k + 2},2))')
    wb["itens_Remanesc"]["BP1"] = None
    for col in tt.COL_ANTES.values():
        wb["itens_Consumidos"][f"{col}1"] = None
    wb["itens_Consumidos"]["H9"] = "=1"
    with pytest.raises(ValueError, match="H9"):
        tt.instalar_travas_temporais(wb)
    assert m["BI1"].value is None  # nada escrito antes da validação completa


# ------------------------------------------------------- espelho Python
def _pasta(metodo="PC (Pedidos de Compra)", ciclo="C3", corte=date(2026, 6, 30)):
    wb = Workbook()
    c = wb.active
    c.title = "CONTROLE"
    c["B1"], c["B2"], c["B3"], c["G17"] = metodo, ciclo, corte, "Reconstrução histórica"
    p = wb.create_sheet("parametros")
    for k in range(5):
        p.cell(2 + k, 1, "Sim" if k else "Nao")
        p.cell(2 + k, 3, date(2023 + k, 1, 1))
        p.cell(2 + k, 8, date(2023 + k, 1, 1) if k else None)
        p.cell(2 + k, 9, date(2023 + k, 1, 1))
    p["H5"] = date(2026, 3, 1)  # C3: efeito posterior à abertura
    m = wb.create_sheet("MEMORIA_RESULTADOS")
    m["BI1"] = tt.MARCADOR
    for cel in ("BI2", "BI4", "BI6", "BI7", "BI8", "BI9"):
        m[cel] = False
    m["T49"], m["W49"], m["AL2"], m["BB2"] = 1, 1, 0, 1
    ir = wb.create_sheet("itens_Remanesc")
    ir["A2"], ir["B2"], ir["C2"] = "I1", 2000, 25.47
    it = wb.create_sheet("itens_Consumidos")
    it["A2"], it["B2"], it["C2"] = "I1", 2000, 25.47
    for k, u in enumerate((1, 1.06, 1.1077, 1.14281409, None)):
        it.cell(k + 2, 21, u)
    cee = wb.create_sheet("CICLO_EM_EXECUCAO")
    cee["D5"] = corte
    cee["D13"], cee["E13"] = 78, 29.11
    h = wb.create_sheet("historico_VU")
    h["A2"], h["C2"], h["D2"], h["E2"], h["F2"] = "I1", 25.47, 27, 28.21, 29.11
    pos = wb.create_sheet("posicao_contratual")
    pos["A2"], pos["S2"] = "I1", 1532
    wb.create_sheet("aditivos")
    pc = wb.create_sheet("itens_PC")
    pc["B2"], pc["D2"] = date(2026, 1, 15), 331.11
    wb.create_sheet("RESULTADOS_DETALHE")
    return wb


def test_e3_resolvida_somente_com_excel_e_python_concordes():
    wb = _pasta()
    m = wb["MEMORIA_RESULTADOS"]
    wb["itens_Remanesc"]["BP2"] = 26
    m["BI2"], m["BI10"] = True, 2247.18  # (78-26) x 29,11 + 26 x 28,21
    r = tt.avaliar_resolucoes(wb)
    assert r["e3"]["resolvido"] and r["e3"]["execucao"] == 2247.18 and not r["divergencias"]
    assert not tv.auditar_travas(wb, resolucoes=r)["travas"]["E3"]
    # Excel resolveu, mas o total diverge do Python: fecha.
    m["BI10"] = 2270.58
    assert tt.avaliar_resolucoes(wb)["divergencias"]
    # Python não confirma (quantidade excede o consumo medido): fecha.
    m["BI10"] = 2247.18
    wb["itens_Remanesc"]["BP2"] = 79
    r = tt.avaliar_resolucoes(wb)
    assert not r["e3"]["resolvido"] and r["divergencias"]
    assert tv.auditar_travas(wb, resolucoes=r)["travas"]["T1236"]


def test_e3_zero_informado_contra_pc_anterior_ao_efeito_e_contradicao():
    wb = _pasta()
    wb["itens_Remanesc"]["BP2"] = 0
    r = tt.avaliar_resolucoes(wb)
    assert not r["e3"]["resolvido"] and "contraditórias" in r["e3"]["motivo"]
    wb["itens_PC"]["B2"] = date(2026, 3, 15)  # PC só depois do efeito: zero é admissível
    assert tt.avaliar_resolucoes(wb)["e3"]["resolvido"]


@pytest.mark.parametrize("ajuste,motivo", [
    (lambda wb: wb["parametros"].__setitem__("H5", date(2026, 7, 1)), "posterior ao corte"),
    (lambda wb: wb["parametros"].__setitem__("H4", date(2026, 2, 1)), "mais de um VU"),
    (lambda wb: wb["CONTROLE"].__setitem__("G29", "Sim"), "G29"),
    (lambda wb: wb["itens_Remanesc"].__setitem__("BP2", None), "não informado"),
])
def test_e3_sem_evidencia_suficiente_permanece_bloqueada(ajuste, motivo):
    wb = _pasta()
    wb["itens_Remanesc"]["BP2"] = 26
    ajuste(wb)
    r = tt.avaliar_resolucoes(wb)
    assert not r["e3"]["resolvido"] and motivo in r["e3"]["motivo"]


def _itens_com_aditivo(b_informado, bg_cache, valido=True):
    wb = _pasta(metodo="Itens Consumidos", ciclo="C4", corte=date(2027, 12, 31))
    wb["parametros"]["H5"] = date(2026, 1, 1)
    wb["itens_Remanesc"]["B2"] = 1000
    wb["itens_Consumidos"]["B2"] = b_informado
    ad = wb["aditivos"]
    ad["A2"], ad["B2"], ad["D2"], ad["E2"] = "I1", date(2026, 6, 15), "Acréscimo", 100
    ad["N2"], ad["J2"], ad["L2"], ad["O2"] = 100 if valido else 90, 10.33, 1033.0, "OK"
    wb["MEMORIA_RESULTADOS"]["BG2"] = bg_cache
    return wb


def test_e7_quantidade_original_reconstruida_com_prova_dupla():
    wb = _itens_com_aditivo(1000, "RECONSTRUIDO")
    r = tt.avaliar_resolucoes(wb)
    assert r["e7"]["reconstruidos"] == {"I1": 1100.0} and not r["divergencias"]
    assert not tv.auditar_travas(wb, resolucoes=r)["travas"]["E7"]
    itens = {"itens": [{"item": "I1", "qtd_contratada": 1000}]}
    tt.aplicar_qtd_vigente(itens, r)
    assert itens["itens"][0] == {"item": "I1", "qtd_contratada": 1100.0,
                                 "qtd_contratada_informada": 1000,
                                 "qtd_contratada_reconstruida_e7": True}


@pytest.mark.parametrize("b,bg,valido", [
    (1007, "ERRO", True),          # contraditória: nem original nem vigente
    (1000, "ERRO", False),         # aditivo inválido: não reconstrói
    (1200, "ERRO", True),          # contada em dobro
])
def test_e7_contradicao_ou_aditivo_invalido_continua_bloqueando(b, bg, valido):
    wb = _itens_com_aditivo(b, bg, valido)
    r = tt.avaliar_resolucoes(wb)
    assert not r["e7"]["reconstruidos"]
    assert tv.auditar_travas(wb, resolucoes=r)["travas"]["E7"]


def test_e7_excel_reconstruiu_e_python_nao_confirma_fecha():
    wb = _itens_com_aditivo(1000, "RECONSTRUIDO", valido=False)
    r = tt.avaliar_resolucoes(wb)
    assert r["divergencias"] and not r["e7"]["reconstruidos"]
    a = tv.auditar_travas(wb, resolucoes=r)
    assert a["bloqueado"] and a["travas"]["T1236"] and tt.MOTIVO_DIVERGENCIA in a["motivos"]


def test_sem_camada_1236_o_comportamento_e_o_homologado():
    wb = _itens_com_aditivo(1000, None)
    wb["MEMORIA_RESULTADOS"]["BI1"] = None
    r = tt.avaliar_resolucoes(wb)
    assert not r["instalado"] and not r["e7"]["reconstruidos"]
    assert tv.auditar_travas(wb, resolucoes=r)["travas"]["E7"]  # 12.33 inalterada


def test_e4_valores_do_ciclo_conferidos_contra_o_cache():
    wb = _pasta(metodo="Itens Consumidos", ciclo="C3")
    it, m = wb["itens_Consumidos"], wb["MEMORIA_RESULTADOS"]
    for k in (1, 2, 4):  # só C3 com efeito posterior ao início da janela
        wb["parametros"].cell(k + 2, 8, wb["parametros"].cell(k + 2, 3).value)
    it["K2"], it["AS2"] = 78, 26
    for col in ("AQ2", "AR2", "AT2"):
        it[col] = 0
    m["BI8"] = True
    # 52 x 25,47 x 1,14281409 + 26 x 25,47 x 1,1077 = 1513,59 + 733,54
    it["L2"] = 2247.13
    r = tt.avaliar_resolucoes(wb)
    assert r["e4"][3] and not r["divergencias"], r["divergencias"]
    it["L2"] = 2270.38  # fator integral: divergência
    assert tt.avaliar_resolucoes(wb)["divergencias"]


# ------------------------------------- invariância (percentuais, admissibilidade, VU, leiaute)
def _valores(wb):
    return {(ws.title, c.coordinate): c.value for ws in wb.worksheets
            for row in ws.iter_rows() for c in row if c.value is not None}


def _declarada(aba, coord):
    """Células que as camadas 12.36 podem escrever (ver docs/FINANCEIRO_ADITIVOS_TRAVAS_TEMPORAIS.md)."""
    from openpyxl.utils.cell import coordinate_from_string
    import _apresentacao_bloqueio_1236 as ab
    import _potencial_pc_cobertura_1236 as rp1
    if (aba, coord) in rp1.CELULAS_DECLARADAS | ab.CELULAS_DECLARADAS:  # RP-1 e VTA fechado
        return True
    col, lin = coordinate_from_string(coord)
    if aba == "MEMORIA_RESULTADOS":
        return (col in ("BH", *tt.COLUNAS_MEMORIA)
                or (col in ("BG", "AH", "BA") and 2 <= lin <= 200)
                or (col == "L" and 54 <= lin <= 252)
                # Efeito posterior ao corte (BI13): índice do VU em Y; D32 vazio; D33 por F(k-1).
                or (col == "Y" and 2 <= lin <= 201)
                or coord in ("BD7", "BF3", "BF4", "BF9", "T23", "T50", "B33", "E26", "D32", "D33"))
    if aba == "CICLO_EM_EXECUCAO":
        return col == "E" and 13 <= lin <= 211  # efeito posterior ao corte: VU vigente no corte
    if aba == "RESULTADOS_DETALHE":
        return coord == "B36"
    if aba == "itens_Remanesc":
        return col == tt.COL_E3
    if aba == "itens_Consumidos":
        return col in (*tt.COL_ANTES.values(), *tt.COL_VAL.values(), "D", "Q", "V") and lin <= 200
    return False


def test_camadas_1236_so_alteram_celulas_declaradas(monkeypatch):
    """Percentuais, admissibilidade, fatores, arredondamento do VU e leiaute: idênticos à 12.35."""
    import _financeiro_aditivos_1236 as fa
    import _potencial_pc_cobertura_1236 as rp1
    com = _valores(load_workbook(io.BytesIO(obter_coleta_oficial_bytes())))
    monkeypatch.setattr(fa, "instalar_financeiro_aditivos", lambda wb: None)
    monkeypatch.setattr(tt, "instalar_travas_temporais", lambda wb: None)
    monkeypatch.setattr(rp1, "instalar_cobertura_potencial_pc", lambda wb: None)
    import _apresentacao_bloqueio_1236 as ab
    monkeypatch.setattr(ab, "instalar_apresentacao_bloqueio", lambda wb: None)
    sem = _valores(load_workbook(io.BytesIO(obter_coleta_oficial_bytes())))
    alteradas = {k for k in sem.keys() | com.keys() if sem.get(k) != com.get(k)}
    assert alteradas, "camadas 12.36 não instaladas"
    fora = sorted(k for k in alteradas if not _declarada(*k))
    assert not fora, fora[:20]
    # RP-1 só apresenta (itens_PC!M19/S19 e textos da RESULTADOS) — nenhuma
    # outra célula dessas abas muda.
    for aba in ("parametros", "historico_VU", "CONTROLE", "aditivos", "financeiro", "itens_PC",
                "posicao_contratual", "CICLO_EM_EXECUCAO", "RESULTADOS"):
        assert not [k for k in alteradas if k[0] == aba
                    and k not in rp1.CELULAS_DECLARADAS | ab.CELULAS_DECLARADAS
                    # efeito posterior ao corte: só o VU da posição (E13:E211), envolvido
                    and not (aba == "CICLO_EM_EXECUCAO" and _declarada(*k))], aba
    for r in range(13, 212):
        k = ("CICLO_EM_EXECUCAO", f"E{r}")
        assert com[k] == f"=IF({tt._pe_cee_cond()},{tt._pe_vu_posicao(r)},{sem[k][1:]})", k
        # Contrato 29c1/29c2: a aba não lê a memória do VTA (condição local).
        assert "RESULTADOS!" not in com[k] and "VTA" not in com[k].upper(), k
    for r in range(2, 202):  # Y: só o índice do VU muda (C_k -> C_{k-1} sob BI13), duas vezes
        k = ("MEMORIA_RESULTADOS", f"Y{r}")
        antes, depois = tt._pe_y_indice(r)
        assert com[k] == sem[k].replace(antes, depois) and sem[k].count(antes) == 2, k
    # Nenhuma célula preexistente foi apagada (só substituída nas declaradas).
    assert not [k for k in sem.keys() - com.keys()]


def test_b33_com_forma_diferente_da_homologada_nao_e_reescrito():
    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    m = wb["MEMORIA_RESULTADOS"]
    for col in tt.COLUNAS_MEMORIA:
        for r in range(1, 201):
            m[f"{col}{r}"] = None
    wb["itens_Remanesc"]["BP1"] = None
    for col in tt.COL_ANTES.values():
        wb["itens_Consumidos"][f"{col}1"] = None
    m["B33"] = "=1"
    with pytest.raises(ValueError, match="B33"):
        tt.instalar_travas_temporais(wb)
    assert m["B33"].value == "=1" and m["BI1"].value is None


def test_selo_do_vta_tolera_w51_vazio_sem_tratar_ausencia_como_zero(gerada):
    """E26: só o argumento de ROUND ganha N(); ISNUMBER segue exigindo número em W51."""
    e26 = gerada["MEMORIA_RESULTADOS"]["E26"].value
    assert e26.count(tt.SELO_W51_1236) == 1
    assert "ROUND($W$51" not in e26 and tt.SELO_W51_1235 not in e26
    # O resto do selo é exatamente o 12.35 (nenhum outro ramo ou rótulo muda).
    assert e26.replace(tt.SELO_W51_1236, tt.SELO_W51_1235).count(tt.SELO_W51_1235) == 1
    assert "ISNUMBER($W$55),ROUND($W$55,2)=0" in e26  # W55 é sempre numérico (ROUND(SUM))


@pytest.mark.parametrize("selo", ["=1", '=IF(TRUE,"CALCULADO — CONFERIR","")',
                                  "=OR(AND(ISNUMBER($W$51),ROUND($W$51,2)=0),ROUND($W$51,2)=1)"])
def test_selo_com_forma_diferente_da_homologada_nao_e_reescrito(selo):
    wb = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    m = wb["MEMORIA_RESULTADOS"]
    for col in tt.COLUNAS_MEMORIA:
        for r in range(1, 201):
            m[f"{col}{r}"] = None
    wb["itens_Remanesc"]["BP1"] = None
    for col in tt.COL_ANTES.values():
        wb["itens_Consumidos"][f"{col}1"] = None
    m["B33"] = tt.B33_1235
    m["E26"] = selo
    with pytest.raises(ValueError, match="E26"):
        tt.instalar_travas_temporais(wb)
    assert m["E26"].value == selo and m["BI1"].value is None and m["B33"].value == tt.B33_1235
