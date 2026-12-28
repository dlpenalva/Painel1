"""Cl8us 12.43 — VTA pelo último valor formalizado: quando é oficial (dados sintéticos)."""
from datetime import date
from io import BytesIO

import pytest

from _conferencia_incremental_1243 import MOTIVOS, formula_conferencia, incremental_comprovado
from _politica_entrega_segura import (
    CATEGORIA_HOMOLOGACAO, CATEGORIA_PENDENTE_CONFIRMACAO, classificar_bloqueios_documentais)
from _previa_vta_formalizado import MODO, ler_previa_base_formalizada


def _wb(ch6="OK", **celulas):
    from test_previa_vta_formalizado import _wb as base
    w = base()
    w["CONTROLE"]["G17"] = MODO
    for nome in ("financeiro", "itens_PC", "itens_Consumidos", "CICLO_EM_EXECUCAO", "cobertura_temporal"):
        w.create_sheet(nome)
    valores = dict(AT1="VTA_INCREMENTAL_1214", AT2=12440000, AT4="OK", B26=12440000, B4="Financeiro",
                   T26=1, CH6=ch6)
    for celula, valor in valores.items():
        w["MEMORIA_RESULTADOS"][celula] = valor
    for nome, valor in celulas.items():
        aba, celula = nome.split("__")
        w[aba][celula] = valor
    return w


def _pago(valor):
    return dict(financeiro__A2=date(2026, 8, 1), financeiro__B2="c4", financeiro__C2=valor)


COMPLETO = dict(MEMORIA_RESULTADOS__T26=0, MEMORIA_RESULTADOS__BT3=1, MEMORIA_RESULTADOS__W46=4,
                MEMORIA_RESULTADOS__W48=1, MEMORIA_RESULTADOS__W53=1000000, MEMORIA_RESULTADOS__W54=0)


@pytest.mark.parametrize("ch6, celulas", [
    ("OK", {}),                                                       # sem histórico: não é exigido
    ("OK", dict(MEMORIA_RESULTADOS__W48=315000)),                    # histórico incompleto não é prova
    ("OK", dict(COMPLETO, MEMORIA_RESULTADOS__W66=315000, MEMORIA_RESULTADOS__BT3=None)),  # sem cobertura financeira
    ("OK", dict(COMPLETO, MEMORIA_RESULTADOS__W66=11440000, MEMORIA_RESULTADOS__AT3=12450000)),  # histórico completo e igual
    ("OK", _pago(10000000)),
])
def test_condicoes_comprovadas_homologam(ch6, celulas):
    r = ler_previa_base_formalizada(_wb(ch6, **celulas))
    assert r["disponivel"] and r["homologada"] and r["divergencia"] is None
    assert classificar_bloqueios_documentais({"previa_vta_formalizado": r}) == []
    assert incremental_comprovado({"previa_vta_formalizado": r}, 12440000)
    assert not incremental_comprovado({"previa_vta_formalizado": r}, 12440000.01)


@pytest.mark.parametrize("ch6, celulas", [
    ("HISTORICO", dict(COMPLETO, MEMORIA_RESULTADOS__W66=11440000.01)),
    ("EXECUCAO", _pago(10000000.01)),
    ("EXECUCAO", dict(MEMORIA_RESULTADOS__B4="PCs", itens_PC__B2=date(2026, 8, 5), itens_PC__D2=10000001)),
    # Excel e Python discordam, nos dois sentidos.
    ("REVISAR", {}),
    ("OK", _pago(10000000.01)),
])
def test_divergencia_economica_mantem_preliminar(ch6, celulas):
    r = ler_previa_base_formalizada(_wb(ch6, **celulas))
    esperado = ch6 if ch6 != "OK" else "REVISAR"
    assert r["disponivel"] and not r["homologada"] and r["divergencia"] == MOTIVOS[esperado]
    bloqueio, = classificar_bloqueios_documentais({"previa_vta_formalizado": r})
    assert bloqueio["categoria"] == CATEGORIA_PENDENTE_CONFIRMACAO and bloqueio["afeta"] == ["vta"]
    assert not incremental_comprovado({"previa_vta_formalizado": r}, 12440000)


def test_saldo_elegivel_maior_que_a_base_formalizada():
    w = _wb("BASE", CONTROLE__G8=9000000, MEMORIA_RESULTADOS__AT2=9440000, MEMORIA_RESULTADOS__B26=9440000)
    assert ler_previa_base_formalizada(w)["divergencia"] == MOTIVOS["BASE"]


def test_coleta_anterior_sem_a_conferencia_continua_em_homologacao():
    r = ler_previa_base_formalizada(_wb(None))
    assert r["disponivel"] and not r["homologada"]
    bloqueio, = classificar_bloqueios_documentais({"previa_vta_formalizado": r})
    assert bloqueio["categoria"] == CATEGORIA_HOMOLOGACAO


def test_formula_cabe_no_excel_e_nao_exige_historico():
    f = formula_conferencia()
    assert len(f) < 8192 and f.isprintable() and f.count("(") == f.count(")")
    # 12.44: o histórico só impede o VTA quando a conferência cruzada demonstra divergência (CN51).
    assert f.endswith(')<=0.005,"DUPLICIDADE",IF($CN$51="DIVERGÊNCIA IDENTIFICADA","HISTORICO","OK")),"OK")))))),"REVISAR")))')


def test_termo_mostra_so_parcelas_que_somam_o_vta():
    from _templates_documentos import _composicao_didatica_vta
    linhas = [("Último valor formalizado", 1100000.0), ("Impacto elegível do reajuste", 15000.0),
              ("Movimentos líquidos não incorporados", 0.0)]
    dados = {"composicao_incremental": [{"descricao": d, "valor": v} for d, v in linhas],
             "parcelas_vta": [{"ciclo": "C4", "valor_atualizado": 13750.0}], "vta": 1115000.0}
    assert _composicao_didatica_vta(dados) == linhas[:2]
    dados["composicao_incremental"][2]["valor"] = -1000.25
    assert len(_composicao_didatica_vta(dados)) == 3


def _itens(ch6, *, consumo=100000, antes=None, posicao=900000, corte=date(2026, 12, 7), nome="1", d5=None, d6=None,
           ch8=None):
    """1.000.000 elegíveis em C4; o consumo do ciclo e a posição no corte têm de fechar por item."""
    w = _wb(ch6, MEMORIA_RESULTADOS__B4="Itens", MEMORIA_RESULTADOS__CH8=ch8, CICLO_EM_EXECUCAO__D6=d6)
    ce = w["CICLO_EM_EXECUCAO"]
    ce["C3"], ce["D5"], ce["A13"], ce["C13"] = "C4", d5 or corte, nome, posicao
    ic = w["itens_Consumidos"]
    ic["A2"], ic["M2"], ic["AT2"] = "1", consumo, antes
    w["itens_Remanesc"]["C2"] = 8
    return w


@pytest.mark.parametrize("ch6, dados, aprovado", [
    ("OK", {}, True),
    ("OK", dict(consumo=150000, antes=50000), True),            # consumo anterior ao efeito fica fora
    ("OK", dict(consumo=0, posicao=1000000, ch8=True), True),
    ("OK", dict(consumo=None, posicao=1000000), True),           # saldo provado, zero não comprovado
    ("OK", dict(consumo=0, posicao=1000000), False),             # só o Python vê o zero: REVISAR
    ("OK", dict(consumo=None, posicao=1000000, ch8=True), False),  # só o Excel vê o zero: REVISAR
    ("SALDO", dict(posicao=899999.99), False),
    ("SALDO", dict(consumo=1100000, posicao=0), False),          # consumiu mais que o elegível
    ("SALDO", dict(d5=date(2026, 11, 30)), False),               # posição de outra data não prova
    ("SALDO", dict(nome="2"), False),
    ("SALDO", dict(posicao=None), False),
    ("OK", dict(posicao=899999.99), False),                      # só o Excel aprova: REVISAR
])
def test_itens_provam_o_saldo_sem_exigir_historico(ch6, dados, aprovado):
    r = ler_previa_base_formalizada(_itens(ch6, **dados))
    assert r["disponivel"] and r["homologada"] is aprovado
    if aprovado:
        saldo = dados.get("posicao", 900000)
        assert r["saldo_itens"] == {"quantidade": saldo, "base": saldo * 8, "atualizado": saldo * 10.44}
    else:
        assert r["divergencia"] == MOTIVOS["SALDO" if ch6 == "SALDO" else "REVISAR"]
        # Posição provada com zero discordante: há saldo, mas não há VTA oficial.
        assert ("saldo_itens" in r) is (dados.get("posicao") == 1000000)


def test_remanescente_do_modelo_usa_a_posicao_so_quando_provada():
    from _coleta_oficial import obter_coleta_oficial_bytes
    from openpyxl import load_workbook
    w = load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    m = w["MEMORIA_RESULTADOS"]
    for celula, posicao in (("B35", "ROUND(SUM($AQ$2:$AQ$200),10)"), ("C35", "$AL$12"), ("D35", "$AL$11")):
        assert m[celula].value.startswith(f'=IF($BF$11="BLOQUEADO","",IF($CH$7=TRUE,{posicao},IF($AL$2>0,'), celula
    assert m["CH7"].value.startswith('=IFERROR(AND(CONTROLE!$G$17="Último VTA formalizado",$B$4="Itens",')
    h24 = w["RESULTADOS_DETALHE"]["H24"].value
    assert h24.startswith('=IF(AND(MEMORIA_RESULTADOS!$CH$6="OK",MEMORIA_RESULTADOS!$B$4="Itens"),"VALIDADO",')
    assert m.column_dimensions["CL"].hidden


_CORTE, _DEPOIS = date(2026, 12, 7), date(2026, 12, 31)
_MESES = {f"financeiro__{c}{i + 2}": v for i in range(5)
          for c, v in (("A", date(2026, 8 + i, 1)), ("B", "c4"), ("C", 0))}
_ZERO_FIN = dict(_MESES, parametros__C6=date(2026, 8, 1))
_ZERO_PCS = dict(MEMORIA_RESULTADOS__B4="PCs", cobertura_temporal__B15=_CORTE)


@pytest.mark.parametrize("dados, zero", [
    (_ZERO_FIN, True),
    (dict(_ZERO_FIN, financeiro__C4=None), False),                                  # vazio não é zero
    (dict(_ZERO_FIN, financeiro__C4=None, financeiro__J3=_DEPOIS), True),           # histórico conferido
    (dict(_ZERO_FIN, financeiro__C4=0.01, financeiro__J3=_DEPOIS), False),
    (dict(_ZERO_FIN, financeiro__M4=10), False),                                    # executado e não pago
    (dict(_ZERO_FIN, CICLO_EM_EXECUCAO__D5=_CORTE, CICLO_EM_EXECUCAO__A13="1", CICLO_EM_EXECUCAO__C13=1000000), True),
    (_ZERO_PCS, True),
    (dict(_ZERO_PCS, cobertura_temporal__B15=None), False),
    (dict(_ZERO_PCS, cobertura_temporal__B15=date(2026, 12, 6)), False),
    (dict(_ZERO_PCS, itens_PC__B2=date(2026, 9, 1), itens_PC__C2="C4", itens_PC__D2=1), False),
])
def test_consumo_zero_so_com_prova_expressa(dados, zero):
    r = ler_previa_base_formalizada(_wb(**dict(dados, MEMORIA_RESULTADOS__CH8=zero)))
    assert r["homologada"] is True and r.get("ciclo_consumo_zero") == ("C4" if zero else None)
    r = ler_previa_base_formalizada(_wb(**dict(dados, MEMORIA_RESULTADOS__CH8=not zero)))
    assert r["homologada"] is False and r["divergencia"] == MOTIVOS["REVISAR"]


@pytest.mark.parametrize("dados", [_ZERO_FIN, _ZERO_PCS, dict(_ZERO_PCS, cobertura_temporal__B15=None)])
@pytest.mark.parametrize("d5, posicao", [(_CORTE, 999999), (_CORTE, None), (date(2026, 11, 30), 1000000)])
def test_sem_consumo_no_ciclo_a_posicao_tem_de_ser_a_elegivel(dados, d5, posicao):
    """RP-13: a conferência dos PCs declara o zero, mas não explica a quantidade que falta."""
    dados = dict(dados, MEMORIA_RESULTADOS__CH8=False, CICLO_EM_EXECUCAO__D5=d5,
                 CICLO_EM_EXECUCAO__A13="1", CICLO_EM_EXECUCAO__C13=posicao)
    for ch6, motivo in (("SALDO", "SALDO"), ("OK", "REVISAR")):
        r = ler_previa_base_formalizada(_wb(ch6, **dados))
        assert r["disponivel"] and not r["homologada"] and r["divergencia"] == MOTIVOS[motivo]
        assert "ciclo_consumo_zero" not in r


def test_com_consumo_no_ciclo_a_posicao_nao_e_comparada_com_a_elegivel():
    r = ler_previa_base_formalizada(_wb(**dict(
        _ZERO_PCS, itens_PC__B2=date(2026, 9, 1), itens_PC__C2="C4", itens_PC__D2=1,
        CICLO_EM_EXECUCAO__D5=_CORTE, CICLO_EM_EXECUCAO__A13="1", CICLO_EM_EXECUCAO__C13=999999)))
    assert r["homologada"] and r["divergencia"] is None


def test_modelo_so_zera_o_retroativo_com_consumo_zero_comprovado():
    from _coleta_oficial import obter_coleta_oficial_bytes
    from openpyxl import load_workbook
    w = load_workbook(BytesIO(obter_coleta_oficial_bytes()))
    m, d = w["MEMORIA_RESULTADOS"], w["RESULTADOS_DETALHE"]
    f = m["CH8"].value
    assert len(f) < 8192 and f.count("(") == f.count(")")
    assert f.startswith('=IFERROR(AND(CONTROLE!$G$17="Último VTA formalizado",') and f.endswith(",FALSE)")
    for n in range(1, 5):
        for coluna, metodo in zip("BCD", ("Financeiro", "PCs", "Itens")):
            formula, trava = m[f"{coluna}{10 + n}"].value, f'IF(AND($CH$8=TRUE,$B$4="{metodo}",$T$20={n}),0,IF('
            if metodo == "Itens":  # 12.44: ciclo sem reajuste devido, efeito e BQ vêm antes; a trava segue por dentro
                # 12.45: em Itens vale o retroativo da consolidação, que só é zero com consumo zero informado.
                c = "ABCDE"[n]
                assert formula.startswith(f'=IF($B$4="Itens",{c}$314,IF(OR(AND(CONTROLE!$G$17="Último VTA formalizado",$B$4="Itens",')
                assert m[f"{c}314"].value.startswith(f'=IF({c}$312<>"","",') and f"IF({c}$306=0,0," in m[f"{c}314"].value
                assert '"CONSUMO"' in m[f"{c}312"].value and '"VAZIOS"' in m[f"{c}312"].value
                assert formula.count(trava) == 1
            else:
                assert formula.startswith("=" + trava)
        assert d[f"B{16 + n}"].value.startswith("=IF(AND(MEMORIA_RESULTADOS!$CH$8=TRUE,")
    assert "IF(AND($T$57=0,$CH$8<>TRUE),1," in m["T58"].value
