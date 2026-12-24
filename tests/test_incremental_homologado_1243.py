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
    for nome in ("financeiro", "itens_PC", "itens_Consumidos"):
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
    assert f.endswith(')>0.005,"HISTORICO","OK"),"OK")))),"REVISAR")))')


def test_termo_mostra_so_parcelas_que_somam_o_vta():
    from _templates_documentos import _composicao_didatica_vta
    linhas = [("Último valor formalizado", 1100000.0), ("Impacto elegível do reajuste", 15000.0),
              ("Movimentos líquidos não incorporados", 0.0)]
    dados = {"composicao_incremental": [{"descricao": d, "valor": v} for d, v in linhas],
             "parcelas_vta": [{"ciclo": "C4", "valor_atualizado": 13750.0}], "vta": 1115000.0}
    assert _composicao_didatica_vta(dados) == linhas[:2]
    dados["composicao_incremental"][2]["valor"] = -1000.25
    assert len(_composicao_didatica_vta(dados)) == 3


def _itens(ch6, *, consumo=100000, antes=None, posicao=900000, corte=date(2026, 12, 7), nome="1", d5=None):
    """1.000.000 elegíveis em C4; o consumo do ciclo e a posição no corte têm de fechar por item."""
    w = _wb(ch6, MEMORIA_RESULTADOS__B4="Itens")
    ce = w.create_sheet("CICLO_EM_EXECUCAO")
    ce["C3"], ce["D5"], ce["A13"], ce["C13"] = "C4", d5 or corte, nome, posicao
    ic = w["itens_Consumidos"]
    ic["A2"], ic["M2"], ic["AT2"] = "1", consumo, antes
    w["itens_Remanesc"]["C2"] = 8
    return w


@pytest.mark.parametrize("ch6, dados, aprovado", [
    ("OK", {}, True),
    ("OK", dict(consumo=150000, antes=50000), True),            # consumo anterior ao efeito fica fora
    ("OK", dict(consumo=0, posicao=1000000), True),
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
        assert "saldo_itens" not in r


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
