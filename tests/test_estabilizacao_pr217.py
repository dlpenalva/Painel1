"""Estabilização PR #217 — regressões corrigidas na Coleta 12.14 candidata.

1. Upload: a aba de apoio GRAFICOS (última por construção) não pode gerar o
   aviso de que RESULTADOS deixou de ser a última aba; RESULTADOS fora do
   lugar continua avisado.
2. Gate de aditivos do VTA (11.7): reconhecido através dos ramos exatos da
   12.14, sem aceitar núcleo sem gate nem envoltório desconhecido.
3. Página de upload: as conferências da candidata ficam em função própria,
   chamada uma vez após o resultado consolidado.
"""
from __future__ import annotations

from _camada_1243 import controle_1242
import io
from pathlib import Path

import pytest
from openpyxl import load_workbook

from _coleta_oficial import _gate_vta_canonico, obter_coleta_oficial_bytes
from _coleta_reajuste import ler_coleta_reajuste

AVISO_ULTIMA = "A aba RESULTADOS deve permanecer como a última aba do arquivo."
PAGINA = (Path(__file__).resolve().parents[1] / "pages" / "03_Valor_Global.py").read_text(
    encoding="utf-8"
)


@pytest.fixture(scope="module")
def coleta_bytes():
    return obter_coleta_oficial_bytes()


def _salvar(wb) -> bytes:
    saida = io.BytesIO()
    wb.save(saida)
    return saida.getvalue()


def test_coleta_gerada_nao_emite_aviso_falso_de_ultima_aba(coleta_bytes):
    wb = load_workbook(io.BytesIO(coleta_bytes))
    assert wb.sheetnames[-2:] == ["RESULTADOS", "GRAFICOS"]
    diagnostico = ler_coleta_reajuste(coleta_bytes)
    assert diagnostico["valido"]
    assert AVISO_ULTIMA not in (diagnostico.get("avisos") or [])


def test_resultados_fora_do_lugar_continua_avisado(coleta_bytes):
    wb = load_workbook(io.BytesIO(coleta_bytes))
    wb.move_sheet("RESULTADOS", offset=-1)
    assert wb.sheetnames[-2:] == ["RESULTADOS_DETALHE", "GRAFICOS"]
    diagnostico = ler_coleta_reajuste(_salvar(wb))
    assert AVISO_ULTIMA in (diagnostico.get("avisos") or [])


def test_gate_canonico_atravessa_somente_os_ramos_exatos_da_1214(coleta_bytes):
    wb = load_workbook(io.BytesIO(coleta_bytes))
    mem = wb["MEMORIA_RESULTADOS"]
    for linha in mem.iter_rows():  # 12.43: só o endereço da confirmação mudou
        for c in linha:
            if controle_1242(c.value) != c.value:
                c.value = controle_1242(c.value)
    assert _gate_vta_canonico(mem)
    original = mem["B26"].value
    # Núcleo sem o gate de aditivos: não canônico.
    mem["B26"] = original.replace('IF($T$48>0,"",', "", 1)[:-1]
    assert not _gate_vta_canonico(mem)
    # Envoltório desconhecido: não canônico.
    mem["B26"] = '=IF(CONTROLE!$G$99="x",0,' + original[1:] + ")"
    assert not _gate_vta_canonico(mem)
    mem["B26"] = original
    assert _gate_vta_canonico(mem)
    mem["T40"] = '=IF(TRUE,"",' + mem["T40"].value[1:] + ")"
    assert not _gate_vta_canonico(mem)


def test_aba_executiva_gerada_nao_tem_motor_de_calculo(coleta_bytes):
    """Contrato homologado: RESULTADOS só espelha; a 12.14 calcula em AL20:AL22."""
    import re

    wb = load_workbook(io.BytesIO(coleta_bytes))
    ws = wb["RESULTADOS"]
    proibidas = ("SUM", "ROUND", "PRODUCT", "AVERAGE", "MINIFS", "MAXIFS", "INDIRECT")
    for linha in ws.iter_rows():
        for c in linha:
            if isinstance(c.value, str) and c.value.startswith("="):
                corpo = re.sub(r'"[^"]*"', '""', c.value)[1:].upper()
                for funcao in proibidas:
                    assert funcao + "(" not in corpo, f"RESULTADOS!{c.coordinate} usa {funcao}"
    mem = wb["MEMORIA_RESULTADOS"]
    assert mem.column_dimensions["AL"].hidden
    # 12.43: na divergência do bloco M:R o retroativo (só pagamentos) permanece visível.
    assert mem["AL20"].value == '=IF(OR($AL$9="OK",$CF$8="DIVERGENTE",$CF$9<>""),ROUND($AL$3-$AL$10,2),"")'
    assert mem["AL21"].value == '=IF(ISNUMBER(VTA_FINAL),SUM(itens_Consumidos!$AO$2:$AO$6),"")'
    assert mem["AL22"].value == (
        '=IF(AND(ISNUMBER(RESULTADOS!B9),ISNUMBER(RESULTADOS!D9)),'
        'ROUND(RESULTADOS!B9-RESULTADOS!D9,2),"")'
    )
    assert all(mem[f"AL{r}"].protection.locked for r in (20, 21, 22))


def test_celulas_executivas_alteradas_tem_forma_exata(coleta_bytes):
    from _apresentacao_1238 import (
        formula_data_neutra, formula_rotulo_referencia, formula_situacao_referencia,
    )
    from _coleta_oficial import TEMPLATE_COLETA_OFICIAL
    from _conferencias_execucao import PREFIXO_ALERTA_C13
    from tests._extensoes_coleta_1214 import c13_corte_mensal
    from tests._extensoes_coleta_1214 import (
        CELULAS_RESULTADOS_1214, CELULAS_RESULTADOS_RP1_1236, TRAVAS_1233,
        formula_esperada_1233,
    )

    template = load_workbook(TEMPLATE_COLETA_OFICIAL)["RESULTADOS"]
    gerada = load_workbook(io.BytesIO(coleta_bytes))["RESULTADOS"]
    formulas = lambda ws: {
        c.coordinate: c.value for linha in ws.iter_rows() for c in linha
        if isinstance(c.value, str) and c.value.startswith("=")
    }
    ft, fg = formulas(template), formulas(gerada)
    # 12.43: os quadros comparativos só espelham a memória, na mesma linha.
    from tests._extensoes_coleta_1214 import COMPARATIVO_1243
    memoria = {"C": "CI", "D": "CJ", "E": "CK"}
    for celula in COMPARATIVO_1243 & set(fg):
        formula = fg.pop(celula)
        if celula[0] in memoria:
            assert formula == f"=MEMORIA_RESULTADOS!{memoria[celula[0]]}{celula[1:]}", celula
    # F8 e os quatro títulos de fotografia passaram de rótulos fixos a fórmulas.
    from tests._extensoes_coleta_1214 import _referencia_1237
    assert template["F8"].value == "SALDO REMANESCENTE"
    novos = {"F8": _referencia_1237("F8", template["F8"].value)}
    novos.update({f"B{67 + k}": formula_rotulo_referencia(k) for k in range(1, 5)})
    # 12.43 / RP-13: B8 diz a situação do VTA e B85:G92 é o quadro da conferência, só espelho.
    from tests._extensoes_coleta_1214 import B8_1243, C14_1243, QUADRO_1243 as quadro, situacao_1243
    assert all("MEMORIA_RESULTADOS!BQ29" in fg[c] for c in quadro)
    assert template["B8"].value == "VTA OFICIAL" and fg["B8"] == B8_1243 and fg["C14"] == C14_1243
    # 12.44: B13 só espelha a conferência cruzada; B16:D16 trocam o cabeçalho quando há Resultados A e B.
    from tests._camada_1244 import NOVAS_1244, titulo_do_quadro
    assert NOVAS_1244 == {"B13": fg["B13"]}
    cabecalho = {c: template[c].value for c in ("B16", "C16", "D16")}
    for celula, texto in cabecalho.items():
        assert fg[celula] == titulo_do_quadro(celula, texto), celula
    assert set(ft) | set(novos) | quadro | {"B8", "C14", *NOVAS_1244, *cabecalho} == set(fg)
    for celula, esperado in novos.items():
        assert fg[celula] == esperado, celula
    situacoes = {f"E{67 + k}": formula_situacao_referencia(k) for k in range(1, 5)}
    from _conferencias_execucao import FORMULAS_MENSAGENS_1243, FORMULAS_MENSAGENS_RESULTADOS
    for celula in ("C13", "D32"):  # 12.43 (RP-13): só a Coleta gerada troca estes dois textos
        assert ft[celula] == FORMULAS_MENSAGENS_RESULTADOS[celula]
        ft[celula] = FORMULAS_MENSAGENS_1243[celula]
    for celula, formula in ft.items():
        esperado = (
            formula_esperada_1233("RESULTADOS", celula, formula)
            if celula in CELULAS_RESULTADOS_1214 or ("RESULTADOS", celula) in TRAVAS_1233
            or celula in ("F9", "B19", "D19")
            or celula in CELULAS_RESULTADOS_RP1_1236     # 12.36: RP-1 e bloqueados
            else formula
        )
        if celula in situacoes:
            esperado = situacoes[celula]
        elif celula == "D20":
            esperado = formula_data_neutra(esperado)
        elif celula == "C13":
            esperado = c13_corte_mensal(PREFIXO_ALERTA_C13 + esperado[1:])
        elif celula == "F10":  # 12.43: motivo do saldo indisponível; texto base intacto
            esperado = ('=IF(AND(MEMORIA_RESULTADOS!$CB$6<>"",NOT(ISNUMBER(F9))),'
                        'MEMORIA_RESULTADOS!$CB$6,' + esperado[1:] + ')')
        assert fg[celula] == situacao_1243(celula, esperado), celula
        assert fg[celula].count("(") == fg[celula].count(")"), celula


def test_conferencias_da_candidata_em_funcao_propria_chamada_uma_vez():
    inicio = PAGINA.index("def _render_conferencias_candidata_1214(resultado):")
    # Fim na próxima função de topo; a função fica fora dos trechos medidos
    # por testes homologados (comunicados pós-documentos e documentos).
    fim = PAGINA.index("\ndef ", inicio + 1)
    assert PAGINA.index("def _render_comunicados_pos_documentos") > fim
    corpo = PAGINA[inicio:fim]
    for marcador in (
        'resultado.get("conferencia_vta_financeiro")',
        'resultado.get("saldo_temporal_comum")',
        'resultado.get("previa_vta_formalizado")',
    ):
        assert corpo.count(marcador) == 1
        # 12.44: a composição e a conferência cruzada têm funções próprias e leem a mesma chave.
        assert PAGINA.count(marcador) == (3 if "previa_vta" in marcador else 1)
    assert PAGINA.count("def _render_conferencia_cruzada(resultado):") == 1
    # Nenhum dos quatro cards de resumo é repetido nas conferências.
    for card in ('"Índice"', '"Ciclos analisados"', '"Retroativo reconhecido"', '"Percentual acumulado"'):
        assert card not in corpo
    chamada = (
        "    render_resultado_consolidado(resultado, diagnostico_coleta)\n"
        "    _render_conferencias_candidata_1214(resultado)\n"
    )
    assert PAGINA.count(chamada) == 1
    assert PAGINA.count("_render_conferencias_candidata_1214(resultado)") == 2


# --------------------------------------------------------------------------
# CICLO_EM_EXECUCAO excluída: detecção segura, bloqueio e orientação.
# --------------------------------------------------------------------------
def _sem_ciclo_em_execucao(coleta_bytes, *, como_excel: bool) -> bytes:
    import re

    wb = load_workbook(io.BytesIO(coleta_bytes))
    del wb["CICLO_EM_EXECUCAO"]
    if como_excel:  # o Excel reescreve cada referência à aba excluída como #REF!
        padrao = re.compile(r"'?CICLO_EM_EXECUCAO'?!\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?")
        for ws in wb.worksheets:
            for linha in ws.iter_rows():
                for c in linha:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        c.value = padrao.sub("#REF!", c.value)
    return _salvar(wb)


@pytest.mark.parametrize("como_excel", [True, False], ids=["excel_ref", "aba_sumida"])
def test_exclusao_da_aba_ciclo_em_execucao_bloqueia_com_orientacao(coleta_bytes, como_excel):
    from _coleta_reajuste import MENSAGEM_CICLO_EM_EXECUCAO_EXCLUIDA
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime

    conteudo = _sem_ciclo_em_execucao(coleta_bytes, como_excel=como_excel)
    diagnostico = ler_coleta_reajuste(conteudo)
    assert diagnostico["valido"] is False
    assert any(b.startswith(MENSAGEM_CICLO_EM_EXECUCAO_EXCLUIDA)
               for b in diagnostico["bloqueios_estruturais"])
    with pytest.raises(ValueError):
        processar_coleta_oficial_runtime(conteudo)


def test_coleta_sem_aba_e_sem_referencia_direta_continua_aceita():
    """Retrocompatibilidade: o template alcança a aba só por INDIRECT protegido."""
    from _coleta_oficial import TEMPLATE_COLETA_OFICIAL

    conteudo = Path(TEMPLATE_COLETA_OFICIAL).read_bytes()
    assert "CICLO_EM_EXECUCAO" not in load_workbook(io.BytesIO(conteudo)).sheetnames
    diagnostico = ler_coleta_reajuste(conteudo)
    assert not any("CICLO_EM_EXECUCAO foi excluída" in b
                   for b in diagnostico.get("bloqueios_estruturais") or [])


# --------------------------------------------------------------------------
# Modalidade nova escolhida sem evidência suficiente: VTA indisponível,
# nunca o valor histórico como se fosse válido (sem fallback silencioso).
# --------------------------------------------------------------------------
HISTORICO_VALIDO = {"disponivel": True, "valor_total_atualizado": 10900.0,
                    "executado_atualizado": 1000.0, "potencial_restante_atualizado": 9900.0}


@pytest.mark.parametrize("previa", [
    {"modo_integrado": True, "disponivel": False, "oficial": False},
    {"modo_integrado": True, "disponivel": True, "oficial": False, "valor": 10900.0},
    {"modo_integrado": True, "disponivel": False, "oficial": True},
])
@pytest.mark.parametrize("metodo", ["financeiro", "pc", "consumidos"])
def test_ultimo_vta_sem_prova_nao_recai_no_historico(previa, metodo):
    from _integracao_vta_incremental import aplicar_incremental_ao_vta

    assert aplicar_incremental_ao_vta(dict(HISTORICO_VALIDO), previa, metodo) is None


def test_ultimo_vta_com_pendencia_e_decomposicao_divergente_fica_indisponivel():
    from _integracao_vta_incremental import aplicar_incremental_ao_vta

    previa = {"modo_integrado": True, "disponivel": True, "oficial": True, "valor": 11000.0,
              "base": 10000.0, "impacto": 1000.0, "movimentos": 0.0}
    assert aplicar_incremental_ao_vta(dict(HISTORICO_VALIDO), previa, "financeiro",
                                      pendente=True) is None


def test_ramos_novos_sem_prova_devolvem_vazio_no_xls(coleta_bytes):
    """B26/T25/T40: com a modalidade escolhida e sem prova, o ramo é "" ou
    CALCULO MANUAL REQUERIDO; a fórmula histórica só roda fora da modalidade."""
    mem = load_workbook(io.BytesIO(coleta_bytes))["MEMORIA_RESULTADOS"]
    assert mem["B26"].value.startswith(
        '=IF($BF$5="BLOQUEADO","",'  # 12.33: trava econômica externa
        'IF(OR($BD$2="BLOQUEADO",$BD$3="BLOQUEADO"),"",'
        'IF(CONTROLE!$G$17="Último VTA formalizado",IF(AT4="OK",AT2,""),'
        'IF($AL$2>0,IF($AL$9="OK",$AL$8,""),')
    assert mem["T25"].value.startswith(
        '=IF(AND(AND($B$4="PCs",CONTROLE!$G$30="Sim"),$AY$202<>"OK"),"CALCULO MANUAL REQUERIDO",')
    assert mem["T40"].value.startswith(
        '=IF(AND(AND($B$4="PCs",CONTROLE!$G$30="Sim"),$AY$202<>"OK"),"",')
