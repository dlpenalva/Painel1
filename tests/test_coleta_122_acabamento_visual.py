"""Coleta 12.2 — acabamento visual de itens_PC, aditivos, CONTROLE e
CICLO_EM_EXECUCAO.

Somente apresentacao. A prova de que nada estrutural mudou e uma ASSINATURA
por aba (sem estilos): valores e formulas por coordenada, mesclas, validacoes
(sem os textos da mensagem de entrada), celulas editaveis, colunas/linhas
ocultas, filtro, congelamento e protecao. As assinaturas esperadas foram
calculadas, com esta mesma funcao, na Coleta 12.1 (main 2ae72bd): template
oficial e aba CICLO_EM_EXECUCAO gerada em runtime.
"""
from __future__ import annotations

from _camada_1243 import desfazer_ciclo
import hashlib
import io
import os
import sys
from datetime import datetime
from pathlib import Path

import pytest
from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "tools"))

import aplicar_coleta_122_acabamento_visual as av  # noqa: E402
from _coleta_oficial import COLUNAS_ITENS_PC_OFICIAL  # noqa: E402
from _versao import CL8US_VERSION, COLETA_VERSION  # noqa: E402

TEMPLATE = RAIZ / "templates" / "COLETA_REAJUSTE_OFICIAL.xlsx"
ABA_CICLO = "CICLO_EM_EXECUCAO"

_CACHE: dict[str, object] = {}


def _template():
    if "template" not in _CACHE:
        _CACHE["template"] = load_workbook(TEMPLATE)
    return _CACHE["template"]


def _gerado():
    if "gerado" not in _CACHE:
        from _coleta_oficial import obter_coleta_oficial_bytes

        _CACHE["gerado"] = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    return _CACHE["gerado"]


def _valor(valor) -> str:
    texto = getattr(valor, "text", None)       # ArrayFormula
    if texto is not None:
        return f"ARRAY[{getattr(valor, 'ref', '')}]{texto}"
    return repr(valor)


def assinatura(ws, valores_anteriores=None) -> str:
    """Hash da estrutura da aba, independente de cor, fonte, borda e largura."""
    partes: list[str] = []
    for (linha, coluna), celula in sorted(ws._cells.items()):
        if celula.value is not None:
            valor = (valores_anteriores or {}).get((linha, coluna), celula.value)
            partes.append(f"V{linha},{coluna}={_valor(valor)}")
        if celula.protection.locked is False:
            partes.append(f"U{linha},{coluna}")
    partes += [f"M{m}" for m in sorted(map(str, ws.merged_cells.ranges))]
    partes += sorted(
        "D" + "|".join(map(str, (
            dv.sqref, dv.type, dv.operator, dv.formula1, dv.formula2, dv.allow_blank,
            dv.showErrorMessage, dv.errorStyle, dv.errorTitle, dv.error,
        )))
        for dv in ws.data_validations.dataValidation
    )
    partes += [f"C{k}" for k, d in sorted(ws.column_dimensions.items()) if d.hidden]
    partes += [f"R{k}" for k, d in sorted(ws.row_dimensions.items()) if d.hidden]
    partes.append(f"F{ws.auto_filter.ref}|{ws.freeze_panes}|{ws.protection.sheet}")
    return hashlib.sha256("\n".join(partes).encode("utf-8")).hexdigest()


# Coleta 12.17 (fechamento 12.36): CICLO_EM_EXECUCAO gerada com o ramo local do efeito
# posterior ao corte em E13:E211 (prova diferencial em test_ciclo_em_execucao_gerada...).
ASSINATURA_CICLO_1236 = "ac25377aeb39b2ce798ab8f97924ac36081901d0cdfffb04ad7136ab089a242f"

# Coleta 12.1 (2ae72bd). Nenhuma aba do template muda de estrutura nesta frente.
# Coleta 12.4: as abas marcadas recebem ROUND(...,2) nas agregacoes monetarias
# e a RESULTADOS ganha SALDO REMANESCENTE — EVOLUCAO (aplicar_coleta_124_precisao_saldo).
# Coleta 12.5: saldo sobe para B65:G72 e o bloco PCs desce para B74:G83; o rotulo
# MEMORIA_RESULTADOS!V68 acompanha (aplicar_coleta_125_saldo_posicao).
# 12.7: somente conferencias em MEMORIA_RESULTADOS/RESULTADOS_DETALHE
# e mensagens condicionais em RESULTADOS; demais assinaturas preservadas.
ASSINATURAS_TEMPLATE_121: dict[str, str] = {
    "comparativo_VTA": "2a4be709d887f1c136d00c3e918eead47f921d4290070414f67bb78645a06a67",
    "CONTROLE": "8f0c95e47e79daeb831c587957a06a979c3012ac085eb93e2e42b2d822014452",
    "parametros": "e9a30868b83a2e3c276f7d4801ae6c2add0bcc557b92fd79872ca3bab86e38e1",
    "financeiro": "291a637da251e2d579c9dbb85bdc3e01d51814d059ba6b7f1d549d62273c1fed",  # 12.4
    "itens_Remanesc": "09a29c9cacee3851a9288f7986f59d308fc119fd665d8f8a38c0fec8c752f9d1",
    "itens_Consumidos": "f50c1e368498ac92046097cf28b566b1f8a5967e33aaf6ddf7e633bcd2460d63",  # 12.4
    "itens_PC": "fc7fa79ce3c0d519a80239392e7acd161036682c740fdc69bb60396b5b3d1758",  # 12.4
    "aditivos": "b307532ca71a0384856210d49c445db3b479520e7c8e58ebbc5c26c7cd622e61",
    "posicao_referencia": "efbda739d9886cff654c64974511799115730c88f69fe65cbdd52c75cc388ea5",
    "posicao_contratual": "6cbdd37302efba8e84f55718fd2b8fb7b137ea87f26fa48b0698dd0cd4b179f1",
    "itens_RC": "efd87949078538d682dc306a0a33fcb894000e6864386fb8188c65d3ee8ef567",
    "historico_VU": "de7563cfcbda1421db08cb47e4130f5b865c57c2640c0794e8739d54b0aade42",
    "cobertura_temporal": "b073ae3439ee845443e506347cc84777b4470a9c1d910e9bde1485c47e5fdb1d",  # 12.6
    # 12.6: B10:B14/B15/B44 exigem EFEITO_FINANCEIRO comprovado na linha paga.
    # 12.8: X280:X284 (competencia sem lancamento = R$ 0,00 na conferencia) e
    # AG9 (legenda de C10: reconhecido no calculo x aprovacao administrativa).
    "MEMORIA_RESULTADOS": "5c1552167ccbb30e2c028b8c3a4ac7ec201b52d44165e45d19326116ce82411c",  # 12.8
    "RESULTADOS_DETALHE": "fbdf9b7b9382d5704b50bd227d95d6d984c8a1f34b20bf7d7be33aa0a9c08013",  # 12.7
    # 12.8: somente RESULTADOS!C13 (texto da situacao com status CONFERIR/BASE INSUFICIENTE).
    "RESULTADOS": "2044846d467562bb4ea6e6c44d39cfee8c1c0748b16b45be434be5aff500ddbd",  # 12.8
}
ASSINATURA_CICLO_121 = "44775bfa3c587759ab8d0f1fc177119355cdef65a06c74bfd032a31721ded638"


# =========================================================================== #
# INTEGRIDADE ESTRUTURAL
# =========================================================================== #
def assinatura_valores(ws, faixa: str) -> str:
    """Hash de valores/formulas e celulas editaveis de uma faixa da aba."""
    partes = [
        f"{c.coordinate}={_valor(c.value)}|{c.protection.locked}"
        for linha in ws[faixa] for c in linha
    ]
    return hashlib.sha256("\n".join(partes).encode("utf-8")).hexdigest()


# CONTROLE ganha o ORIENTADOR DA COLETA (D4:H34 + auxiliares J:L ocultas); o
# bloco A:B funcional segue identico ao da 12.1. A unica excecao visual e o
# cabecalho do RESUMO DO REAJUSTE, alinhado de A6:B6 para A5:B5.
ASSINATURAS_CONTROLE_A_B_121 = {
    "A1:B3": "86458ff2a1f66102f6969fb8d869256281535ec565626a729d8c1435a02170fb",
    "A7:B14": "e9a8686806ae4bfc812c9c628cdd46c34e6159749f5574bccb0be809597cfe52",
}


def test_template_tem_a_mesma_estrutura_da_coleta_121_em_todas_as_abas():
    wb = _template()
    assert wb.sheetnames == list(ASSINATURAS_TEMPLATE_121)
    for aba, esperado in ASSINATURAS_TEMPLATE_121.items():
        if aba == "CONTROLE":
            continue                   # orientador da coleta: teste proprio abaixo
        assert assinatura(wb[aba]) == esperado, aba


def test_controle_bloco_a_b_funcional_identico_ao_da_121():
    for wb in (_template(), _gerado()):
        ws = wb["CONTROLE"]
        for faixa, esperado in ASSINATURAS_CONTROLE_A_B_121.items():
            assert assinatura_valores(ws, faixa) == esperado, faixa


def test_controle_sem_a_orientacao_do_fluxo_antigo_em_a4_b4():
    for wb in (_template(), _gerado()):
        ws = wb["CONTROLE"]
        assert (ws["A4"].value, ws["B4"].value) == (None, None)
        assert ws["D4"].value == "Data-limite considerada nos cálculos e resultados."
        textos = " ".join(str(c.value) for linha in ws.iter_rows() for c in linha if c.value)
        assert "ciclos fora da analise" not in textos and "Preencher FINANCEIRO" not in textos


def _bytes_gerado() -> bytes:
    from _coleta_oficial import obter_coleta_oficial_bytes

    return obter_coleta_oficial_bytes()


def _desfazer_camada_1236(ws):
    """Desfaz SOMENTE o ramo do efeito posterior ao corte (Coleta 12.17, fechamento 12.36).

    E13:E211 = IF(condicao local, VU do ciclo anterior, formula homologada): a
    condicao le apenas parametros e CONTROLE (nenhuma referencia a memoria do VTA)
    e o ramo padrao e a formula anterior INTEGRAL.
    """
    from _travas_temporais_1236 import _pe_cee_cond, _pe_vu_posicao

    for l in range(13, 212):
        prefixo = f"=IF({_pe_cee_cond()},{_pe_vu_posicao(l)},"
        f = ws.cell(l, 5).value
        assert f.startswith(prefixo) and f.endswith(")"), l
        assert "RESULTADOS!" not in f and "VTA" not in f.upper(), l
        ws.cell(l, 5).value = "=" + f[len(prefixo):-1]
    return ws


def _desfazer_camada_1215(ws, retirar_if):
    """Desfaz SOMENTE a declaracao "Houve consumo?" (Coleta 12.15).

    A6:C6/D6:G6 (pergunta), a validacao Sim/Nao de D6, a formula opcional de
    C13:C211 (antes celula vazia de entrada) e o IF do erro "DECLARADO SEM
    CONSUMO" no status K.
    """
    from _ciclo_em_execucao import CELULA_SEM_CONSUMO, formula_qtd_sem_consumo
    from openpyxl.styles import Protection

    for faixa in ("A6:C6", "D6:G6"):
        ws.unmerge_cells(faixa)
    ws["A6"] = None
    ws[CELULA_SEM_CONSUMO] = None
    ws[CELULA_SEM_CONSUMO].protection = Protection(locked=True)
    ws.data_validations.dataValidation = [
        dv for dv in ws.data_validations.dataValidation
        if str(dv.sqref) != CELULA_SEM_CONSUMO
    ]
    for l in range(13, 212):
        assert ws.cell(l, 3).value == formula_qtd_sem_consumo(l).replace(",10)", ",2)")
        ws.cell(l, 3).value = None
        ws.cell(l, 11).value = retirar_if(
            ws.cell(l, 11).value,
            f'IF(AND(OR($D$6="Não",$D$6="Nao"),R{l}=TRUE,ABS(D{l})>0.005),'
            '"ERRO: DECLARADO SEM CONSUMO, MAS A QTD DIFERE DA REFERENCIA",',
        )
    return ws


def test_ciclo_em_execucao_gerada_tem_a_mesma_estrutura_da_121():
    # bf98d03: exclusivamente B/D/I/K/P/Q, linhas 13:211. Prova diferencial:
    # desfazer SOMENTE as alterações documentadas e exigir a assinatura antiga.
    ws = _gerado()[ABA_CICLO]
    foto = (
        'IFERROR(IF(AND(ISNUMBER(INDEX(parametros!$I$2:$I$6,MATCH($C$3,{"C0","C1","C2","C3","C4"},0))),'
        'INDEX(parametros!$I$2:$I$6,MATCH($C$3,{"C0","C1","C2","C3","C4"},0))>0),'
        'INDEX(parametros!$I$2:$I$6,MATCH($C$3,{"C0","C1","C2","C3","C4"},0)),'
        'IF(parametros!$I$1="DATA_ABERTURA_FISICA_EXATA","",$F$3)),"")'
    )

    def substituir(formula, novo, antigo):
        assert formula.count(novo) == 1, novo
        return formula.replace(novo, antigo, 1)

    def retirar_if(formula, prefixo):
        # O fechamento correspondente é localizado por balanço de parênteses,
        # sem contar caracteres de literais Excel entre aspas.
        assert formula.count(prefixo) == 1
        inicio = formula.index(prefixo)
        corpo = inicio + len(prefixo)
        nivel, aspas = 1, False
        for i in range(corpo, len(formula)):
            c = formula[i]
            if c == '"':
                aspas = not aspas
            elif not aspas:
                if c == '(':
                    nivel += 1
                elif c == ')':
                    nivel -= 1
                    if nivel == 0:
                        return formula[:inicio] + formula[corpo:i] + formula[i+1:]
        raise AssertionError("IF sem fechamento")

    # 12.34 / Coleta 12.15: assinatura vigente (com a declaracao D6). Depois a
    # camada 12.15 e desfeita numa copia e o teste segue identico ao anterior.
    # Coleta 12.17 (fechamento 12.36): assinatura vigente com o ramo do efeito posterior
    # ao corte em E13:E211. Desfeito SOMENTE esse ramo numa copia, volta a assinatura 12.15.
    # 12.43 / Coleta 12.24: desfeitas só a precisão das quantidades e a linha A10,
    # volta exatamente a assinatura 12.17.
    assert assinatura(desfazer_ciclo(load_workbook(io.BytesIO(_bytes_gerado()))[ABA_CICLO])) == ASSINATURA_CICLO_1236
    assert assinatura(_desfazer_camada_1236(desfazer_ciclo(load_workbook(io.BytesIO(_bytes_gerado()))[ABA_CICLO]))) == (
        "43ba2a4f0fe97691ae34310b79ae450a9ecf04b5bacb6685d4795de0c3606b0d")
    ws = _desfazer_camada_1215(
        _desfazer_camada_1236(desfazer_ciclo(load_workbook(io.BytesIO(_bytes_gerado()))[ABA_CICLO])), retirar_if)

    anteriores = {}
    for l in range(13, 212):
        for col in (2, 16):
            f = ws.cell(l, col).value
            f = retirar_if(f, f'IF(NOT(ISNUMBER({foto})),"",')
            assert f'INT({foto})' in f
            anteriores[l, col] = f.replace(f'INT({foto})', 'INT($F$3)')
        anteriores[l, 17] = substituir(ws.cell(l, 17).value, f'IF(P{l}=$C$3,{foto},', f'IF(P{l}=$C$3,$F$3,')
        anteriores[l, 4] = substituir(ws.cell(l, 4).value, f'OR(NOT(ISNUMBER(B{l})),NOT(ISNUMBER(I{l})))', f'NOT(ISNUMBER(B{l}))')
        anteriores[l, 9] = substituir(ws.cell(l, 9).value, f',Q{l}>$D$5)', ')')
        anteriores[l, 11] = retirar_if(ws.cell(l, 11).value,
            f'IF(AND(ISNUMBER(Q{l}),Q{l}>$D$5),"ERRO: REFERENCIA FISICA POSTERIOR A POSICAO",')
    assert len(anteriores) == 199 * 6
    assert assinatura(ws) == "51670e3e0732d442c84b1d28e6f5be00893dc5652b078543fb2d035e76cd1ab7"
    assert assinatura(ws, anteriores) == ASSINATURA_CICLO_121


# =========================================================================== #
# AJUSTE 1 — itens_PC: separacao L|M so por estilo
# =========================================================================== #
def test_itens_pc_separa_entrada_e_resultados_por_borda_dupla():
    # Nenhuma coluna inserida: A:L continuam as colunas oficiais (o runtime so
    # troca os rotulos de H1/J1 na copia entregue) e M1 o quadro.
    pc = _template()["itens_PC"]
    assert [pc.cell(1, c).value for c in range(1, 13)] == COLUNAS_ITENS_PC_OFICIAL[:12]
    for wb in (_template(), _gerado()):
        ws = wb["itens_PC"]
        assert ws["M1"].value == av.CABECALHO_PC_ESPERADO["M1"]
        for linha in (1, 2, 9, 10, 33, 2500, 5001):
            lado = ws[f"L{linha}"].border.right
            assert lado.style == "double", linha
            assert lado.color.rgb == "FF" + av.COR_SEPARACAO_PC, linha
        # O resto da grade de dados segue com a borda fina.
        assert ws["K2"].border.right.style == "thin"
        assert ws["A2"].border.left.style == "thin"
        assert ws.auto_filter.ref == "A1:L5001"


# =========================================================================== #
# AJUSTE 2 — aditivos: mensagem NOVO ITEM em A2:A200
# =========================================================================== #
def _validacoes(ws) -> dict:
    return {str(dv.sqref): dv for dv in ws.data_validations.dataValidation}


def test_aditivos_item_mostra_orientacao_de_novo_item():
    for wb in (_template(), _gerado()):
        ws = wb["aditivos"]
        assert ws["A1"].value == "ITEM"                      # cabecalho curto
        item = _validacoes(ws)[av.FAIXA_ITEM_ADITIVOS]
        assert item.type is None                             # qualquer valor
        assert item.showInputMessage and item.promptTitle == "NOVO ITEM"
        mensagem = item.prompt.replace("_x000a_", "\n")
        assert mensagem == av.MENSAGEM_NOVO_ITEM
        assert "Cadastre primeiro em itens_Remanesc como N001, N002..." in mensagem
        assert "A QTD_BASE_ORIGINAL ficará 0 automaticamente." in mensagem
        assert "Informe o VU_ORIGINAL e, depois, registre aqui a data e a quantidade" in mensagem
        assert len(mensagem) <= 255


def test_aditivos_dropdowns_e_demais_validacoes_preservados():
    for wb in (_template(), _gerado()):
        dvs = _validacoes(wb["aditivos"])
        if "GRAFICOS" in wb.sheetnames:  # 12.44: já incluído no último VTA formalizado?
            incluido = dvs.pop("Q2:Q200")
            assert (incluido.type, incluido.formula1) == ("list", '"Sim,Não"')
        assert set(dvs) == {"H2:H200 M2:M200", "D2:D200", "A2:A200", "E2:E200", "G2:G200"}
        assert (dvs["H2:H200 M2:M200"].type, dvs["H2:H200 M2:M200"].formula1) == (
            "list", '"Sim,Nao"')
        assert dvs["D2:D200"].formula1 == '"Acrescimo,Acréscimo - novo item,Supressao"'
        assert (dvs["G2:G200"].type, dvs["G2:G200"].formula1) == ("list", '"C0,C1,C2,C3,C4"')
        assert dvs["E2:E200"].promptTitle == "QUANTIDADE DO ADITIVO"
        assert dvs["D2:D200"].promptTitle == "ITEM NOVO"


# =========================================================================== #
# AJUSTE 3 — CONTROLE!B1: largura + orientacao em C1 por formatacao condicional
# =========================================================================== #
def _regras_c1(ws):
    # Alerta 12.0 em C1; orientacao do metodo em C1:H1 (C estreita no
    # orientador da coleta: o fundo acompanha o texto que transborda).
    por_faixa = {str(faixa.sqref): faixa.rules for faixa in ws.conditional_formatting}
    return [por_faixa["C1"][0], por_faixa["C1:H1"][0]]


def test_controle_b1_mesmo_dropdown_e_coluna_mais_larga():
    from _metodo_apuracao import OPCOES_DROPDOWN

    # Template: lista homologada; copia entregue: rotulos canonicos reescritos
    # em runtime (_garantir_dropdown_metodo) — ambos inalterados nesta frente.
    opcoes = {"template": av.OPCOES_METODO, "gerado": ",".join(OPCOES_DROPDOWN)}
    for origem, wb in (("template", _template()), ("gerado", _gerado())):
        ws = wb["CONTROLE"]
        lista = [dv for dv in ws.data_validations.dataValidation if str(dv.sqref) == "B1"]
        assert len(lista) == 1
        assert (lista[0].type, lista[0].formula1) == ("list", f'"{opcoes[origem]}"')
        assert max(map(len, opcoes[origem].split(","))) <= av.LARGURA_CONTROLE_B - 8
        assert ws["B1"].value == "SELECIONE AQUI"
        assert ws["B1"].protection.locked is False
        assert ws.column_dimensions["B"].width >= 33


def test_controle_orientacao_nao_sobrescreve_nada():
    for wb in (_template(), _gerado()):
        ws = wb["CONTROLE"]
        assert ws["C1"].value == av.FORMULA_C1               # alerta 12.0 intacto
        assert all(ws[f"{c}1"].value is None for c in "DEFGH")
        regras = _regras_c1(ws)
        assert [r.formula for r in regras] == [
            ['LEFT($C$1,8)="CONFERIR"'], [av.FORMULA_CF_ORIENTACAO[1:]]]
        orientacao = regras[1].dxf
        assert orientacao.numFmt.formatCode == av.FORMATO_ORIENTACAO
        assert "← Selecione o método de apuração" in orientacao.numFmt.formatCode
        assert orientacao.fill.bgColor.rgb.endswith(av.COR_ORIENTACAO_FUNDO)
        # Formula sem funcoes: identica em qualquer idioma; so le CONTROLE.
        assert "(" not in av.FORMULA_CF_ORIENTACAO.replace('($B$1="', "")
        assert "!" not in av.FORMULA_CF_ORIENTACAO


# =========================================================================== #
# AJUSTE 4 — CICLO_EM_EXECUCAO: paleta clara das demais abas
# =========================================================================== #
AMARELO_CLARO, CINZA_CLARO, AZUL_CLARO, VERDE_CLARO = (
    "FFFFF2CC", "FFEDEDED", "FFDDEBF7", "FFE2EFDA")


def _fundo(celula) -> str:
    return celula.fill.fgColor.rgb


def _luminancia(argb: str) -> float:
    r, g, b = (int(argb[i:i + 2], 16) / 255 for i in (2, 4, 6))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def test_ciclo_entradas_amarelas_e_editaveis_calculos_cinza_e_travados():
    ws = _gerado()[ABA_CICLO]
    assert _fundo(ws["D5"]) == AMARELO_CLARO and ws["D5"].protection.locked is False
    for linha in (13, 100, 211):
        entrada = ws.cell(linha, 3)
        assert _fundo(entrada) == AMARELO_CLARO and entrada.protection.locked is False
        for coluna in (1, 2, 4, 5, 6, 7):
            calculo = ws.cell(linha, coluna)
            assert _fundo(calculo) == CINZA_CLARO, calculo.coordinate
            assert calculo.protection.locked is not False, calculo.coordinate
    assert _fundo(ws["C3"]) == _fundo(ws["F3"]) == CINZA_CLARO
    assert _fundo(ws["A11"]) == CINZA_CLARO


def test_ciclo_cabecalhos_azuis_e_total_verde():
    ws = _gerado()[ABA_CICLO]
    for coord in ("A1", "A3", "D3", "A5", "A7", "A12", "B12", "D12", "E12", "F12", "G12"):
        assert _fundo(ws[coord]) == AZUL_CLARO, coord
    assert _fundo(ws["C12"]) == AMARELO_CLARO                 # cabecalho da entrada
    assert _fundo(ws["A9"]) == VERDE_CLARO                    # total validado
    assert ws["A9"].number_format == "R$ #,##0.00"


def test_ciclo_sem_fundos_escuros_e_com_fontes_escuras():
    ws = _gerado()[ABA_CICLO]
    for linha in ws.iter_rows(min_row=1, max_row=211, max_col=7):
        for celula in linha:
            if celula.fill.fill_type == "solid":
                assert _luminancia(_fundo(celula)) > 0.8, celula.coordinate
            cor = celula.font.color.rgb if celula.font.color is not None else None
            if isinstance(cor, str):
                assert _luminancia(cor) < 0.5, celula.coordinate


def test_ciclo_validacao_temporal_so_ganha_cor():
    ws = _gerado()[ABA_CICLO]
    regras = {r.formula[0]: r.dxf.fill.bgColor.rgb for faixa in ws.conditional_formatting
              if str(faixa.sqref) == "A11:G11" for r in faixa.rules}
    assert regras == {
        '$A$11="POSICAO FISICA NA DATA DE CORTE - REFERENCIA VALIDADA."': VERDE_CLARO,
        'OR($A$11="POSICAO FISICA POSTERIOR A DATA DE CORTE.",'
        '$A$11="DATA DE CORTE DA APURACAO NAO INFORMADA EM CONTROLE!B3.")': "FFFBE5E8",
    }
    # As mensagens coloridas sao exatamente as que a formula de A11 produz.
    for chave in regras:
        for texto in chave.split('"')[1::2]:
            assert texto in ws["A11"].value


def test_ciclo_regras_condicionais_anteriores_preservadas():
    ws = _gerado()[ABA_CICLO]
    faixas = sorted(str(f.sqref) for f in ws.conditional_formatting)
    assert faixas == sorted(["D5", "A13:G211", "C13:C211", "A13:I211", "A11:G11", "A10:G10"])


def test_ciclo_colunas_mais_confortaveis():
    ws = _gerado()[ABA_CICLO]
    larguras = {c: ws.column_dimensions[c].width for c in "ABCDEFG"}
    assert larguras == {"A": 20, "B": 26, "C": 26, "D": 26, "E": 20, "F": 22, "G": 28}
    assert ws.row_dimensions[12].height == 58


# =========================================================================== #
# VERSAO
# =========================================================================== #
def test_marcador_do_xls_mostra_a_coleta_123_em_a16_b17():
    ws = _gerado()["CONTROLE"]
    assert [ws[c].value for c in ("A16", "B16", "A17", "B17")] == [
        "Modelo de Coleta", COLETA_VERSION, "Gerado pelo Cl8us", CL8US_VERSION]
    # As antigas coordenadas de carimbo agora pertencem ao Orientador.
    assert ws["A25"].value == "Aditivos/supressões no período"
    assert ws["A26"].value == "Pedido de reajuste?"
    assert ws["B25"].value is None and ws["B26"].value is None
    for rotulo, coord in (("Modelo de Coleta", "A16"), ("Gerado pelo Cl8us", "A17")):
        assert [c.coordinate for row in ws.iter_rows() for c in row
                if c.value == rotulo] == [coord]
    assert not ws.row_dimensions[16].hidden and not ws.row_dimensions[17].hidden


def test_leitura_do_marcador_por_rotulo_vale_para_a_nova_e_as_anteriores():
    from _compatibilidade_coleta import detectar_linhagem_coleta

    assert detectar_linhagem_coleta(_gerado())["marcador_publico"] == COLETA_VERSION
    anterior = RAIZ / "tests" / "fixtures" / "coletas_compat" / "coleta_11_pc.xlsx"
    wb = load_workbook(anterior, data_only=False)
    assert wb["CONTROLE"]["B24"].value == "11.0"                 # marcador antigo
    assert detectar_linhagem_coleta(wb)["marcador_publico"] == "11.0"


# =========================================================================== #
# ORIENTADOR DA COLETA (CONTROLE)
# =========================================================================== #
import aplicar_coleta_122_orientador_controle as orc  # noqa: E402


def _coord_orientador(wb, coord):
    # Mapa independente da implementacao, para verificar equivalencia.
    if wb is _template():
        return coord
    import re
    m = re.fullmatch(r"([D-H])(\d+)", coord)
    if m and 5 <= int(m[2]) <= 34:
        return dict(D="A", E="D", F="E", G="F", H="G")[m[1]] + str(int(m[2]) + 16)
    return coord


def _formula_orientador(wb, formula):
    if wb is _template():
        return formula
    import re
    # O descritor tem apenas referencias locais nas colunas E:H e linhas 8:11.
    return re.sub(r"(?<![A-Z0-9_])([\$]?)([E-H])([\$]?)(8|9|11)(?!\d)",
                  lambda m: m[1] + dict(E="D", F="E", G="F", H="G")[m[2]]
                  + m[3] + str(int(m[4]) + 16), formula)


def test_orientador_formulas_batem_com_o_descritor_e_sao_ascii():
    orc.validar_ascii_e_parenteses()
    # Coleta 12.19: a Coleta gerada sai sem a terminologia de "reconciliação"
    # (K93); o modelo-base segue com o texto do descritor.
    from _apresentacao_1238 import texto_sem_termos
    for wb, gerado in ((_template(), False), (_gerado(), True)):
        ws = wb["CONTROLE"]
        for celula, formula in orc.formulas().items():
            assert ws[_coord_orientador(wb, celula)].value == _formula_orientador(wb, formula), celula
        for linha, (chave, texto) in orc.CONSTANTES.items():
            esperado = texto_sem_termos(texto) if gerado else texto
            assert (ws[f"J{linha}"].value, ws[f"K{linha}"].value) == (chave, esperado), linha


def test_orientador_le_somente_o_metodo_fora_da_controle():
    externas = set()
    for formula in orc.formulas().values():
        externas |= {ref.split("!")[0] for ref in formula.replace("(", " ").replace(",", " ")
                     .replace("&", " ").replace("=", " ").split() if "!" in ref}
    assert externas == {"MEMORIA_RESULTADOS"}
    for aba in _template().worksheets:
        if aba.title == "CONTROLE":
            continue
        for linha in aba.iter_rows():
            for celula in linha:
                if isinstance(celula.value, str) and "CONTROLE!" in celula.value:
                    for alvo in ("$D$", "$E$", "$F$", "$J$", "$K$", "$L$"):
                        assert f"CONTROLE!{alvo}" not in celula.value, celula.coordinate


def test_orientador_textos_fixos_e_layout():
    for wb in (_template(), _gerado()):
        ws = wb["CONTROLE"]
        def v(coord):
            return ws[_coord_orientador(wb, coord)].value
        assert ws["C3"].value is None
        assert ws["D4"].value == "Data-limite considerada nos cálculos e resultados."
        assert v("D5") == "ORIENTADOR DA COLETA — O QUE PEDIR AO FISCAL"
        assert v("D6").startswith("Use este quadro para definir o mínimo necessário")
        assert ws["A5"].value == "RESUMO DO REAJUSTE"
        assert ws["B5"].value == "VALOR"
        assert ws["A6"].value is None and ws["B6"].value is None
        assert [v(f"{c}7") for c in "DEF"] == [
            "PARÂMETRO COMPLEMENTAR", "SELEÇÃO", "COMO ISSO MUDA O PEDIDO AO FISCAL"]
        assert v("D8") == "Histórico da execução está completo?"
        assert v("D9") == "Aditivos/supressões no período"
        assert [v(f"{c}10") for c in "EFGH"] == ["C1", "C2", "C3", "C4"]
        assert v("D10") == "Pedido de reajuste?"
        assert v("D11") == "Situação"
        assert v("D12") == "Ciclos com pedido nesta análise"
        assert [v(f"{c}16") for c in "DEF"] == [
            "INFORMAÇÃO", "STATUS", "POR QUE / PARA QUE SERVE"]
        assert v("D25") == "O QUE VOCÊ VAI PEDIR AO FISCAL"
        assert "CHAR(10)&CHAR(10)" in v("D26")
        assert "$K$96" in v("D26")
        caixa = "D26:H34" if wb is _template() else "A42:H50"
        assert caixa in {str(r) for r in ws.merged_cells.ranges}
        assert not any(str(r) in {f"D{x}:H{x}" for x in range(26, 35)}
                       for r in ws.merged_cells.ranges) if wb is _template() else True
        conteudo = str([c.value for linha in ws.iter_rows() for c in linha])
        for texto_obsoleto in (
            "Leitura automática (parametros)", "Informar, se não houver leitura", "Considerado"
        ):
            assert texto_obsoleto not in conteudo
        assert "Base histórica do método" not in conteudo
        assert ws.column_dimensions["C"].width < 4
        ocultas = {i for d in ws.column_dimensions.values() if d.hidden
                   for i in range(d.min, d.max + 1)}
        assert {10, 11, 12} <= ocultas and not {4, 5, 6, 7, 8} & ocultas
        assert ws.sheet_view.showGridLines is False
        for linha in ((4, 15, 16, 17, 18) if wb is _template() else (4, 31, 32, 33, 34)):
            assert not ws.row_dimensions[linha].hidden, linha


def test_orientador_dropdowns_e_campos_editaveis():
    for wb in (_template(), _gerado()):
        ws = wb["CONTROLE"]
        dvs = {str(dv.sqref): dv for dv in ws.data_validations.dataValidation}
        def novo(faixa):
            return ":".join(_coord_orientador(wb, c) for c in faixa.split(":"))
        assert (dvs[novo("E8")].type, dvs[novo("E8")].formula1) == ("list", "$K$56:$K$58")
        assert (dvs[novo("E9")].type, dvs[novo("E9")].formula1) == ("list", "$K$60:$K$62")
        assert (dvs[novo("E11:H11")].type, dvs[novo("E11:H11")].formula1) == ("list", "$K$64:$K$65")
        assert [ws[f"K{r}"].value for r in (56, 57, 58)] == ["Sim", "Parcialmente", "Não confirmado"]
        assert [ws[f"K{r}"].value for r in (60, 61, 62)] == ["Não", "Sim", "Não sei"]
        assert [ws[f"K{r}"].value for r in (64, 65)] == ["Sim", "Não"]
        for celula in ("E8", "E9", "E11", "F11", "G11", "H11"):
            c = ws[novo(celula)]
            assert c.protection.locked is False, celula
            assert c.fill.fgColor.rgb.endswith("FFF2CC"), celula
        for celula in ("D26", "G12", "E17", "J48"):
            assert ws[novo(celula)].protection.locked is not False, celula


def test_orientador_status_coloridos_pelo_codigo_oculto():
    for wb in (_template(), _gerado()):
        ws = wb["CONTROLE"]
        alvo = "E17:E23" if wb is _template() else "D33:D39"
        regras = {r.formula[0] for faixa in ws.conditional_formatting
                  if str(faixa.sqref) == alvo for r in faixa.rules}
        assert regras == {f"$J17={codigo}" for codigo in orc.CORES_STATUS}
        assert [ws[f"K{r}"].value for r in range(50, 55)] == [
            "OBRIGATÓRIO", "COMPLEMENTAR", "DISPENSÁVEL", "VERIFICAR", "NÃO SE APLICA"]


def test_controle_1211_preserva_aviso_e_campos_principais():
    antigo, novo = _template()["CONTROLE"], _gerado()["CONTROLE"]
    assert novo["C1"].value == antigo["C1"].value
    for alvo in ("C1", "C1:H1"):
        def regras(ws):
            return [(r.formula, r.dxfId) for f in ws.conditional_formatting
                    if str(f.sqref) == alvo for r in f.rules]
        assert regras(novo) == regras(antigo)
    assert novo["D5"].value == "HISTÓRICO DO VALOR CONTRATUAL (OPCIONAL)"
    # 12.43: linha vazia entre as duas tabelas; 12.26: rótulo que só aparece quando as casas do preço importam.
    assert novo["A20"].value.startswith("=IF(MEMORIA_RESULTADOS!$B$321,") and novo["A20"].value.endswith(',"")')
    assert novo["A21"].value == antigo["D5"].value
    assert {"D5:H5", "G7:H7", "G8:H8", "G9:H9", "A42:H50",
            # 12.44: a ajuda D10:H12 deu lugar a ajuda, pergunta, resposta e orientação.
            "D10:H10", "D11:F11", "G11:H11", "D12:H12"} <= {
        str(m) for m in novo.merged_cells.ranges}
    assert all(not novo[c].protection.locked for c in ("G7", "G8", "G9"))
    assert all(not novo.row_dimensions[n].hidden for n in range(20, 51))


def test_orientador_regra_abertura_nunca_dispensada_e_sem_literal_de_ano():
    # A posicao na abertura do ultimo ciclo e sempre OBRIGATORIO (codigo 1).
    assert orc.DIAGNOSTICO[3][1] == "=1"
    textos = " ".join(t for _l, (_c, t) in orc.CONSTANTES.items())
    assert "YYYY" not in textos and "até o dia atual" not in textos
    assert "mais recentes disponíveis até a data de corte da apuração" in textos
    # dd/mm sem ano e sem TEXT() (formato de TEXT depende do idioma).
    assert "YEAR" not in orc.ESTADO["J38"] and "TEXT(" not in orc.ESTADO["J38"]


# --------------------------------------------------------------------------- #
# Excel real (RUN_EXCEL_INTEGRATION=1): textos dinamicos por cenario
# --------------------------------------------------------------------------- #
excel_real = pytest.mark.skipif(
    os.environ.get("RUN_EXCEL_INTEGRATION") != "1",
    reason="defina RUN_EXCEL_INTEGRATION=1 para executar o Excel COM",
)
PC, FIN, IT = "PC (Pedidos de Compra)", "Financeiro (Mensalidade)", "Itens Consumidos"


@pytest.fixture(scope="module")
def cenarios_excel(tmp_path_factory):
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from test_coleta_118_excel_real import _dados
    from tests._excel_com import excel_privado

    caminho = tmp_path_factory.mktemp("orientador") / "Coleta_orientador.xlsx"
    caminho.write_bytes(gerar_coleta_oficial_preenchida(_dados()))
    casos = {
        "pc_completo": (PC, "Sim", "Não", "Sim"),
        "pc_parcial_aditivos": (PC, "Parcialmente", "Sim", "Sim"),
        "fin_nao_confirmado_nao_sei": (FIN, "Não confirmado", "Não sei", "Sim"),
        "itens": (IT, "Sim", "Não", "Sim"),
        "sem_metodo": ("SELECIONE AQUI", None, None, None),
    }
    with excel_privado() as sessao:
        leituras = _cenarios_no_excel(sessao.app, caminho, casos)
    return leituras


def _cenarios_no_excel(excel, caminho: Path, casos: dict) -> dict:
    """Todo proxy COM vive so aqui; ao retornar, o Excel pode encerrar."""
    from tests._excel_com import com_abrir, com_metodo

    leituras = {}
    livro = com_abrir(excel, caminho.resolve())
    ws = livro.Worksheets("CONTROLE")
    for nome, (metodo, hist, adt, pedidos) in casos.items():
        ws.Unprotect()
        ws.Range("B1").Value = metodo
        ws.Range("B3").Value = datetime(2027, 8, 31)
        ws.Range("D24").Value = hist
        ws.Range("D25").Value = adt
        ws.Range("D27").Value = pedidos
        for coluna in "EFG":                       # C2..C4 sem pedido
            ws.Range(f"{coluna}27").Value = "Não" if pedidos else None
        com_metodo(excel, "CalculateFull")
        leituras[nome] = {
            "ciclo": ws.Range("B2").Text,
            "corte": ws.Range("B3").Value,
            "saida": [linha for linha in ws.Range("A42").Text.splitlines() if linha],
            "ciclos_pedido": ws.Range("F28").Text,
            "status": [ws.Range(f"D{r}").Text for r in range(33, 40)],
            "c1": ws.Range("C1").Text,
        }
    com_metodo(livro, "Close", False)
    return leituras


def _ddmm(valor) -> str:
    return f"{valor.day:02d}/{valor.month:02d}"


@excel_real
def test_excel_pc_historico_completo_sem_aditivos(cenarios_excel):
    r = cenarios_excel["pc_completo"]
    ciclo = r["ciclo"]
    assert ciclo == "C4"
    assert r["saida"] == [
        "Para concluir a apuração, favor informar:",
        "1. os Pedidos de Compra mais recentes disponíveis até a data de corte da "
        "apuração, indicando quais foram pagos/aceitos e quais não foram;",
        f"2. as quantidades remanescentes por item na abertura do {ciclo};",
        f"3. as quantidades remanescentes por item na data de corte ({_ddmm(r['corte'])}), "
        "correspondente à posição atual.",
        "Objetivos da coleta: apurar retroativo, VU por ciclo, VTA e o valor remanescente "
        "atualizado na abertura do último ciclo.",
    ]
    assert r["ciclos_pedido"] == "C1"
    assert r["status"] == ["OBRIGATÓRIO", "NÃO SE APLICA", "DISPENSÁVEL", "OBRIGATÓRIO",
                           "OBRIGATÓRIO", "NÃO SE APLICA", "DISPENSÁVEL"]


@excel_real
def test_excel_historico_parcial_e_aditivos_acrescentam_itens(cenarios_excel):
    r = cenarios_excel["pc_parcial_aditivos"]
    ciclo = r["ciclo"]
    assert r["saida"][2] == ("2. posição física ou evidência equivalente apenas para os "
                             "períodos não cobertos pelo histórico da execução;")
    assert r["saida"][4] == (f"4. os acréscimos e supressões ocorridos desde a abertura do "
                             f"{ciclo}, com item, quantidade e data de efeito;")
    assert r["saida"][-2].startswith("5. as quantidades remanescentes por item na data de corte")
    assert r["status"][2] == "COMPLEMENTAR" and r["status"][5] == "OBRIGATÓRIO"


@excel_real
def test_excel_financeiro_e_itens(cenarios_excel):
    fin = cenarios_excel["fin_nao_confirmado_nao_sei"]
    assert fin["saida"][1].startswith("1. os valores do financeiro por competência")
    assert any("a confirmação de que o histórico da execução cobre" in t for t in fin["saida"])
    assert any("a confirmação sobre acréscimos ou supressões" in t for t in fin["saida"])
    assert fin["status"][2] == "VERIFICAR" and fin["status"][5] == "VERIFICAR"
    itens = cenarios_excel["itens"]
    assert itens["saida"][1].startswith(
        "1. as quantidades remanescentes por item na abertura de cada ciclo anterior")
    assert itens["status"][:3] == ["NÃO SE APLICA", "NÃO SE APLICA", "OBRIGATÓRIO"]


@excel_real
def test_excel_sem_metodo_orienta_selecao(cenarios_excel):
    r = cenarios_excel["sem_metodo"]
    assert r["saida"] == [
        "Selecione primeiro o método de apuração em CONTROLE!B1.",
        "Objetivos da coleta: apurar retroativo, VU por ciclo, VTA e o valor remanescente "
        "atualizado na abertura do último ciclo.",
    ]
    assert r["c1"] == "← Selecione o método de apuração"
