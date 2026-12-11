from __future__ import annotations

from datetime import date
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from _coleta_reajuste import ler_coleta_reajuste
from _coleta_oficial import gerar_coleta_oficial_preenchida
from _efeitos_financeiros_pc import (
    efeito_financeiro_pc,
    reconciliar_inicios_efeito,
)
from _motor_temporal import montar_motor_temporal
from _motor_vta_sombra import _valor_parcela_pc
from _leitor_masterfile_v10 import _ler_itens_pc_v10


ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "templates" / "COLETA_REAJUSTE_OFICIAL.xlsx"


def _por_ciclo(inicio_c1: date | None = date(2024, 4, 18)):
    limites = {
        "C0": (date(2022, 10, 1), date(2023, 9, 30)),
        "C1": (date(2023, 10, 1), date(2024, 9, 30)),
        "C2": (date(2024, 10, 1), date(2025, 9, 30)),
        "C3": (date(2025, 10, 1), date(2026, 9, 30)),
        "C4": (date(2026, 10, 1), date(2027, 9, 30)),
    }
    resultado = {}
    for ciclo, (data_inicio, data_fim) in limites.items():
        ativo = ciclo == "C1"
        resultado[ciclo] = {
            "ciclo": ciclo,
            "data_inicio": data_inicio,
            "data_fim": data_fim,
            "computar_nesta_apuracao": "Sim" if ativo else "Nao",
            "percentual_reajuste": 0.10 if ativo else 0.0,
            "fator_acumulado": 1.10 if ativo else 1.0,
            "inicio_efeito_financeiro": inicio_c1 if ativo else None,
        }
    return resultado


def _pc(numero: str, data_pc: date | None, pago: str = "Nao", ciclo="C1"):
    return {
        "numero_pc": numero,
        "data_pc": data_pc,
        "ciclo": ciclo,
        "valor_pc": 100.0,
        "pc_pago_a_contratada": pago,
        "campos_vta": {
            "pc_pago_a_contratada": pago,
            "elegivel_retroativo_pc": pago == "Sim",
        },
    }


def _classificar(item, por_ciclo=None):
    por = por_ciclo or _por_ciclo()
    resultado = montar_motor_temporal(
        {"ciclos": {"por_ciclo": por}, "itens_pc": {"itens": [item]}, "resumo": {}}
    )
    return resultado.pcs[0]


@pytest.mark.parametrize(
    ("data_pc", "esperado"),
    [
        (date(2024, 4, 10), "Nao"),
        (date(2024, 4, 18), "Sim"),
        (date(2024, 4, 25), "Sim"),
    ],
)
def test_comparacao_usa_dia_exato(data_pc, esperado):
    reg = _por_ciclo()["C1"]
    assert efeito_financeiro_pc(data_pc, "C1", reg) == esperado


def test_pc_anterior_preserva_ciclo_nominal_e_zeros():
    pc = _classificar(_pc("PC-ANTES", date(2024, 4, 10), "Nao"))
    assert pc.ciclo_temporal == "C1"
    assert pc.efeito_financeiro_pc == "Nao"
    assert pc.fator_aplicado == 1.0
    assert pc.valor_devido == 100.0
    assert pc.delta == 0.0
    assert pc.retroativo == 0.0


def test_pc_na_data_e_posterior_aplicam_fator_sem_mudar_ciclo():
    for data_pc in (date(2024, 4, 18), date(2024, 4, 25)):
        pc = _classificar(_pc("PC-EFEITO", data_pc, "Nao"))
        assert pc.ciclo_temporal == "C1"
        assert pc.efeito_financeiro_pc == "Sim"
        assert pc.fator_aplicado == pytest.approx(1.10)
        assert pc.valor_devido == 110.0
        assert pc.delta == 10.0


def test_pago_reconhece_somente_incremento_depois_dos_efeitos():
    antes = _classificar(_pc("PC-PAGO-A", date(2024, 4, 10), "Sim"))
    depois = _classificar(_pc("PC-PAGO-D", date(2024, 4, 18), "Sim"))
    assert antes.retroativo == 0.0
    assert depois.retroativo == 10.0


def test_c0_e_ciclo_fora_da_apuracao_usam_fator_neutro():
    c0 = _classificar(_pc("PC-C0", date(2023, 4, 10), "Nao", "C0"))
    assert c0.ciclo_temporal == "C0"
    assert c0.efeito_financeiro_pc == "Nao"
    assert c0.fator_aplicado == 1.0

    por = _por_ciclo()
    por["C2"]["fator_acumulado"] = 1.25  # historico preservado
    fora = _classificar(_pc("PC-C2", date(2025, 4, 10), "Nao", "C2"), por)
    assert por["C2"]["fator_acumulado"] == 1.25
    assert fora.efeito_financeiro_pc == "Nao"
    assert fora.fator_aplicado == 1.0
    assert fora.delta == 0.0


def test_ciclo_ativo_sem_inicio_bloqueia_sem_retroativo():
    pc = _classificar(_pc("PC-SEM-DATA-CANONICA", date(2024, 4, 18), "Sim"), _por_ciclo(None))
    assert pc.efeito_financeiro_pc is None
    assert pc.fator_aplicado is None
    assert pc.valor_devido is None
    assert pc.retroativo is None
    erros = [a for a in pc.alertas if a["nivel"] == "ERRO_GRAVE"]
    assert any("PC-SEM-DATA-CANONICA" in a["mensagem"] and "C1" in a["mensagem"] for a in erros)


def test_data_pc_invalida_nao_causa_crash_e_fica_indeterminada():
    pc = _classificar(_pc("PC-INVALIDO", None, "Sim"))
    assert pc.ciclo_temporal is None
    assert pc.efeito_financeiro_pc is None
    assert pc.fator_aplicado is None
    assert any(a["codigo"] == "PC_SEM_DATA" for a in pc.alertas)


def test_vta_sombra_usa_valor_historico_independente_do_efeito():
    # Etapa 26C: efeito financeiro governa retroativo, nunca o valor historico.
    base = {"valor_pc": 100.0, "fator_acumulado": 1.10, "valor_atualizado": 110.0}
    assert _valor_parcela_pc({**base, "efeito_financeiro_pc": "Nao"}) == 110.0
    assert _valor_parcela_pc({**base, "efeito_financeiro_pc": "Sim"}) == 110.0
    assert _valor_parcela_pc(base) == 110.0
    # Sem valor_atualizado, deriva do fator historico canonico.
    derivado = {"valor_pc": 100.0, "fator_acumulado": 1.10,
                "efeito_financeiro_pc": "Nao"}
    assert _valor_parcela_pc(derivado) == 110.0
    # Sem base segura: 0.0 (cai em inconsistencia diagnosticada), nunca nominal.
    assert _valor_parcela_pc({"valor_pc": 100.0}) == 0.0


def test_template_usa_l_sem_deslocar_resumos_metadados_e_limite():
    wb = load_workbook(TEMPLATE, data_only=False)
    ws = wb["itens_PC"]
    assert ws["L1"].value == "EFEITO_FINANCEIRO_PC"
    assert ws["M1"].value == "TODOS OS PCs CADASTRADOS POR CICLO"
    assert [ws.cell(2, c).value for c in range(13, 21)] == [
        "CICLO", "QTD. DE PCs", "VALOR ORIGINAL TOTAL",
        "VALOR DOS PCs COM FATOR DO CICLO", "RETROATIVO RECONHECIDO",
        "VALOR EM ANÁLISE - NÃO PAGOS (ÁREA GEST.)", "RETROATIVO POTENCIAL",
        "QTD. COM ALERTA",
    ]
    assert ws["V1"].value == "COMPUTA_VTA"
    assert ws["AC1"].value == "JUSTIFICATIVA_VTA"
    assert wb["parametros"]["H1"].value == "INICIO_EFEITO_FINANCEIRO"
    assert all(str(ws[f"L{r}"].value).startswith("=") for r in range(2, 101))
    # 26G: a grade cobre a capacidade canonica; L101 passou a ter formula.
    assert str(ws["L101"].value).startswith("=")
    assert [str(dv.sqref) for dv in ws.data_validations.dataValidation] == ["G2:G5001"]
    # A regra de linha A2:L5001 continua sendo a primeira da sua faixa e
    # para no primeiro acerto. Outras faixas entraram depois, cada uma com
    # origem documentada em tests/_itens_pc_formatacao_1233.py.
    from tests._itens_pc_formatacao_1233 import REGRAS_ITENS_PC, regras_itens_pc

    assert regras_itens_pc(ws) == REGRAS_ITENS_PC
    linha = next(r for f, r in ws.conditional_formatting._cf_rules.items()
                 if str(f.sqref) == "A2:L5001")
    assert linha[0].stopIfTrue is True


def test_formulas_pc_separam_nominal_reconhecido_analise_e_delta():
    ws = load_workbook(TEMPLATE, data_only=False)["itens_PC"]
    # Etapa 26C: E = fator HISTORICO do ciclo, desacoplado de L (efeito).
    assert 'VLOOKUP(C2,parametros!$A$11:$E$15,5,0)' in ws["E2"].value
    assert "L2" not in ws["E2"].value
    assert "ROUND(D2*E2,2)" in ws["F2"].value
    assert 'L2="Sim",ROUND(F2-D2,2),0' in ws["H2"].value
    # Etapa 27B: G="Nao" OU vazio -> potencial (I/J); somente G="Sim" zera.
    # Coleta 12.0: a decisao "Sim" passou a ser lida da coluna tecnica AD
    # (PC_PAGO_NORMALIZADO, derivada de G sem diferenca de caixa/acento/espaco).
    # A regra 27B e a mesma: so "Sim" zera; "Nao" ou vazio -> potencial.
    ad2 = ws["AD2"].value
    assert ws["AD1"].value == "PC_PAGO_NORMALIZADO"
    assert "G2" in ad2 and '"Sim"' in ad2 and '"Nao"' in ad2
    assert ad2.startswith('=IFERROR(IF(UPPER(TRIM(SUBSTITUTE(G2,CHAR(160)," ")))="","",')
    assert ws["I2"].value.startswith('=IF(AD2="Sim",0,')
    assert "F2" in ws["I2"].value
    assert ws["J2"].value.startswith('=IF(AD2="Sim",0,')
    assert 'L2="Sim",ROUND(F2-D2,2),0' in ws["J2"].value
    assert "INICIO_EFEITO ausente: PC" in ws["K2"].value
    # Etapa 27B: G vazio nao e erro estrutural (AD2 fica ""); texto que nao e
    # Sim nem Nao continua sendo erro (AD2 = "INVALIDO").
    assert 'AD2="INVALIDO"' in ws["K2"].value
    assert "B2>=" in ws["L2"].value
    # M:T: Q soma H; R soma I; S soma J. Valor integral nao vira retroativo.
    assert "$H$2:$H$5001" in ws["Q3"].value
    assert "$I$2:$I$5001" in ws["R3"].value
    assert "$J$2:$J$5001" in ws["S3"].value


def _workbook_upload(
    inicio_h: date | None,
    inicio_meta: date | None,
    *,
    metadado_removido: bool = False,
) -> bytes:
    wb = load_workbook(TEMPLATE, data_only=False)
    ws = wb["itens_PC"]
    ws["A2"] = "PC-UPLOAD"
    ws["B2"] = date(2024, 4, 18)
    ws["D2"] = 100.0
    ws["G2"] = "Sim"
    # O template oficial e limpo; o upload de teste precisa da janela do C1.
    wb["parametros"]["C3"] = date(2023, 10, 1)
    wb["parametros"]["D3"] = date(2024, 9, 30)
    wb["parametros"]["A3"] = "Sim"
    wb["parametros"]["H3"] = inicio_h
    if metadado_removido:
        # §8.2: simula editor de XLSX que removeu a propriedade tecnica.
        wb.properties.keywords = None
    else:
        partes = [] if inicio_meta is None else [f"C1={inicio_meta.isoformat()}"]
        wb.properties.keywords = "CL8US_INICIO_EFEITO:" + ",".join(partes)
    saida = BytesIO()
    wb.save(saida)
    return saida.getvalue()


def test_upload_fonte_ausente_vira_lacuna_e_nao_rejeita():
    # §14: sem inicio de efeito para o ciclo ativo -> INSUFICIENCIA (lacuna),
    # nao inconsistencia. Upload continua valido; nada e inventado.
    ausente = ler_coleta_reajuste(_workbook_upload(None, None))
    assert ausente["valido"] is True
    assert not ausente["pronto_para_consolidar"]
    assert any(
        "PC-UPLOAD" in msg and "C1" in msg
        for msg in ausente["lacunas_apuracao"]
    )
    assert not any(
        "PC-UPLOAD" in msg for msg in ausente["bloqueios_criticos"]
    )
    assert ausente["status_base"] in (
        "ANALISE_PARCIAL_INFORMACOES_INSUFICIENTES",
        "ANALISE_COM_INCONSISTENCIAS",
    )


def test_upload_fontes_divergentes_e_inconsistencia_soft_nao_rejeita():
    # §8.1: ambos existem e divergem -> bloqueia calculo dependente e a
    # formalizacao, mas NAO rejeita o upload global.
    divergente = ler_coleta_reajuste(
        _workbook_upload(date(2024, 4, 18), date(2024, 4, 19))
    )
    assert divergente["valido"] is True
    assert not divergente["pronto_para_consolidar"]
    assert divergente["status_base"] == "ANALISE_COM_INCONSISTENCIAS"
    assert any(
        "inconsistente" in msg.lower() and "C1" in msg
        for msg in divergente["inconsistencias"]
    )


def test_upload_visivel_sem_metadado_passa_com_aviso():
    # §8.2 (teste obrigatorio): remover SOMENTE o metadado CL8US_INICIO_EFEITO,
    # manter parametros!H. O upload DEVE passar (aviso tecnico nao bloqueante).
    payload = _workbook_upload(date(2024, 4, 18), None, metadado_removido=True)
    diag = ler_coleta_reajuste(payload)
    assert diag["valido"] is True
    assert not any(
        "PC-UPLOAD" in msg for msg in diag["bloqueios_criticos"]
    )
    assert any("CL8US_INICIO_EFEITO" in aviso for aviso in diag["avisos"])


def test_fontes_parametros_e_metadado_reconciliam_sem_terceira_fonte():
    wb = load_workbook(BytesIO(_workbook_upload(date(2024, 4, 18), date(2024, 4, 18))))
    inicios, erros, tem_visivel, tem_meta = reconciliar_inicios_efeito(wb)
    assert erros == []
    assert tem_visivel and tem_meta
    assert inicios["C1"] == date(2024, 4, 18)


def test_gerador_persiste_mesma_data_em_parametros_e_metadado():
    dados = {
        "origem": "Reajuste Simples",
        "indice": "IST",
        "data_base_original": "01/02/2023",
        "data_corte": "31/01/2025",
        "ciclos": [{
            "ciclo": "C1",
            "data_inicio": "01/02/2024",
            "data_fim": "31/01/2025",
            "financeiro_inicio": "18/04/2024",
            "percentual_aplicado": 0.10,
            "objeto_analise_atual": True,
            "situacao": "TEMPESTIVO",
        }],
    }
    wb = load_workbook(BytesIO(gerar_coleta_oficial_preenchida(dados)), data_only=False)
    # Regra petrea (etapa 30): H persiste a COMPETENCIA do inicio dos efeitos
    # (primeiro dia do mes); o dia exato do pedido fica na admissibilidade.
    assert wb["parametros"]["H3"].value.date() == date(2024, 4, 1)
    assert wb["parametros"]["H3"].number_format == "mm/yyyy"
    assert "CL8US_INICIO_EFEITO:C1=2024-04-01" in wb.properties.keywords


def test_leitor_recompoe_xls_sem_cache_e_coincide_com_regra_python():
    payload = gerar_coleta_oficial_preenchida({
        "origem": "Reajuste Simples",
        "indice": "IST",
        "data_base_original": "01/02/2023",
        "data_corte": "31/01/2025",
        "ciclos": [{
            "ciclo": "C1",
            "data_inicio": "01/02/2024",
            "data_fim": "31/01/2025",
            "financeiro_inicio": "18/04/2024",
            "percentual_aplicado": 0.10,
            "objeto_analise_atual": True,
        }],
    })
    wb = load_workbook(BytesIO(payload), data_only=False)
    ws = wb["itens_PC"]
    # Regra petrea (etapa 30): a fronteira do efeito e a COMPETENCIA mensal
    # (31/03 antes do efeito de 04/2024; 01/04 ja com efeito).
    for linha, numero, data_pc in (
        (2, "PC-ANTES", date(2024, 3, 31)),
        (3, "PC-DEPOIS", date(2024, 4, 1)),
    ):
        ws[f"A{linha}"] = numero
        ws[f"B{linha}"] = data_pc
        ws[f"D{linha}"] = 100.0
        ws[f"G{linha}"] = "Nao"
    saida = BytesIO()
    wb.save(saida)

    wb_valores = load_workbook(BytesIO(saida.getvalue()), data_only=True)
    leitura = _ler_itens_pc_v10(wb_valores)
    itens = {i["numero_pc"]: i for i in leitura["itens"]}
    assert itens["PC-ANTES"]["ciclo"] == "C1"
    assert itens["PC-ANTES"]["efeito_financeiro_pc"] == "Nao"
    # Etapa 26C: efeito "Nao" zera retroativo/delta, nunca o valor historico.
    assert itens["PC-ANTES"]["fator_acumulado"] == pytest.approx(1.10)
    assert itens["PC-ANTES"]["valor_atualizado"] == 110.0
    assert itens["PC-ANTES"]["delta_potencial"] == 0.0
    assert itens["PC-DEPOIS"]["ciclo"] == "C1"
    assert itens["PC-DEPOIS"]["efeito_financeiro_pc"] == "Sim"
    assert itens["PC-DEPOIS"]["fator_acumulado"] == pytest.approx(1.10)
    assert itens["PC-DEPOIS"]["valor_atualizado"] == 110.0
    assert itens["PC-DEPOIS"]["valor_atualizado_em_analise"] == 110.0
    assert itens["PC-DEPOIS"]["delta_potencial"] == 10.0


def test_regressao_50_pcs_preserva_identidade_ciclo_e_efeito():
    payload = gerar_coleta_oficial_preenchida({
        "origem": "Regressao 50 PCs",
        "indice": "IST",
        "data_base_original": "01/02/2023",
        "data_corte": "31/01/2025",
        "ciclos": [{
            "ciclo": "C1",
            "data_inicio": "01/02/2024",
            "data_fim": "31/01/2025",
            "financeiro_inicio": "18/04/2024",
            "percentual_aplicado": 0.10,
            "objeto_analise_atual": True,
        }],
    })
    wb = load_workbook(BytesIO(payload), data_only=False)
    ws = wb["itens_PC"]
    # Regra petrea (etapa 30): fronteira do efeito por COMPETENCIA — metade
    # dos PCs em 03/2024 (antes do efeito 04/2024) e metade em 04/2024.
    for indice in range(50):
        linha = indice + 2
        ws[f"A{linha}"] = f"PC-{indice + 1:03d}"
        ws[f"B{linha}"] = (
            date(2024, 3, 10) if indice % 2 == 0 else date(2024, 4, 18)
        )
        ws[f"D{linha}"] = 100.0
        ws[f"G{linha}"] = "Nao"
    saida = BytesIO()
    wb.save(saida)
    leitura = _ler_itens_pc_v10(
        load_workbook(BytesIO(saida.getvalue()), data_only=True)
    )
    assert len(leitura["itens"]) == 50
    assert len({i["numero_pc"] for i in leitura["itens"]}) == 50
    assert {i["ciclo"] for i in leitura["itens"]} == {"C1"}
    assert sum(i["efeito_financeiro_pc"] == "Nao" for i in leitura["itens"]) == 25
    assert sum(i["efeito_financeiro_pc"] == "Sim" for i in leitura["itens"]) == 25
    assert leitura["totais"]["total_original"] == 5000.0
    # Etapa 26C: TODOS os PCs do ciclo computado sao atualizados pelo fator
    # historico (50 x 110); o efeito Sim/Nao segue governando so o retroativo.
    assert leitura["totais"]["total_atualizado"] == 5500.0
    assert sum(
        (i["delta_potencial"] or 0.0) for i in leitura["itens"]
    ) == pytest.approx(25 * 10.0)
