"""Gate de upload da guia nova no mesmo entry point utilizado pela aplicação."""
from datetime import date
from io import BytesIO

import pytest
from openpyxl import load_workbook

from _coleta_oficial import ABAS_COLETA_GERADA, gerar_coleta_oficial_preenchida
from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
from _seguranca_xlsx import XlsxLimiteError, XlsxEstruturaError


@pytest.fixture(scope="module")
def payload():
    return gerar_coleta_oficial_preenchida({
        "origem": "Teste integração guia",
        "indice": "IST",
        "data_base_original": "01/08/2022",
        "data_corte": date(2026,12,7),
        "ciclos": [{
            "ciclo": "C4",
            "data_inicio": date(2026,8,1),
            "data_fim": date(2027,7,31),
            "data_pedido": date(2026,8,1),
            "financeiro_inicio": date(2026,8,1),
            "percentual_aplicado": 0.0444,
            "objeto_analise_atual": True,
        }],
    })


def _alterar(payload, alterar):
    w=load_workbook(BytesIO(payload))
    alterar(w)
    b=BytesIO()
    w.save(b)
    w.close()
    return b.getvalue()


def test_upload_real_da_coleta_gerada_com_guia(payload):
    w=load_workbook(BytesIO(payload))
    assert w.sheetnames==ABAS_COLETA_GERADA
    assert w["GRAFICOS"].sheet_state=="visible"
    w.close()
    resultado,diagnostico=processar_coleta_oficial_runtime(payload)
    assert diagnostico["valido"]
    assert diagnostico["processamento_progressivo"]
    assert resultado["ok"]
    # Não exigir cache do Excel para aceitar o upload estrutural.
    assert resultado.get("previa_vta_formalizado",{}).get("selecionada") is False


def test_upload_real_com_uma_planilha_padrao_vazia(payload):
    arquivo=_alterar(payload,lambda w:w.create_sheet("Planilha1"))
    _,diag=processar_coleta_oficial_runtime(arquivo)
    assert diag["valido"]


def test_upload_real_sem_guia_de_apoio(payload):
    def remover(w):
        w.remove(w["GRAFICOS"])
        # Ausência de guia não invalida dados nem fórmulas do motor original.
    arquivo=_alterar(payload,remover)
    resultado,diag=processar_coleta_oficial_runtime(arquivo)
    assert diag["valido"]
    assert not resultado.get("previa_vta_formalizado")
    assert not resultado.get("conferencia_vta_financeiro")


@pytest.mark.parametrize("violacao",["aba_desconhecida","linha","coluna","oculta","planilha_preenchida"])
def test_upload_real_rejeita_excecoes_fora_da_guia(payload,violacao):
    def alterar(w):
        if violacao=="aba_desconhecida":
            w.create_sheet("EXTRA")
        elif violacao=="linha":
            w["GRAFICOS"]["A81"]="fora"  # limite 12.14: 80 linhas (gráfico 04)
        elif violacao=="coluna":
            w["GRAFICOS"]["K1"]="fora"
        elif violacao=="oculta":
            w["GRAFICOS"].sheet_state="hidden"
        else:
            w.create_sheet("Planilha1")["A1"]="não vazia"
    arquivo=_alterar(payload,alterar)
    # O leitor converte o erro de segurança em ValueError com a mensagem
    # original; ambos os caminhos são rejeição, nunca aceitação silenciosa.
    with pytest.raises((ValueError,XlsxLimiteError,XlsxEstruturaError),match="limites de segurança|estrutura interna não permitida"):
        processar_coleta_oficial_runtime(arquivo)


def test_compatibilidade_nome_legado(payload):
    arquivo=_alterar(payload,lambda w:setattr(w["GRAFICOS"],"title","GUIA_VISUAL"))
    _,diag=processar_coleta_oficial_runtime(arquivo)
    assert diag["valido"]


def test_rejeita_duas_abas_visuais(payload):
    arquivo=_alterar(payload,lambda w:w.create_sheet("GUIA_VISUAL"))
    with pytest.raises((ValueError,XlsxLimiteError,XlsxEstruturaError)):
        processar_coleta_oficial_runtime(arquivo)
