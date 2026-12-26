"""RP-1 — retroativo potencial de PCs: apurado sempre, incorporado uma única vez.

Regra primária permanente (docs/REGRAS_PRIMARIAS_CL8US.md):

* o potencial é SEMPRE apurado, demonstrado e destacado;
* integra o VTA por critério prudencial apenas na parte ainda NÃO contemplada
  na execução/saldo atualizados (parcela adicional);
* o potencial de PCs do ciclo vigente já está na valorização desse ciclo
  (abertura, posição física, E3 ou fonte temporal, sempre ao VU atualizado) —
  "já contemplado", não somado de novo;
* negativos: inalterados (visíveis, nunca reduzem o VTA nem compensam positivo).

Demonstração da dupla contagem corrigida (homologação operacional, cenário 02):
PC-011 (R$ 700,00, C4, não pago, fator 1,32). A posição física de C4 já valoriza o
consumo dele a VU x 1,32 = R$ 924,00 (base 700 + reajuste 224); a regra anterior
somava de novo os R$ 224,00 de potencial: VTA 27.106,00 em vez de 26.882,00.
"""
from __future__ import annotations

import io
import warnings
from datetime import date

import pytest
from openpyxl import load_workbook

import _apresentacao_bloqueio_1236 as ab
import _motor_composicao_vta as C
import _potencial_pc_cobertura_1236 as rp1
from _resultado_consolidado import montar_resultado_consolidado
from tests.test_vta_potencial_pc import (
    REMANESCENTE_C2,
    _leitura,
    _pc,
    _provar_composicao,
    _resultado,
)

warnings.filterwarnings("ignore")

AVISO = "não representa valor reconhecido nem autorizado para pagamento"


def _com_data(pc, d):
    pc["data_pc"] = d
    return pc


# ------------------------------------------------------------- motor (Python)
def test_pc_do_ciclo_anterior_nao_pago_e_parcela_adicional():
    comp = C.montar_composicao_vta(_leitura([_pc("C0", 1000.0), _pc("C1", 500.0, potencial=30.0)]))
    assert comp["retroativo_potencial_positivo_apurado"] == 30.0
    assert comp["retroativo_potencial_contemplado"] == 0.0
    assert comp["retroativo_potencial_vta"] == 30.0
    assert comp["tem_potencial_contemplado"] is False
    assert comp["vta_composicao"] == round(1000.0 + 500.0 + REMANESCENTE_C2 + 30.0, 2)
    _provar_composicao(comp)


def test_pc_do_ciclo_vigente_nao_pago_ja_contemplado():
    comp = C.montar_composicao_vta(_leitura([_pc("C0", 1000.0), _pc("C2", 700.0, potencial=70.0)]))
    assert comp["retroativo_potencial_apurado"] == 70.0                 # visível
    assert comp["retroativo_potencial_contemplado"] == 70.0
    assert comp["retroativo_potencial_vta"] == 0.0                      # nada somado de novo
    assert comp["vta_composicao"] == round(1000.0 + REMANESCENTE_C2, 2)
    _provar_composicao(comp)


@pytest.mark.parametrize("ciclo", ["C1", "C2"])
def test_pago_e_nao_pago_resultam_no_mesmo_vta(ciclo):
    """Tudo o mais idêntico: pago (reconhecido) x não pago (potencial) = mesmo VTA."""
    pago = C.montar_composicao_vta(_leitura([_pc("C0", 1000.0), _pc(ciclo, 500.0, reconhecido=50.0)]))
    nao_pago = C.montar_composicao_vta(_leitura([_pc("C0", 1000.0), _pc(ciclo, 500.0, potencial=50.0)]))
    assert pago["vta_composicao"] == nao_pago["vta_composicao"]
    _provar_composicao(pago)
    _provar_composicao(nao_pago)


def test_pc_vigente_anterior_a_abertura_de_referencia_segue_incorporado_com_alerta():
    """Sem cobertura demonstrável o potencial NÃO é eliminado (regra conservadora)."""
    leitura = _leitura([_pc("C0", 1000.0), _com_data(_pc("C2", 700.0, potencial=70.0), date(2023, 12, 20))])
    leitura["referencia_abertura_pc"] = {"data": date(2024, 1, 1), "ciclo": "C2"}
    comp = C.montar_composicao_vta(leitura)
    assert comp["retroativo_potencial_contemplado"] == 0.0
    assert comp["retroativo_potencial_vta"] == 70.0
    # 12.36 (BP8): o consumo anterior à fotografia está fora da abertura/posição
    # valorizada — a base + o reconhecido entram na execução uma única vez (antes
    # da correção a base desse PC ficava fora do VTA) e o potencial segue adicional.
    assert any("fora da abertura/posicao valorizada" in a for a in comp["alertas"])
    antes = [l for l in comp["execucao_por_ciclo"] if "antes da fotografia" in l["descricao"]]
    assert len(antes) == 1 and antes[0]["valor_atualizado"] == 700.0 and antes[0]["valor_base"] == 700.0
    sem_antes = C.montar_composicao_vta(_leitura([_pc("C0", 1000.0), _pc("C2", 700.0, potencial=70.0)]))
    assert comp["vta_composicao"] == round(sem_antes["vta_composicao"] + 700.0 + 70.0, 2)
    _provar_composicao(comp)


def test_pc_vigente_a_partir_da_abertura_de_referencia_contemplado():
    leitura = _leitura([_pc("C0", 1000.0), _com_data(_pc("C2", 700.0, potencial=70.0), date(2024, 1, 1))])
    leitura["referencia_abertura_pc"] = {"data": date(2024, 1, 1), "ciclo": "C2"}
    comp = C.montar_composicao_vta(leitura)
    assert comp["retroativo_potencial_contemplado"] == 70.0
    assert comp["retroativo_potencial_vta"] == 0.0


def test_ciclo_vigente_sem_valorizacao_nada_contemplado():
    assert rp1.cobrir_potencial_vigente([(date(2024, 2, 1), 70.0)], vigente_valorizado=False,
                                        referencia=date(2024, 1, 1)) == (0.0, 0)
    assert rp1.cobrir_potencial_vigente([(date(2024, 2, 1), 70.0), (date(2023, 5, 1), 10.0)],
                                        vigente_valorizado=True,
                                        referencia=date(2024, 1, 1)) == (70.0, 1)
    # Sem referência de abertura: toda a parcela do vigente está na valorização.
    assert rp1.cobrir_potencial_vigente([(None, 70.0)], vigente_valorizado=True,
                                        referencia=None) == (70.0, 0)


@pytest.mark.parametrize("xls", [0.0, None, 69.98])
def test_prova_dupla_excel_python_divergente_fecha_a_composicao(xls):
    leitura = _leitura([_pc("C0", 1000.0), _pc("C2", 700.0, potencial=70.0)])
    leitura["potencial_pc_cobertura_1236"] = {"instalado": True, "contemplado": xls}
    comp = C.montar_composicao_vta(leitura)
    assert comp["disponivel"] is False
    assert "diverge entre Excel" in comp["motivo"]
    assert comp["vta_composicao"] is None


def test_prova_dupla_convergente_emite():
    leitura = _leitura([_pc("C0", 1000.0), _pc("C2", 700.0, potencial=70.0)])
    leitura["potencial_pc_cobertura_1236"] = {"instalado": True, "contemplado": 70.0}
    comp = C.montar_composicao_vta(leitura)
    assert comp["disponivel"] is True and comp["retroativo_potencial_contemplado"] == 70.0


def test_negativo_inalterado_e_nao_compensa_positivo_contemplado():
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, potencial=-40.0), _pc("C2", 700.0, potencial=70.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    assert comp["retroativo_potencial_apurado"] == 30.0
    assert comp["retroativo_potencial_positivo_apurado"] == 70.0
    assert comp["retroativo_potencial_negativo"] == -40.0
    assert comp["retroativo_potencial_contemplado"] == 70.0
    assert comp["retroativo_potencial_vta"] == 0.0
    assert comp["vta_composicao"] == comp["vta_sem_potencial"]          # negativo não reduz
    _provar_composicao(comp)


def test_pc_posterior_ao_corte_ou_excluido_fica_fora_de_tudo():
    pcs = [_pc("C0", 1000.0), _pc("C2", 700.0, potencial=70.0, dentro_do_corte=False),
           _pc("C2", 800.0, potencial=80.0, entra="Nao")]
    comp = C.montar_composicao_vta(_leitura(pcs))
    assert comp["retroativo_potencial_positivo_apurado"] == 0.0
    assert comp["retroativo_potencial_contemplado"] == 0.0
    assert comp["retroativo_potencial_vta"] == 0.0


# --------------------------------------------- consolidado e documentos (RP-1)
def test_consolidado_distingue_apurado_contemplado_e_adicional():
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, potencial=30.0), _pc("C2", 700.0, potencial=90.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    resultado = _resultado(comp)
    resultado["totais_canonicos_pc"]["ate_o_corte"]["delta_potencial"] = 120.0
    cons = montar_resultado_consolidado(resultado, {})
    assert cons["retroativo_potencial_apurado"] == 120.0            # sempre visível
    assert cons["retroativo_potencial_contemplado"] == 90.0
    assert cons["retroativo_potencial_vta"] == 30.0
    assert cons["tem_potencial_contemplado"] is True
    assert cons["vta"] == round(cons["vta_sem_potencial"] + 30.0, 2)
    frase = cons["frase_parcela_potencial"]
    assert "não é somado de novo" in frase and AVISO in frase


def test_consolidado_sem_parcela_adicional_mantem_potencial_visivel():
    comp = C.montar_composicao_vta(_leitura([_pc("C0", 1000.0), _pc("C2", 700.0, potencial=70.0)]))
    resultado = _resultado(comp)
    resultado["totais_canonicos_pc"]["ate_o_corte"]["delta_potencial"] = 70.0
    cons = montar_resultado_consolidado(resultado, {})
    assert cons["tem_parcela_potencial"] is False
    assert cons["tem_potencial_contemplado"] is True
    assert cons["retroativo_potencial_apurado"] == 70.0
    assert "R$ 70,00" in cons["frase_parcela_potencial"]


def test_despacho_e_termo_distinguem_as_tres_medidas():
    from _templates_documentos import _texto_parcela_potencial
    texto = _texto_parcela_potencial({
        "vta_retroativo_potencial": 0.0, "vta_retroativo_potencial_apurado": 224.0,
        "vta_retroativo_potencial_contemplado": 224.0, "vta_tem_parcela_potencial": False,
    })
    assert "224,00" in texto and "não são somados novamente" in texto and AVISO in texto
    # Sem contemplado: regra anterior intacta (parcela adicional = todo o positivo).
    anterior = _texto_parcela_potencial({"vta_retroativo_potencial": 30.0,
                                         "vta_tem_parcela_potencial": True})
    assert "inclui" in anterior and "30,00" in anterior


def test_regra_primaria_registrada_nas_instrucoes_tecnicas():
    from pathlib import Path
    doc = (Path(__file__).resolve().parents[1] / "docs" / "REGRAS_PRIMARIAS_CL8US.md").read_text(
        encoding="utf-8")
    for trecho in ("RP-1", "uma única vez", "já contemplad", "parcela adicional",
                   "sempre", "negativ", AVISO):
        assert trecho in doc, trecho
    # Instruções técnicas do projeto apontam para a regra primária.
    leia_me = (Path(__file__).resolve().parents[1] / "README.txt").read_text(encoding="utf-8")
    assert "docs/REGRAS_PRIMARIAS_CL8US.md" in leia_me and "RP-1" in leia_me


# ------------------------------------------------- Coleta gerada (runtime)
@pytest.fixture(scope="module")
def coletas():
    from _coleta_oficial import obter_coleta_oficial_bytes
    com = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    mp = pytest.MonkeyPatch()
    mp.setattr(rp1, "instalar_cobertura_potencial_pc", lambda wb: None)
    mp.setattr(ab, "instalar_apresentacao_bloqueio", lambda wb: None)
    try:
        sem = load_workbook(io.BytesIO(obter_coleta_oficial_bytes()))
    finally:
        mp.undo()
    return com, sem


def test_coleta_area_bp_t39_t47(coletas):
    com, _ = coletas
    m = com["MEMORIA_RESULTADOS"]
    for addr, formula in rp1.formulas_memoria().items():
        if addr == "BP3":
            # A linha vazia 20 da Coleta 12.24 deslocou a confirmação de PCs.
            assert formula.count('CONTROLE!$G$29="Sim"') == 1
            formula = formula.replace('CONTROLE!$G$29="Sim"', 'CONTROLE!$G$30="Sim"')
        assert m[addr].value == formula, addr
    assert m.column_dimensions["BP"].hidden
    assert m["T39"].value == "=ROUND($BP$5,2)"
    assert m["T47"].value == "=ROUND($T$41-$BP$2,2)"
    assert com["itens_PC"]["S19"].value == rp1._S19


def test_coleta_apresentacao_so_envolve_a_formula_homologada(coletas):
    from tests._camada_1244 import com_continuidade, sem_continuidade
    com, sem = coletas

    def sob_1244(aba, addr, envolver):
        """A 12.44 envolve por fora, nas duas Coletas: retira, aplica a camada testada e repõe."""
        if aba != "RESULTADOS":
            return envolver(sem[aba][addr].value)
        return com_continuidade(addr, envolver(sem_continuidade(addr, sem[aba][addr].value)))
    for (aba, addr) in rp1.ENVOLTORIOS:
        assert com[aba][addr].value == sob_1244(aba, addr, lambda f: rp1.envolver(aba, addr, f)), (aba, addr)
    for aba, addr, antigo, novo in rp1._TROCAS:
        assert novo in com[aba][addr].value and antigo not in com[aba][addr].value, (aba, addr)
    for (aba, addr) in ab.CELULAS_DECLARADAS:
        assert com[aba][addr].value == sob_1244(aba, addr, ab.envolver), (aba, addr)


def test_todo_consumidor_de_t39_e_conhecido(coletas):
    """T39 passou a ser só a parcela ADICIONAL: cada consumidor foi revisto (RP-1).

    Um consumidor novo precisa decidir se quer o adicional (T39) ou o positivo
    apurado (BP2) — o teste obriga essa decisão.
    """
    com, _ = coletas
    achados = set()
    for ws in com.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                if "RETROATIVO_POTENCIAL_VTA" in v or "MEMORIA_RESULTADOS!$T$39" in v or (
                        ws.title == "MEMORIA_RESULTADOS" and "$T$39" in v):
                    achados.add((ws.title, c.coordinate))
    assert achados == {
        ("MEMORIA_RESULTADOS", "T25"), ("MEMORIA_RESULTADOS", "T66"), ("MEMORIA_RESULTADOS", "T67"),
        ("itens_PC", "M19"), ("itens_PC", "S19"),
        ("RESULTADOS", "B10"), ("RESULTADOS", "D9"), ("RESULTADOS", "D10"),
        ("RESULTADOS_DETALHE", "A6"), ("RESULTADOS_DETALHE", "C8"), ("RESULTADOS_DETALHE", "E8"),
        ("RESULTADOS_DETALHE", "B61"), ("RESULTADOS_DETALHE", "B62"), ("RESULTADOS_DETALHE", "B84"),
        ("RESULTADOS_DETALHE", "C84"), ("RESULTADOS_DETALHE", "C86"),
        # R2 (12.37): a fotografia da referência oficial dos PCs reproduz B26 — usa a
        # mesma composição de T25 (adicional T39, RP-1), nunca o positivo apurado.
        ("GRAFICOS", "F60"), ("GRAFICOS", "F61"), ("GRAFICOS", "F62"),
        ("GRAFICOS", "F63"), ("GRAFICOS", "F64"), ("GRAFICOS", "F65"),
    }, sorted(achados)


def test_instalacao_idempotente_e_fail_closed(coletas):
    com, sem = coletas
    antes = {(ws.title, c.coordinate): c.value for ws in com.worksheets for row in ws.iter_rows()
             for c in row if c.value is not None}
    rp1.instalar_cobertura_potencial_pc(com)
    ab.instalar_apresentacao_bloqueio(com)
    depois = {(ws.title, c.coordinate): c.value for ws in com.worksheets for row in ws.iter_rows()
              for c in row if c.value is not None}
    assert antes == depois
    sem["MEMORIA_RESULTADOS"]["T39"] = "=ROUND(SUM($T$42:$T$45),2)"
    with pytest.raises(ValueError, match="T39"):
        rp1.instalar_cobertura_potencial_pc(sem)
    assert sem["MEMORIA_RESULTADOS"]["BP1"].value is None        # nada escrito
    c17 = sem["RESULTADOS"]["C17"].value
    sem["RESULTADOS"]["C19"] = 123
    with pytest.raises(ValueError, match="C19"):
        ab.instalar_apresentacao_bloqueio(sem)
    assert sem["RESULTADOS"]["C17"].value == c17                 # nada escrito


def test_linha_potencial_cita_so_os_ciclos_da_parcela_adicional():
    pcs = [_pc("C0", 1000.0), _pc("C1", 500.0, potencial=30.0), _pc("C2", 700.0, potencial=90.0)]
    comp = C.montar_composicao_vta(_leitura(pcs))
    (linha,) = [l for l in comp["linhas"] if l.get("natureza") == "POTENCIAL"]
    assert linha["ciclo"] == "C1" and linha["valor_atualizado"] == 30.0


def _quadro_termo(potencial_apurado, adicional, contemplado):
    from docx import Document
    from test_pc_ux_1 import _caso_sintetico_consolidacao, _leitura_documental
    from _templates_documentos import _extrair_dados, _ta_secao2_pc
    dados = _extrair_dados(_leitura_documental(_caso_sintetico_consolidacao()), None)
    dados["situacao_retroativos_pc"]["potencial"] = potencial_apurado
    dados["situacao_retroativos_pc"]["por_ciclo"] = {}
    dados["vta_retroativo_potencial"] = adicional
    dados["vta_tem_parcela_potencial"] = bool(adicional)
    dados["vta_retroativo_potencial_contemplado"] = contemplado
    doc = Document()
    _ta_secao2_pc(doc, dados)
    item_24 = next(p.text for p in doc.paragraphs if p.text.startswith("2.4."))
    (quadro,) = [t for t in doc.tables if t.rows[0].cells[0].text == "Natureza"]
    return item_24, [[c.text for c in r.cells] for r in quadro.rows[2:]]


def test_termo_quadro_sem_parcela_adicional_mantem_potencial_visivel():
    """Cenário 02: apurado 224 = já contemplado; adicional 0 — continua no Termo."""
    item_24, linhas = _quadro_termo(224.0, 0.0, 224.0)
    assert "R$ 224,00 refere-se a Pedidos de Compra do ciclo vigente" in item_24
    assert "a parcela potencial adicional incorporada é de R$ 0,00" in item_24
    assert linhas == [["retroativo potencial", "R$ 224,00",
                       "Sim, já refletido na execução/saldo atualizados", "Não",
                       "Aguardando validação pela área gestora"]]


def test_termo_quadro_discrimina_adicional_contemplado_e_apurado():
    """V3: apurado 334 = já contemplado 224 (C4) + adicional 110 (C3), uma vez cada."""
    item_24, linhas = _quadro_termo(334.0, 110.0, 224.0)
    assert "corresponde a R$ 110,00" in item_24 and "R$ 224,00 refere-se" in item_24
    assert linhas == [
        ["retroativo potencial adicional", "R$ 110,00", "Sim", "Não",
         "Aguardando validação pela área gestora"],
        ["retroativo potencial já contemplado (ciclo vigente)", "R$ 224,00",
         "Sim, já refletido na execução/saldo atualizados", "Não",
         "Aguardando validação pela área gestora"],
        # R8 (12.37): rótulo do POSITIVO apurado (mesmo valor; o líquido técnico não é apresentado).
        ["retroativo potencial positivo apurado", "R$ 334,00",
         "Sim, uma única vez (já contemplado + adicional)", "Não",
         "Valor apurado = já contemplado + parcela adicional"],
    ]
