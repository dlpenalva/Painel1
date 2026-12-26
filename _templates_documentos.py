"""Geradores de documentos administrativos/juridicos em DOCX.

Gera o Despacho Saneador e a Minuta de Termo de Apostilamento a partir dos
dados canonicos do Objeto Processo de Reajuste. Nao recalcula valores — apenas
apresenta os dados ja consolidados pelos motores oficiais, em LINGUAGEM
ADMINISTRATIVA (nunca expoe vocabulario de implementacao do XLS/Python).

Campos manuais ausentes recebem o marcador [PREENCHER: <descricao>] com
destaque amarelo. Ausencia de dado automatico nunca vira zero.

Nenhum arquivo entregue pode conter emoji/pictograma (sanitizacao no output).

Interface publica:
    gerar_despacho_saneador(leitura_ou_objeto, identificacao, campos_manuais) -> bytes
    gerar_termo_apostila(leitura_ou_objeto, identificacao, campos_manuais) -> bytes
    diagnosticar_campos_manuais(leitura_ou_objeto, identificacao, campos_manuais) -> list[dict]
"""
from __future__ import annotations

import re
from datetime import datetime
from io import BytesIO
from typing import Any

from docx import Document
from docx.enum.table import WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph

from _sumario_executivo import (
    NAO_HOUVE_PEDIDO,
    NAO_INFORMADO,
    formatar_moeda as _formatar_moeda_base,
    formatar_preco_unitario,
    montar_dados_sumario_executivo,
    texto_percentual_fator,
    _num_ou_none,
)
from _objeto_processo_reajuste import (
    montar_objeto_processo_reajuste,
    obter_objeto_processo_reajuste,
)
from _reajuste_utils import (
    FRASE_SEM_CICLOS_COMPUTADOS,
    expressao_quantidade_ciclos,
    gerado_em_brasilia,
    tem_sem_pedido,
)
from _sanitizacao_documental import remover_emojis_leve
from _metodo_apuracao import normalizar_metodo
from _retroativo_itens import MENSAGEM_AUSENTE, RETROATIVO_PENDENTE, com_divergencia

# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------

def formatar_moeda(valor: Any) -> str:
    """Valor negativo com o sinal antes da moeda: −R$ 384,00."""
    texto = _formatar_moeda_base(valor)
    return f"−{texto[1:]}" if texto.startswith("-") else texto


PREENCHER_TAG = "[PREENCHER: {}]"
# Despacho Saneador: pendencias e adequacao orcamentaria (modelo aprovado).
PREENCHER_PENDENCIA_TAG = "[PREENCHER, EM CASO DE PENDÊNCIA]"
# Secao 6 do MODELO em branco: orientacao neutra, sem afirmar existencia nem
# ausencia de pendencias.
TEXTO_PENDENCIAS_MODELO = (
    "Registrar abaixo as pendências identificadas na análise, quando houver. "
    "Caso não existam pendências, registrar expressamente essa condição."
)
FRASE_SEM_PENDENCIAS = "Não existem pendências nesta data."
TEXTO_EXERCICIOS_SUBSEQUENTES = (
    "Os valores eventualmente previstos para exercícios subsequentes "
    "permanecem sujeitos à confirmação pela gerência competente nos "
    "respectivos instrumentos orçamentários. Quando a própria manifestação "
    "financeira condicionar esses valores à aprovação, publicação ou "
    "disponibilização do instrumento orçamentário correspondente, eles terão "
    "caráter de previsão ou programação, não representando, por si só, "
    "disponibilidade ou reserva orçamentária já constituída."
)
COR_NEGATIVO = RGBColor(0xC0, 0x00, 0x00)
_LETRAS = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"


def _fmt_pct_doc(valor: Any) -> str:
    """Formata percentual documental com exatamente duas casas decimais.

    Entrada no formato decimal canonico (0.0421 -> '4,21%').
    """
    numero = _num_ou_none(valor)
    if numero is None:
        return NAO_INFORMADO
    texto = f"{numero * 100:.2f}".replace(".", ",")
    return f"{texto}%"


def _indice_amigavel_doc(indice: Any) -> str | None:
    """Nome amigavel do indice, sem expor codigo tecnico (SGS-433/189/DIMAC).

    Retorna None quando indefinido, para que o chamador use marcador manual.
    """
    texto = remover_emojis_leve(indice).strip()
    if not texto or texto == NAO_INFORMADO:
        return None
    norm = texto.upper()
    if norm.startswith("IST"):
        # user-facing IST (Anatel); legado "IST (Série Local)" ainda reconhecido.
        return "IST (Anatel)"
    if norm.startswith("ICTI"):
        return "ICTI (Ipeadata)"
    if norm.startswith("IPCA"):
        return "IPCA"
    if norm.startswith("IGP"):
        return "IGP-M"
    if norm.startswith("INPC"):
        return "INPC"
    import re as _re
    limpo = _re.sub(r"\s*\[[^\]]*\]\s*", " ", texto)      # remove "[SGS-433]"
    limpo = _re.sub(r"\s*\(\s*\d+\s*\)\s*$", "", limpo)   # remove "(433)"
    return limpo.strip() or None


CAMPOS_MANUAIS_DESPACHO = [
    ("contrato", "Numero do contrato", "despacho"),
    ("empresa_contratada", "Nome da empresa contratada", "despacho"),
    ("objeto_contrato", "Objeto resumido do contrato", "despacho"),
    ("vigencia_ate", "Data final da vigencia contratual", "despacho"),
    ("tipo_atualizacao", "Tipo da atualizacao contratual", "despacho"),
    ("processo_pleito", "Referencias do pleito da contratada", "despacho"),
    ("referencia_analise", "Referencia onde o resultado da analise consta", "despacho"),
    ("memoria_calculo_ref", "Referencia da memoria de calculo", "despacho"),
    ("adequacao_orcamentaria_ref", "Referencia da adequacao orcamentaria", "despacho"),
    ("regularidade_ref", "Referencia das certidoes de regularidade", "despacho"),
    ("regularidade_situacao", "Situacao da regularidade da contratada", "despacho"),
    ("concordancia_ref", "Referencia da manifestacao de concordancia da contratada", "despacho"),
    ("concordancia_situacao", "Situacao da concordancia da contratada", "despacho"),
    ("garantia_situacao", "Situacao da garantia contratual", "despacho"),
    ("docs_desatualizados", "Lista de documentos a desconsiderar (opcional)", "despacho"),
    ("pendencias_complemento", "Complemento manual das pendencias (opcional)", "despacho"),
]

CAMPOS_MANUAIS_TERMO = [
    ("contrato", "Numero do contrato", "termo"),
    ("empresa_contratada", "Nome/qualificacao da empresa contratada", "termo"),
    ("clausula_reajuste", "Clausula contratual do reajuste", "termo"),
    ("deliberacao_institucional",
     "Deliberacao institucional aplicavel (opcional)", "termo"),
    ("instrumentos_posteriores",
     "Instrumentos posteriores considerados (opcional)", "termo"),
    ("representante_telebras_1_nome", "Nome do 1o representante da Telebras", "termo"),
    ("representante_telebras_1_matricula", "Matricula do 1o representante", "termo"),
    ("representante_telebras_2_cargo", "Cargo do 2o representante da Telebras", "termo"),
    ("representante_telebras_2_matricula", "Matricula do 2o representante", "termo"),
    ("solicitacao_data", "Data da solicitacao da contratada", "termo"),
    ("solicitacao_ref", "Referencia documental da solicitacao da contratada", "termo"),
    ("memoria_calculo_ref", "Referencia da memoria de calculo", "termo"),
    ("concordancia_ref", "Referencia da manifestacao de concordancia da contratada", "termo"),
    ("regularidade_ref", "Referencia das certidoes de regularidade", "termo"),
    ("adequacao_orcamentaria_ref", "Referencia da adequacao orcamentaria", "termo"),
    ("processo_ref", "Numero do processo de instrucao", "termo"),
    ("valor_pago_efetivo", "Valor pago efetivo (quando nao apurado automaticamente)", "termo"),
    ("valor_teorico", "Valor devido apos o reajuste (quando nao apurado automaticamente)", "termo"),
    ("valor_original_contrato", "Valor original do contrato", "termo"),
    ("local_data", "Data (ex.: 20/07/2026)", "termo"),
]

TODOS_CAMPOS_MANUAIS = list(
    {c[0]: c for c in CAMPOS_MANUAIS_DESPACHO + CAMPOS_MANUAIS_TERMO}.values()
)

# Campos que sao opcionais (nao entram como pendencia critica no diagnostico).
_CAMPOS_OPCIONAIS = {
    "docs_desatualizados", "pendencias_complemento", "valor_pago_efetivo",
    "valor_teorico", "deliberacao_institucional", "instrumentos_posteriores",
}


# ---------------------------------------------------------------------------
# Helpers XML / DOCX
# ---------------------------------------------------------------------------

# Etapa 26H — politica documental da PREVIA: numero XLS oficial sem resultado
# definitivo e exibido como "R$ x — PREVIA", com highlight verde somente na
# palavra PREVIA. Nunca declara VALIDADO nem resolve a divergencia (26C).
ROTULO_PREVIA = "PRÉVIA"
SUFIXO_PREVIA = f" — {ROTULO_PREVIA}"
COR_HIGHLIGHT_PREVIA = "green"


def _vta_texto_doc(dados: dict) -> str:
    """Texto documental do VTA: valor oficial, PREVIA do XLS, ou vazio."""
    vta = dados.get("vta")
    if vta is not None:
        return formatar_moeda(vta)
    vta_previa = dados.get("vta_previa")
    if vta_previa is not None:
        return f"{formatar_moeda(vta_previa)}{SUFIXO_PREVIA}"
    return ""


def _texto_comparacao_valor_contratual(dados: dict, *, despacho: bool = False) -> str:
    """Comparacao documental opcional: nunca altera o VTA ou o retroativo."""
    from math import isfinite
    if dados.get("_modo_branco"):
        return ""
    historico = dados.get("historico_valor_contratual") or {}
    anterior = _num_ou_none(historico.get("valor_formalizado_anterior"))
    novo = _num_ou_none(dados.get("vta"))
    if anterior is None or novo is None or not isfinite(anterior) or not isfinite(novo) or anterior <= 0 or novo <= 0:
        return ""
    valor_anterior = formatar_moeda(anterior)
    if historico.get("origem") == "informado":
        referencia = " ".join(str(historico.get("instrumento_referencia") or "").split())
        if referencia:
            valor_anterior += f" (referência: {referencia})"
    if dados.get("vta_tem_parcela_potencial") or _contemplado(dados):
        return (
            f"O valor total anteriormente formalizado do Contrato era de {valor_anterior}. "
            f"O Valor Total Atualizado apurado corresponde a {formatar_moeda(novo)}, "
            "incluída a parcela de natureza potencial, conforme discriminada neste documento."
        )
    if despacho:
        return (
            f"O valor total anteriormente formalizado do Contrato era de {valor_anterior} "
            f"e o Valor Total Atualizado apurado corresponde a {formatar_moeda(novo)}."
        )
    return (
        f"O valor total do Contrato passa de {valor_anterior} "
        f"para {formatar_moeda(novo)}."
    )


_ORDINAIS = {"C1": "primeiro", "C2": "segundo", "C3": "terceiro", "C4": "quarto"}


def _dados_continuidade(dados_op: dict) -> dict:
    """Parcelas prontas da modalidade do último VTA formalizado; {} nas demais."""
    previa = dados_op.get("previa_vta_formalizado") or {}
    ajuste, conferencia = previa.get("ajuste_historico"), previa.get("conferencia_cruzada")
    if not previa.get("modo_integrado") or not (ajuste or conferencia):
        return {}
    pct = ((dados_op.get("parametros_v10") or {}).get("por_ciclo")) or {}
    ciclos = [c for c in previa.get("ciclos_apurados") or []
              if _num_ou_none((pct.get(c) or {}).get("percentual_reajuste")) != 0]
    return {"ajuste": ajuste or {}, "conferencia": conferencia or {}, "base": previa.get("base"), "ciclos": ciclos,
            "movimentos": previa.get("movimentos"), "impacto": previa.get("impacto"), "valor": previa.get("valor")}


def _texto_reajustes_dos_ciclos(ciclos: list[str]) -> str:
    """'do reajuste referente ao terceiro ciclo contratual (C3)', no singular ou no plural."""
    nomes = [f"{_ORDINAIS.get(c, c)} ciclo contratual ({c})" for c in ciclos]
    if not nomes:
        return "do reajuste em análise"
    if len(nomes) == 1:
        return f"do reajuste referente ao {nomes[0]}"
    return "dos reajustes referentes ao " + ", ao ".join(nomes[:-1]) + f" e ao {nomes[-1]}"


def _paragrafos_ajuste_termo(dados: dict) -> list[str]:
    """Subitens 3.X do Termo: só com a adequação metodológica aplicada e VTA oficial."""
    cont = dados.get("continuidade_vta") or {}
    ajuste = cont.get("ajuste") or {}
    vta = _num_ou_none(dados.get("vta"))
    if dados.get("_modo_branco") or not ajuste.get("aplicado") or vta is None:
        return []
    if ajuste.get("sobre_valor_integral"):
        # C0 só é citado quando o primeiro reajuste recomposto é o do C1.
        c0 = " (C0)" if (ajuste.get("ciclos") or [""])[0] == "C1" else ""
        metodologia = (
            "A metodologia anterior aplicou o reajuste sobre o valor integral do contrato, inclusive "
            f"sobre as parcelas executadas antes do início dos efeitos financeiros dos reajustes{c0}. "
            "A metodologia atual considera, em cada ciclo, apenas as parcelas executadas a partir da "
            "respectiva data de efeito e os quantitativos remanescentes.")
        origem = "Em decorrência dessa adequação metodológica"
    else:
        metodologia = (
            "Os reajustes anteriormente formalizados foram recompostos considerando, em cada ciclo, apenas "
            "as parcelas executadas a partir da respectiva data de efeito e os quantitativos remanescentes.")
        origem = "Em decorrência dessa recomposição"
    outros = " e das alterações contratuais ainda não incorporadas" if round(cont.get("movimentos") or 0, 2) else ""
    ligacao = ", " if outros else " e "
    return [
        metodologia,
        f"{origem}, procede-se à redução de {formatar_moeda(ajuste['valor_deduzido'])} no valor global do "
        f"contrato, conforme memória de cálculo.",
        f"Em razão da redução mencionada no item anterior{ligacao}{_texto_reajustes_dos_ciclos(cont['ciclos'])}"
        f"{outros}, o valor total atualizado do contrato passa de {formatar_moeda(cont['base'])} "
        f"para {formatar_moeda(vta)}.",
    ]


def _set_highlight(run, cor: str = "yellow") -> None:
    rPr = run._r.get_or_add_rPr()
    highlight = OxmlElement("w:highlight")
    highlight.set(qn("w:val"), cor)
    rPr.append(highlight)


def _repetir_cabecalho(tabela) -> None:
    tr = tabela.rows[0]._tr
    trPr = tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)


def _adicionar_run(p, texto: str, negrito: bool = False, tamanho: int = 11,
                   cor: RGBColor | None = None, italico: bool = False) -> Any:
    run = p.add_run(remover_emojis_leve(texto))
    run.bold = negrito
    run.italic = italico
    run.font.name = "Calibri"
    run.font.size = Pt(tamanho)
    if cor:
        run.font.color.rgb = cor
    return run


def _titulo_secao(doc: Document, texto: str, tamanho: int = 11,
                  alinhamento=WD_ALIGN_PARAGRAPH.LEFT) -> Any:
    p = doc.add_paragraph()
    p.alignment = alinhamento
    # Titulo de secao nunca fica sozinho no fim da pagina.
    p.paragraph_format.keep_with_next = True
    _adicionar_run(p, texto, negrito=True, tamanho=tamanho)
    return p


def _titulo_quadro(
    doc: Document,
    texto: str,
    *,
    negrito: bool = True,
    italico: bool = False,
) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # O titulo acompanha a tabela: nunca fica sozinho no fim da pagina (mesma
    # regra do titulo de quadro do Despacho Saneador).
    p.paragraph_format.keep_with_next = True
    _adicionar_run(
        p, texto, negrito=negrito, italico=italico, tamanho=10
    )


# VTA-POT-1: amarelo-palha muito claro, o mesmo do XLS, da web e do PDF.
# Destaca APENAS a linha da parcela POTENCIAL — nunca o total, nunca vermelho.
COR_SHADING_POTENCIAL = "FFF4CC"


def _sombrear_celula(celula, cor: str) -> None:
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), cor)
    celula._tc.get_or_add_tcPr().append(shd)


def _sombrear_linha(row, cor: str) -> None:
    """Aplica sombreamento suave a uma linha de tabela (somente apresentacao)."""
    for celula in row.cells:
        _sombrear_celula(celula, cor)


def _configurar_box_discreto(paragrafo, fundo: str = "F2F2F2") -> None:
    ppr = paragrafo._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fundo)
    ppr.append(shd)
    bordas = OxmlElement("w:pBdr")
    for lado in ("top", "left", "bottom", "right"):
        borda = OxmlElement(f"w:{lado}")
        borda.set(qn("w:val"), "single")
        borda.set(qn("w:sz"), "6")
        borda.set(qn("w:space"), "6")
        borda.set(qn("w:color"), "BFBFBF")
        bordas.append(borda)
    ppr.append(bordas)


def _adicionar_box_retroativos(doc: Document, dados: dict, *, saneador: bool) -> None:
    situacao = dados.get("situacao_retroativos_pc") or {}
    if not situacao:
        return
    reconhecido = _num_ou_none(situacao.get("reconhecido"))
    em_analise = _num_ou_none(situacao.get("em_analise"))
    # R8 (12.37): o quadro publica o potencial POSITIVO apurado e, em linha
    # propria, o NEGATIVO nao confirmado. O liquido tecnico nao e apresentado
    # no lugar do positivo; o negativo nao compensa o positivo nem reduz o VTA.
    potencial, potencial_negativo, _liquido = _potencial_partes(situacao)
    ha_negativo = potencial_negativo is not None and round(potencial_negativo, 2) < 0
    reconhecido_negativo = _num_ou_none(situacao.get("reconhecido_negativo"))
    incorporado = _num_ou_none(dados.get("vta_retroativo_potencial"))
    # RP-1: parcela do potencial ja contemplada na execucao/saldo atualizados
    # do ciclo vigente (nao somada de novo). Entra na discriminacao.
    contemplado = _contemplado(dados) or 0.0
    discriminar = bool(contemplado)
    valores_exibidos = (
        (reconhecido, em_analise, potencial, incorporado, potencial_negativo)
        if saneador else (reconhecido, potencial, incorporado, potencial_negativo)
    )
    if not any(
        valor is not None and abs(valor) > 0.004
        for valor in valores_exibidos
    ):
        return

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _configurar_box_discreto(p)
    _adicionar_run(p, "SITUAÇÃO DOS VALORES RETROATIVOS", negrito=True, tamanho=10)
    p.add_run().add_break()
    _adicionar_run(p, f"Retroativo reconhecido: {formatar_moeda(reconhecido)}", tamanho=10)
    if reconhecido is not None and reconhecido_negativo is not None and round(reconhecido_negativo, 2) < 0:
        p.add_run().add_break()
        _adicionar_run(
            p,
            "Dos quais reajuste negativo efetivamente reconhecido (PC pago): "
            + formatar_moeda(reconhecido_negativo),
            tamanho=10,
        )
    if saneador:
        p.add_run().add_break()
        _adicionar_run(
            p,
            "Valor em análise pela área gestora: " + formatar_moeda(em_analise),
            tamanho=10,
        )
    p.add_run().add_break()
    if discriminar and contemplado:
        _adicionar_run(
            p,
            "Retroativo potencial positivo apurado: " + formatar_moeda(potencial),
            tamanho=10,
        )
        p.add_run().add_break()
        _adicionar_run(
            p,
            "Já contemplado na execução/saldo atualizados do ciclo vigente "
            "(não somado novamente): " + formatar_moeda(contemplado),
            tamanho=10,
        )
        p.add_run().add_break()
        _adicionar_run(
            p,
            "Parcela potencial adicional incorporada ao VTA: "
            + formatar_moeda(incorporado),
            tamanho=10,
        )
    else:
        _adicionar_run(
            p, f"Retroativo potencial: {formatar_moeda(potencial)}", tamanho=10
        )
    if ha_negativo:
        p.add_run().add_break()
        _adicionar_run(
            p,
            "Potencial negativo não confirmado (não compensa o positivo nem "
            "reduz o VTA): " + formatar_moeda(potencial_negativo),
            tamanho=10,
        )
    p.add_run().add_break()
    p.add_run().add_break()

    if saneador:
        texto = (
            "O retroativo reconhecido integra a apuração corrente. "
            "O retroativo potencial está associado aos Pedidos de Compra ainda "
            "em análise pela área gestora, a quem competem a confirmação e os "
            "procedimentos relacionados ao eventual pagamento.\n\n"
            "Enquanto não houver confirmação, o retroativo potencial não integra "
            "o valor reconhecido a pagar."
        )
    else:
        texto = (
            "O retroativo reconhecido integra a apuração corrente. O retroativo "
            "potencial está associado aos Pedidos de Compra ainda em análise pela "
            "área gestora. Sua confirmação e eventual pagamento competem à área "
            "gestora.\n\nEnquanto não confirmado, o retroativo potencial não "
            "integra o valor reconhecido a pagar."
        )
    if contemplado:
        texto += (
            " A parcela do retroativo potencial referente aos Pedidos de Compra "
            "do ciclo vigente já integra a execução e o saldo atualizados e "
            "integra o Valor Total Atualizado uma única vez."
        )
    if discriminar and ha_negativo:
        # Regra 2 (PC-VTA-POT-TOTAL-1): o negativo permanece visivel, nao
        # reduz o VTA e nao compensa parcela potencial positiva.
        texto += (
            " O valor apurado é líquido: parcelas potenciais negativas "
            "permanecem visíveis, não reduzem o Valor Total Atualizado e "
            "não compensam as parcelas potenciais positivas."
        )
    partes = texto.split("\n")
    for indice, parte in enumerate(partes):
        if indice:
            p.add_run().add_break()
        if parte:
            _adicionar_run(p, parte, tamanho=10)


def _run_campo_manual(p, descricao: str, tamanho: int = 11) -> Any:
    run = p.add_run(PREENCHER_TAG.format(descricao))
    run.font.name = "Calibri"
    run.font.size = Pt(tamanho)
    _set_highlight(run, "yellow")
    return run


def _run_placeholder_pendencia(p, tamanho: int = 11) -> Any:
    """Placeholder editavel de pendencia, em caixa alta e destaque amarelo."""
    run = p.add_run(PREENCHER_PENDENCIA_TAG)
    run.font.name = "Calibri"
    run.font.size = Pt(tamanho)
    _set_highlight(run, "yellow")
    return run


def _texto_ou_marcador(p, valor: Any, descricao: str, tamanho: int = 11,
                        negrito: bool = False, cor: RGBColor | None = None) -> None:
    if valor is not None and str(valor).strip():
        run = p.add_run(remover_emojis_leve(valor))
        run.bold = negrito
        run.font.name = "Calibri"
        run.font.size = Pt(tamanho)
        if cor:
            run.font.color.rgb = cor
    else:
        _run_campo_manual(p, descricao, tamanho)


def _campo(campos_manuais: dict, chave: str) -> Any:
    if not campos_manuais:
        return None
    v = campos_manuais.get(chave)
    if v is None:
        return None
    if isinstance(v, str) and not v.strip():
        return None
    return v


def _valor_moeda_ou_marcador(p, valor: Any, descricao: str, tamanho: int = 11) -> None:
    numero = _num_ou_none(valor)
    if numero is not None:
        run = p.add_run(formatar_moeda(numero))
        run.font.name = "Calibri"
        run.font.size = Pt(tamanho)
        if numero < 0:
            run.font.color.rgb = COR_NEGATIVO
    else:
        _run_campo_manual(p, descricao, tamanho)


def _configurar_documento() -> Document:
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.5)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.5)
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)
    return doc


LARGURA_REF, LARGURA_REF_TOTAL = Cm(1.3), Cm(3.4)  # a segunda, quando há "Total (A − B + C)"


def _acabamento_de_leiaute(doc: Document) -> None:
    """Últimos cuidados de leitura do Termo e do Saneador, sem mudar texto nem identidade visual.

    "R$" nunca se separa do valor; a coluna "Ref.", de uma letra, cede largura às demais; e o
    parágrafo que segue um quadro não fica colado nele.
    """
    for texto in doc.element.body.iter(qn("w:t")):
        if texto.text and "R$ " in texto.text:
            texto.text = texto.text.replace("R$ ", "R$\u00a0")
    util = doc.sections[0].page_width - doc.sections[0].left_margin - doc.sections[0].right_margin
    for tabela in doc.tables:
        if tabela.rows[0].cells[0].text.strip() == "Ref.":
            demais = len(tabela.columns) - 1
            total = any(c.text.strip().startswith("Total") for c in tabela.columns[0].cells)
            ref = LARGURA_REF_TOTAL if total else LARGURA_REF
            livre = util - ref
            # Quadro de três colunas: a descrição recebe a maior parte.
            larguras = [ref] + ([int(livre * .66), int(livre * .34)] if demais == 2 else [int(livre / demais)] * demais)
            tabela.autofit = False
            for coluna, largura in zip(tabela.columns, larguras):
                coluna.width = largura
                for celula in coluna.cells:
                    celula.width = largura
        seguinte = tabela._tbl.getnext()
        if seguinte is not None and seguinte.tag == qn("w:p"):
            paragrafo = Paragraph(seguinte, doc)
            if paragrafo.text.strip() and not paragrafo.paragraph_format.space_before:
                paragrafo.paragraph_format.space_before = Pt(8)


def _adicionar_id_apuracao_rodape(doc: Document, dados: dict) -> None:
    """Registra a rastreabilidade sem interferir no corpo juridico do documento.

    So escreve quando ha id_apuracao (nunca em modelo em branco, cujo `dados`
    nao carrega essa chave). A data/hora acompanha o mesmo bloco/run — nao e
    a apuracao, o upload ou o commit: e o instante em que estes bytes
    especificos foram montados (fonte unica: gerado_em_brasilia()).
    """
    id_apuracao = str(dados.get("id_apuracao") or "").strip()
    if not id_apuracao:
        return
    paragrafo = doc.sections[0].footer.paragraphs[0]
    paragrafo.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragrafo.add_run(
        f"ID da apuração: {id_apuracao} | Gerado em {gerado_em_brasilia()}"
    )
    run.font.name = "Calibri"
    run.font.size = Pt(8)
    run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)


def _adicionar_tabela(
    doc: Document,
    cabecalho: list[str],
    linhas: list[list[str]],
    *,
    repetir_cabecalho: bool = True,
    destacar_placeholders: bool = False,
    destacar_placeholders_embutidos: bool = False,
    linhas_destaque: set[int] | None = None,
) -> Any:
    """Monta a tabela do documento.

    ``linhas_destaque`` recebe indices de ``linhas`` (base 0, sem contar o
    cabecalho) que saem no amarelo-palha da parcela POTENCIAL (VTA-POT-1).
    """
    n_cols = len(cabecalho)
    tabela = doc.add_table(rows=1, cols=n_cols)
    tabela.style = "Table Grid"
    tabela.rows[0].height = Pt(16)
    tabela.rows[0].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
    celulas_cab = tabela.rows[0].cells
    for i, texto in enumerate(cabecalho):
        celulas_cab[i].text = ""
        # O cabecalho nunca fica isolado no fim da pagina: acompanha a 1a linha.
        celulas_cab[i].paragraphs[0].paragraph_format.keep_with_next = True
        run = celulas_cab[i].paragraphs[0].add_run(remover_emojis_leve(texto))
        run.bold = True
        run.font.name = "Calibri"
        run.font.size = Pt(10)
    if repetir_cabecalho:
        _repetir_cabecalho(tabela)
    destaque = linhas_destaque or set()
    for indice_linha, linha in enumerate(linhas):
        row = tabela.add_row()
        row.height = Pt(16)
        row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        if indice_linha in destaque:
            _sombrear_linha(row, COR_SHADING_POTENCIAL)
        for i, celula_texto in enumerate(linha):
            row.cells[i].text = ""
            texto = remover_emojis_leve(celula_texto)
            negativo = False
            try:
                val_num = float(
                    str(celula_texto).replace("−", "-").replace("R$ ", "").replace(".", "").replace(",", ".")
                )
                negativo = val_num < 0
            except (ValueError, AttributeError):
                pass
            paragrafo_celula = row.cells[i].paragraphs[0]
            if texto.endswith(SUFIXO_PREVIA):
                # Etapa 26H: highlight verde SOMENTE na palavra PREVIA.
                run = paragrafo_celula.add_run(texto[: -len(ROTULO_PREVIA)])
                run.font.name = "Calibri"
                run.font.size = Pt(10)
                run_previa = paragrafo_celula.add_run(ROTULO_PREVIA)
                run_previa.font.name = "Calibri"
                run_previa.font.size = Pt(10)
                _set_highlight(run_previa, COR_HIGHLIGHT_PREVIA)
                continue
            partes = (
                re.split(r"(\[PREENCHER:[^\]]+\])", texto)
                if destacar_placeholders_embutidos and "[PREENCHER:" in texto
                else [texto]
            )
            for parte in partes:
                if not parte:
                    continue
                run = paragrafo_celula.add_run(parte)
                run.font.name = "Calibri"
                run.font.size = Pt(10)
                if destacar_placeholders and parte.startswith("[PREENCHER:"):
                    _set_highlight(run, "yellow")
                elif negativo and "R$" in str(celula_texto):
                    run.font.color.rgb = COR_NEGATIVO
    if len(linhas) <= 8:
        # Quadro curto nao se parte entre paginas: toda linha, exceto a
        # ultima, acompanha a seguinte (o anexo paginado em blocos nao entra).
        for row in tabela.rows[:-1]:
            for celula in row.cells:
                for par in celula.paragraphs:
                    par.paragraph_format.keep_with_next = True
    return tabela


# ---------------------------------------------------------------------------
# Extracao de dados canonicos
# ---------------------------------------------------------------------------

def _extrair_dados(leitura_ou_objeto: dict, identificacao: dict | None) -> dict:
    dados = montar_dados_sumario_executivo(leitura_ou_objeto, identificacao)
    if not dados.get("disponivel"):
        return {
            "disponivel": False,
            "identificacao_externa": dict(identificacao or {}),
            "pendencias": {},
        }

    ciclos = dados.get("ciclos") or []
    ciclos_reajuste = [c for c in ciclos if not c.get("eh_base")]
    ciclos_computados = [c for c in ciclos_reajuste if c.get("computar") == "Sim"]

    financeiro = dados.get("financeiro") or {}
    sintese = dados.get("sintese") or {}
    aditivos_raw = (dados.get("aditivos") or {}).get("itens") or []

    fin_por_ciclo = {r["ciclo"]: r for r in financeiro.get("financeiro_por_ciclo") or []}
    pc_por_ciclo = {r["ciclo"]: r for r in financeiro.get("pc_por_ciclo") or []}

    objeto_proc = _objeto_do_documento(leitura_ou_objeto)
    dados_op = objeto_proc.get("dados_operacionais") or {}
    if not dados_op and isinstance(leitura_ou_objeto, dict):
        dados_op = leitura_ou_objeto
    vta_sombra = dados_op.get("vta_sombra") or {}
    parcelas_vta = vta_sombra.get("parcelas_computadas") or []
    controle_operacional = dados_op.get("controle") or {}
    # Metodo CANONICO (_metodo_apuracao): 'pc' | 'principal' | 'd' | ''.
    # Exposicao de sinal ja existente em CONTROLE!B1 — nenhuma heuristica
    # nova e nenhuma regra de negocio criada aqui.
    metodo_canonico = normalizar_metodo(controle_operacional.get("modo"))
    metodo_pc = metodo_canonico == "pc"
    situacao_pc = _situacao_retroativos_pc(dados_op) if metodo_pc else None

    aditivos = []
    for ad in aditivos_raw:
        aditivos.append({
            "identificador_interno": ad.get("identificador_interno"),
            "rotulo_documental": (
                ad.get("rotulo_documental") or ad.get("ciclo")
            ),
            "instrumento": ad.get("instrumento"),
            "item": ad.get("item"),
            "tipo_alteracao": ad.get("tipo_alteracao"),
            "ciclo": ad.get("ciclo"),
            "data_alteracao": ad.get("data_alteracao"),
            "quantidade": ad.get("quantidade"),
            "valor_original": ad.get("valor_original"),
            "valor_atualizado": ad.get("valor_atualizado"),
        })

    return {
        "disponivel": True,
        **({"parcelas_candidatas":dados["parcelas_candidatas"]} if dados.get("parcelas_candidatas") else {}),
        **({"composicao_incremental": dados["composicao_incremental"]} if dados.get("composicao_incremental") else {}),
        **({"pagamento_pendente_experimental": dados["pagamento_pendente_experimental"]}
           if dados.get("pagamento_pendente_experimental") else {}),
        **({"pagamento_pendente_documental": dados["pagamento_pendente_documental"]}
           if dados.get("pagamento_pendente_documental") else {}),
        "id_apuracao": dados.get("id_apuracao"),
        "historico_valor_contratual": controle_operacional.get("historico_valor_contratual") or {},
        "continuidade_vta": _dados_continuidade(dados_op),
        "ciclos": ciclos,
        "ciclos_reajuste": ciclos_reajuste,
        "ciclos_computados": ciclos_computados,
        "var_acumulada": sintese.get("variacao_acumulada"),
        "vta": sintese.get("vta"),
        "vta_previa": sintese.get("vta_previa"),
        "vta_execucao_atualizada": sintese.get("vta_execucao_atualizada"),
        "vta_saldo_remanescente_atualizado": sintese.get(
            "vta_saldo_remanescente_atualizado"
        ),
        # VTA-POT-1: parcela prudencial lida pronta da sintese canonica.
        "vta_sem_potencial": sintese.get("vta_sem_potencial"),
        "vta_retroativo_potencial": sintese.get("vta_retroativo_potencial"),
        "vta_retroativo_potencial_apurado": sintese.get(
            "vta_retroativo_potencial_apurado"
        ),
        "vta_retroativo_potencial_contemplado": sintese.get(
            "vta_retroativo_potencial_contemplado"
        ),
        "vta_tem_parcela_potencial": bool(
            sintese.get("vta_tem_parcela_potencial")
        ),
        "vta_tem_potencial_apurado": bool(
            sintese.get("vta_tem_potencial_apurado")
        ),
        "fin_por_ciclo": fin_por_ciclo,
        "pc_por_ciclo": pc_por_ciclo,
        "parcelas_vta": parcelas_vta,
        "aditivos": aditivos,
        "financeiro": financeiro,
        "sintese": sintese,
        "identificacao": dados.get("identificacao") or {},
        "identificacao_externa": dict(identificacao or {}),
        "pendencias": objeto_proc.get("pendencias") or {},
        "historico_vu": dados.get("historico_vu") or {},
        "referencias_vta": (
            (leitura_ou_objeto or {}).get("referencias_vta")
            or (dados.get("referencias_vta") if isinstance(dados, dict) else None)
            or {}
        ),
        "metodo": metodo_canonico,
        # Medida propria do metodo Itens Consumidos (nunca Financeiro/PC),
        # publicada apenas quando a cadeia a considera valida e confiavel.
        "retroativo_consumidos": _retroativo_consumidos_publicavel(
            dados, objeto_proc
        ),
        "retroativo_itens": com_divergencia(
            _avaliacao_retroativo_itens(objeto_proc), dados.get("campos_nao_confiaveis")),
        "campos_nao_confiaveis": list(dados.get("campos_nao_confiaveis") or ()),
        "metodo_pc": metodo_pc,
        "data_corte": (
            controle_operacional.get("data_corte")
            or (situacao_pc or {}).get("data_corte")
        ),
        "situacao_retroativos_pc": situacao_pc,
    }


def _situacao_retroativos_pc(dados_operacionais: dict) -> dict[str, Any] | None:
    """Expõe nos documentos o mesmo consolidado canônico usado em RESULTADOS.

    A presença da chave é preservada: valor ausente continua ``None`` e zero
    conhecido continua ``0.0``. Os documentos não completam lacunas com zero.
    """
    totais_pc = (dados_operacionais.get("itens_pc_v10") or {}).get(
        "totais_canonicos"
    ) or dados_operacionais.get("totais_canonicos_pc") or {}
    ate_o_corte = totais_pc.get("ate_o_corte") or {}
    if not totais_pc or not ate_o_corte:
        return None

    def _valor(chave: str) -> float | None:
        if chave not in ate_o_corte:
            return None
        valor = _num_ou_none(ate_o_corte.get(chave))
        return round(valor, 2) if valor is not None else None

    return {
        "quantidade": ate_o_corte.get("quantidade"),
        "quantidade_reconhecida": ate_o_corte.get("quantidade_reconhecida"),
        "original_reconhecido": _valor("valor_original_reconhecido"),
        "atualizado_reconhecido": _valor("valor_atualizado_reconhecido"),
        "reconhecido": _valor("retroativo"),
        "em_analise": _valor("valor_atualizado_em_analise"),
        "potencial": _valor("delta_potencial"),
        # R8 (12.37): parcela NEGATIVA nao confirmada (PC nao pago) e reajuste
        # negativo EFETIVAMENTE reconhecido (PC pago), publicados a parte. O
        # positivo apurado e `potencial - potencial_negativo` (BP2).
        "potencial_negativo": _valor("delta_potencial_negativo"),
        "reconhecido_negativo": _valor("retroativo_negativo_reconhecido"),
        "por_ciclo": totais_pc.get("por_ciclo") or {},
        "intervalo_precluso": totais_pc.get("intervalo_precluso") or {},
        "indeterminado": totais_pc.get("indeterminado") or {},
        "posterior_ao_corte": totais_pc.get("posterior_ao_corte") or {},
        "posterior_ao_corte_por_ciclo": (
            totais_pc.get("posterior_ao_corte_por_ciclo") or {}
        ),
        "data_corte": totais_pc.get("data_corte"),
        "corte_aplicado": bool(totais_pc.get("corte_aplicado")),
    }


def _objeto_do_documento(leitura_ou_objeto: dict) -> dict:
    """Objeto do processo efetivamente materializado — a MESMA resolucao do
    sumario (`montar_dados_sumario_executivo`): usa o objeto ja anexado e, so
    na ausencia dele, materializa a partir da leitura.

    Sem isto, a mesma leitura produzia resultados documentais diferentes
    conforme o chamador tivesse ou nao anexado o snapshot. Nao ha segunda
    cadeia: e a mesma funcao canonica sobre a mesma entrada.
    """
    objeto = obter_objeto_processo_reajuste(leitura_ou_objeto)
    if (
        objeto is None
        and isinstance(leitura_ou_objeto, dict)
        and leitura_ou_objeto.get("ok")
    ):
        objeto = montar_objeto_processo_reajuste(leitura_ou_objeto)
    return objeto or {}


# Campo canonico do retroativo de cada metodo na reconciliacao XLS x Python.
_CAMPO_RETRO_RECONCILIACAO = {
    "principal": "RETRO_FIN",
    "pc": "RETRO_PC",
    "d": "RETRO_ITENS",
}


def _retroativo_nao_confiavel(dados_sumario: dict, metodo: str | None) -> bool:
    """Divergencia relevante XLS x Python no retroativo do metodo.

    Consome `campos_nao_confiaveis`, que o sumario ja calculou uma unica vez
    por `campos_nao_confiaveis_para_documentos` — o gate documental canonico.
    O Termo nao reclassifica divergencia nem escolhe entre XLS e Python.
    """
    campos = set(dados_sumario.get("campos_nao_confiaveis") or ())
    if not campos:
        return False
    campo = _CAMPO_RETRO_RECONCILIACAO.get(str(metodo or ""))
    # RETRO_OFICIAL e o retroativo oficial consolidado: divergente ele, o
    # documento nao publica retroativo de metodo algum.
    return bool(campo and campo in campos) or "RETRO_OFICIAL" in campos


def _consumidos_disponivel(objeto_proc: dict) -> bool:
    """Decisao canonica de disponibilidade do metodo Itens Consumidos.

    Fonte: `memoria_por_ciclo.conferencias_metodologicas`, entrada do metodo
    `consumidos`. Ela ja incorpora falha de completude, remanescente em FALHA
    e ajuste de execucao invalido (glosa maior que o calculado) — cenarios em
    que o subtotal por ciclo AINDA EXISTE mas nao pode ser publicado.

    Fail-closed: sem conferencia canonica, nao se publica valor.
    """
    conferencias = (
        (objeto_proc or {}).get("memoria_por_ciclo") or {}
    ).get("conferencias_metodologicas") or []
    for conferencia in conferencias:
        if str((conferencia or {}).get("metodo") or "") == "consumidos":
            return bool(conferencia.get("disponivel"))
    return False


def _retroativo_consumidos_canonico(objeto_proc: dict) -> float | None:
    """Retroativo do metodo Itens Consumidos, da cadeia canonica do metodo.

    Fonte do VALOR: `objeto["memoria_por_ciclo"]["retroativo_itens"]`, a avaliação de
    `_retroativo_itens`. Nao ha recalculo aqui.

    A disponibilidade de cada ciclo e dada por `evidencias`, nunca pelo valor:
    zero COM evidencia e zero apurado; sem evidencia nao ha base. Financeiro e
    PC nunca servem de fallback.

    O chamador so deve invocar esta funcao apos `_consumidos_disponivel`.
    """
    # Sem avaliação não há valor: a soma por ciclo reapresentaria reajustes já concedidos.
    return _num_ou_none(_avaliacao_retroativo_itens(objeto_proc).get("valor"))


def _avaliacao_retroativo_itens(objeto_proc: dict) -> dict:
    """Situação do retroativo de Itens (ver _retroativo_itens); {} em dados sem a avaliação."""
    return ((objeto_proc or {}).get("memoria_por_ciclo") or {}).get("retroativo_itens") or {}


def _retroativo_consumidos_publicavel(
    dados_sumario: dict, objeto_proc: dict
) -> float | None:
    """Valor de Consumidos apenas quando a cadeia o considera publicavel."""
    if _retroativo_nao_confiavel(dados_sumario, "d"):
        return None
    return _retroativo_consumidos_canonico(objeto_proc)


ROTULO_RETROATIVO_ITENS = "Retroativo apurado sobre o consumo declarado"


def _retroativo_total(dados: dict) -> float | None:
    if dados.get("metodo") == "d":
        return None  # Itens: dado residual de Financeiro ou PC não é fonte do retroativo
    fin = dados.get("financeiro") or {}
    t_fin = fin.get("delta_total_financeiro")
    if t_fin is not None:
        return t_fin
    return fin.get("delta_total_pc")


def _linhas_financeiro(dados: dict) -> list[dict]:
    if dados.get("fin_por_ciclo"):
        return list(dados["fin_por_ciclo"].values())
    if dados.get("pc_por_ciclo"):
        return list(dados["pc_por_ciclo"].values())
    return []


def _valor_pago_total(dados: dict) -> float | None:
    linhas = _linhas_financeiro(dados)
    if not linhas:
        return None
    return round(sum(_num_ou_none(l.get("valor_pago")) or 0.0 for l in linhas), 2)


def _valor_atualizado_total(dados: dict) -> float | None:
    linhas = _linhas_financeiro(dados)
    if not linhas:
        return None
    return round(sum(_num_ou_none(l.get("valor_atualizado")) or 0.0 for l in linhas), 2)


def _indice_doc(dados: dict) -> str | None:
    return _indice_amigavel_doc((dados.get("identificacao") or {}).get("indice"))


def _formatar_competencia(valor: Any) -> str | None:
    """Converte uma data já apurada para mm/aaaa, sem alterar o valor-fonte."""
    texto = str(valor or "").strip()
    if not texto or texto == NAO_INFORMADO:
        return None
    for formato, tamanho in (("%d/%m/%Y", 10), ("%Y-%m-%d", 10), ("%m/%Y", 7)):
        try:
            return datetime.strptime(texto[:tamanho], formato).strftime("%m/%Y")
        except ValueError:
            continue
    return None


def _sem_pedido_ciclo(c: dict) -> bool:
    """Ciclo em que a CONTRATADA nao apresentou pedido.

    Fonte unica: o marcador gravado na propria SITUACAO do ciclo. Data de
    pedido ausente, sozinha, NAO caracteriza "nao houve pedido" — continua
    sendo ausencia de informacao (legado), e a redacao de ausencia atual segue
    valendo para esse caso.
    """
    return tem_sem_pedido(c.get("situacao"))


def _data_pedido_documental(c: dict) -> str:
    """Data do pedido para uso em texto corrido; vazia quando nao ha data real."""
    if _sem_pedido_ciclo(c):
        return ""
    texto = str(c.get("data_pedido") or "").strip()
    if texto in ("", NAO_INFORMADO, NAO_HOUVE_PEDIDO):
        return ""
    return texto


def _ciclo_precluso(c: dict) -> bool:
    """Ciclo precluso: a apuracao nao produz efeitos financeiros para ele."""
    situacao = remover_emojis_leve(c.get("situacao") or "").strip().lower()
    return "preclu" in situacao


def _data_canonica_ou_none(valor: Any) -> str | None:
    """Data ja apurada, ou None quando a apuracao nao a produziu.

    ``NAO_INFORMADO`` e a forma normalizada da ausencia no sumario: aqui ela
    volta a ser ausencia, nunca texto exibivel dentro de uma afirmacao.
    """
    texto = str(valor or "").strip()
    if not texto or texto == NAO_INFORMADO:
        return None
    return texto


def _efeito_financeiro_ciclo(c: dict) -> str:
    """Frase administrativa de efeitos financeiros de um ciclo."""
    inicio = _formatar_competencia(c.get("inicio_efeito_financeiro"))
    if _ciclo_precluso(c):
        return "Sem efeitos financeiros"
    if inicio:
        return f"A partir de {inicio}"
    return NAO_INFORMADO


_MESES_EXTENSO = (
    "janeiro", "fevereiro", "março", "abril", "maio", "junho",
    "julho", "agosto", "setembro", "outubro", "novembro", "dezembro",
)


def _lista_natural(itens: list[str]) -> str:
    if not itens:
        return ""
    if len(itens) == 1:
        return itens[0]
    return ", ".join(itens[:-1]) + " e " + itens[-1]


def _competencias_sem_efeito(c: dict) -> list[str]:
    """Competencias do ciclo que nao produzem efeitos financeiros.

    Fonte unica: o bloco `meses_sem_efeito` que a apuracao ja consolida a
    partir dos marcos canonicos (inicio do ciclo x INICIO_EFEITO_FINANCEIRO).
    O gerador NAO recria temporalidade: sem status "ok" nao ha o que declarar.
    """
    situacao = remover_emojis_leve(c.get("situacao") or "").strip().lower()
    if "preclu" in situacao:
        # Preclusao integral ja e declarada como "Sem efeitos financeiros";
        # nunca vira perda parcial de competencias.
        return []
    bloco = c.get("meses_sem_efeito") or {}
    if str(bloco.get("status") or "") != "ok":
        return []
    return [str(x).strip() for x in (bloco.get("competencias") or []) if str(x).strip()]


def _competencias_por_extenso(competencias: list[str]) -> str:
    """'01/2026', '02/2026' -> 'janeiro e fevereiro de 2026'."""
    grupos: list[tuple[str, list[str]]] = []
    for comp in competencias:
        mes_txt, _, ano = str(comp).partition("/")
        try:
            nome_mes = _MESES_EXTENSO[int(mes_txt) - 1]
        except (ValueError, IndexError):
            nome_mes = mes_txt
        if grupos and grupos[-1][0] == ano:
            grupos[-1][1].append(nome_mes)
        else:
            grupos.append((ano, [nome_mes]))
    return _lista_natural([f"{_lista_natural(m)} de {ano}" for ano, m in grupos])


def _frase_perda_efeitos(c: dict, *, nomear_ciclo: bool) -> str | None:
    competencias = _competencias_sem_efeito(c)
    if not competencias:
        return None
    inicio = _formatar_competencia(c.get("inicio_efeito_financeiro"))
    if not inicio:
        return None
    ciclo = remover_emojis_leve(c.get("ciclo") or "").strip()
    referencia = f"do ciclo {ciclo}" if (nomear_ciclo and ciclo) else "deste ciclo"
    rotulo = "a competência de" if len(competencias) == 1 else "as competências de"
    return (
        "Em razão da data do pedido, os efeitos financeiros do reajuste "
        f"{referencia} iniciam-se em {inicio}, não alcançando {rotulo} "
        f"{_competencias_por_extenso(competencias)}."
    )


def _paragrafos_perda_efeitos(
    doc: Document,
    dados: dict,
    *,
    secao: str | None = None,
    primeiro_item: int = 1,
) -> None:
    """Declara, ciclo a ciclo, as competencias sem efeitos financeiros.

    Compartilhada pelo Despacho Saneador e pelo Termo de Apostila para que os
    dois documentos declarem a mesma perda a partir da mesma fonte temporal.
    Por padrao os paragrafos saem sem numeracao (Despacho Saneador); o Termo
    informa `secao` e `primeiro_item` para emiti-los como itens "1.3.", "1.4."
    O modelo em branco traz a instrucao neutra na mesma posicao e, no Termo,
    com a mesma numeracao do primeiro item.
    """
    if dados.get("_modo_branco"):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        instrucao = (
            "Havendo competências não alcançadas pelos efeitos financeiros do "
            "reajuste em razão da data do pedido, deverão ser expressamente "
            "indicadas neste item."
        )
        if secao is not None:
            instrucao = f"{secao}.{primeiro_item}. {instrucao}"
        _adicionar_run(p, instrucao)
        return
    ciclos = dados.get("ciclos_computados") or []
    nomear = len(ciclos) > 1
    numero = primeiro_item
    for c in ciclos:
        frase = _frase_perda_efeitos(c, nomear_ciclo=nomear)
        if not frase:
            continue
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if secao is not None:
            frase = f"{secao}.{numero}. {frase}"
            numero += 1
        _adicionar_run(p, frase)


# ---------------------------------------------------------------------------
# Camada de apresentacao humanizada do VTA (nunca expoe vocabulario do XLS)
# ---------------------------------------------------------------------------

def _descricao_vta_humana(parcela: dict) -> str:
    """Traduz a parcela do VTA para linguagem administrativa."""
    fonte = str(parcela.get("fonte_parcela") or "").strip().lower()
    ciclo = remover_emojis_leve(parcela.get("ciclo") or "").strip().upper()
    if "aditivo" in fonte or "supress" in fonte:
        return f"Aditivo/supressão computável ({ciclo})" if ciclo else "Aditivo/supressão computável"
    if "remanesc" in fonte or "residual" in fonte or "saldo" in fonte:
        return "Saldo remanescente atualizado"
    if ciclo:
        return f"{ciclo} - execução atualizada"
    return "Parcela de composição do Valor Total Atualizado"


ROTULO_PARCELA_POTENCIAL = "Retroativo potencial — POTENCIAL"


def _texto_parcela_potencial(dados: dict) -> str:
    """Frase unica da regra prudencial.

    Potencial incorporado (> 0) -> frase da parcela somada ao VTA.
    Potencial apurado negativo  -> frase informativa: o valor e dito, mas o
    VTA NAO foi reduzido por ele (piso prudencial).
    """
    potencial = _num_ou_none(dados.get("vta_retroativo_potencial"))
    contemplado = _contemplado(dados)
    if contemplado:
        # RP-1: o potencial do ciclo vigente ja integra a execucao/saldo
        # atualizados; continua destacado e nao e somado de novo.
        positivo = round(contemplado + (potencial or 0.0), 2)
        return (
            f"Retroativo potencial positivo apurado: {formatar_moeda(positivo)}. Desse valor, "
            f"{formatar_moeda(contemplado)} referem-se a Pedidos de Compra do ciclo "
            "vigente cujo consumo já integra a execução e o saldo atualizados e não "
            "são somados novamente ao Valor Total Atualizado; a parcela potencial "
            f"adicional incorporada por critério prudencial é de {formatar_moeda(potencial or 0.0)}. "
            "O retroativo potencial permanece sujeito à confirmação pela área gestora "
            "e não representa valor reconhecido nem autorizado para pagamento."
        )
    if dados.get("vta_tem_parcela_potencial") and potencial and round(potencial, 2):
        return (
            f"O Valor Total Atualizado inclui {formatar_moeda(potencial)} de "
            "retroativo potencial, considerado por critério prudencial. A parcela "
            "permanece sujeita à confirmação pela área gestora e não representa, "
            "nesta data, retroativo reconhecido a pagar."
        )
    apurado = _num_ou_none(dados.get("vta_retroativo_potencial_apurado"))
    if apurado is not None and round(apurado, 2) < 0:
        return (
            "POTENCIAL — NÃO INCORPORADO AO VTA. Parcela potencial apurada: "
            f"{formatar_moeda(apurado)}. Por critério prudencial, valores "
            "potenciais negativos não reduzem o VTA."
        )
    return ""


def _potencial_partes(situacao: dict) -> tuple[float | None, float | None, float | None]:
    """R8 (12.37): (positivo apurado, negativo nao confirmado, liquido tecnico).

    `potencial` e o liquido da cadeia canonica; `potencial_negativo` a parcela
    negativa PC a PC. Payload sem a parcela (anterior a 12.37) representa um
    unico sinal: o negativo e o proprio liquido quando < 0. Nada e recalculado
    alem da separacao das duas parcelas ja somadas na origem.
    """
    liquido = _num_ou_none((situacao or {}).get("potencial"))
    if liquido is None:
        return None, None, None
    negativo = _num_ou_none((situacao or {}).get("potencial_negativo"))
    if negativo is None:
        negativo = min(liquido, 0.0)
    return round(liquido - negativo, 2), round(negativo, 2) + 0.0, liquido


def _contemplado(dados: dict) -> float | None:
    """RP-1: potencial positivo ja contemplado na valorizacao do vigente."""
    valor = _num_ou_none(dados.get("vta_retroativo_potencial_contemplado"))
    return valor if valor is not None and round(valor, 2) > 0 else None


def _paragrafo_parcela_potencial(doc: Document, dados: dict) -> None:
    texto = _texto_parcela_potencial(dados)
    if not texto:
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(p, texto)


def _parcela_com_sinal(rotulo: str, valor: float | None) -> tuple[str, float | None]:
    """A redução traz o sinal no rótulo e o valor em módulo, sem dupla indicação."""
    if rotulo.startswith("Redução") and valor is not None and valor < 0:
        return f"(−) {rotulo}", -valor
    return rotulo, valor


def _composicao_didatica_vta(dados: dict) -> list[tuple[str, float | None]]:
    """Agrupa as parcelas em componentes didaticos (execucao por ciclo, saldo,
    aditivos), somando por rubrica. Nunca inventa; apenas soma o que existe.

    VTA-POT-1: no metodo PC o VTA passa a carregar o retroativo POTENCIAL. Ele
    entra como PARCELA PROPRIA e identificada — nunca diluido na execucao nem
    no saldo —, e a conferencia de fechamento passa a considerar as tres
    parcelas. O valor vem pronto da cadeia canonica; aqui nada e recalculado.
    """
    comp_pendente = dados.get("pagamento_pendente_documental")
    if comp_pendente:
        return [(r["descricao"], r["valor"]) for r in comp_pendente["componentes"]]
    if dados.get("composicao_incremental"):
        # Movimento zero já está na base: a linha só aparece quando há valor.
        return [(r["descricao"], r["valor"]) for r in dados["composicao_incremental"]
                if not r["descricao"].startswith("Movimentos") or round(r["valor"], 2)]
    executado = _num_ou_none(dados.get("vta_execucao_atualizada"))
    saldo = _num_ou_none(dados.get("vta_saldo_remanescente_atualizado"))
    potencial = _num_ou_none(dados.get("vta_retroativo_potencial")) or 0.0
    vta = _num_ou_none(dados.get("vta"))
    if vta is None:
        vta = _num_ou_none(dados.get("vta_previa"))
    if (
        executado is not None
        and saldo is not None
        and vta is not None
        and abs(round(executado + saldo + potencial, 2) - round(vta, 2)) <= 0.01
    ):
        linhas: list[tuple[str, float | None]] = [
            ("Execução atualizada anterior ao corte", round(executado, 2)),
            ("Saldo remanescente atualizado no corte", round(saldo, 2)),
        ]
        if round(potencial, 2):
            linhas.append((ROTULO_PARCELA_POTENCIAL, round(potencial, 2)))
        return linhas

    parcelas = dados.get("parcelas_vta") or []
    grupos: dict[str, float | None] = {}
    ordem: list[str] = []
    for p in parcelas:
        desc = _descricao_vta_humana(p)
        valor = _num_ou_none(p.get("valor_atualizado"))
        if valor is None:
            valor = _num_ou_none(p.get("valor"))
        if desc not in grupos:
            grupos[desc] = None
            ordem.append(desc)
        if valor is not None:
            grupos[desc] = (grupos[desc] or 0.0) + valor
    return [(d, grupos[d]) for d in ordem]


TITULO_HISTORICO_VU = "HISTÓRICO DOS VALORES UNITÁRIOS POR CICLO"


def montar_historico_vu_documental(dados: dict) -> dict:
    """Estrutura neutra do quadro de VUs, unica para Saneador e Apostila.

    Fonte: dados["historico_vu"] (aba historico_VU via sumario executivo),
    ja truncada em C0..ultimo ciclo da analise SEM filtrar ciclos historicos
    com COMPUTAR=Nao (o quadro e historico contratual). Nunca inventa zeros.
    """
    hvu = dados.get("historico_vu") or {}
    itens = hvu.get("itens") or []
    ciclos = hvu.get("ciclos") or []
    if not itens or not ciclos:
        return {"disponivel": False, "cabecalhos": [], "linhas": [],
                "ciclo_final": None}
    cabecalhos = ["Item"] + [f"VU_{c}" for c in ciclos]
    linhas: list[list[str]] = []
    for reg in itens:
        vus = reg.get("vus") or {}
        linha = [str(reg.get("item") or "")]
        for c in ciclos:
            valor = vus.get(c)
            linha.append(formatar_preco_unitario(valor) if valor is not None else "")
        linhas.append(linha)
    return {"disponivel": True, "cabecalhos": cabecalhos, "linhas": linhas,
            "ciclo_final": hvu.get("ultimo_ciclo")}


def _secao_valores_unitarios_por_ciclo(
    doc: Document, dados: dict, texto_intro: str | None = None,
    *, titulo: str | None = None, repetir_cabecalho: bool = True,
) -> None:
    """Renderiza o HISTORICO DOS VALORES UNITARIOS POR CICLO (C0..ultimo).

    A paginacao em blocos e preservada; cada bloco reemite o cabecalho e o
    marca como linha de cabecalho, para que a continuacao permaneca legivel.
    """
    quadro = montar_historico_vu_documental(dados)
    if not quadro["disponivel"]:
        return
    if texto_intro:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, texto_intro)
    rotulo = titulo or TITULO_HISTORICO_VU
    _titulo_quadro(doc, rotulo)
    linhas = quadro["linhas"]
    blocos = [linhas[:10]]
    restante = linhas[10:]
    while restante:
        blocos.append(restante[:12])
        restante = restante[12:]
    for indice, bloco in enumerate(blocos):
        if indice:
            doc.add_page_break()
            _titulo_quadro(doc, f"{rotulo} (continuação)")
        _adicionar_tabela(
            doc,
            quadro["cabecalhos"],
            bloco,
            repetir_cabecalho=repetir_cabecalho,
        )
    doc.add_paragraph()


# ---------------------------------------------------------------------------
# TERMO DE APOSTILAMENTO (modelo canonico §6)
# ---------------------------------------------------------------------------

def gerar_termo_apostila(
    resultado: dict,
    identificacao: dict | None = None,
    campos_manuais: dict | None = None,
) -> bytes:
    """Gera o Termo de Apostila de uma apuração com VTA oficial.

    RP-13: a autorização é exigida no próprio gerador, não só no botão da página.
    Use sempre esta função para emitir o documento.
    """
    from _seguranca_documental import exigir_vta_oficial
    exigir_vta_oficial(resultado)
    return _renderizar_termo_apostila(resultado, identificacao, campos_manuais)


def _renderizar_termo_apostila(
    leitura_ou_objeto: dict,
    identificacao: dict | None = None,
    campos_manuais: dict | None = None,
    *,
    modo_modelo_em_branco: bool = False,
) -> bytes:
    """Monta o DOCX do Termo, sem decidir autorização (uso interno e testes de redação).

    Estrutura do modelo aprovado em 09/09/2026: qualificacao, CONSIDERANDO,
    secoes 1 a 8, assinaturas e ANEXO 1 (historico dos valores unitarios) ao
    final. A secao 2 tem redacao propria por metodo canonico (PC, Financeiro
    e Itens Consumidos). `modo_modelo_em_branco=True` produz a mesma estrutura
    sem afirmar fato algum ainda nao comprovado.

    O documento e camada de APRESENTACAO: nenhum valor e recalculado aqui.
    """
    if campos_manuais is None:
        campos_manuais = {}
    dados = _extrair_dados(leitura_ou_objeto, identificacao)
    if dados.get("parcelas_candidatas") and not modo_modelo_em_branco:
        raise ValueError("Emissão bloqueada: novas parcelas da candidata aguardam homologação documental.")
    if dados.get("pagamento_pendente_experimental"):
        raise ValueError(
            "Emissão bloqueada: pagamento pendente experimental aguarda homologação documental."
        )
    if not modo_modelo_em_branco and dados.get("vta") is None and dados.get("vta_previa") is not None:
        # Nem a montagem aceita um valor em PRÉVIA no lugar do VTA oficial.
        from _seguranca_documental import MENSAGEM_VTA_PRELIMINAR, VtaNaoOficialError
        raise VtaNaoOficialError("Emissão bloqueada: " + MENSAGEM_VTA_PRELIMINAR)
    dados["_modo_branco"] = bool(modo_modelo_em_branco)
    doc = _configurar_documento()

    _ta_titulo(doc, dados, campos_manuais)
    _ta_qualificacao(doc, campos_manuais)
    _ta_considerandos(doc, dados, campos_manuais)
    _ta_abertura(doc)
    _ta_secao1_reajustes(doc, dados, campos_manuais)
    _ta_secao2_retroativo(doc, dados, campos_manuais)
    _ta_secao3_composicao_vta(doc, dados)
    _ta_secao4_valores_unitarios(doc, dados)
    _ta_secao5_aditivos(doc, dados)
    _ta_secoes_finais(doc, dados, campos_manuais)
    _ta_assinaturas(doc, campos_manuais)
    _ta_anexo1_valores_unitarios(doc, dados)
    _adicionar_id_apuracao_rodape(doc, dados)
    _acabamento_de_leiaute(doc)

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Etapa 29B — modelos em branco (wrappers finos, sem duplicar estrutura).
# Nao leem session_state; produzem bytes deterministicos a partir de {} apenas.
# ---------------------------------------------------------------------------

def gerar_modelo_branco_despacho() -> bytes:
    """Modelo em branco do Despacho Saneador (sem dados de Coleta/sessao)."""
    return gerar_despacho_saneador({}, {}, {}, modo_modelo_em_branco=True)


def gerar_modelo_branco_termo() -> bytes:
    """Modelo em branco do Termo de Apostila (sem dados de Coleta/sessao)."""
    return _renderizar_termo_apostila({}, {}, {}, modo_modelo_em_branco=True)


# Modelo aprovado em 09/09/2026. A parcela potencial e SEMPRE nomeada em caixa
# baixa: a natureza ("nao integra o valor reconhecido a pagar") e explicada no
# texto, nunca incorporada ao nome da parcela.
ROTULO_POTENCIAL_TERMO = "retroativo potencial"
# R8 (12.37): o apurado apresentado e o POSITIVO total; o liquido tecnico nao o
# substitui. O negativo nao confirmado tem linha e rotulo proprios.
ROTULO_POTENCIAL_APURADO_TERMO = "retroativo potencial positivo apurado"
ROTULO_POTENCIAL_NEGATIVO_TERMO = "potencial negativo não confirmado"
# RP-1 (12.36): com potencial do ciclo vigente ja contemplado na execucao/saldo.
ROTULO_POTENCIAL_ADICIONAL_TERMO = "retroativo potencial adicional"
ROTULO_POTENCIAL_CONTEMPLADO_TERMO = "retroativo potencial já contemplado (ciclo vigente)"
TITULO_TERMO = "TERMO DE APOSTILA"
TITULO_TERMO_MODELO = "TERMO DE APOSTILA - MODELO PADRÃO"
TITULO_ANEXO_VU = "ANEXO 1 - HISTÓRICO DOS VALORES UNITÁRIOS POR CICLO"

# Estrutura comum do Termo. Titulos e cabecalhos dos quadros sao FONTE UNICA,
# consumida tanto pelo documento processado quanto pelo modelo em branco: o
# modelo difere no CONTEUDO das celulas, nunca na estrutura.
TITULO_QUADRO1_TERMO = "Quadro 1 — Síntese dos reajustes concedidos"
CABECALHO_QUADRO1_TERMO = [
    "Ref.", "Ciclo", "Percentual aplicado", "Efeitos financeiros", "Situação",
]
ROTULO_ACUMULADO_TERMO = "Acumulado"
EFEITO_ACUMULADO_TERMO = "Conforme composição dos ciclos"
SITUACAO_ACUMULADO_TERMO = "Percentual acumulado apurado"
TITULO_QUADRO2_FINANCEIRO_TERMO = "Quadro 2 — Apuração financeira por ciclo"
CABECALHO_QUADRO2_FINANCEIRO_TERMO = [
    "Ciclo", "Valor pago efetivo", "Valor devido após o reajuste",
    "Diferença/retroativo",
]
TITULO_QUADRO3_TERMO = "Quadro 3 — Composição do Valor Total Atualizado do Contrato"
CABECALHO_QUADRO3_TERMO = ["Ref.", "Descrição", "Valor"]
TITULO_QUADRO4_TERMO = "Quadro 4 — Aditivos e supressões considerados"
CABECALHO_QUADRO4_TERMO = ["Ciclo", "Alterações consideradas", "Impacto atualizado total"]
TITULO_TABELA_ANEXO_VU = "Tabela 1 - Valores unitários por ciclo"


def _ta_titulo(doc: Document, dados: dict, cm: dict) -> None:
    titulo = TITULO_TERMO_MODELO if dados.get("_modo_branco") else TITULO_TERMO
    _titulo_secao(doc, titulo, tamanho=12,
                  alinhamento=WD_ALIGN_PARAGRAPH.CENTER)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _adicionar_run(p, "Contrato nº ")
    _texto_ou_marcador(p, _campo(cm, "contrato"), "Numero do contrato")
    doc.add_paragraph()


def _ta_par(doc: Document, numero: str) -> Any:
    """Paragrafo numerado do corpo do Termo (ex.: "2.1.")."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(p, f"{numero}. ")
    return p


def _ta_potenciais(dados: dict) -> tuple[float | None, float | None, bool]:
    """(incorporado ao VTA, apurado liquido, sao_diferentes).

    Consome valores JA PRONTOS da cadeia canonica — nada e recalculado. A
    disponibilidade vem dos SINAIS canonicos (`vta_tem_parcela_potencial`,
    `vta_tem_potencial_apurado`, presenca da grandeza em
    `situacao_retroativos_pc`), nunca de truthiness: apurado liquido igual a
    R$ 0,00 e um resultado conhecido, nao ausencia — e pode conviver com uma
    parcela incorporada positiva, por forca da regra prudencial.
    """
    incorporado = _num_ou_none(dados.get("vta_retroativo_potencial"))
    if not dados.get("vta_tem_parcela_potencial"):
        incorporado = None
    situacao = dados.get("situacao_retroativos_pc") or {}
    apurado = _num_ou_none(situacao.get("potencial"))
    if apurado is None and dados.get("vta_tem_potencial_apurado"):
        apurado = _num_ou_none(dados.get("vta_retroativo_potencial_apurado"))
    diferentes = (
        incorporado is not None and apurado is not None
        and round(incorporado, 2) != round(apurado, 2)
    )
    return incorporado, apurado, diferentes


def _ta_tem_potencial(dados: dict) -> bool:
    """Ha parcela potencial MATERIAL a declarar no documento.

    Zero conhecido sozinho nao gera bloco (nao se escreve "potencial de
    R$ 0,00" so para preencher espaco); mas apurado zero com incorporado
    positivo e material — o documento precisa explicar os dois.
    """
    incorporado, apurado, _ = _ta_potenciais(dados)
    if incorporado is not None and round(incorporado, 2):
        return True
    return apurado is not None and round(apurado, 2) != 0


def _ta_ordem_ciclo(ciclo: Any) -> tuple[int, str]:
    texto = str(ciclo).strip().upper()
    return (
        int(texto[1]) if len(texto) == 2 and texto[0] == "C"
        and texto[1].isdigit() else 99,
        texto,
    )


def _ta_origem_potencial(
    dados: dict, apurado: float | None
) -> list[tuple[str, float, float | None]]:
    """Decomposicao por ciclo do retroativo potencial APURADO.

    Le `situacao_retroativos_pc["por_ciclo"]`, que a cadeia canonica ja agrega
    por ciclo; o renderer nao recompoe nada a partir dos PCs. `delta_potencial`
    e a parcela de retroativo potencial do ciclo; `valor_atualizado_em_analise`
    e o valor atualizado dos PCs ainda em analise pela area gestora naquele
    ciclo — nunca a execucao total do ciclo.

    Devolve lista vazia quando a decomposicao nao fecha com o total apurado
    (PCs sem ciclo, em intervalo precluso ou indeterminados nao entram no
    `por_ciclo`): nesse caso o documento informa o total e a origem generica,
    sem atribuir ciclo algum.
    """
    if apurado is None:
        return []
    por_ciclo = (dados.get("situacao_retroativos_pc") or {}).get("por_ciclo") or {}
    origens: list[tuple[str, float, float | None]] = []
    for ciclo in sorted(por_ciclo, key=_ta_ordem_ciclo):
        bloco = por_ciclo.get(ciclo) or {}
        # R8 (12.37): a origem explica o POSITIVO apurado, ciclo a ciclo.
        potencial = _num_ou_none(
            bloco.get("delta_potencial_positivo")
            if "delta_potencial_positivo" in bloco else bloco.get("delta_potencial")
        )
        if potencial is None or not round(potencial, 2):
            continue
        em_analise = _num_ou_none(bloco.get("valor_atualizado_em_analise"))
        if em_analise is not None and not round(em_analise, 2):
            em_analise = None
        origens.append((remover_emojis_leve(ciclo).strip(),
                        round(potencial, 2), em_analise))
    if not origens:
        return []
    # Fechamento EXATO em centavos: comparacao monetaria inteira, imune a
    # representacao binaria. Diferenca de 1 centavo NAO e igualdade. Isto e
    # validacao de APRESENTACAO — nenhum valor e alterado, rateado ou
    # corrigido; nao fechando, a origem por ciclo simplesmente nao e publicada.
    centavos_total = round(round(apurado, 2) * 100)
    centavos_ciclos = sum(round(valor * 100) for _c, valor, _e in origens)
    if centavos_total != centavos_ciclos:
        return []
    return origens


def _ta_texto_origem_potencial(dados: dict, apurado: float | None) -> str:
    """Frase automatica da ORIGEM do retroativo potencial apurado (metodo PC).

    Vazia quando a decomposicao canonica por ciclo nao esta disponivel de
    forma confiavel: nunca inventa ciclo nem valor-base.
    """
    origens = _ta_origem_potencial(dados, apurado)
    if not origens:
        return ""
    total = formatar_moeda(apurado)
    if len(origens) == 1:
        # Publica o delta do PROPRIO ciclo, nunca o total consolidado.
        ciclo, potencial_ciclo, em_analise = origens[0]
        valor_ciclo = formatar_moeda(potencial_ciclo)
        # A sujeicao a validacao ja foi dita na frase de abertura do item 2.4;
        # aqui interessa identificar o ciclo de origem, sem repeti-la.
        texto = (
            f" O retroativo potencial apurado de {total} decorre dos Pedidos de "
            f"Compra do ciclo {ciclo}."
        )
        if em_analise is not None:
            texto += (
                f" Esses eventos correspondem a {formatar_moeda(em_analise)} em "
                f"valor atualizado em análise no ciclo, dos quais {valor_ciclo} "
                "representam a diferença potencial decorrente do reajuste."
            )
        return texto
    ciclos = [ciclo for ciclo, _p, _e in origens]
    lista = ", ".join(ciclos[:-1]) + " e " + ciclos[-1]
    partes = []
    for ciclo, potencial, em_analise in origens:
        parte = f"{ciclo} — {formatar_moeda(potencial)} de retroativo potencial"
        if em_analise is not None:
            parte += (
                f", associado a {formatar_moeda(em_analise)} em valor "
                "atualizado em análise"
            )
        partes.append(parte)
    return (
        f" O retroativo potencial apurado de {total} decorre de parcelas ainda "
        f"sujeitas à validação nos ciclos {lista}. Por ciclo, correspondem a: "
        + "; ".join(partes) + "."
    )


def _ta_qualificacao(doc: Document, cm: dict) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(p,
        "A TELECOMUNICAÇÕES BRASILEIRAS S.A. - TELEBRAS, sociedade de economia "
        "mista, vinculada ao Ministério das Comunicações, com sede no SIG, "
        "Quadra 04, Bloco A, Salas 201 a 224, Edifício Capital Financial Center, "
        "CEP nº 70.610-440, inscrita no CNPJ sob o n.º 00.336.701/0001-04, "
        "doravante denominada TELEBRAS, neste ato representada por ")
    _texto_ou_marcador(p, _campo(cm, "representante_telebras_1_nome"), "Nome do 1o representante da Telebras")
    _adicionar_run(p, ", Matrícula ")
    _texto_ou_marcador(p, _campo(cm, "representante_telebras_1_matricula"), "Matricula do 1o representante")
    _adicionar_run(p, ", e por seu ")
    _texto_ou_marcador(p, _campo(cm, "representante_telebras_2_cargo"), "Cargo do 2o representante da Telebras")
    _adicionar_run(p, ", Matrícula ")
    _texto_ou_marcador(p, _campo(cm, "representante_telebras_2_matricula"), "Matricula do 2o representante")
    _adicionar_run(p, ", nos termos da Diretriz nº 229/2018, apostila o Contrato nº ")
    _texto_ou_marcador(p, _campo(cm, "contrato"), "Numero do contrato")
    _adicionar_run(p, ", celebrado com a empresa ")
    _texto_ou_marcador(p, _campo(cm, "empresa_contratada"), "Nome/qualificacao da empresa contratada")
    _adicionar_run(p,
        ", doravante denominada CONTRATADA, com fundamento no parágrafo 7º do "
        "art. 81 da Lei nº 13.303, de 30 de junho de 2016, na legislação "
        "aplicável, no Regulamento de Licitações e Contratos da Telebras e nos "
        "documentos constantes do processo.")
    doc.add_paragraph()


TEXTO_CONSIDERANDO_ATA_1869 = (
    "A deliberação da Diretoria Executiva da Telebras, consignada na Ata da "
    "1869ª Reunião Ordinária, de 13 de janeiro de 2026, que revogou a "
    "suspensão anteriormente imposta à tramitação dos reajustes contratuais e "
    "restabeleceu a normalidade do respectivo processamento;"
)
TEXTO_CONSIDERANDO_DUAS_CASAS = (
    "A adoção, em cada ciclo de reajuste, do respectivo percentual apurado "
    "com duas casas decimais;"
)


def _ta_considerandos(doc: Document, dados: dict, cm: dict) -> None:
    """CONSIDERANDO do modelo aprovado, com numeracao sempre sequencial.

    Itens inaplicaveis (deliberacao institucional e instrumentos posteriores
    nao informados) simplesmente nao sao emitidos no documento processado —
    sem lacuna na numeracao e sem considerando vazio.
    """
    _titulo_secao(doc, "CONSIDERANDO:")
    branco = dados.get("_modo_branco")
    contador = {"n": 0}

    def item():
        contador["n"] += 1
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, f"{contador['n']}. ", negrito=True)
        return p

    deliberacao = _campo(cm, "deliberacao_institucional")
    instrumentos = _campo(cm, "instrumentos_posteriores")

    # 1 — clausula contratual do reajuste (sem hardcode: nao ha fonte canonica)
    p1 = item()
    _texto_ou_marcador(
        p1, _campo(cm, "clausula_reajuste"), "Clausula contratual do reajuste"
    )
    _adicionar_run(p1, " do Contrato nº ")
    _texto_ou_marcador(p1, _campo(cm, "contrato"), "Numero do contrato")
    _adicionar_run(p1,
        ", que disciplina o reajuste contratual, os ciclos de apuração, a "
        "admissibilidade dos pedidos e os respectivos efeitos financeiros;")

    # Deliberacao da Diretoria Executiva (texto institucional fixo; nao depende
    # de `deliberacao_institucional`, reservado a deliberacao adicional).
    _adicionar_run(item(), TEXTO_CONSIDERANDO_ATA_1869)

    # 2 — solicitacao da CONTRATADA (situacao e data canonicas)
    p3 = item()
    if branco:
        _adicionar_run(p3,
            "A solicitação da CONTRATADA a ser identificada pela data ")
        _run_campo_manual(p3, "Data da solicitacao da contratada")
        _adicionar_run(p3, " e pela referência documental ")
        _run_campo_manual(p3, "Referencia documental da solicitacao da contratada")
        _adicionar_run(p3, ";")
    else:
        ciclos = dados.get("ciclos_computados") or []
        situacoes = [
            remover_emojis_leve(c.get("situacao") or "").strip().upper()
            for c in ciclos
        ]
        tempestiva = bool(situacoes) and all(
            situacao.startswith("TEMPESTIVO") for situacao in situacoes
        )
        # Nenhum ciclo computado teve pedido: nao se pode afirmar solicitacao
        # que nao existiu. Caso misto mantem a redacao ordinaria — a
        # solicitacao existiu para parte dos ciclos, e o Quadro 1 discrimina.
        if ciclos and all(_sem_pedido_ciclo(c) for c in ciclos):
            _adicionar_run(
                p3,
                "A inexistência de pedido da CONTRATADA para os ciclos "
                "analisados, que permanecem preclusos, sem efeitos "
                "financeiros;",
            )
        else:
            datas = {
                _data_pedido_documental(c)
                for c in ciclos
                if _data_pedido_documental(c)
            }
            data_canonica = next(iter(datas)) if len(datas) == 1 else None
            _adicionar_run(
                p3,
                "A solicitação tempestiva da CONTRATADA, de " if tempestiva
                else "A solicitação da CONTRATADA, de ",
            )
            _texto_ou_marcador(
                p3,
                data_canonica or _campo(cm, "solicitacao_data"),
                "Data da solicitacao da contratada",
            )
            _adicionar_run(p3, ", instruída em ")
            _texto_ou_marcador(
                p3,
                _campo(cm, "solicitacao_ref"),
                "Referencia documental da solicitacao da contratada",
            )
            _adicionar_run(p3, ";")

    # 3 — informacoes da area gestora (nunca afirmadas como "aprovadas").
    # O considerando herdado sobre "distinguir o historico ja formalizado" foi
    # removido: nao consta do modelo aprovado e a vedacao a dupla contagem ja
    # esta na secao 3 e no item 5.2.
    p5 = item()
    if branco:
        _adicionar_run(p5,
            "As informações da área gestora que vierem a fundamentar a "
            "formalização deverão abranger, quando aplicável, a execução, o "
            "saldo remanescente, os itens contratuais, os aditivos/supressões e "
            "os documentos de suporte da apuração;")
    else:
        _adicionar_run(p5,
            "As informações encaminhadas pela área gestora do contrato quanto à "
            "execução, ao saldo remanescente, aos itens contratuais, aos "
            "aditivos/supressões e aos documentos de suporte da apuração")
        processo = _campo(cm, "processo_ref")
        if processo is not None:
            _adicionar_run(p5, ", instruídas no Processo ")
            _adicionar_run(p5, remover_emojis_leve(processo).strip())
        _adicionar_run(p5, ";")

    # 4 — memoria de calculo (potencial so quando existir de fato)
    p6 = item()
    if branco:
        _adicionar_run(p6, "A memória de cálculo a ser indicada em ")
        _run_campo_manual(p6, "Referencia da memoria de calculo")
        _adicionar_run(p6,
            " deverá apresentar, quando aplicável, os ciclos de reajuste, os "
            "percentuais aplicáveis, os efeitos financeiros, o retroativo "
            "reconhecido, o retroativo potencial e a composição do Valor Total "
            "Atualizado do Contrato;")
    else:
        _adicionar_run(p6, "A memória de cálculo constante em ")
        _texto_ou_marcador(p6, _campo(cm, "memoria_calculo_ref"),
                           "Referencia da memoria de calculo")
        # VTA-C2: em Itens Consumidos nao ha fonte independente de pagamento;
        # o retroativo existe, mas nao se rotula "reconhecido".
        _adicionar_run(p6,
            ", que apurou os ciclos de reajuste, os percentuais aplicáveis, os "
            "efeitos financeiros, o retroativo"
            + ("" if dados.get("metodo") == "d" else " reconhecido"))
        if _ta_tem_potencial(dados):
            _adicionar_run(p6, ", o retroativo potencial")
        _adicionar_run(p6,
            " e a composição do Valor Total Atualizado do Contrato;")

    # 5 — indice e percentual acumulado
    p7 = item()
    if branco:
        _adicionar_run(p7,
            "O índice contratual e o percentual aplicável deverão ser informados "
            "nos campos a seguir: ")
        _run_campo_manual(p7, "Indice contratual")
        _adicionar_run(p7, " e ")
        _run_campo_manual(p7, "Percentual aplicavel")
        _adicionar_run(p7, ";")
    else:
        _adicionar_run(p7, "O índice contratual utilizado na análise, qual seja ")
        indice = _indice_doc(dados)
        if indice:
            _adicionar_run(p7, indice, negrito=True)
        else:
            _run_campo_manual(p7, "Indice contratual")
        _adicionar_run(p7, ", e o percentual acumulado apurado de ")
        var = dados.get("var_acumulada")
        if var is not None:
            _adicionar_run(p7, _fmt_pct_doc(var), negrito=True)
        else:
            _run_campo_manual(p7, "Percentual acumulado apurado")
        _adicionar_run(p7, ";")

    # 6 — concordancia da CONTRATADA
    p8 = item()
    if branco:
        _adicionar_run(p8,
            "A concordância da CONTRATADA, se aplicável, deverá ser registrada em ")
        _run_campo_manual(p8,
                          "Referencia da manifestacao de concordancia da contratada")
        _adicionar_run(p8, ";")
    else:
        _adicionar_run(p8, "As manifestações de concordância da CONTRATADA "
                           "constantes em ")
        _texto_ou_marcador(p8, _campo(cm, "concordancia_ref"),
                           "Referencia da manifestacao de concordancia da contratada")
        _adicionar_run(p8, ";")

    # 7 — certidoes de regularidade
    p9 = item()
    if branco:
        _adicionar_run(p9,
            "As certidões de regularidade da CONTRATADA a referenciar em ")
        _run_campo_manual(p9, "Referencia das certidoes de regularidade")
        _adicionar_run(p9, ";")
    else:
        _adicionar_run(p9, "As certidões de regularidade da CONTRATADA "
                           "constantes em ")
        _texto_ou_marcador(p9, _campo(cm, "regularidade_ref"),
                           "Referencia das certidoes de regularidade")
        _adicionar_run(p9, ";")

    # 8 — adequacao orcamentaria (referencia manual, sem fato inventado)
    p10 = item()
    ref_adequacao = _campo(cm, "adequacao_orcamentaria_ref")
    _adicionar_run(
        p10,
        "A manifestação da Gerência Financeira e Orçamentária – GFO relativa "
        "à adequação orçamentária da presente atualização contratual, "
        "constante do documento ",
    )
    _texto_ou_marcador(
        p10, ref_adequacao, "Referencia da adequacao orcamentaria"
    )
    _adicionar_run(p10, ".")

    # 9 — Despacho Saneador (referencia manual, sem fato inventado)
    p11 = item()
    _adicionar_run(
        p11,
        "O Despacho Saneador relativo à presente matéria, constante do "
        "documento ",
    )
    _texto_ou_marcador(
        p11, _campo(cm, "despacho_saneador_ref"),
        "Referencia do Despacho Saneador",
    )
    _adicionar_run(p11, ".")

    # Percentual de cada ciclo com duas casas decimais (texto fixo).
    _adicionar_run(item(), TEXTO_CONSIDERANDO_DUAS_CASAS)

    # Itens adicionais permanecem condicionais e vêm depois dos itens fixos.
    if branco:
        p_del = item()
        _adicionar_run(
            p_del, "A deliberação institucional aplicável, quando houver: "
        )
        _run_campo_manual(p_del, "Deliberacao institucional aplicavel")
        _adicionar_run(p_del, ";")
    elif deliberacao is not None and not re.search(
        r"1869\s*[ªº°a]?\s*(?:reuni|R\.?O\b)", str(deliberacao), re.IGNORECASE
    ):
        # A Ata da 1869ª RO ja e emitida como considerando fixo: uma
        # deliberacao adicional que a repita nao gera item duplicado. Apenas
        # citar o numero (ex.: um processo "1869/2026") nao a descarta.
        p_del = item()
        texto_del = remover_emojis_leve(deliberacao).strip().rstrip(".;")
        _adicionar_run(p_del, texto_del + ";")

    if branco:
        p_inst = item()
        _adicionar_run(p_inst,
            "Os instrumentos posteriores considerados, quando houver: ")
        _run_campo_manual(p_inst, "Instrumentos posteriores considerados")
        _adicionar_run(p_inst, ".")
    elif instrumentos is not None:
        p_inst = item()
        texto_inst = remover_emojis_leve(instrumentos).strip().rstrip(".;")
        _adicionar_run(p_inst, "Os instrumentos posteriores considerados: "
                            + texto_inst + ".")
    doc.add_paragraph()


def _ta_abertura(doc: Document) -> None:
    _titulo_secao(doc, "FORMALIZA-SE O PRESENTE TERMO DE APOSTILA:")
    doc.add_paragraph()


def _ta_secao1_reajustes(doc: Document, dados: dict, cm: dict) -> None:
    _titulo_secao(doc, "1. Dos reajustes concedidos")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    branco = dados.get("_modo_branco")
    _adicionar_run(p, "1.1. Ao Contrato nº ")
    _texto_ou_marcador(p, _campo(cm, "contrato"), "Numero do contrato")
    if branco:
        _adicionar_run(p,
            ", os reajustes a serem formalizados deverão ser indicados no "
            "Quadro 1.")
    else:
        _adicionar_run(p,
            ", formalizam-se os reajustes contratuais apurados, conforme Quadro 1.")

    _titulo_quadro(doc, TITULO_QUADRO1_TERMO, negrito=False, italico=True)
    # Estrutura unica: o modelo em branco muda apenas o CONTEUDO das celulas
    # (placeholders), nunca as linhas nem a ordem dos blocos que seguem.
    if branco:
        linhas: list[list[str]] = [[
            "[PREENCHER: Ref.]", "[PREENCHER: Ciclo]",
            "[PREENCHER: Percentual aplicável]", "[PREENCHER: Efeitos financeiros]",
            "[PREENCHER: Situação]",
        ]]
        ref_acum = "[PREENCHER: Ref.]"
        pct_acum = "[PREENCHER: Percentual acumulado]"
        situacao_acum = "[PREENCHER: Situação do acumulado]"
    else:
        linhas = []
        ciclos = dados.get("ciclos_computados") or []
        for i, c in enumerate(ciclos):
            pct = c.get("percentual_reajuste")
            linhas.append([
                _LETRAS[i] if i < len(_LETRAS) else str(i + 1),
                remover_emojis_leve(c.get("ciclo") or ""),
                _fmt_pct_doc(pct) if pct is not None else NAO_INFORMADO,
                _efeito_financeiro_ciclo(c),
                remover_emojis_leve(c.get("situacao") or NAO_INFORMADO),
            ])
        ref_acum = _LETRAS[len(ciclos)] if len(ciclos) < len(_LETRAS) else "Acum."
        var = dados.get("var_acumulada")
        pct_acum = _fmt_pct_doc(var) if var is not None else NAO_INFORMADO
        situacao_acum = SITUACAO_ACUMULADO_TERMO
    linhas.append([
        ref_acum, ROTULO_ACUMULADO_TERMO, pct_acum,
        EFEITO_ACUMULADO_TERMO, situacao_acum,
    ])
    _adicionar_tabela(
        doc, CABECALHO_QUADRO1_TERMO, linhas, destacar_placeholders=branco,
    )
    # Itens 1.2 (duas casas decimais) e 1.3+ (perda de efeitos) ficam abaixo do
    # Quadro 1; a numeracao pertence ao Termo, nao ao Despacho Saneador. O
    # modelo em branco traz os mesmos itens, com a regra e a instrucao neutra.
    _paragrafo_percentual_fator(doc, dados, com_exemplo=False, prefixo="1.2. ")
    _paragrafos_perda_efeitos(doc, dados, secao="1", primeiro_item=3)
    doc.add_paragraph()


def _paragrafo_percentual_fator(
    doc: Document, dados: dict, *, com_exemplo: bool, prefixo: str = ""
) -> None:
    """Explicacao do percentual (2 casas) e do fator; texto de fonte unica.

    `prefixo` permite ao Termo emitir o mesmo texto como item numerado ("1.2. ").

    A regra das duas casas e criterio institucional, nao fato da apuracao: o
    modelo em branco a emite igual ao documento processado. Sem ciclos, o
    exemplo numerico nunca e montado — `texto_percentual_fator` devolve so a
    frase geral.
    """
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(
        p,
        prefixo + texto_percentual_fator(dados.get("ciclos"), com_exemplo=com_exemplo),
    )


def _data_documental(valor: Any) -> str:
    if valor is None or not str(valor).strip():
        return NAO_INFORMADO
    if hasattr(valor, "strftime"):
        try:
            return valor.strftime("%d/%m/%Y")
        except (TypeError, ValueError):
            pass
    texto = str(valor).strip()
    for formato in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(texto[:10], formato).strftime("%d/%m/%Y")
        except ValueError:
            continue
    return remover_emojis_leve(texto)


def _texto_metodo_pc(dados: dict, *, objetivo: bool) -> str:
    corte = _data_documental(dados.get("data_corte"))
    if objetivo:
        return (
            "Metodologia utilizada: Pedidos de Compra (PC). Data de corte: "
            f"{corte}. Integram a execução considerada os PCs pagos com data até "
            "o corte. PCs não pagos e com data do PC até o corte permanecem como "
            "valor em análise "
            "pela área gestora. C0 não recebe reajuste; de C1 em diante, o "
            "reajuste observa os efeitos financeiros. PCs posteriores ao corte "
            "não integram esta apuração."
        )
    return (
        "No método Pedidos de Compra (PC), a data de corte adotada é "
        f"{corte}. Os PCs pagos com data até o corte integram a execução "
        "considerada; os PCs não pagos e com data do PC até o corte permanecem "
        "como valor em análise pela "
        "área gestora. C0 não recebe reajuste e não gera retroativo. De C1 em "
        "diante, havendo efeito financeiro, a diferença dos PCs pagos constitui "
        "retroativo reconhecido e a diferença dos PCs não pagos constitui "
        "retroativo potencial. PCs posteriores à data de corte não integram "
        "esta apuração."
    )


def _linhas_pc_documentais(dados: dict) -> list[list[str]]:
    situacao = dados.get("situacao_retroativos_pc") or {}
    por_ciclo = situacao.get("por_ciclo") or {}
    linhas = []
    for ciclo in ("C0", "C1", "C2", "C3", "C4"):
        bloco = por_ciclo.get(ciclo)
        if not bloco:
            continue
        original = _num_ou_none(bloco.get("valor_original_reconhecido"))
        atualizado = _num_ou_none(bloco.get("valor_atualizado_reconhecido"))
        retro = _num_ou_none(bloco.get("retroativo"))
        linhas.append([
            ciclo,
            formatar_moeda(original),
            formatar_moeda(atualizado),
            formatar_moeda(retro),
        ])
    totais = {
        "valor_original_reconhecido": _num_ou_none(
            situacao.get("original_reconhecido")
        ),
        "valor_atualizado_reconhecido": _num_ou_none(
            situacao.get("atualizado_reconhecido")
        ),
        "retroativo": _num_ou_none(situacao.get("reconhecido")),
    }
    residuais = {}
    for chave, total in totais.items():
        if total is None:
            residuais[chave] = None
            continue
        exibido = sum(
            _num_ou_none((por_ciclo.get(ciclo) or {}).get(chave)) or 0.0
            for ciclo in ("C0", "C1", "C2", "C3", "C4")
        )
        residuais[chave] = round(total - exibido, 2)
    quantidade_residual = sum(
        int((situacao.get(chave) or {}).get("quantidade") or 0)
        for chave in ("intervalo_precluso", "indeterminado")
    )
    if quantidade_residual or any(
        valor is not None and abs(valor) > 0.004 for valor in residuais.values()
    ):
        linhas.append([
            "Outras situações até a data de corte",
            formatar_moeda(residuais["valor_original_reconhecido"]),
            formatar_moeda(residuais["valor_atualizado_reconhecido"]),
            formatar_moeda(residuais["retroativo"]),
        ])
    return linhas


def _ta_secao2_retroativo(doc: Document, dados: dict, cm: dict) -> None:
    """Secao 2, com redacao propria por METODO CANONICO.

    O metodo vem de `dados["metodo"]` (CONTROLE!B1 normalizado): nenhuma
    inferencia por presenca de tabela. O despacho e EXPLICITO — Financeiro so
    quando o metodo canonico e `principal`. Metodo ausente, desconhecido ou
    PC sem consolidacao caem em bloco neutro, nunca em Financeiro por
    conveniencia.
    """
    _titulo_secao(doc, "2. Da apuração financeira dos valores retroativos")
    if dados.get("_modo_branco"):
        _ta_secao2_branco(doc)
        return
    metodo = dados.get("metodo")
    if metodo == "pc":
        if dados.get("situacao_retroativos_pc"):
            _ta_secao2_pc(doc, dados)
        else:
            _ta_secao2_pc_sem_consolidacao(doc)
    elif metodo == "d":
        if dados.get("pagamento_pendente_documental"):
            _ta_secao2_pagamento_pendente(doc, dados)
        else:
            _ta_secao2_consumidos(doc, dados)
    elif metodo == "principal":
        _ta_secao2_financeiro(doc, dados, cm)
    else:
        _ta_secao2_metodo_indefinido(doc)


def _ta_secao2_pc_sem_consolidacao(doc: Document) -> None:
    """PC declarado, sem consolidacao dos Pedidos de Compra disponivel."""
    texto = (
        "A apuração segue o método de Pedidos de Compra, cuja consolidação não "
        "se encontra disponível nesta análise. Os valores retroativos deverão "
        "ser apurados e conferidos antes da formalização."
    )
    p = _ta_par(doc, "2.1")
    _adicionar_run(p, texto)
    _titulo_quadro(
        doc, "Quadro 2 — Situação da apuração financeira",
        negrito=False, italico=True,
    )
    _adicionar_tabela(doc, ["Situação"], [[texto]])
    doc.add_paragraph()


def _ta_secao2_metodo_indefinido(doc: Document) -> None:
    """Metodo ausente ou desconhecido: nenhuma metodologia e afirmada."""
    texto = (
        "O método de apuração aplicável não está definido nesta análise. Os "
        "valores retroativos deverão ser apurados e informados conforme o "
        "método próprio do contrato, antes da formalização."
    )
    p = _ta_par(doc, "2.1")
    _adicionar_run(p, texto)
    _titulo_quadro(
        doc, "Quadro 2 — Situação da apuração financeira",
        negrito=False, italico=True,
    )
    _adicionar_tabela(doc, ["Situação"], [[texto]])
    doc.add_paragraph()


def _ta_secao2_branco(doc: Document) -> None:
    """Modelo em branco: instrui o preenchimento, sem afirmar apuracao."""
    p = _ta_par(doc, "2.1")
    _adicionar_run(p,
        "Os valores financeiros que eventualmente integrem a formalização "
        "deverão ser informados nos campos e quadros desta seção, incluindo o "
        "valor pago efetivo ")
    _run_campo_manual(p, "Valor pago efetivo")
    _adicionar_run(p, ", o valor devido após o reajuste ")
    _run_campo_manual(p, "Valor devido apos o reajuste")
    _adicionar_run(p, " e a diferença ou retroativo ")
    _run_campo_manual(p, "Valor retroativo a pagar")
    _adicionar_run(p, ", quando aplicável, conforme Quadro 2.")
    # A redacao e o quadro desta secao variam por metodo canonico; o modelo
    # adota o formato da apuracao financeira e avisa quem o preenche.
    _adicionar_run(p,
        " Esta seção deverá ser adaptada ao método de apuração adotado "
        "(Financeiro, Pedidos de Compra ou Itens Consumidos).")
    _titulo_quadro(
        doc, TITULO_QUADRO2_FINANCEIRO_TERMO, negrito=False, italico=True,
    )
    _adicionar_tabela(
        doc,
        CABECALHO_QUADRO2_FINANCEIRO_TERMO,
        [[
            "[PREENCHER: Ciclo]",
            "[PREENCHER: Valor pago efetivo]",
            "[PREENCHER: Valor devido apos o reajuste]",
            "[PREENCHER: Valor retroativo a pagar]",
        ]],
        destacar_placeholders=True,
    )
    doc.add_paragraph()


def _ta_secao2_pc(doc: Document, dados: dict) -> None:
    """Metodo Pedidos de Compra: execucao reconhecida e retroativo potencial."""
    situacao = dados["situacao_retroativos_pc"]
    corte = _data_documental(dados.get("data_corte"))

    p = _ta_par(doc, "2.1")
    _adicionar_run(p,
        "Para a apuração pelo método de Pedidos de Compra, são considerados "
        "como execução reconhecida os Pedidos de Compra marcados como pagos à "
        "CONTRATADA e com data até a data de corte da apuração, fixada em "
        f"{corte}.")

    p = _ta_par(doc, "2.2")
    _adicionar_run(p,
        "No ciclo inicial (C0), por se tratar do período anterior ao primeiro "
        "reajuste, os valores dos Pedidos de Compra são considerados pelos "
        "seus valores originais, sem geração de retroativo. A partir de C1, "
        "quando o Pedido de Compra estiver alcançado pelos efeitos financeiros "
        "do reajuste, a diferença entre o valor originalmente considerado e o "
        "valor reajustado corresponde ao retroativo reconhecido.")

    p = _ta_par(doc, "2.3")
    _adicionar_run(p,
        "Com esses critérios, a execução reconhecida até a data de corte "
        "corresponde a ")
    _adicionar_run(p, formatar_moeda(situacao.get("original_reconhecido")),
                   negrito=True)
    _adicionar_run(p, " em valores originais e a ")
    _adicionar_run(p, formatar_moeda(situacao.get("atualizado_reconhecido")),
                   negrito=True)
    _adicionar_run(p,
        " após a aplicação dos reajustes cabíveis, resultando em retroativo "
        "reconhecido de ")
    _adicionar_run(p, formatar_moeda(situacao.get("reconhecido")), negrito=True)
    _adicionar_run(p, ", conforme Quadro 2.")

    _titulo_quadro(
        doc, "Quadro 2 — Execução reconhecida e retroativo por ciclo",
        negrito=False, italico=True,
    )
    linhas = _linhas_pc_documentais(dados)
    linhas.append([
        "Total",
        formatar_moeda(situacao.get("original_reconhecido")),
        formatar_moeda(situacao.get("atualizado_reconhecido")),
        formatar_moeda(situacao.get("reconhecido")),
    ])
    _adicionar_tabela(
        doc,
        ["Ciclo", "Pedidos de Compra reconhecidos / valor original",
         "Pedidos de Compra reconhecidos / valor atualizado",
         "Retroativo reconhecido"],
        linhas,
    )
    doc.add_paragraph()

    incorporado, apurado_liquido, _diferentes_liquido = _ta_potenciais(dados)
    if not _ta_tem_potencial(dados):
        # Sem parcela potencial MATERIAL: nao ha 2.4-2.7 nem Quadro 3. Zero
        # apurado isolado nao vira paragrafo so para preencher espaco.
        return

    # R8 (12.37): o apurado apresentado e o POSITIVO; o negativo nao confirmado
    # tem frase e linha proprias e nunca e abatido do positivo.
    apurado, valor_negativo, _liquido = _potencial_partes({
        "potencial": apurado_liquido,
        "potencial_negativo": (dados.get("situacao_retroativos_pc") or {}).get("potencial_negativo"),
    })
    negativo = valor_negativo is not None and round(valor_negativo, 2) < 0
    diferentes = (
        incorporado is not None and apurado is not None
        and round(incorporado, 2) != round(apurado, 2)
    )
    # ORIGEM da parcela: decomposicao canonica por ciclo, quando confiavel.
    # Explica o APURADO, que e a grandeza que decorre dos deltas dos PCs.
    texto_origem = _ta_texto_origem_potencial(dados, apurado)
    p = _ta_par(doc, "2.4")
    _adicionar_run(p,
        "Além do retroativo reconhecido, foram identificados Pedidos de Compra "
        "ainda sujeitos à validação pela área gestora.")
    if incorporado is not None:
        _adicionar_run(p,
            " O retroativo potencial incorporado ao Valor Total Atualizado do "
            f"Contrato corresponde a {formatar_moeda(incorporado)}.")
        if diferentes and not texto_origem:
            _adicionar_run(p,
                " O retroativo potencial positivo apurado é de "
                f"{formatar_moeda(apurado)}.")
    elif apurado is not None and not texto_origem:
        _adicionar_run(p,
            " O retroativo potencial apurado corresponde a "
            f"{formatar_moeda(apurado)}.")
    if texto_origem:
        _adicionar_run(p, texto_origem)
    contemplado = _contemplado(dados)
    if contemplado:
        # RP-1: apurado, ja contemplado e adicional, cada um pelo nome.
        _adicionar_run(p,
            f" Desse retroativo potencial, {formatar_moeda(contemplado)} refere-se "
            "a Pedidos de Compra do ciclo vigente cujo consumo já integra a "
            "execução e o saldo atualizados e não é somado novamente ao Valor "
            "Total Atualizado do Contrato; a parcela potencial adicional "
            f"incorporada é de {formatar_moeda(incorporado or 0.0)}.")
    if negativo:
        _adicionar_run(p,
            f" Há também {formatar_moeda(valor_negativo)} de potencial negativo "
            "não confirmado. Por critério prudencial, parcela potencial negativa "
            "permanece visível, não reduz o Valor Total Atualizado do Contrato e "
            "não compensa parcela potencial positiva.")

    p = _ta_par(doc, "2.5")
    _adicionar_run(p,
        "Para fins de transparência, a situação dos valores retroativos "
        "apurados fica consolidada no quadro complementar.")

    _titulo_quadro(
        doc, "Quadro complementar — Situação dos valores retroativos",
        negrito=False, italico=True,
    )
    linhas_q3 = [[
        "Retroativo reconhecido",
        formatar_moeda(situacao.get("reconhecido")),
        "Sim, já refletido na execução atualizada",
        "Sim",
        "Reconhecido",
    ]]
    destaque: set[int] = set()
    if incorporado is not None:
        destaque.add(len(linhas_q3))
        linhas_q3.append([
            ROTULO_POTENCIAL_ADICIONAL_TERMO if contemplado else ROTULO_POTENCIAL_TERMO,
            formatar_moeda(incorporado),
            "Sim",
            "Não",
            "Aguardando validação pela área gestora",
        ])
        if contemplado:
            destaque.add(len(linhas_q3))
            linhas_q3.append([
                ROTULO_POTENCIAL_CONTEMPLADO_TERMO,
                formatar_moeda(contemplado),
                "Sim, já refletido na execução/saldo atualizados",
                "Não",
                "Aguardando validação pela área gestora",
            ])
        if diferentes:
            destaque.add(len(linhas_q3))
            linhas_q3.append([
                ROTULO_POTENCIAL_APURADO_TERMO,
                formatar_moeda(apurado),
                # RP-1: o positivo apurado integra o VTA uma unica vez (ja
                # contemplado + adicional).
                "Sim, uma única vez (já contemplado + adicional)"
                if contemplado else "Não",
                "Não",
                "Valor apurado = já contemplado + parcela adicional"
                if contemplado else
                "Valor apurado, distinto da parcela incorporada",
            ])
    elif apurado is not None and (round(apurado, 2) or not negativo):
        destaque.add(len(linhas_q3))
        linhas_q3.append([
            ROTULO_POTENCIAL_TERMO,
            formatar_moeda(apurado),
            # RP-1: sem parcela adicional, o potencial positivo do ciclo
            # vigente esta no VTA pela execucao/saldo atualizados.
            "Sim, já refletido na execução/saldo atualizados"
            if contemplado else NAO_INFORMADO,
            "Não",
            "Aguardando validação pela área gestora",
        ])
    if negativo:
        # R8 (12.37): linha propria; nunca abatida do positivo.
        destaque.add(len(linhas_q3))
        linhas_q3.append([
            ROTULO_POTENCIAL_NEGATIVO_TERMO,
            formatar_moeda(valor_negativo),
            "Não",
            "Não",
            "Parcela potencial negativa não reduz o Valor Total Atualizado",
        ])
    _adicionar_tabela(
        doc,
        ["Natureza", "Valor", "Integra o Valor Total Atualizado",
         "Integra o valor reconhecido a pagar nesta data", "Situação"],
        linhas_q3,
        linhas_destaque=destaque,
    )
    doc.add_paragraph()

    if incorporado is not None:
        p = _ta_par(doc, "2.6")
        _adicionar_run(p,
            f"O retroativo potencial, no valor de {formatar_moeda(incorporado)}, "
            "integra o Valor Total Atualizado do Contrato e é considerado para "
            "fins de adequação orçamentária, por critério prudencial.")

    p = _ta_par(doc, "2.7" if incorporado is not None else "2.6")
    _adicionar_run(p,
        "A inclusão dessa parcela no Valor Total Atualizado não representa "
        "reconhecimento definitivo da obrigação nem autoriza, por si só, o "
        "pagamento. A conversão do retroativo potencial em retroativo "
        "reconhecido dependerá da validação dos respectivos Pedidos de Compra "
        "pela área gestora, a quem competem a confirmação desses eventos e os "
        "procedimentos relacionados ao eventual pagamento.")
    doc.add_paragraph()


def _ta_secao2_financeiro(doc: Document, dados: dict, cm: dict) -> None:
    """Metodo Financeiro (Mensalidade): execucao por competencia.

    Nenhuma mencao a Pedido de Compra e nenhuma mencao a retroativo potencial,
    que nao e grandeza deste metodo.
    """
    p = _ta_par(doc, "2.1")
    _adicionar_run(p,
        "A apuração financeira consolidada indicou, na execução realizada por "
        "competência, valor pago efetivo de ")
    vp = _valor_pago_total(dados)
    if vp is not None:
        _adicionar_run(p, formatar_moeda(vp), negrito=True)
    else:
        _valor_moeda_ou_marcador(p, _campo(cm, "valor_pago_efetivo"),
                                 "Valor pago efetivo")
    _adicionar_run(p, " e valor devido após o reajuste de ")
    vat = _valor_atualizado_total(dados)
    if vat is not None:
        _adicionar_run(p, formatar_moeda(vat), negrito=True)
    else:
        _valor_moeda_ou_marcador(p, _campo(cm, "valor_teorico"),
                                 "Valor devido apos o reajuste")
    _adicionar_run(p, ", resultando em valor retroativo a pagar de ")
    # Mesma selecao explicita da secao 3: secoes 2 e 3 nunca divergem.
    retro = _ta_retroativo_do_metodo(dados)
    if retro is not None:
        _adicionar_run(p, formatar_moeda(retro), negrito=True)
    else:
        if dados.get("_modo_branco"):
            _run_campo_manual(p, "Valor retroativo a pagar")
        else:
            _adicionar_run(p, "Não apurado", negrito=True)
    _adicionar_run(p, ", conforme Quadro 2.")

    _titulo_quadro(
        doc, TITULO_QUADRO2_FINANCEIRO_TERMO, negrito=False, italico=True,
    )
    linhas: list[list[str]] = []
    tot_pago = tot_teorico = tot_delta = None
    for lin in _linhas_financeiro(dados):
        vpg = _num_ou_none(lin.get("valor_pago"))
        vtc = _num_ou_none(lin.get("valor_atualizado"))
        vdl = _num_ou_none(lin.get("delta"))
        linhas.append([
            remover_emojis_leve(lin.get("ciclo") or ""),
            formatar_moeda(vpg) if vpg is not None else "",
            formatar_moeda(vtc) if vtc is not None else "",
            formatar_moeda(vdl) if vdl is not None else "",
        ])
        if vpg is not None:
            tot_pago = (tot_pago or 0.0) + vpg
        if vtc is not None:
            tot_teorico = (tot_teorico or 0.0) + vtc
        if vdl is not None:
            tot_delta = (tot_delta or 0.0) + vdl
    if not linhas:
        linhas = [["—", "", "", ""]]
    # A coluna Total não pode transformar retroativo oficial
    # indisponível em zero a partir de componentes informativos.
    total_delta = _ta_retroativo_do_metodo(dados)
    linhas.append([
        "Total",
        formatar_moeda(tot_pago) if tot_pago is not None else "",
        formatar_moeda(tot_teorico) if tot_teorico is not None else "",
        formatar_moeda(total_delta) if total_delta is not None else "Não apurado",
    ])
    _adicionar_tabela(doc, CABECALHO_QUADRO2_FINANCEIRO_TERMO, linhas)
    doc.add_paragraph()


def _quadro_pagamento_pendente_docx(doc: Document, dados: dict) -> None:
    from _sumario_executivo import CAMPOS_PAGAMENTO_PENDENTE_DOCUMENTAL, TEXTO_NATUREZA_PAGAMENTO_PENDENTE
    comp = dados["pagamento_pendente_documental"]
    for r in comp["linhas"]:
        _titulo_quadro(doc, f"Ciclo {r['ciclo']} — consumo e pagamento")
        linhas = [[rotulo, RETROATIVO_PENDENTE if chave == "retroativo" and r[chave] is None
                   else formatar_moeda(-r[chave] if chave == "glosa" else r[chave])]
                  for chave, rotulo in CAMPOS_PAGAMENTO_PENDENTE_DOCUMENTAL]
        destaques = {i for i,(chave, _) in enumerate(CAMPOS_PAGAMENTO_PENDENTE_DOCUMENTAL)
                     if chave in ("principal_pendente", "retroativo_potencial_apurado")}
        _adicionar_tabela(doc, ["Indicador", "Valor"], linhas, linhas_destaque=destaques)
    _adicionar_run(doc.add_paragraph(), TEXTO_NATUREZA_PAGAMENTO_PENDENTE)


def _ta_secao2_pagamento_pendente(doc: Document, dados: dict) -> None:
    _adicionar_run(_ta_par(doc, "2.1"),
        "A apuração considera as quantidades consumidas informadas, os valores unitários "
        "aplicáveis e as parcelas de pagamento declaradas por ciclo. Não presume "
        "pagamento integral a partir do consumo físico.")
    _adicionar_run(_ta_par(doc, "2.2"),
        "Os valores das modalidades de pagamento pendente constam dos quadros seguintes, "
        "distinguindo as deduções definitivas, o principal pendente e o retroativo potencial.")
    _quadro_pagamento_pendente_docx(doc, dados)
    doc.add_paragraph()


def _ta_secao2_consumidos(doc: Document, dados: dict) -> None:
    """Metodo Itens Consumidos: consumo itemizado, sem base mensal nem PC.

    O retroativo vem da medida PROPRIA do metodo
    (`dados["retroativo_consumidos"]`), nunca de Financeiro ou PC. Ausencia e
    distinta de zero: sem evidencia consumida, o documento nao afirma valor.
    """
    p = _ta_par(doc, "2.1")
    _adicionar_run(p,
        "Para a apuração pelo método de Itens Consumidos, a base considerada é "
        "o consumo itemizado declarado para o contrato, atualizado pelos ciclos "
        "de reajuste aplicáveis, sem apuração de execução por competência "
        "mensal.")

    p = _ta_par(doc, "2.2")
    _adicionar_run(p,
        "As quantidades consumidas informadas constituem a base da apuração.")
    # O ANEXO 1 traz os VALORES UNITARIOS por ciclo, nunca as quantidades — e
    # so pode ser citado quando o historico existe (coerencia com a secao 4).
    if montar_historico_vu_documental(dados)["disponivel"]:
        _adicionar_run(p,
            " Os valores unitários aplicáveis aos itens em cada ciclo de "
            "reajuste ficam consolidados no ANEXO 1 deste Termo de Apostila.")
    else:
        _adicionar_run(p,
            " Os valores unitários aplicáveis aos itens em cada ciclo de "
            "reajuste deverão ser conferidos e complementados para a formação "
            "do histórico correspondente.")

    p = _ta_par(doc, "2.3")
    retro = _num_ou_none(dados.get("retroativo_consumidos"))
    if retro is not None:
        _adicionar_run(p,
            "O retroativo resultante da atualização do consumo declarado "
            "corresponde a ")
        _adicionar_run(p, formatar_moeda(retro), negrito=True)
        _adicionar_run(p, ".")
    elif (dados.get("retroativo_itens") or {}).get("mensagem"):
        # Há consumo, mas não há prova suficiente do valor: nunca dizer que não há consumo.
        _adicionar_run(p, dados["retroativo_itens"]["mensagem"])
    elif dados.get("retroativo_itens") is None and dados.get("ciclos"):
        _adicionar_run(p, MENSAGEM_AUSENTE)
    else:
        _adicionar_run(p,
            "Não há, nesta análise, consumo declarado que permita apurar "
            "retroativo pelo método de Itens Consumidos.")
    doc.add_paragraph()


def _ta_retroativo_do_metodo(dados: dict) -> float | None:
    """Retroativo da fonte canonica do metodo em uso — NUNCA de outro metodo.

    `_retroativo_total` nao serve como helper transversal: sua semantica e
    "Financeiro primeiro, depois PC", e num contrato apurado por PC com dado
    residual em `financeiro` ele devolveria a grandeza errada. A selecao aqui
    e explicita por metodo:

      principal -> financeiro.delta_total_financeiro
      pc        -> situacao_retroativos_pc.reconhecido (o mesmo da secao 2)
      d         -> retroativo_consumidos (ja filtrado por validade)
      outros    -> None (redacao neutra)

    Divergencia relevante XLS x Python no campo do metodo suprime o valor.
    """
    metodo = dados.get("metodo")
    if _retroativo_nao_confiavel(dados, metodo):
        return None
    if metodo == "principal":
        fin = dados.get("financeiro") or {}
        return _num_ou_none(fin.get("delta_total_financeiro"))
    if metodo == "pc":
        situacao = dados.get("situacao_retroativos_pc") or {}
        if not situacao:
            return None
        return _num_ou_none(situacao.get("reconhecido"))
    if metodo == "d":
        return _num_ou_none(dados.get("retroativo_consumidos"))
    return None


def _ta_secao3_composicao_vta(doc: Document, dados: dict) -> None:
    """Composicao do VTA (Quadro 3), com as parcelas REAIS da cadeia canonica.

    Nada e recalculado: as parcelas vem de `_composicao_didatica_vta`. A
    parcela potencial, quando existe, aparece como parcela propria e nomeada
    em caixa baixa; a explicacao da natureza fica nos paragrafos seguintes.
    """
    _titulo_secao(doc, "3. Da composição do Valor Total Atualizado do Contrato")
    contador = {"n": 1}

    def par():
        contador["n"] += 1
        return _ta_par(doc, f"3.{contador['n']}")

    p = _ta_par(doc, "3.1")
    if dados.get("_modo_branco"):
        _adicionar_run(p,
            "O Valor Total Atualizado do Contrato deverá considerar a execução "
            "já realizada em valor atualizado, os saldos ainda a executar em "
            "valor atualizado, inclusive intermediários quando existirem, e os "
            "ajustes contratuais aplicáveis, quando houver. O Quadro 3 deverá "
            "ter uma linha para cada parcela da composição, acrescentando-se "
            "outras além de A, B e C quando necessário.")
    elif dados.get("composicao_incremental"):
        _adicionar_run(p,
            "O Valor Total Atualizado do Contrato parte do último valor total "
            "formalizado, que já contempla os reajustes anteriores, e acrescenta o "
            "impacto do reajuste sobre as quantidades elegíveis na data de início "
            "dos efeitos e as alterações contratuais ainda não incorporadas, quando houver."
            + (" A redução decorrente da adequação metodológica é deduzida uma única vez."
               if _paragrafos_ajuste_termo(dados) else ""))
    else:
        _adicionar_run(p,
            "O Valor Total Atualizado do Contrato considera a execução já "
            "realizada em valor atualizado, os saldos ainda a executar em valor "
            "atualizado, inclusive intermediários quando existirem, e os "
            "ajustes contratuais aplicáveis, quando houver.")

    _titulo_quadro(doc, TITULO_QUADRO3_TERMO, negrito=False, italico=True)
    branco = bool(dados.get("_modo_branco"))
    linhas: list[list[str]] = []
    destaque_potencial: set[int] = set()
    if branco:
        # Mesma estrutura do processado (parcelas + Total), com campos. A
        # composicao tem tamanho variavel: A e B sao as parcelas usuais e C
        # cobre a terceira (ex.: retroativo potencial), quando houver.
        for ref in ("A", "B", "C"):
            sufixo = ", quando houver" if ref == "C" else ""
            linhas.append([
                ref,
                PREENCHER_TAG.format(f"Descricao da parcela {ref}{sufixo}"),
                PREENCHER_TAG.format(f"Valor da parcela {ref}{sufixo}"),
            ])
        valor_total = PREENCHER_TAG.format("Valor Total Atualizado do Contrato")
    else:
        for i, (desc, valor) in enumerate(_composicao_didatica_vta(dados)):
            rotulo = desc
            if dados.get("pagamento_pendente_documental") and dados["pagamento_pendente_documental"]["componentes"][i]["potencial"]:
                destaque_potencial.add(i)
            if desc == ROTULO_PARCELA_POTENCIAL:
                # Nome documental do Termo: caixa baixa, sem sufixo em caixa alta.
                rotulo = ROTULO_POTENCIAL_TERMO
                destaque_potencial.add(i)
            rotulo, valor = _parcela_com_sinal(rotulo, valor)
            linhas.append([
                _LETRAS[i] if i < len(_LETRAS) else str(i + 1),
                rotulo,
                formatar_moeda(valor) if valor is not None else "",
            ])
        valor_total = _vta_texto_doc(dados)
    # O rotulo do Total cita as referencias das parcelas efetivamente presentes
    # acima, sem quantidade fixa; o valor do Total nao muda.
    refs_parcelas = [linha[0] for linha in linhas]
    # Parcela em módulo com "(−)" no rótulo é subtraída: Total (A − B + C).
    soma = "".join((" − " if linha[1].startswith("(−)") else " + ") + linha[0] for linha in linhas)[3:]
    linhas.append([
        f"Total ({soma})" if refs_parcelas else "Total",
        "Valor Total Atualizado do Contrato",
        valor_total,
    ])
    _adicionar_tabela(doc, CABECALHO_QUADRO3_TERMO, linhas,
                      linhas_destaque=destaque_potencial,
                      destacar_placeholders=branco)

    ajuste_termo = _paragrafos_ajuste_termo(dados)
    comparacao = "" if ajuste_termo else _texto_comparacao_valor_contratual(dados)
    if comparacao:
        _adicionar_run(par(), comparacao)
    for texto in ajuste_termo:
        _adicionar_run(par(), texto)

    if branco:
        p = par()
        _adicionar_run(p,
            "Havendo retroativo já incorporado ao valor da execução atualizada "
            "considerado na composição do Quadro 3, deverá ser registrado que "
            "ele não é somado novamente como parcela separada, vedada a dupla "
            "contagem do mesmo valor.")
    elif dados.get("pagamento_pendente_documental"):
        from _sumario_executivo import TEXTO_NATUREZA_PAGAMENTO_PENDENTE
        _adicionar_run(par(), TEXTO_NATUREZA_PAGAMENTO_PENDENTE)
    elif dados.get("composicao_incremental"):
        retro = _ta_retroativo_do_metodo(dados)
        if retro is not None and round(retro, 2):
            _adicionar_run(par(),
                f"O retroativo de {formatar_moeda(retro)} já está contido no impacto "
                "elegível do reajuste indicado no Quadro 3 e não é somado novamente, "
                "vedada a dupla contagem do mesmo valor.")
    else:
        incorporado, _apurado, _dif = _ta_potenciais(dados)
        vta_txt = _vta_texto_doc(dados)
        if incorporado is not None:
            p = par()
            if vta_txt:
                _adicionar_run(p,
                    "O Valor Total Atualizado do Contrato corresponde a "
                    f"{vta_txt} e inclui expressamente "
                    f"{formatar_moeda(incorporado)} de retroativo potencial.")
            else:
                _adicionar_run(p,
                    "O Valor Total Atualizado do Contrato inclui expressamente "
                    f"{formatar_moeda(incorporado)} de retroativo potencial.")
            p = par()
            _adicionar_run(p,
                f"A parcela de {formatar_moeda(incorporado)} integra o Valor "
                "Total Atualizado do Contrato e a adequação orçamentária, mas "
                "permanece destacada em razão de sua natureza potencial e não "
                "integra, nesta data, o valor reconhecido a pagar à CONTRATADA.")
        retro = _ta_retroativo_do_metodo(dados)
        if retro is not None and round(retro, 2):
            p = par()
            # VTA-C2: no metodo Itens Consumidos nao ha fonte independente de
            # pagamento — o valor existe, mas nao se rotula "reconhecido".
            rotulo_retro = (
                "O retroativo" if dados.get("metodo") == "d"
                else "O retroativo reconhecido"
            )
            _adicionar_run(p,
                f"{rotulo_retro} de {formatar_moeda(retro)} já está "
                "incorporado ao valor da execução atualizada considerado na "
                "composição do Quadro 3. Por essa razão, ele não é somado "
                "novamente como parcela separada, pois isso resultaria em "
                "dupla contagem do mesmo valor.")
    doc.add_paragraph()


def _ta_secao4_valores_unitarios(doc: Document, dados: dict) -> None:
    """Somente a remissao: o quadro (potencialmente enorme) vai ao ANEXO 1.

    Sem historico de valores unitarios no documento processado, nao se afirma
    que o quadro existe: a redacao vira fail-safe e o ANEXO 1 nao e emitido.
    """
    _titulo_secao(doc, "4. Dos valores unitários")
    p = _ta_par(doc, "4.1")
    if dados.get("_modo_branco"):
        _adicionar_run(p,
            "Os valores unitários dos itens, considerados os ciclos de reajuste "
            "aplicáveis até a presente atualização, deverão ser consolidados no "
            "quadro do ANEXO 1 deste Termo de Apostila.")
    elif montar_historico_vu_documental(dados)["disponivel"]:
        _adicionar_run(p,
            "Os valores unitários dos itens, considerados os ciclos de reajuste "
            "aplicáveis até a presente atualização, ficam consolidados conforme "
            "quadro constante do ANEXO 1 deste Termo de Apostila.")
    else:
        _adicionar_run(p,
            "Os valores unitários por ciclo não puderam ser consolidados nesta "
            "análise e deverão ser conferidos e complementados para a formação "
            "do histórico correspondente.")
    doc.add_paragraph()


def _ta_grupos_aditivos(aditivos: list[dict]) -> list[tuple[str, str, str, str]]:
    """(ciclo, alteracoes consideradas, frase de impacto, valor do impacto).

    Fonte unica do agrupamento por ciclo: alimenta tanto a sintese em texto
    quanto o Quadro 4. Nao recalcula nada — apenas soma o que ja veio pronto.
    """
    grupos: dict[str, dict[str, Any]] = {}
    for ad in aditivos:
        ciclo = remover_emojis_leve(ad.get("ciclo") or "Sem ciclo").strip()
        grupo = grupos.setdefault(
            ciclo, {"total": 0.0, "tem_valor": False, "tipos": {}}
        )
        tipo = remover_emojis_leve(
            ad.get("tipo_alteracao") or "Alteração"
        ).strip()
        chave_tipo = "supressao" if "supr" in tipo.lower() else (
            "acrescimo" if "acresc" in tipo.lower()
            or "acrésc" in tipo.lower() else "alteracao"
        )
        grupo["tipos"][chave_tipo] = grupo["tipos"].get(chave_tipo, 0) + 1
        valor = _num_ou_none(ad.get("valor_atualizado"))
        if valor is not None:
            grupo["total"] += valor
            grupo["tem_valor"] = True

    def _ordem(ciclo: str) -> tuple[int, str]:
        texto = ciclo.upper()
        return (
            int(texto[1]) if len(texto) == 2 and texto[0] == "C"
            and texto[1].isdigit() else 99,
            texto,
        )

    saida: list[tuple[str, str, str, str]] = []
    for ciclo in sorted(grupos, key=_ordem):
        grupo = grupos[ciclo]
        tipos = grupo["tipos"]
        partes_tipo = []
        if tipos.get("acrescimo"):
            n = tipos["acrescimo"]
            partes_tipo.append(f"{n} acréscimo" + ("" if n == 1 else "s"))
        if tipos.get("supressao"):
            n = tipos["supressao"]
            partes_tipo.append(f"{n} supressão" if n == 1 else f"{n} supressões")
        if tipos.get("alteracao"):
            n = tipos["alteracao"]
            partes_tipo.append(f"{n} alteração" if n == 1 else f"{n} alterações")
        tipos_txt = " e ".join(partes_tipo)
        if grupo["tem_valor"]:
            valor_txt = formatar_moeda(grupo["total"])
            impacto = f"impacto atualizado total {valor_txt}"
        else:
            valor_txt = "A confirmar"
            impacto = "impacto a confirmar"
        saida.append((ciclo, tipos_txt, impacto, valor_txt))
    return saida


def _sintese_aditivos_por_ciclo(aditivos: list[dict]) -> list[str]:
    """Rotulos executivos por ciclo, sem expor chaves tecnicas internas."""
    return [
        f"{ciclo} — {tipos} — {impacto}"
        for ciclo, tipos, impacto, _valor in _ta_grupos_aditivos(aditivos)
    ]


def _ta_secao5_aditivos(doc: Document, dados: dict) -> None:
    _titulo_secao(doc, "5. Dos aditivos e supressões considerados")
    aditivos = dados.get("aditivos") or []
    p1 = _ta_par(doc, "5.1")
    branco = bool(dados.get("_modo_branco"))
    linhas_q4: list[list[str]] | None = None
    if branco:
        # O modelo mostra o Quadro 4 que o documento processado emite quando
        # ha alteracoes contratuais: mesmo titulo, mesmos cabecalhos.
        _adicionar_run(p1,
            "Os aditivos e supressões considerados, quando houver, deverão ser "
            "registrados no Quadro 4.")
        linhas_q4 = [[
            "[PREENCHER: Ciclo]",
            "[PREENCHER: Alterações consideradas]",
            "[PREENCHER: Impacto atualizado total]",
        ]]
    elif not aditivos:
        # Sem alteracoes: frase objetiva, nunca uma tabela vazia.
        _adicionar_run(p1,
            "Não foram identificados aditivos ou supressões específicos na "
            "base processada, sem prejuízo da conferência dos instrumentos já "
            "formalizados no processo.")
    else:
        _adicionar_run(p1,
            "Foram consideradas na apuração as alterações contratuais "
            "registradas nos respectivos ciclos, conforme Quadro 4.")
        linhas_q4 = [
            [ciclo, tipos, valor]
            for ciclo, tipos, _impacto, valor in _ta_grupos_aditivos(aditivos)
        ]
    if linhas_q4 is not None:
        _titulo_quadro(doc, TITULO_QUADRO4_TERMO, negrito=False, italico=True)
        _adicionar_tabela(
            doc, CABECALHO_QUADRO4_TERMO, linhas_q4, destacar_placeholders=branco,
        )
        doc.add_paragraph()

    p2 = _ta_par(doc, "5.2")
    _adicionar_run(p2,
        "Os aditivos e supressões computáveis integram o Valor Total "
        "Atualizado quando não estiverem refletidos na execução atualizada, no "
        "saldo remanescente ou no valor formalizado anterior, vedada a dupla "
        "contagem.")
    espaco_apos_capitulo = doc.add_paragraph()
    espaco_apos_capitulo.paragraph_format.space_after = Pt(6)


def _ta_secoes_finais(doc: Document, dados: dict, cm: dict) -> None:
    _titulo_secao(doc, "6. Das demais condições contratuais")
    p6 = _ta_par(doc, "6.1")
    _adicionar_run(p6,
        "Permanecem inalteradas e em pleno vigor as demais cláusulas e condições "
        "do Contrato e de seus instrumentos posteriores não modificadas por este "
        "Termo de Apostila.")
    doc.add_paragraph()

    _titulo_secao(doc, "7. Da garantia contratual")
    p7 = _ta_par(doc, "7.1")
    _adicionar_run(p7,
        "A CONTRATADA deverá atualizar a garantia contratual, prevista na "
        "cláusula própria do Contrato, no prazo contratualmente estabelecido, "
        "observado o Valor Total Atualizado do Contrato")
    vta_txt = "" if dados.get("_modo_branco") else _vta_texto_doc(dados)
    if vta_txt:
        _adicionar_run(p7, " de ")
        _adicionar_run(p7, vta_txt, negrito=True)
        incorporado, _apurado, _dif = _ta_potenciais(dados)
        if incorporado is not None:
            _adicionar_run(p7,
                f", que inclui {formatar_moeda(incorporado)} de retroativo "
                "potencial")
    else:
        # Sem VTA confiavel (inclusive no modelo em branco) nao se afirma que
        # houve apuracao: a redacao e prospectiva.
        _adicionar_run(p7, " que vier a ser apurado nesta atualização")
    _adicionar_run(p7, ".")
    doc.add_paragraph()

    _titulo_secao(doc, "8. Da vinculação processual")
    p8 = _ta_par(doc, "8.1")
    _adicionar_run(p8,
        "O presente apostilamento vincula-se, para todos os fins, aos documentos "
        "instruídos no Processo ")
    _texto_ou_marcador(p8, _campo(cm, "processo_ref"),
                       "Numero do processo de instrucao")
    _adicionar_run(p8, ".")
    doc.add_paragraph()


def _ta_assinaturas(doc: Document, cm: dict) -> None:
    p_local = doc.add_paragraph()
    p_local.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _adicionar_run(p_local, "Brasília/DF, ")
    _texto_ou_marcador(p_local, _campo(cm, "local_data"), "Data")
    _adicionar_run(p_local, ".")
    doc.add_paragraph()
    doc.add_paragraph()

    # Dois representantes da TELEBRAS (nenhuma assinatura da CONTRATADA).
    for chave_nome, desc_nome in (
        ("representante_telebras_1_nome", "Nome do 1o representante da Telebras"),
        ("representante_telebras_2_cargo", "Cargo do 2o representante da Telebras"),
    ):
        p_ent = doc.add_paragraph()
        p_ent.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _adicionar_run(p_ent, "TELECOMUNICAÇÕES BRASILEIRAS S.A. - TELEBRAS")
        p_rep = doc.add_paragraph()
        p_rep.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _texto_ou_marcador(p_rep, _campo(cm, chave_nome), desc_nome)
        # Entidade e signatario nunca se separam entre paginas.
        p_ent.paragraph_format.keep_with_next = True
        doc.add_paragraph()
    # O bloco inteiro (data + dois signatarios) acompanha-se: nenhuma
    # assinatura fica isolada no topo da pagina seguinte.
    corpo = doc.element.body
    paragrafos = [Paragraph(el, doc) for el in corpo.iterchildren()
                  if el.tag.endswith("}p")]
    for par in paragrafos[-9:-1]:
        par.paragraph_format.keep_with_next = True


def _ta_anexo1_valores_unitarios(doc: Document, dados: dict) -> None:
    """ANEXO 1, ao final do documento: historico dos valores unitarios.

    No modelo em branco o anexo existe sempre, com estrutura de placeholder —
    e um modelo, e o quadro precisa estar la para ser preenchido. No documento
    processado sem historico, o anexo NAO e emitido e a secao 4 ja registra a
    indisponibilidade: um anexo vazio afirmaria um quadro que nao existe.
    """
    if dados.get("_modo_branco"):
        _ta_anexo1_modelo(doc)
        return
    quadro = montar_historico_vu_documental(dados)
    if not quadro["disponivel"]:
        return
    doc.add_page_break()
    _titulo_secao(doc, TITULO_ANEXO_VU, tamanho=12,
                  alinhamento=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    _secao_valores_unitarios_por_ciclo(
        doc, dados, titulo=TITULO_TABELA_ANEXO_VU,
    )


def _ta_anexo1_modelo(doc: Document) -> None:
    """ANEXO 1 do MODELO PADRAO: estrutura e placeholders, sem afirmar dados."""
    doc.add_page_break()
    _titulo_secao(doc, TITULO_ANEXO_VU, tamanho=12,
                  alinhamento=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    _titulo_quadro(doc, TITULO_TABELA_ANEXO_VU)
    _adicionar_tabela(
        doc,
        ["Item", "VU_C0", "VU_C1"],
        [["[PREENCHER: Item]", "[PREENCHER: VU_C0]", "[PREENCHER: VU_C1]"]],
        destacar_placeholders=True,
    )
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(p,
        "A tabela deverá ser gerada conforme os itens e ciclos efetivamente "
        "existentes na apuração.")
    doc.add_paragraph()


# ---------------------------------------------------------------------------
# DESPACHO SANEADOR (modelo canonico §7)
# ---------------------------------------------------------------------------

def gerar_despacho_saneador(
    leitura_ou_objeto: dict,
    identificacao: dict | None = None,
    campos_manuais: dict | None = None,
    *,
    modo_modelo_em_branco: bool = False,
) -> bytes:
    """Gera o Despacho Saneador em DOCX e retorna os bytes.

    `modo_modelo_em_branco=True` reutiliza a mesma estrutura enxuta sem afirmar
    fatos não comprovados. Nos dois modos, o gerador apenas apresenta dados já
    consolidados; não recalcula valores nem cria classificação processual.
    """
    if campos_manuais is None:
        campos_manuais = {}
    dados = _extrair_dados(leitura_ou_objeto, identificacao)
    # R11 (12.37): resultados parciais — o Despacho lista o que nao foi emitido.
    dados["suficiencia_resultados"] = (
        (leitura_ou_objeto or {}).get("suficiencia_resultados") or {}
        if isinstance(leitura_ou_objeto, dict) and not modo_modelo_em_branco else {}
    )
    # R2 (12.37): fotografias por referencia — so a remissao, sem segundo VTA.
    dados["fotografias_economicas"] = (
        (leitura_ou_objeto or {}).get("fotografias_economicas") or {}
        if isinstance(leitura_ou_objeto, dict) and not modo_modelo_em_branco else {}
    )
    dados["_modo_branco"] = bool(modo_modelo_em_branco)
    # Documento de análise: sai com ressalvas; só é recusado sem base para analisar.
    import _ressalvas_saneador as ressalvas
    ressalvas.exigir_base(dados)
    ressalvas.segregar(dados)
    doc = _configurar_documento()

    _ds_assunto_enxuto(doc, dados, campos_manuais)
    _ds_secao1_identificacao(doc, dados, campos_manuais)
    _ds_secao2_pedido_parametros(doc, dados, campos_manuais)
    _ds_secao3_resultado(doc, dados, campos_manuais)
    _ds_secao4_documentos(doc, dados, campos_manuais)
    _ds_secao5_controle_adequacao(doc, dados, campos_manuais)
    _ds_secao6_pendencias(doc, dados, campos_manuais)
    _ds_secao7_conclusao(doc, dados, campos_manuais)
    _adicionar_id_apuracao_rodape(doc, dados)
    _acabamento_de_leiaute(doc)

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


def _ds_valor_identificacao(dados: dict, cm: dict, chave_manual: str,
                            *aliases: str) -> Any:
    externa = dados.get("identificacao_externa") or {}
    for alias in aliases:
        valor = externa.get(alias)
        if valor is not None and str(valor).strip():
            return valor
    return _campo(cm, chave_manual)


def _ds_texto_ou_tag(valor: Any, descricao: str) -> str:
    if valor is None or not str(valor).strip() or str(valor).strip() == NAO_INFORMADO:
        return PREENCHER_TAG.format(descricao)
    if hasattr(valor, "strftime"):
        try:
            return valor.strftime("%d/%m/%Y")
        except (TypeError, ValueError):
            pass
    return remover_emojis_leve(valor).strip()


def _ds_tipo_atualizacao(dados: dict, cm: dict) -> str | None:
    valor = _ds_valor_identificacao(
        dados, cm, "tipo_atualizacao",
        "tipo_atualizacao", "tipo_instrumento", "tipo_analise",
    )
    if valor is not None and str(valor).strip():
        return remover_emojis_leve(valor).strip()
    if dados.get("_modo_branco"):
        return None
    return "atualização contratual"


def _ds_assunto_enxuto(doc: Document, dados: dict, cm: dict) -> None:
    _titulo_secao(doc, "DESPACHO SANEADOR", tamanho=12,
                  alinhamento=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _adicionar_run(p, "Assunto: ", negrito=True)
    _adicionar_run(
        p, "Saneamento para formalização de atualização contratual - "
    )
    rotulos = _ds_rotulos_ciclos(dados)
    if rotulos and len(rotulos) == 1:
        _adicionar_run(p, f"reajuste do Ciclo {rotulos[0]}")
    elif rotulos:
        _adicionar_run(p, f"reajustes dos Ciclos {', '.join(rotulos)}")
    else:
        _adicionar_run(p, "reajuste(s) do(s) Ciclo(s) ")
        _run_campo_manual(p, "Ciclos de reajuste")
    _adicionar_run(p, " (")
    contratada = _ds_valor_identificacao(
        dados, cm, "empresa_contratada",
        "empresa_contratada", "contratada",
    )
    _texto_ou_marcador(p, contratada, "Nome da empresa contratada")
    _adicionar_run(p, ")")

    p_ref = doc.add_paragraph()
    p_ref.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _adicionar_run(p_ref, "Referência(s): ", negrito=True)
    _texto_ou_marcador(
        p_ref, _campo(cm, "processo_pleito"), "Referencia do pedido"
    )
    doc.add_paragraph()


def _ds_rotulos_ciclos(dados: dict) -> list[str] | None:
    """Rotulos dos ciclos do documento, na ordem canonica do Quadro 1.

    Fail-closed: modelo em branco, ausencia de ciclos ou ciclo sem rotulo
    devolvem None, e o chamador usa marcador em vez de inventar ciclo.
    """
    if dados.get("_modo_branco"):
        return None
    ciclos = _ds_ciclos_relevantes(dados)
    rotulos = [remover_emojis_leve(c.get("ciclo") or "").strip() for c in ciclos]
    if not rotulos or not all(rotulos):
        return None
    return rotulos


def _ds_titulo(doc: Document, numero: int, texto: str) -> Any:
    p = _titulo_secao(doc, f"{numero}. {texto.upper()}", tamanho=11)
    p.paragraph_format.keep_with_next = True
    return p


def _ds_titulo_quadro(doc: Document, texto: str) -> None:
    """Titulo de quadro exclusivo do Saneador: esquerda, italico, sem negrito."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.keep_with_next = True
    _adicionar_run(p, texto, negrito=False, italico=True, tamanho=10)


def _ds_secao1_identificacao(doc: Document, dados: dict, cm: dict) -> None:
    _ds_titulo(doc, 1, "Identificação")
    contrato = _ds_valor_identificacao(
        dados, cm, "contrato", "contrato", "numero_contrato"
    )
    contratada = _ds_valor_identificacao(
        dados, cm, "empresa_contratada",
        "empresa_contratada", "contratada",
    )
    objeto = _ds_valor_identificacao(
        dados, cm, "objeto_contrato", "objeto_contrato", "objeto"
    )
    vigencia = _ds_valor_identificacao(
        dados, cm, "vigencia_ate",
        "vigencia_ate", "fim_vigencia", "data_fim_vigencia",
    )

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(p, "Realiza-se o saneamento processual do Contrato nº ")
    _texto_ou_marcador(p, contrato, "Numero do contrato")
    _adicionar_run(p, ", celebrado com ")
    _texto_ou_marcador(p, contratada, "Nome da empresa contratada")
    _adicionar_run(p, ", cujo objeto é ")
    _texto_ou_marcador(p, objeto, "Objeto resumido do contrato")
    _adicionar_run(p, ", com vigência até ")
    if vigencia is not None:
        _adicionar_run(p, _ds_texto_ou_tag(vigencia, "Data final da vigencia contratual"))
    else:
        _run_campo_manual(p, "Data final da vigencia contratual")
    _adicionar_run(p, ".")


def _ds_ciclos_relevantes(dados: dict) -> list[dict]:
    return list(dados.get("ciclos_computados") or [])


def _ds_secao2_pedido_parametros(doc: Document, dados: dict, cm: dict) -> None:
    _ds_titulo(doc, 2, "Pedido e parâmetros da análise")
    branco = bool(dados.get("_modo_branco"))
    ciclos = _ds_ciclos_relevantes(dados)
    tipo = _ds_tipo_atualizacao(dados, cm)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if branco:
        _adicionar_run(p, "Deverão ser registrados o pedido de ")
        _run_campo_manual(p, "Tipo da atualizacao contratual")
        _adicionar_run(
            p,
            ", a data correspondente e a respectiva referência documental. "
            "Os parâmetros da análise deverão constar do Quadro 1.",
        )
    else:
        # Nenhum ciclo relevante teve pedido: o documento NAO pode afirmar
        # pedido inexistente nem apontar referencia documental de um pleito
        # que nao houve. Caso misto segue a redacao ordinaria, e o Quadro 1
        # discrimina ciclo a ciclo.
        sem_pedido_todos = bool(ciclos) and all(_sem_pedido_ciclo(c) for c in ciclos)
        if sem_pedido_todos:
            rotulos = [
                remover_emojis_leve(c.get("ciclo") or "").strip()
                for c in ciclos
            ]
            rotulos = [r for r in rotulos if r]
            _adicionar_run(p, "Não houve pedido da CONTRATADA para ")
            if len(ciclos) == 1:
                _adicionar_run(
                    p,
                    f"o ciclo {rotulos[0]}" if rotulos else "o ciclo analisado",
                )
                _adicionar_run(p, ", que permanece precluso, sem efeitos financeiros")
            else:
                _adicionar_run(
                    p,
                    f"os ciclos {', '.join(rotulos)}" if rotulos
                    else "os ciclos analisados",
                )
                _adicionar_run(p, ", que permanecem preclusos, sem efeitos financeiros")
        else:
            _adicionar_run(p, "A CONTRATADA apresentou pedido de ")
            _adicionar_run(p, tipo or "atualização contratual")
            if len(ciclos) == 1:
                _adicionar_run(p, " em ")
                pedido = _data_pedido_documental(ciclos[0])
                if pedido:
                    _adicionar_run(p, pedido)
                else:
                    _run_campo_manual(p, "Data do pedido")
            elif ciclos:
                _adicionar_run(p, " nas datas indicadas no Quadro 1")
            else:
                _adicionar_run(p, " em ")
                _run_campo_manual(p, "Data do pedido")
            _adicionar_run(p, ", conforme ")
            _texto_ou_marcador(p, _campo(cm, "processo_pleito"), "Referencia do pedido")
        if not ciclos:
            _adicionar_run(
                p,
                ". Os parâmetros de ciclo não foram disponibilizados pela fonte "
                "canônica; o Quadro 1 deve ser complementado.",
            )
        elif len(ciclos) == 1:
            _adicionar_run(p, ". A análise considerou ")
            ciclo = ciclos[0]
            _adicionar_run(p, "a data-base ")
            _adicionar_run(p, _ds_texto_ou_tag(ciclo.get("data_inicio"), "Data-base"))
            _adicionar_run(p, ", a referência econômica ")
            indice = _indice_doc(dados)
            if indice:
                _adicionar_run(p, indice)
            else:
                _run_campo_manual(p, "Indice ou referencia economica")
            _adicionar_run(
                p,
                " e classificou o ciclo como " if _sem_pedido_ciclo(ciclo)
                else " e classificou o pedido como ",
            )
            situacao = ciclo.get("situacao")
            if situacao and situacao != NAO_INFORMADO:
                _adicionar_run(p, remover_emojis_leve(situacao))
            else:
                _run_campo_manual(p, "Situacao do pedido")
            _adicionar_run(p, ", com efeitos financeiros ")
            efeito = _efeito_financeiro_ciclo(ciclo)
            if efeito != NAO_INFORMADO:
                _adicionar_run(p, efeito.lower())
            else:
                _run_campo_manual(p, "Data ou competencia do efeito financeiro")
            _adicionar_run(p, ".")
        else:
            _adicionar_run(p, ". A análise considerou ")
            _adicionar_run(
                p,
                "as datas-base, situações e efeitos financeiros indicados no "
                "Quadro 1, com referência econômica ",
            )
            indice = _indice_doc(dados)
            if indice:
                _adicionar_run(p, indice)
            else:
                _run_campo_manual(p, "Indice ou referencia economica")
            _adicionar_run(p, ".")

    _ds_paragrafos_perda_efeitos(doc, dados)

    if dados.get("metodo_pc") and dados.get("situacao_retroativos_pc"):
        p_metodo = doc.add_paragraph()
        p_metodo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p_metodo, _texto_metodo_pc(dados, objetivo=True))

    _ds_titulo_quadro(doc, "Quadro 1 - Síntese da análise")
    cabecalho = [
        "Ciclo", "Data-base", "Data do pedido", "Situação",
        "Efeito financeiro", "Percentual",
    ]
    if branco:
        linhas = [[PREENCHER_TAG.format(rotulo) for rotulo in cabecalho]]
    else:
        linhas = []
        for ciclo in ciclos:
            pct = ciclo.get("percentual_reajuste")
            linhas.append([
                _ds_texto_ou_tag(ciclo.get("ciclo"), "Ciclo"),
                _ds_texto_ou_tag(ciclo.get("data_inicio"), "Data-base"),
                _ds_texto_ou_tag(ciclo.get("data_pedido"), "Data do pedido"),
                _ds_texto_ou_tag(
                    remover_emojis_leve(ciclo.get("situacao") or ""), "Situacao"
                ),
                _ds_texto_ou_tag(
                    _efeito_financeiro_ciclo(ciclo), "Efeito financeiro"
                ),
                _fmt_pct_doc(pct) if pct is not None
                else PREENCHER_TAG.format("Percentual"),
            ])
        if not linhas:
            linhas = [[PREENCHER_TAG.format(rotulo) for rotulo in cabecalho]]
    _adicionar_tabela(
        doc, cabecalho, linhas,
        destacar_placeholders=True,
        destacar_placeholders_embutidos=True,
    )
    _ds_paragrafo_acumulado(doc, dados)
    _paragrafo_percentual_fator(doc, dados, com_exemplo=True)
    doc.add_paragraph()


def _ds_paragrafo_acumulado(doc: Document, dados: dict) -> None:
    """Acumulado dos ciclos logo abaixo do Quadro 1.

    Consome o percentual acumulado canonico (`var_acumulada`, o mesmo do
    Termo): o gerador nao soma percentuais nem recompoe fatores. Ausencia
    vira marcador, nunca 0,00%.
    """
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    var = None if dados.get("_modo_branco") else _num_ou_none(
        dados.get("var_acumulada")
    )
    if var is not None:
        _adicionar_run(p, f"Acumulado dos ciclos: {_fmt_pct_doc(var)}", negrito=True)
    else:
        _adicionar_run(p, "Acumulado dos ciclos: ", negrito=True)
        _run_campo_manual(p, "Percentual acumulado dos ciclos")
    _adicionar_run(
        p,
        ", apurado pela composição dos fatores de reajuste de cada ciclo, e "
        "não pela soma dos respectivos percentuais.",
    )


def _ds_tempestivo_asterisco(c: dict) -> bool:
    """Situacao canonica do ciclo apresentada como TEMPESTIVO*."""
    return "TEMPESTIVO*" in remover_emojis_leve(c.get("situacao") or "").upper()


def _ds_paragrafo_tempestivo_asterisco(doc: Document, c: dict) -> None:
    """Redacao do TEMPESTIVO*: mesmas fontes de `_frase_perda_efeitos`.

    Ciclo, inicio dos efeitos e competencias sem efeito vem prontos do
    sumario canonico; faltando algum, o trecho vira marcador.
    """
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(
        p,
        "Em razão da data do pedido, os efeitos financeiros do reajuste "
        "referente ao ciclo ",
    )
    _texto_ou_marcador(p, remover_emojis_leve(c.get("ciclo") or "").strip(), "Ciclo")
    _adicionar_run(p, " iniciam-se em ")
    _texto_ou_marcador(
        p, _formatar_competencia(c.get("inicio_efeito_financeiro")),
        "Competencia de inicio dos efeitos financeiros",
    )
    competencias = _competencias_sem_efeito(c)
    _adicionar_run(
        p,
        ", não alcançando as competências de " if len(competencias) > 1
        else ", não alcançando a competência de ",
    )
    _texto_ou_marcador(
        p, _competencias_por_extenso(competencias),
        "Competencia nao alcancada pelos efeitos financeiros",
    )
    _adicionar_run(
        p,
        ". Por essa razão, a situação indicada como TEMPESTIVO* é acompanhada "
        "de asterisco, a fim de sinalizar essa particularidade quanto ao termo "
        "inicial dos efeitos financeiros.",
    )


def _ds_paragrafos_perda_efeitos(doc: Document, dados: dict) -> None:
    """Perda de competencias no Saneador.

    Ciclo TEMPESTIVO* recebe a redacao propria do asterisco; os demais
    seguem exatamente a redacao compartilhada com o Termo de Apostila.
    """
    ciclos = dados.get("ciclos_computados") or []
    if dados.get("_modo_branco") or not any(
        _ds_tempestivo_asterisco(c) for c in ciclos
    ):
        _paragrafos_perda_efeitos(doc, dados)
        return
    nomear = len(ciclos) > 1
    for c in ciclos:
        if _ds_tempestivo_asterisco(c):
            _ds_paragrafo_tempestivo_asterisco(doc, c)
            continue
        frase = _frase_perda_efeitos(c, nomear_ciclo=nomear)
        if not frase:
            continue
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, frase)


def _ds_total_presente(dados: dict, chave: str) -> float | None:
    linhas = _linhas_financeiro(dados)
    if not linhas:
        return None
    valores = []
    for linha in linhas:
        valor = _num_ou_none(linha.get(chave))
        if valor is None:
            return None
        valores.append(valor)
    return round(sum(valores), 2)


TEXTO_FOTOGRAFIAS_DESPACHO = (
    "As fotografias econômicas por referência (aberturas dos ciclos e posição atual) "
    "constam do anexo do Sumário Executivo como VTA demonstrativo, não oficial. Não "
    "substituem o Valor Total Atualizado do Contrato indicado acima nem produzem efeito "
    "de formalização ou pagamento."
)


def _ds_secao3_resultado(doc: Document, dados: dict, cm: dict) -> None:
    _ds_titulo(doc, 3, "Resultado")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(p, "Conforme memória de cálculo ")
    memoria_ref = _campo(cm, "memoria_calculo_ref") or _campo(cm, "referencia_analise")
    if dados.get("_modo_branco"):
        _run_campo_manual(p, "Referencia da memoria de calculo")
        _adicionar_run(
            p, ", os resultados essenciais deverão ser preenchidos no Quadro 2. "
            "O quadro deverá ser adaptado ao método de apuração adotado "
            "(Financeiro, Pedidos de Compra ou Itens Consumidos)."
        )
    else:
        _texto_ou_marcador(p, memoria_ref, "Referencia da memoria de calculo")
        _adicionar_run(p, ", a apuração apresentou os resultados abaixo.")

    import _ressalvas_saneador as ressalvas
    if ressalvas.ativa(dados):
        # Modalidade não homologada: nenhum valor é apresentado como devido, a pagar ou oficial.
        linhas = [[rotulo, formatar_moeda(valor)] for rotulo, valor in ressalvas.quadro(dados)]
        _ds_titulo_quadro(doc, "Quadro 2 - Valores calculados, ainda não validados")
        if linhas:
            _adicionar_tabela(doc, ["Informação", "Valor não validado"], linhas,
                              linhas_destaque=set(range(len(linhas))))
            _ds_paragrafo(doc, "As linhas não se somam. Os valores não autorizam pagamento nem formalização.")
        retroativo = _ta_retroativo_do_metodo(dados) if dados.get("metodo") == "d" else None
        if retroativo is not None:
            # O retroativo de Itens tem validação própria: não depende da modalidade usada no VTA.
            _ds_paragrafo(doc, f"{ROTULO_RETROATIVO_ITENS}: {formatar_moeda(retroativo)}. Este cálculo foi "
                          "conferido. O valor não autoriza pagamento enquanto o VTA não for validado.")
        elif not linhas:
            _ds_paragrafo(doc, "Os valores ainda não foram calculados. Consulte a seção 6.")
        _ds_ajuste_historico(doc, dados)
        _ds_conferencia_cruzada(doc, dados)
        doc.add_paragraph()
        return

    if dados.get("pagamento_pendente_documental"):
        comp = dados["pagamento_pendente_documental"]
        _ds_titulo_quadro(doc, "Quadro 2 - Composição financeira")
        linhas = [[r["descricao"], formatar_moeda(r["valor"])] for r in comp["componentes"]]
        linhas.append(["Valor Total Atualizado do Contrato", formatar_moeda(comp["total"])])
        _adicionar_tabela(doc, ["Resultado", "Valor"], linhas,
                          linhas_destaque={i for i,r in enumerate(comp["componentes"]) if r["potencial"]})
        _quadro_pagamento_pendente_docx(doc, dados)
        return
    tipo = (_ds_tipo_atualizacao(dados, cm) or "").strip().lower()
    rotulo_devido = (
        "Valor devido após o reajuste"
        if tipo == "reajuste"
        else "Valor devido após a atualização contratual"
    )
    situacao_pc = dados.get("situacao_retroativos_pc") or {}
    if dados.get("metodo_pc") and situacao_pc:
        pago = _num_ou_none(situacao_pc.get("original_reconhecido"))
        devido = _num_ou_none(situacao_pc.get("atualizado_reconhecido"))
        retro = _num_ou_none(situacao_pc.get("reconhecido"))
        rotulo_pago = "Valor original"
        rotulo_devido = "Valor atualizado"
        rotulo_retro = "Retroativo reconhecido"
    else:
        pago = _ds_total_presente(dados, "valor_pago")
        devido = _ds_total_presente(dados, "valor_atualizado")
        # Itens: o valor segue a preencher; com pendência, a ressalva é expressa.
        retro = _retroativo_total(dados)
        rotulo_pago = "Valor pago no período analisado"
        rotulo_retro = "Retroativo a pagar"
        if dados.get("metodo") == "d" and not dados.get("_modo_branco"):
            # Itens: mesma fonte do Termo (2.3). O consumo não prova pagamento; por isso o valor
            # é identificado como apurado, e não como devido. Sem apuração válida, segue a preencher.
            retro = _ta_retroativo_do_metodo(dados)
            if retro is not None:
                rotulo_retro = ROTULO_RETROATIVO_ITENS
    vta = _vta_texto_doc(dados)
    rotulo_vta_doc = "Valor Total Atualizado do Contrato"
    if dados.get("vta") is None and dados.get("vta_previa") is not None:
        from _seguranca_documental import ROTULO_NAO_VALIDADO
        rotulo_vta_doc += f" ({ROTULO_NAO_VALIDADO})"
    linhas = [
        [
            rotulo_pago,
            formatar_moeda(pago) if pago is not None
            else PREENCHER_TAG.format("Valor pago no periodo analisado"),
        ],
        [
            rotulo_devido,
            formatar_moeda(devido) if devido is not None
            else PREENCHER_TAG.format("Valor devido apos a atualizacao contratual"),
        ],
        [
            rotulo_retro,
            formatar_moeda(retro) if retro is not None
            else (dados.get("retroativo_itens") or {}).get("mensagem")
            or PREENCHER_TAG.format("Valor retroativo a pagar"),
        ],
    ]
    # VTA-POT-1: a parcela potencial entra ANTES do total, identificada como
    # POTENCIAL e com shading suave. O VTA continua aparecendo UMA unica vez.
    destaque_sintese: set[int] = set()
    potencial_vta = _num_ou_none(dados.get("vta_retroativo_potencial"))
    if dados.get("vta_tem_parcela_potencial") and potencial_vta:
        destaque_sintese.add(len(linhas))
        linhas.append([
            ROTULO_PARCELA_POTENCIAL, formatar_moeda(potencial_vta),
        ])
    linhas.append([
        rotulo_vta_doc,
        vta or PREENCHER_TAG.format("Valor Total Atualizado do Contrato"),
    ])
    _ds_titulo_quadro(doc, "Quadro 2 - Síntese financeira")
    if dados.get("metodo_pc") and situacao_pc:
        linhas_pc = _linhas_pc_documentais(dados)
        linhas_pc.append([
            "Total",
            formatar_moeda(situacao_pc.get("original_reconhecido")),
            formatar_moeda(situacao_pc.get("atualizado_reconhecido")),
            formatar_moeda(situacao_pc.get("reconhecido")),
        ])
        _adicionar_tabela(
            doc,
            ["Ciclo", "Valor original", "Valor atualizado", "Retroativo reconhecido"],
            linhas_pc,
        )
        # VTA-POT-1: no metodo PC o quadro de resultado mostra a parcela
        # POTENCIAL separada, com shading suave, e so depois o VTA — que
        # continua aparecendo UMA unica vez.
        linhas_resultado: list[list[str]] = []
        destaque_resultado: set[int] = set()
        if dados.get("vta_tem_parcela_potencial") and potencial_vta:
            destaque_resultado.add(len(linhas_resultado))
            linhas_resultado.append([
                ROTULO_PARCELA_POTENCIAL, formatar_moeda(potencial_vta),
            ])
        linhas_resultado.append([
            rotulo_vta_doc,
            vta or PREENCHER_TAG.format("Valor Total Atualizado do Contrato"),
        ])
        _adicionar_tabela(
            doc,
            ["Resultado", "Valor"],
            linhas_resultado,
            destacar_placeholders=True,
            destacar_placeholders_embutidos=True,
            linhas_destaque=destaque_resultado,
        )
    else:
        _adicionar_tabela(
            doc, ["Resultado", "Valor"], linhas,
            destacar_placeholders=True,
            destacar_placeholders_embutidos=True,
            linhas_destaque=destaque_sintese,
        )
    comparacao = _texto_comparacao_valor_contratual(dados, despacho=True)
    if comparacao:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, comparacao)
    _paragrafo_parcela_potencial(doc, dados)
    if (dados.get("fotografias_economicas") or {}).get("disponivel"):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, TEXTO_FOTOGRAFIAS_DESPACHO)
    _ds_ajuste_historico(doc, dados)
    _ds_conferencia_cruzada(doc, dados)
    doc.add_paragraph()
    _adicionar_box_retroativos(doc, dados, saneador=True)


def _ds_paragrafo(doc: Document, texto: str, titulo: str = "") -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if titulo:
        _adicionar_run(p, titulo, negrito=True)
    _adicionar_run(p, texto)


def _ds_ajuste_historico(doc: Document, dados: dict) -> None:
    """Seção condicional do Saneador: adequação metodológica do valor contratual.

    Só existe no fluxo excepcional. A causa é descrita apenas quando declarada ou
    comprovada pela conta; sem quantificação, a seção informa só a pendência. A escolha
    do analista integra a proposta e nunca é apresentada como aprovação.
    """
    cont = dados.get("continuidade_vta") or {}
    ajuste = cont.get("ajuste") or {}
    if dados.get("_modo_branco") or ajuste.get("estado") not in (
            "PROPOSTO", "APLICADO", "MANTIDO", "CONTRADICAO", "INSUFICIENTE", "INDICIO", "SINAL_OPOSTO", "DUPLICIDADE"):
        return
    aplicado, mantido = bool(ajuste.get("aplicado")), bool(ajuste.get("mantido"))

    doc.add_paragraph()
    _titulo_secao(doc, "ADEQUAÇÃO METODOLÓGICA DO VALOR CONTRATUAL")
    if ajuste.get("quantificado"):
        if ajuste.get("sobre_valor_integral"):
            _ds_paragrafo(doc, "A metodologia anteriormente adotada aplicou o percentual acumulado de reajuste sobre o "
                          "valor integral do contrato, alcançando inclusive parcelas executadas antes do início dos "
                          "efeitos financeiros dos respectivos reajustes.")
        else:
            _ds_paragrafo(doc, "O último valor formalizado supera a recomposição dos reajustes anteriores. A causa da "
                          "diferença não está comprovada nesta base e deve ser conferida nos instrumentos.")
        _ds_paragrafo(doc, "A metodologia atual preserva os valores das parcelas executadas anteriormente a cada data de "
                      "efeito e aplica o reajuste exclusivamente sobre a execução elegível e os quantitativos "
                      "remanescentes de cada ciclo.")
        _ds_paragrafo(doc, "A recomposição dos valores resultou na diferença demonstrada abaixo, conforme memória de "
                      "cálculo.")
        from _continuidade_1244 import CORES, demonstracao, titulos_da_demonstracao
        linhas = demonstracao(ajuste, base=cont.get("base"), impacto=cont.get("impacto"),
                              movimentos=cont.get("movimentos"), valor=cont.get("valor"),
                              oficial=_num_ou_none(dados.get("vta")) is not None)
        _ds_titulo_quadro(doc, "Quadro 2-A - Adequação metodológica e efeito no Valor Total Atualizado")
        tabela = _adicionar_tabela(
            doc, titulos_da_demonstracao(ajuste),
            [[rotulo, *("Não deduzida" if v is None else formatar_moeda(v) for v in (a, b))]
             for rotulo, a, b, _ in linhas])
        # Descrição mais larga e valores à direita, para comparar A e B de relance.
        tabela.autofit = False
        for linha in tabela.rows:
            for coluna, largura in enumerate((Cm(6.6), Cm(4.7), Cm(4.7))):
                linha.cells[coluna].width = largura
                if coluna:
                    linha.cells[coluna].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for coluna, largura in zip(tabela.columns, (Cm(6.6), Cm(4.7), Cm(4.7))):
            coluna.width = largura
        depois_do_quadro = len(doc.paragraphs)
        adotada = 2 if aplicado else 1 if mantido else None
        for linha, (*_, papel) in zip(tabela.rows[1:], linhas):
            if papel == "oficial" and adotada:
                # Verde só no resultado da metodologia adotada: o outro é comparativo.
                _sombrear_celula(linha.cells[adotada], CORES[papel])
            elif papel:
                _sombrear_linha(linha, CORES[papel])
            if adotada:
                for run in linha.cells[adotada].paragraphs[0].runs:
                    run.bold = True
        cheio = _num_ou_none(ajuste.get("sem_arredondar"))
        if cheio is not None and abs(round(cheio - ajuste["recomposto"], 2)) > 0.005:
            _ds_paragrafo(doc, f"Com os preços anteriores sem arredondamento a centavos, o VTA recomposto seria "
                          f"{formatar_moeda(cheio)}. A precisão dos preços deve ser confirmada no instrumento.")
        if aplicado or mantido:
            if aplicado:
                fundamento = (
                    "A adequação considera, em cada ciclo, somente as parcelas executadas a partir da data de efeito "
                    f"e os quantitativos remanescentes. A diferença de {formatar_moeda(ajuste['valor_deduzido'])} é "
                    "deduzida uma única vez e não recebe reajuste.")
            else:
                fundamento = (
                    f"A diferença metodológica demonstrada, de {formatar_moeda(ajuste['diferenca'])}, foi informada e "
                    "não foi deduzida: permanece na composição do valor anterior. O reajuste atual incide somente "
                    "sobre os quantitativos remanescentes elegíveis.")
            _ds_paragrafo(doc, f"{ajuste.get('metodologia')} {fundamento} A escolha integra a proposta; a aprovação "
                          "ocorre na tramitação do Termo de Apostila.", "METODOLOGIA ADOTADA PARA A PROPOSTA — ")
        else:
            _ds_paragrafo(doc, "A diferença ainda não foi deduzida. O VTA projetado é preliminar e não permite "
                          "a formalização.")
        doc.paragraphs[depois_do_quadro].paragraph_format.space_before = Pt(8)
        _ds_paragrafo(doc, "A diferença identificada refere-se à composição do valor global do contrato e, por si só, não "
                      "caracteriza pagamento indevido à contratada. Os valores retroativos são apurados sobre as "
                      "parcelas efetivamente executadas e elegíveis, consideradas as diferenças entre os valores "
                      "devidos e os pagos. A execução futura observará os preços unitários reajustados e os "
                      "quantitativos efetivamente consumidos.", "EFEITOS FINANCEIROS DA ADEQUAÇÃO METODOLÓGICA — ")
    if not (aplicado or mantido):
        _ds_paragrafo(doc, str(ajuste.get("motivo") or ""), "PENDÊNCIA TÉCNICA: ")


def _ds_conferencia_cruzada(doc: Document, dados: dict) -> None:
    """Saneador: resultado da conferência do VTA pelos dois métodos; nunca entra no Termo."""
    conferencia = (dados.get("continuidade_vta") or {}).get("conferencia") or {}
    if dados.get("_modo_branco") or not conferencia.get("estado"):
        return
    if conferencia["estado"] != "DIVERGÊNCIA IDENTIFICADA":
        if conferencia.get("mensagem"):
            _ds_paragrafo(doc, str(conferencia["mensagem"]), "CONFERÊNCIA DO VTA — ")
        return
    _titulo_secao(doc, "DIVERGÊNCIA NA CONFERÊNCIA DO VTA")
    # A frase final da Coleta é dita uma única vez, no fecho do parágrafo.
    explicacao = [str(x) for x in conferencia.get("explicacao") or []
                  if not str(x).startswith("Enquanto não for esclarecida")]
    _ds_paragrafo(doc, " ".join([
        f"O cálculo pelo último VTA formalizado resulta em {formatar_moeda(conferencia.get('ultimo_vta'))} e a "
        f"reconstrução pelo histórico de execução, em {formatar_moeda(conferencia.get('reconstrucao'))}: diferença de "
        f"{formatar_moeda(conferencia.get('diferenca'))}.",
        *explicacao, "Enquanto a divergência não for esclarecida, o VTA não é oficial."]))


def _ds_juntar_campos(*valores: tuple[Any, str]) -> str:
    partes = []
    for valor, descricao in valores:
        if valor is None or not str(valor).strip():
            partes.append(PREENCHER_TAG.format(descricao))
        elif isinstance(valor, (int, float)) and not isinstance(valor, bool):
            partes.append(formatar_moeda(valor))
        else:
            partes.append(remover_emojis_leve(valor).strip())
    return " / ".join(partes)


def _ds_secao4_documentos(doc: Document, dados: dict, cm: dict) -> None:
    _ds_titulo(doc, 4, "Documentos e verificações")
    memoria_ref = _campo(cm, "memoria_calculo_ref") or _campo(cm, "referencia_analise")
    linhas = [
        ["Memória de cálculo", _ds_juntar_campos(
            (memoria_ref, "Referencia da memoria de calculo"),
        )],
        ["Adequação orçamentária", _ds_juntar_campos(
            (_campo(cm, "adequacao_orcamentaria_ref"),
             "Referencia da adequacao orcamentaria"),
        )],
        ["Regularidade da contratada", _ds_juntar_campos(
            (_campo(cm, "regularidade_ref"),
             "Referencia da regularidade da contratada"),
            (_campo(cm, "regularidade_situacao"),
             "Situacao da regularidade da contratada"),
        )],
        ["Concordância da contratada", _ds_juntar_campos(
            (_campo(cm, "concordancia_ref"),
             "Referencia da concordancia da contratada"),
            (_campo(cm, "concordancia_situacao"),
             "Situacao da concordancia da contratada"),
        )],
        # Sem fonte canonica de concordancia da area gestora: nunca preenchida
        # automaticamente; fica como marcador, como as demais referencias.
        ["Concordância da área gestora", _ds_juntar_campos(
            (_campo(cm, "concordancia_gestora_ref"),
             "Referencia da concordancia da area gestora"),
            (_campo(cm, "concordancia_gestora_situacao"),
             "Situacao da concordancia da area gestora"),
        )],
        [
            "Garantia contratual",
            "Deverá observar os valores, condições e prazos estabelecidos no "
            "contrato, quando aplicável.",
        ],
    ]
    _ds_titulo_quadro(doc, "Quadro 3 - Documentos e verificações")
    _adicionar_tabela(
        doc, ["Documento ou verificação", "Referência ou situação"], linhas,
        destacar_placeholders=True,
        destacar_placeholders_embutidos=True,
    )
    doc.add_paragraph()


def _ds_secao5_controle_adequacao(doc: Document, dados: dict, cm: dict) -> None:
    """Controle da adequacao orcamentaria (secao 5 do modelo canonico).

    No documento processado a redacao e declarativa, sem atribuir a GFO ato
    alem da manifestacao existente. Ausencia de referencia permanece visivel
    como placeholder. O modelo em branco conserva a redacao instrucional.
    """
    _ds_titulo(doc, 5, "Controle da adequação orçamentária")
    ref_adequacao = _campo(cm, "adequacao_orcamentaria_ref")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if dados.get("_modo_branco"):
        _adicionar_run(
            p,
            "Registrar a manifestação da Gerência Financeira e "
            "Orçamentária – GFO relativa à adequação "
            "orçamentária da presente atualização contratual, "
            "conforme documento ",
        )
    else:
        _adicionar_run(
            p,
            "Para fins de formalização, registra-se a manifestação da "
            "Gerência Financeira e Orçamentária – GFO relativa à adequação "
            "orçamentária da presente atualização contratual, conforme "
            "documento ",
        )
    _texto_ou_marcador(
        p, ref_adequacao, "Referencia da adequacao orcamentaria",
    )
    _adicionar_run(p, ", observados os termos e limites nela consignados.")

    p_exercicios = doc.add_paragraph()
    p_exercicios.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(p_exercicios, TEXTO_EXERCICIOS_SUBSEQUENTES)
    doc.add_paragraph()


def _ds_pendencias_tecnicas(dados: dict, cm: dict) -> list[str]:
    resultado: list[str] = []
    pendencias = dados.get("pendencias") or {}
    for chave in ("bloqueantes", "advertencias"):
        for item in pendencias.get(chave) or []:
            texto = remover_emojis_leve(item).strip()
            if texto and texto not in resultado:
                resultado.append(texto)
    docs = _campo(cm, "docs_desatualizados")
    if docs:
        itens = docs if isinstance(docs, (list, tuple)) else [docs]
        texto = "Documentos desatualizados: " + ", ".join(str(item) for item in itens)
        resultado.append(remover_emojis_leve(texto))
    complemento = _campo(cm, "pendencias_complemento")
    if complemento:
        resultado.append(remover_emojis_leve(complemento).strip())
    if cm.get("pendencia_critica") and not resultado:
        resultado.append("Pendência impeditiva indicada para complementação.")
    return resultado


def _ds_ha_providencia_gestora(dados: dict) -> bool:
    """Ha Pedidos de Compra em analise / retroativo potencial a registrar.

    E uma PROVIDENCIA da area gestora, nao uma pendencia impeditiva: nao
    entra em `_ds_tem_pendencia_impeditiva` e nao bloqueia o saneamento. Serve
    apenas para o documento nao afirmar ausencia de pendencias tendo uma
    providencia real a declarar logo abaixo.
    """
    situacao = dados.get("situacao_retroativos_pc") or {}
    if not (dados.get("metodo_pc") and situacao):
        return False
    em_analise = _num_ou_none(situacao.get("em_analise"))
    potencial = _num_ou_none(situacao.get("potencial"))
    return bool(
        (em_analise is not None and abs(em_analise) > 0.004)
        or (potencial is not None and abs(potencial) > 0.004)
    )


def _ds_vta_pendente(dados: dict) -> bool:
    """A minuta não comprova saneamento sem VTA oficial, inclusive se há prévia."""
    from math import isfinite
    valor = dados.get("vta")
    return not (
        isinstance(valor, (int, float))
        and not isinstance(valor, bool)
        and isfinite(valor)
        and valor >= 0
    )


def _ds_retroativo_pendente(dados: dict) -> str:
    """Motivo do retroativo de Itens ainda não validado; vazio quando não há pendência."""
    if dados.get("_modo_branco") or dados.get("metodo") != "d":
        return ""
    return str((dados.get("retroativo_itens") or {}).get("mensagem") or "").strip()


def _ds_ha_ressalva(dados: dict) -> bool:
    """Qualquer resultado sem validação: impede declarar regularidade ou ausência de pendências."""
    import _ressalvas_saneador as ressalvas
    conferencia = (dados.get("continuidade_vta") or {}).get("conferencia") or {}
    return bool(ressalvas.ativa(dados) or _ds_retroativo_pendente(dados) or _ds_vta_pendente(dados)
                or (dados.get("metodo") == "d" and (dados.get("retroativo_itens") or {}).get("vta_sem_regra"))
                or _ds_resultados_nao_emitidos(dados)
                or conferencia.get("estado") == "DIVERGÊNCIA IDENTIFICADA")


def _ds_secao6_pendencias(doc: Document, dados: dict, cm: dict) -> None:
    """Pendências em destaque; a frase de ausência de pendências nunca recebe o destaque."""
    _ds_titulo(doc, 6, "Pendências")
    inicio = len(doc.paragraphs)
    _ds_escrever_pendencias(doc, dados, cm)
    if dados.get("_modo_branco"):
        return
    for p in doc.paragraphs[inicio:]:
        if p.text.strip() and not p.text.startswith(FRASE_SEM_PENDENCIAS):
            _configurar_box_discreto(p, COR_SHADING_POTENCIAL)


def _ds_escrever_pendencias(doc: Document, dados: dict, cm: dict) -> None:
    import _ressalvas_saneador as ressalvas
    if dados.get("_modo_branco"):
        # Modelo em branco: ainda nao ha analise que permita afirmar que existem
        # ou que nao existem pendencias. Orientacao neutra + campo; a frase
        # padrao (FRASE_SEM_PENDENCIAS) e exclusiva do documento processado.
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, TEXTO_PENDENCIAS_MODELO)
        p_ph = doc.add_paragraph()
        p_ph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _run_placeholder_pendencia(p_ph)
        return
    pendencias = _ds_pendencias_tecnicas(dados, cm)
    documental = _ds_ha_pendencia_documental(dados, cm)
    ha_providencia = _ds_ha_providencia_gestora(dados)
    # A frase padrao AFIRMA ausencia de pendencias: no documento processado
    # ela nao pode conviver com uma providencia real da area gestora.
    vta_pendente = _ds_vta_pendente(dados)
    nao_emitidos = _ds_resultados_nao_emitidos(dados)
    omitir_frase_padrao = (ha_providencia or _ds_ha_ressalva(dados)
                           or bool(dados.get("pagamento_pendente_documental")))
    if dados.get("pagamento_pendente_documental"):
        _adicionar_run(doc.add_paragraph(), "PROVIDÊNCIA DA ÁREA GESTORA: confirmar as parcelas declaradas e sua exigibilidade. O retroativo potencial não constitui reconhecimento de obrigação a pagar.")

    def _ressalva_documental(paragrafo, iniciar: bool = False) -> None:
        texto = (
            "Os campos documentais destacados permanecem sujeitos a "
            "preenchimento e conferência."
        )
        _adicionar_run(paragrafo, texto if iniciar else " " + texto)

    if pendencias:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, "PENDÊNCIA TÉCNICA: ", negrito=True)
        _adicionar_run(p, "; ".join(pendencias) + ".")
        if documental:
            _ressalva_documental(p)
    elif not omitir_frase_padrao:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, FRASE_SEM_PENDENCIAS)
        if documental:
            _ressalva_documental(p)
    elif documental:
        # Sem a frase padrao, a ressalva documental ainda precisa aparecer.
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _ressalva_documental(p, iniciar=True)

    if vta_pendente:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, "PENDÊNCIA TÉCNICA: ", negrito=True)
        _adicionar_run(p, "O Valor Total Atualizado do Contrato ainda precisa ser apurado e validado.")
        previa = _num_ou_none(dados.get("vta_previa"))
        if previa is not None:
            _adicionar_run(p, f" Valor calculado, ainda não validado: {formatar_moeda(previa)}.")

    for informacao, motivo, providencia in ressalvas.pendencias(dados):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, "VALORES NÃO VALIDADOS: ", negrito=True)
        _adicionar_run(p, f"{informacao}. Motivo: {motivo} Providência: {providencia}")

    retroativo = _ds_retroativo_pendente(dados)
    ja_dito = " ".join([*pendencias, *(motivo for _, _, motivo in nao_emitidos)])
    if retroativo and retroativo not in ja_dito:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, "RETROATIVO NÃO VALIDADO: ", negrito=True)
        _adicionar_run(p, retroativo)

    # R11 (12.37): cada resultado nao emitido, com o motivo especifico.
    for rotulo, estado, motivo in nao_emitidos:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p, "RESULTADO NÃO EMITIDO: ", negrito=True)
        _adicionar_run(p, f"{rotulo} ({estado}). {motivo}".strip())

    if ha_providencia:
        potencial = _num_ou_none(
            (dados.get("situacao_retroativos_pc") or {}).get("potencial")
        )
        p_gestora = doc.add_paragraph()
        p_gestora.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        _adicionar_run(p_gestora, "PROVIDÊNCIA DA ÁREA GESTORA: ", negrito=True)
        _adicionar_run(
            p_gestora,
            "Há Pedidos de Compra em análise pela área gestora.",
        )
        if potencial is not None:
            _adicionar_run(
                p_gestora,
                " O retroativo potencial associado é de "
                f"{formatar_moeda(potencial)} e não integra o retroativo "
                "reconhecido nesta apuração.",
            )


def _ds_resultados_nao_emitidos(dados: dict) -> list[tuple[str, str, str]]:
    """R11 (12.37): (rotulo, situacao, motivo) dos resultados nao emitidos."""
    suficiencia = dados.get("suficiencia_resultados") or {}
    resultados = suficiencia.get("resultados") or {}
    saida = []
    for chave in suficiencia.get("bloqueados") or []:
        reg = resultados.get(chave) or {}
        if not reg:
            continue
        saida.append((
            str(reg.get("rotulo") or chave),
            str(reg.get("estado_rotulo") or "").lower(),
            "; ".join(m for m in reg.get("motivos") or [] if m),
        ))
    return saida


def _ds_indispensaveis_nao_emitidos(dados: dict) -> list[str]:
    suficiencia = dados.get("suficiencia_resultados") or {}
    resultados = suficiencia.get("resultados") or {}
    return [
        str((resultados.get(c) or {}).get("rotulo") or c)
        for c in suficiencia.get("indispensaveis_bloqueados") or []
    ]


def _ds_ha_pendencia_documental(dados: dict, cm: dict) -> bool:
    if dados.get("_modo_branco"):
        return True
    memoria_ref = _campo(cm, "memoria_calculo_ref") or _campo(cm, "referencia_analise")
    obrigatorios = (
        memoria_ref,
        _campo(cm, "adequacao_orcamentaria_ref"),
        _campo(cm, "regularidade_ref"),
        _campo(cm, "regularidade_situacao"),
        _campo(cm, "concordancia_ref"),
        _campo(cm, "concordancia_situacao"),
    )
    return any(
        valor is None or (isinstance(valor, str) and not valor.strip())
        for valor in obrigatorios
    )


def _ds_tem_pendencia_impeditiva(dados: dict, cm: dict) -> bool:
    pendencias = dados.get("pendencias") or {}
    if pendencias.get("bloqueantes"):
        return True
    flag = cm.get("pendencia_critica")
    if isinstance(flag, str):
        return flag.strip().lower() in ("sim", "true", "1", "critica", "critico")
    return bool(flag)


def _ds_secao7_conclusao(doc: Document, dados: dict, cm: dict) -> None:
    """Conclusao (secao 7).

    O saneamento so e declarado quando o estado real permite: fora do modelo
    em branco, sem pendencia impeditiva, sem pendencia tecnica listada e sem
    campo documental obrigatorio em aberto.
    """
    import _ressalvas_saneador as ressalvas
    _ds_titulo(doc, 7, "Conclusão")
    p_marcos = doc.add_paragraph()
    p_marcos.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if dados.get("_modo_branco"):
        _adicionar_run(
            p_marcos,
            "Deverão ser registrados a data a partir da qual os efeitos "
            "financeiros são reconhecidos, ",
        )
        _run_campo_manual(p_marcos, "Data dos efeitos financeiros")
        _adicionar_run(p_marcos, ", e o próximo marco canônico de reajuste, ")
        _run_campo_manual(p_marcos, "Proxima data canonica de reajuste")
        _adicionar_run(p_marcos, ".")
    else:
        # Os dois marcos sao lidos de forma independente, do ciclo mais
        # recente que efetivamente os declare. Ciclo precluso sem acordo nao
        # tem inicio de efeitos financeiros: nesse caso o documento nao pode
        # afirmar reconhecimento algum nem exibir placeholder como se fosse
        # data de efeitos — a redacao passa a ser neutra, preservando o
        # registro da proxima data canonica.
        ciclos = list(reversed(_ds_ciclos_relevantes(dados)))
        ciclo_referencia, inicio_efeito = next(
            (
                (ciclo, data) for ciclo, data in (
                    (
                        ciclo,
                        _data_canonica_ou_none(
                            ciclo.get("inicio_efeito_financeiro")
                        ),
                    )
                    for ciclo in ciclos if not _ciclo_precluso(ciclo)
                )
                if data
            ),
            (None, None),
        )
        proxima_data = next(
            (
                data for data in (
                    _data_canonica_ou_none(ciclo.get("proxima_data_reajuste"))
                    for ciclo in ciclos
                )
                if data
            ),
            None,
        )
        if inicio_efeito:
            _adicionar_run(
                p_marcos,
                "Considerando que, no âmbito da presente atualização "
                "contratual, os efeitos financeiros relativos ao ciclo ",
            )
            _texto_ou_marcador(
                p_marcos,
                remover_emojis_leve(ciclo_referencia.get("ciclo") or "").strip(),
                "Ciclo de referencia",
            )
            retroativo_em_aberto = _ds_retroativo_pendente(dados) or ressalvas.ativa(dados)
            # Com o retroativo em aberto, o documento registra a data sem afirmar reconhecimento.
            _adicionar_run(p_marcos, " têm início em " if retroativo_em_aberto else " são reconhecidos a partir de ")
            _texto_ou_marcador(
                p_marcos,
                _formatar_competencia(inicio_efeito) or inicio_efeito,
                "Data dos efeitos financeiros",
            )
            _adicionar_run(
                p_marcos,
                ", registra-se que o próximo ciclo de reajuste contratual "
                "estará apto a partir de ",
            )
        else:
            _adicionar_run(
                p_marcos,
                "Não há, nesta análise, data de início de efeitos financeiros "
                "a registrar. Registra-se que o próximo ciclo de reajuste "
                "contratual estará apto a partir de ",
            )
        _texto_ou_marcador(
            p_marcos, proxima_data, "Proxima data canonica de reajuste",
        )
        _adicionar_run(
            p_marcos,
            ", observados os termos e a periodicidade previstos no contrato, "
            "desde que o instrumento jurídico ainda esteja em vigência.",
        )

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if dados.get("_modo_branco"):
        _adicionar_run(
            p,
            "Após o preenchimento e a conferência das informações, deverá ser "
            "avaliado se a instrução reúne condições para prosseguir à "
            "formalização.",
        )
    elif _ds_indispensaveis_nao_emitidos(dados):
        # R11 (12.37): resultados parciais nunca concluem saneamento,
        # aprovacao, formalizacao ou pagamento.
        _adicionar_run(
            p,
            "Não foram emitidos, nesta apuração, resultados indispensáveis à "
            "formalização (" + ", ".join(_ds_indispensaveis_nao_emitidos(dados))
            + "). Os resultados parciais apresentados não fundamentam aprovação, "
            "formalização do reajuste nem pagamento; após a emissão desses "
            "resultados, deverá ser avaliado o prosseguimento da instrução.",
        )
    elif _ds_tem_pendencia_impeditiva(dados, cm):
        _adicionar_run(
            p,
            "A instrução deverá ser complementada quanto às pendências acima "
            "antes do prosseguimento para formalização.",
        )
    elif ressalvas.ativa(dados):
        _adicionar_run(
            p,
            "Este documento é de análise. Os valores do Quadro 2 não foram validados e não fundamentam "
            "aprovação, formalização nem pagamento. Resolvidas as pendências da seção 6, a Coleta deverá "
            "ser reprocessada.",
        )
    elif dados.get("pagamento_pendente_documental"):
        _adicionar_run(p, "A geração da minuta não substitui a validação da área gestora e da GCC. Após a conferência das informações e documentos, avaliar o prosseguimento para formalização.")
    elif (_ds_pendencias_tecnicas(dados, cm) or _ds_ha_pendencia_documental(dados, cm)
          or _ds_ha_ressalva(dados)):
        _adicionar_run(
            p,
            "Após a complementação e conferência das informações documentais "
            "indicadas, deverá ser avaliado o prosseguimento da instrução para "
            "formalização.",
        )
    else:
        _adicionar_run(p, "SANEADO PARA FORMALIZAÇÃO: ", negrito=True)
        _adicionar_run(
            p,
            "encontram-se presentes e formalmente consistentes os documentos "
            "necessários à atualização contratual, inclusive a manifestação da "
            "unidade financeira e orçamentária quanto ao impacto incidente no "
            "exercício vigente.",
        )


def _ds_assunto(doc: Document, cm: dict) -> None:
    _titulo_secao(doc, "DESPACHO SANEADOR", tamanho=12,
                  alinhamento=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _adicionar_run(p, "Assunto: ", negrito=True)
    _adicionar_run(p, "Saneamento para formalização de Termo de Apostila de Reajuste - ")
    _texto_ou_marcador(p, _campo(cm, "contrato"), "Numero do contrato")
    _adicionar_run(p, ".")
    doc.add_paragraph()


def _ds_par(doc: Document, numero: str) -> Any:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(p, f"{numero}. ", negrito=True)
    return p


def _ds_par1(doc: Document, dados: dict) -> None:
    p = _ds_par(doc, "1")
    if dados.get("_modo_branco"):
        # Etapa 29C.1.2: sentido de finalidade, sem afirmar consolidacao feita.
        _adicionar_run(p,
            "Este modelo de despacho saneador destina-se à consolidação dos "
            "elementos documentais, financeiros e formais necessários à "
            "instrução de eventual Termo de Apostila de reajuste contratual. "
            "Os campos destacados devem ser revisados e preenchidos.")
        return
    _adicionar_run(p,
        "Este despacho saneador consolida os elementos documentais, financeiros "
        "e formais necessários à instrução do Termo de Apostila destinado ao "
        "registro de reajuste contratual, com a finalidade de demonstrar a "
        "regularidade mínima da instrução antes da formalização.")


def _ds_par2(doc: Document, dados: dict, cm: dict) -> None:
    p = _ds_par(doc, "2")
    if dados.get("_modo_branco"):
        # Etapa 29C.1.2: nao afirma pleito apresentado nem datas consideradas.
        _adicionar_run(p, "Registrar a referência do eventual pleito da contratada: ")
        _run_campo_manual(p, "Referencias do pleito da contratada")
        _adicionar_run(p,
            ". Para a verificação da anualidade, deverão ser informados a data "
            "da proposta em ")
        _run_campo_manual(p, "Data da proposta")
        _adicionar_run(p, ", o índice contratual ")
        _run_campo_manual(p, "Indice contratual")
        _adicionar_run(p, " e as datas de pedido aplicáveis: ")
        _run_campo_manual(p, "Datas de pedido por ciclo")
        _adicionar_run(p, ".")
        return
    _adicionar_run(p, "A contratada apresentou pleito de reajuste por meio de ")
    _texto_ou_marcador(p, _campo(cm, "processo_pleito"), "Referencias do pleito da contratada")
    _adicionar_run(p,
        ". Para fins de verificação da anualidade, foram consideradas a data da "
        "proposta em ")
    _texto_ou_marcador(p, _campo(cm, "data_proposta"), "Data da proposta")
    _adicionar_run(p, ", o índice contratual ")
    indice = _indice_doc(dados)
    if indice:
        _adicionar_run(p, indice, negrito=True)
    else:
        _run_campo_manual(p, "Indice contratual")
    _adicionar_run(p, " e as datas de pedido registradas na análise: ")
    datas = []
    for c in dados.get("ciclos_reajuste") or []:
        dp = str(c.get("data_pedido") or "").strip()
        if dp and dp != NAO_INFORMADO:
            datas.append(f"{remover_emojis_leve(c.get('ciclo') or '')} em {dp}")
    if datas:
        _adicionar_run(p, "; ".join(datas) + ".")
    else:
        _run_campo_manual(p, "Datas de pedido por ciclo")
        _adicionar_run(p, ".")


def _ds_par3(doc: Document, dados: dict, cm: dict) -> None:
    p = _ds_par(doc, "3")
    if dados.get("_modo_branco"):
        # Etapa 29C.1.2: nao afirma acordo, concessao nem apuracao.
        _adicionar_run(p,
            "Os ciclos que poderão integrar a formalização deverão ser "
            "conferidos nos quadros deste modelo e na seguinte referência: ")
        _run_campo_manual(p, "Referencia onde o resultado da analise consta")
        _adicionar_run(p, ".")
        return
    ciclos = dados.get("ciclos_computados") or []
    if ciclos:
        nomes = ", ".join(remover_emojis_leve(c.get("ciclo") or "") for c in ciclos)
        _adicionar_run(p, f"Acordou-se na concessão de {nomes}, conforme exposto em ")
    else:
        _adicionar_run(p, "Acordou-se na concessão dos ciclos apurados, conforme exposto em ")
    _texto_ou_marcador(p, _campo(cm, "referencia_analise"), "Referencia onde o resultado da analise consta")
    _adicionar_run(p, ".")


def _ds_par4_quadro1(doc: Document, dados: dict, cm: dict) -> None:
    branco = dados.get("_modo_branco")
    p = _ds_par(doc, "4")
    if branco:
        # Etapa 29C.1.2: valor original como instrucao ("deverá ser informado"),
        # sem afirmar que a informacao ja foi prestada.
        _adicionar_run(p, "A análise deverá registrar os ciclos indicados no Quadro 1 abaixo. Quantidade de ciclos: ")
        _run_campo_manual(p, "Quantidade de ciclos objeto da análise")
        _adicionar_run(p, ", com variação acumulada de ")
        _run_campo_manual(p, "Variacao acumulada")
        _adicionar_run(p, ". O valor original do contrato deverá ser informado: ")
        _run_campo_manual(p, "Valor original do contrato")
        _adicionar_run(p, ".")
    else:
        # Conta os ciclos efetivamente considerados, nao as linhas do Quadro 1:
        # ciclos "Fora da apuracao" continuam no quadro para rastreabilidade,
        # mas afirmar que foram considerados contradiz o proprio quadro.
        # Mesma fonte canonica ja usada no item 3 e no Quadro 1 do Termo.
        expressao = expressao_quantidade_ciclos(len(dados.get("ciclos_computados") or []))
        if expressao is None:
            _adicionar_run(p, FRASE_SEM_CICLOS_COMPUTADOS)
        else:
            _adicionar_run(p, f"A análise de reajuste considerou {expressao}, com variação acumulada de ")
            var = dados.get("var_acumulada")
            if var is not None:
                _adicionar_run(p, _fmt_pct_doc(var), negrito=True)
            else:
                _run_campo_manual(p, "Variacao acumulada")
            _adicionar_run(p, ".")
        _adicionar_run(p, " O valor original do contrato informado foi de ")
        _valor_moeda_ou_marcador(p, _campo(cm, "valor_original_contrato"), "Valor original do contrato")
        _adicionar_run(p, ".")

    _titulo_quadro(doc, "Quadro 1 - Síntese dos ciclos de reajuste")
    cabecalho = ["Ciclo", "Data-base", "Data do pedido", "Início financeiro",
                 "Fim financeiro", "Situação", "Percentual aplicado"]
    linhas: list[list[str]] = []
    for c in dados.get("ciclos_reajuste") or []:
        pct = c.get("percentual_reajuste")
        linhas.append([
            remover_emojis_leve(c.get("ciclo") or ""),
            c.get("data_inicio") or NAO_INFORMADO,
            c.get("data_pedido") or NAO_INFORMADO,
            c.get("inicio_efeito_financeiro") or NAO_INFORMADO,
            c.get("data_fim") or NAO_INFORMADO,
            remover_emojis_leve(c.get("situacao") or NAO_INFORMADO),
            _fmt_pct_doc(pct) if pct is not None else NAO_INFORMADO,
        ])
    if branco:
        _adicionar_tabela(doc, cabecalho, [[
            "[PREENCHER: Ciclo]", "[PREENCHER: Data-base]",
            "[PREENCHER: Data do pedido]", "[PREENCHER: Início financeiro]",
            "[PREENCHER: Fim financeiro]", "[PREENCHER: Situação]",
            "[PREENCHER: Percentual aplicável]",
        ]], destacar_placeholders=True)
        doc.add_paragraph()
        return
    if not linhas:
        linhas = [["—"] * 7]
    _adicionar_tabela(doc, cabecalho, linhas)
    doc.add_paragraph()


def _ds_par5_quadro2(doc: Document, dados: dict) -> None:
    p = _ds_par(doc, "5")
    if dados.get("_modo_branco"):
        # Etapa 29C.1.1: o item 5 em branco nao afirma apuracao/analise/
        # consolidacao realizadas — apenas instrui o preenchimento, com os
        # mesmos tres placeholders financeiros destacados.
        _adicionar_run(p,
            "Os valores da apuração financeira deverão ser preenchidos no "
            "quadro abaixo, incluindo, quando aplicável, o valor pago efetivo, "
            "o valor teórico calculado e a diferença ou retroativo "
            "correspondente: ")
        _run_campo_manual(p, "Valor pago efetivo")
        _adicionar_run(p, ", ")
        _run_campo_manual(p, "Valor teorico calculado")
        _adicionar_run(p, " e ")
        _run_campo_manual(p, "Valor retroativo a pagar")
        _adicionar_run(p, ".")
    else:
        _adicionar_run(p, "A apuração financeira consolidada indicou valor pago efetivo de ")
        vp = _valor_pago_total(dados)
        if vp is not None:
            _adicionar_run(p, formatar_moeda(vp), negrito=True)
        else:
            _run_campo_manual(p, "Valor pago efetivo")
        _adicionar_run(p, " e valor teórico calculado de ")
        vat = _valor_atualizado_total(dados)
        if vat is not None:
            _adicionar_run(p, formatar_moeda(vat), negrito=True)
        else:
            _run_campo_manual(p, "Valor teorico calculado")
        _adicionar_run(p, ", resultando em valor retroativo a pagar de ")
        retro = _retroativo_total(dados)
        if retro is not None:
            _adicionar_run(p, formatar_moeda(retro), negrito=True)
        else:
            _run_campo_manual(p, "Valor retroativo a pagar")
        _adicionar_run(p, ".")

    _titulo_quadro(doc, "Quadro 2 - Apuração financeira por ciclo")
    cabecalho = ["Ciclo", "Valor pago efetivo", "Valor teórico calculado", "Diferença/retroativo"]
    if dados.get("_modo_branco"):
        _adicionar_tabela(doc, cabecalho, [[
            "[PREENCHER: Ciclo]", "[PREENCHER: Valor pago efetivo]",
            "[PREENCHER: Valor teórico calculado]", "[PREENCHER: Valor retroativo]",
        ]], destacar_placeholders=True)
        doc.add_paragraph()
        return
    linhas: list[list[str]] = []
    tot_pago = tot_teorico = tot_delta = None
    for lin in _linhas_financeiro(dados):
        vpg = _num_ou_none(lin.get("valor_pago"))
        vtc = _num_ou_none(lin.get("valor_atualizado"))
        vdl = _num_ou_none(lin.get("delta"))
        linhas.append([
            remover_emojis_leve(lin.get("ciclo") or ""),
            formatar_moeda(vpg) if vpg is not None else "",
            formatar_moeda(vtc) if vtc is not None else "",
            formatar_moeda(vdl) if vdl is not None else "",
        ])
        if vpg is not None:
            tot_pago = (tot_pago or 0.0) + vpg
        if vtc is not None:
            tot_teorico = (tot_teorico or 0.0) + vtc
        if vdl is not None:
            tot_delta = (tot_delta or 0.0) + vdl
    if not linhas:
        linhas = [["—", "", "", ""]]
    linhas.append([
        "Total",
        formatar_moeda(tot_pago) if tot_pago is not None else "",
        formatar_moeda(tot_teorico) if tot_teorico is not None else "",
        formatar_moeda(tot_delta) if tot_delta is not None else "",
    ])
    _adicionar_tabela(doc, cabecalho, linhas)
    doc.add_paragraph()


def _ds_par6_quadro3(doc: Document, dados: dict, cm: dict) -> None:
    p = _ds_par(doc, "6")
    if dados.get("_modo_branco"):
        # Etapa 29C.1.2: a premissa de corte como obrigacao de informar, sem
        # afirmar que ja foi definida ou utilizada.
        _adicionar_run(p,
            "Deverá ser informada a premissa de corte a ser adotada para o "
            "cálculo do eventual retroativo e do valor remanescente do "
            "contrato: ")
        _run_campo_manual(p, "Descricao da data/posicao de corte adotada")
        _adicionar_run(p, ".")
    else:
        _adicionar_run(p,
            "Para fins de consolidação contratual, foi adotada a premissa de "
            "considerar, para fins de cálculo do retroativo e consequente cálculo do "
            "valor remanescente do contrato, ")
        _texto_ou_marcador(p, _campo(cm, "data_corte_descricao"), "Descricao da data/posicao de corte adotada")
        _adicionar_run(p, ".")

    _titulo_quadro(doc, "Quadro 3 - Memória fiscal do Valor Total Atualizado Estimado")
    cabecalho = ["Descrição", "Valor"]
    if dados.get("_modo_branco"):
        _adicionar_tabela(doc, cabecalho, [
            ["[PREENCHER: Descrição da parcela]", "[PREENCHER: Valor]"],
            ["Valor total do contrato estimado", "[PREENCHER: Valor Total Atualizado]"],
        ], destacar_placeholders=True)
        doc.add_paragraph()
        return
    linhas: list[list[str]] = []
    for desc, valor in (_parcela_com_sinal(*x) for x in _composicao_didatica_vta(dados)):
        linhas.append([desc, formatar_moeda(valor) if valor is not None else ""])
    linhas.append(["Valor total do contrato estimado", _vta_texto_doc(dados)])
    _adicionar_tabela(doc, cabecalho, linhas)
    doc.add_paragraph()


def _ds_par7_composicao(doc: Document, dados: dict) -> None:
    p = _ds_par(doc, "7")
    _adicionar_run(p,
        "De forma didática, o Valor Total Atualizado Estimado do Contrato pode "
        "ser lido pela seguinte composição:")
    cabecalho = ["Parcela", "Valor"]
    if dados.get("_modo_branco"):
        _adicionar_tabela(doc, cabecalho, [
            ["[PREENCHER: Parcela]", "[PREENCHER: Valor]"],
            ["Valor Total Atualizado Estimado do Contrato",
             "[PREENCHER: Valor Total Atualizado]"],
        ], destacar_placeholders=True)
        doc.add_paragraph()
        return
    componentes = _composicao_didatica_vta(dados)
    linhas = [[desc, formatar_moeda(valor) if valor is not None else ""]
              for desc, valor in (_parcela_com_sinal(*x) for x in componentes)]
    linhas.append(["Valor Total Atualizado Estimado do Contrato",
                   _vta_texto_doc(dados)])
    _adicionar_tabela(doc, cabecalho, linhas)
    doc.add_paragraph()


def _ds_bloco_historico_vu(doc: Document, dados: dict) -> None:
    """Bloco sem numeracao propria (entre os paragrafos 7 e 8): historico de
    VUs vinculado a consolidacao dos valores apurados. Preserva a numeracao
    juridica existente do despacho."""
    _secao_valores_unitarios_por_ciclo(
        doc, dados,
        texto_intro=(
            "Para fins de consolidação da evolução dos preços contratuais, "
            "apresenta-se abaixo o histórico dos valores unitários dos itens "
            "até o último ciclo considerado nesta análise."
        ),
    )


def _ds_par8_aditivos(doc: Document, dados: dict) -> None:
    p = _ds_par(doc, "8")
    aditivos = dados.get("aditivos") or []
    if dados.get("_modo_branco"):
        _adicionar_run(p, "Registrar os aditivos ou supressões considerados: ")
        _run_campo_manual(p, "Aditivos e supressões aplicáveis")
        _adicionar_run(p, ".")
        return
    if not aditivos:
        _adicionar_run(p,
            "Quanto às alterações contratuais consideradas, não foram "
            "identificados eventos específicos na base processada, sem prejuízo "
            "da conferência dos instrumentos já formalizados no processo.")
        return
    _adicionar_run(
        p,
        "Quanto às alterações contratuais consideradas, registra-se: "
        + "; ".join(_sintese_aditivos_por_ciclo(aditivos)) + ".",
    )


def _ds_par9_adequacao(doc: Document, dados: dict, cm: dict) -> None:
    p = _ds_par(doc, "9")
    if dados.get("_modo_branco"):
        _adicionar_run(p, "Registrar a adequação orçamentária, quando aplicável: ")
        _run_campo_manual(p, "Referência e valor da adequação orçamentária")
        _adicionar_run(p, ".")
        return
    _adicionar_run(p,
        "Foi realizada a adequação orçamentária necessária ao prosseguimento da "
        "instrução, no valor de ")
    _valor_moeda_ou_marcador(p, _campo(cm, "adequacao_orcamentaria_valor"), "Valor da adequacao orcamentaria")
    _adicionar_run(p, ", conforme documento ")
    _texto_ou_marcador(p, _campo(cm, "adequacao_orcamentaria_ref"), "Referencia da adequacao orcamentaria")
    _adicionar_run(p, ".")


def _ds_par10_regularidade(doc: Document, dados: dict, cm: dict) -> None:
    p = _ds_par(doc, "10")
    if dados.get("_modo_branco"):
        _adicionar_run(p, "Registrar as certidões de regularidade, quando aplicável: ")
        _run_campo_manual(p, "Referência das certidões de regularidade")
        _adicionar_run(p, ".")
        return
    _adicionar_run(p, "As certidões de regularidade estão presentes em ")
    _texto_ou_marcador(p, _campo(cm, "regularidade_ref"), "Referencia das certidoes de regularidade")
    _adicionar_run(p, ".")


def _ds_par11_concordancia(doc: Document, dados: dict, cm: dict) -> None:
    p = _ds_par(doc, "11")
    if dados.get("_modo_branco"):
        _adicionar_run(p, "Registrar a manifestação da contratada, quando aplicável: ")
        _run_campo_manual(p, "Referência da manifestação da contratada")
        _adicionar_run(p, ".")
        return
    _adicionar_run(p, "A contratada manifestou concordância com os valores propostos conforme registrado em ")
    _texto_ou_marcador(p, _campo(cm, "concordancia_ref"), "Referencia da manifestacao de concordancia da contratada")
    _adicionar_run(p, ".")


def _ds_par12_garantia(doc: Document, dados: dict) -> None:
    p = _ds_par(doc, "12")
    if dados.get("_modo_branco"):
        # Etapa 29C.1.2: nao afirma comunicacao ja realizada a contratada.
        _adicionar_run(p,
            "Registrar, quando aplicável, a comunicação à contratada sobre a "
            "necessidade de atualização ou endosso da garantia contratual, "
            "observados o prazo e as condições previstos no contrato.")
        return
    _adicionar_run(p,
        "A contratada foi informada da necessidade de apresentação do endosso da "
        "garantia contratual, quando aplicável, observando-se o prazo e as "
        "condições previstos no contrato.")


def _ds_par13_docs(doc: Document, cm: dict) -> None:
    docs = _campo(cm, "docs_desatualizados")
    if not docs:
        return
    p = _ds_par(doc, "13")
    _adicionar_run(p,
        "Após atualizações e alinhamentos internos, alguns documentos instruídos "
        "mostram-se desatualizados, devendo ser desconsiderados: ")
    if isinstance(docs, (list, tuple)):
        _adicionar_run(p, ", ".join(str(d) for d in docs))
    else:
        _adicionar_run(p, str(docs))
    _adicionar_run(p, ".")


def _tem_pendencia_critica(dados: dict, cm: dict) -> bool:
    """Soft-block: nao afirmar 'inexiste pendencia critica' se houver pendencia."""
    if not dados.get("disponivel"):
        return True
    flag = cm.get("pendencia_critica")
    if isinstance(flag, str):
        return flag.strip().lower() in ("sim", "true", "1", "critica", "critico")
    return bool(flag)


def _ds_conclusao(doc: Document, dados: dict, cm: dict) -> None:
    # Numeracao final: o item de documentos desatualizados (13) so existe quando
    # ha docs_desatualizados. A conclusao vem logo apos — 14 nesse caso, 13 caso
    # contrario. A logica de soft-block do texto permanece inalterada.
    numero = "14" if _campo(cm, "docs_desatualizados") else "13"
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    _adicionar_run(p, f"{numero}. ", negrito=True)
    if dados.get("_modo_branco"):
        # Etapa 29C.1: a conclusao do modelo em branco nao afirma consolidacao,
        # saneamento nem aptidao — apenas orienta a avaliacao apos o preenchimento.
        _adicionar_run(p,
            "Após o preenchimento e a conferência dos campos deste modelo, "
            "deverá ser avaliado se a instrução reúne condições para prosseguir "
            "à formalização do Termo de Apostila, observadas as alçadas "
            "competentes e os procedimentos internos aplicáveis.")
    elif _tem_pendencia_critica(dados, cm):
        _adicionar_run(p,
            "Diante do exposto, os elementos disponíveis encontram-se "
            "consolidados para análise, permanecendo pendentes as complementações "
            "ou validações indicadas antes da formalização do Termo de Apostila.")
    else:
        _adicionar_run(p,
            "Diante do exposto, estando conferidos os elementos documentais, "
            "financeiros e formais acima indicados, e inexistindo pendência "
            "crítica impeditiva, a instrução poderá prosseguir para formalização "
            "do Termo de Apostila, observadas as alçadas competentes e os "
            "procedimentos internos aplicáveis.")
    doc.add_paragraph()


def _ds_quadro4(doc: Document, dados: dict, cm: dict) -> None:
    _titulo_quadro(doc, "Quadro 4 - Síntese dos principais valores")
    cabecalho = ["Parcela", "Valor"]
    linhas: list[list[str]] = []

    val_orig = _num_ou_none(_campo(cm, "valor_original_contrato"))
    linhas.append(["Valor original do contrato",
                   formatar_moeda(val_orig) if val_orig is not None
                   else PREENCHER_TAG.format("Valor original do contrato")])

    var = dados.get("var_acumulada")
    if var is not None:
        linhas.append(["Variação acumulada do reajuste", _fmt_pct_doc(var)])

    for lin in _linhas_financeiro(dados):
        delta = _num_ou_none(lin.get("delta"))
        if delta is not None:
            ciclo = remover_emojis_leve(lin.get("ciclo") or "")
            linhas.append([f"Retroativo {ciclo}".strip(), formatar_moeda(delta)])

    retro = _retroativo_total(dados)
    if retro is not None:
        linhas.append(["Valor retroativo/represado a pagar", formatar_moeda(retro)])

    vta_texto = _vta_texto_doc(dados)
    if vta_texto:
        linhas.append(["Valor Total Atualizado Estimado do Contrato", vta_texto])

    adeq = _num_ou_none(_campo(cm, "adequacao_orcamentaria_valor"))
    if adeq is not None:
        linhas.append(["Adequação orçamentária registrada", formatar_moeda(adeq)])

    _adicionar_tabela(doc, cabecalho, linhas,
                      destacar_placeholders=bool(dados.get("_modo_branco")))


# ---------------------------------------------------------------------------
# Diagnostico de campos manuais
# ---------------------------------------------------------------------------

def diagnosticar_campos_manuais(
    leitura_ou_objeto: dict,
    identificacao: dict | None = None,
    campos_manuais: dict | None = None,
) -> list[dict]:
    """Retorna lista de campos manuais pendentes: {campo, descricao, documento}."""
    if campos_manuais is None:
        campos_manuais = {}
    pendentes = []
    vistos: set[str] = set()
    for chave, descricao, documento in TODOS_CAMPOS_MANUAIS:
        if chave in _CAMPOS_OPCIONAIS:
            continue
        if _campo(campos_manuais, chave) is None and chave not in vistos:
            vistos.add(chave)
            pendentes.append({"campo": chave, "descricao": descricao, "documento": documento})
    return pendentes
