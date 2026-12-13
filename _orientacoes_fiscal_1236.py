"""Orientações ao fiscal nos campos de preenchimento — Cl8us 12.36 / Coleta 12.17.

Ver ``docs/REGRAS_PRIMARIAS_CL8US.md`` (RP-6). Linguagem simples, sem alterar o
leiaute: a Coleta gerada é homologada SEM comentários de célula (ver
``tests/test_coleta_pagamento_pendente.py``), então os "boxes amarelos" são:

* a mensagem de entrada da validação de dados (caixa amarela que o Excel exibe
  ao selecionar a célula; limite de 255 caracteres), sem restringir valores
  (``type=None``) quando a faixa ainda não tem validação, ou acrescentada à
  validação existente sem mudar tipo, lista ou fórmula;
* uma caixa amarela visível (células mescladas) com o texto aprovado do
  Financeiro na íntegra — ele excede o limite da mensagem de entrada.

O título da coluna G de ``aditivos`` passa a ser a pergunta aprovada. O
template binário mantém o cabeçalho homologado (conferido na geração por
``_aditivos_base_economica_canonica``); a troca é a última etapa, e a lista
C0..C4, a semântica (último ciclo já contemplado no preço do item novo) e o
índice oculto ``P`` ficam inalterados.
"""
from __future__ import annotations

from _layout_aditivos import CABECALHOS_ADITIVOS_12_1

TITULO_ADITIVOS_G = "O PREÇO DO ITEM NOVO CORRESPONDE A QUAL CICLO?"

# Texto aprovado pelo usuário (Financeiro), na íntegra.
TEXTO_FINANCEIRO = (
    "Como preencher o valor mensal? Informe o valor pago na competência em que o serviço ou "
    "fornecimento foi solicitado, independentemente da data de execução ou de pagamento. "
    "Exemplo: se o serviço foi solicitado em março/2025, executado em agosto/2025 e pago em "
    "setembro/2025, registre o valor na competência março/2025. Para competências sem valores "
    "a informar, preencha com R$ 0,00. Não deixe campos vazios."
)
CAIXA_FINANCEIRO = "T2:Y11"

# (aba, faixa, título ≤ 32, mensagem ≤ 255). Faixa sem validação: nova, só orientação.
ORIENTACOES: tuple[tuple[str, str, str, str], ...] = (
    ("financeiro", "C2:C73", "Como preencher o valor mensal?",
     "Valor pago na competência em que o serviço ou fornecimento foi SOLICITADO, não na da "
     "execução nem na do pagamento. Ex.: solicitado em mar/2025, executado em ago/2025 e pago em "
     "set/2025: competência mar/2025. Sem valor: R$ 0,00. Não deixe vazio."),
    ("itens_PC", "B2:B5001", "Data do PC",
     "Data da SOLICITAÇÃO do pedido de compra. Ela enquadra o PC inteiro no ciclo (janela de 12 "
     "meses): cada PC é uma unidade integral. Não divida o PC por item nem use a data de execução "
     "ou de pagamento."),
    ("itens_PC", "D2:D5001", "Valor do PC",
     "Valor integral do PC sem os reajustes em apuração; havendo reajuste já formalizado, pela "
     "última atualização formalizada. O Cl8us aplica só os reajustes devidos. Pagamento parcial "
     "de PC não é suportado."),
    ("itens_PC", "G2:G5001", "PC pago à contratada?",
     "Sim: PC pago (o reajuste devido vira retroativo reconhecido). Não: ainda não pago (vira "
     "retroativo potencial, destacado e sujeito à confirmação da área gestora)."),
    ("itens_Consumidos", "E2:E200 G2:G200 I2:I200 K2:K200 M2:M200", "Quantidade consumida no ciclo",
     "Quantidade consumida do item dentro da janela do ciclo (12 meses), apurada item a item. "
     "Sem consumo: 0 (zero explícito); não deixe vazio. Consumo anterior ao início do efeito "
     "financeiro: informe também em AQ:AT."),
    ("itens_Remanesc", "E2:E200 G2:G200 I2:I200 K2:K200", "Posição física de abertura",
     "Quantidade remanescente do item na data da fotografia de abertura do ciclo (parametros!I), "
     "já com acréscimos e supressões até essa data. Sem saldo: 0 (zero explícito); não deixe "
     "vazio."),
    ("aditivos", "B2:B200", "Data do aditivo",
     "Data de início da alteração: nascimento físico do item novo ou do acréscimo/supressão. O "
     "preço do item novo é informado em G (a que ciclo corresponde): data e preço são informações "
     "distintas."),
    ("aditivos", "G2:G200", "Preço do item novo: qual ciclo?",
     "Só para item novo: ciclo cujo preço já está no VU informado. C0 = preço original do "
     "contrato; C1 a C4 = preço já atualizado até esse ciclo. O Cl8us aplica só os reajustes "
     "posteriores, sem rateio."),
)


def _validacao(ws, faixa: str):
    for dv in ws.data_validations.dataValidation:
        if str(dv.sqref) == faixa:
            return dv
    return None


def _sobrepoe(ws, faixa: str) -> bool:
    from openpyxl.worksheet.cell_range import CellRange
    alvos = [CellRange(p) for p in faixa.split()]
    for dv in ws.data_validations.dataValidation:
        for r in dv.sqref.ranges:
            if any(not a.isdisjoint(CellRange(str(r))) for a in alvos):
                return True
    return False


def instalar_orientacoes_fiscal(wb) -> None:
    """Instala título e orientações (idempotente; fail-closed fora do formato)."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation

    ad = wb["aditivos"]
    if ad["G1"].value not in (CABECALHOS_ADITIVOS_12_1["G"], TITULO_ADITIVOS_G):
        raise ValueError("aditivos!G1 fora do cabeçalho homologado; orientação não aplicada.")
    for aba, faixa, titulo, texto in ORIENTACOES:
        if len(titulo) > 32 or len(texto) > 255:
            raise ValueError(f"Orientação de {aba}!{faixa} excede o limite do Excel.")
        ws = wb[aba]
        dv = _validacao(ws, faixa)
        if dv is None:
            if _sobrepoe(ws, faixa):
                raise ValueError(f"{aba}!{faixa}: validação sobreposta; orientação não aplicada.")
            dv = DataValidation(type=None, allow_blank=True, showErrorMessage=False, sqref=faixa)
            ws.add_data_validation(dv)
        dv.showInputMessage = True
        dv.promptTitle, dv.prompt = titulo, texto
    ad["G1"] = TITULO_ADITIVOS_G

    fin = wb["financeiro"]
    inicio = CAIXA_FINANCEIRO.split(":")[0]
    if fin[inicio].value not in (None, TEXTO_FINANCEIRO):
        raise ValueError("financeiro!T2 ocupada; orientação não aplicada.")
    if fin[inicio].value is None:
        if any(c.value is not None for row in fin[CAIXA_FINANCEIRO] for c in row):
            raise ValueError("Área da orientação do Financeiro ocupada.")
        fin.merge_cells(CAIXA_FINANCEIRO)
    c = fin[inicio]
    c.value = TEXTO_FINANCEIRO
    c.font = Font(name="Calibri", size=11, color="25465C")
    c.alignment = Alignment(wrap_text=True, vertical="top")
    lado = Side(style="thin", color="BF9000")
    for row in fin[CAIXA_FINANCEIRO]:
        for cel in row:
            cel.fill = PatternFill("solid", fgColor="FFF2CC")
            cel.border = Border(left=lado, right=lado, top=lado, bottom=lado)
