"""Orientações ao fiscal nos campos de preenchimento — Cl8us 12.36 / Coleta 12.17.

Ver ``docs/REGRAS_PRIMARIAS_CL8US.md`` (RP-6). Linguagem simples, dentro da
geometria homologada e sem alterar as validações de dados:

* nenhuma validação é criada nem tem tipo, lista, fórmula ou faixa alterados —
  só a mensagem de entrada (caixa amarela do Excel, até 255 caracteres) de
  validações JÁ existentes que não tinham mensagem, ou da coluna G de aditivos
  (alinhada ao título aprovado);
* o texto aprovado do Financeiro, longo demais para a mensagem de entrada, vai na
  íntegra para o espaço livre ``financeiro!B75:L78`` (coluna A só de competências), ao lado das notas homologadas
  de ``M75:R78`` (mesmas linhas, sem linha nem coluna nova);
* nenhum comentário de célula (a Coleta é homologada sem comentários).

O título da coluna G de ``aditivos`` passa a ser a pergunta aprovada; a lista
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
CAIXA_FINANCEIRO = "B75:L78"  # coluna A: exclusiva das competências

# (aba, faixa de uma validação EXISTENTE, título ≤ 32, mensagem ≤ 255).
ORIENTACOES: tuple[tuple[str, str, str, str], ...] = (
    ("itens_PC", "G2:G5001", "Como registrar cada PC",
     "Cada PC é uma unidade integral: data da SOLICITAÇÃO (define o ciclo) e valor integral sem "
     "os reajustes em apuração (ou pela última atualização formalizada). Não divida por item. "
     "Sim = PC pago; Não = não pago. Pagamento parcial não é suportado."),
    ("aditivos", "G2:G200", "Preço do item novo: qual ciclo?",
     "Só para item novo: ciclo cujo preço já está no VU informado. C0 = preço original do "
     "contrato; C1 a C4 = preço já atualizado até esse ciclo. A data do aditivo (B) é o "
     "nascimento físico; o Cl8us aplica só os reajustes posteriores."),
)


def _validacao(ws, faixa: str):
    for dv in ws.data_validations.dataValidation:
        if str(dv.sqref) == faixa:
            return dv
    return None


def instalar_orientacoes_fiscal(wb) -> None:
    """Instala título e orientações (idempotente; fail-closed fora do formato)."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    ad = wb["aditivos"]
    if ad["G1"].value not in (CABECALHOS_ADITIVOS_12_1["G"], TITULO_ADITIVOS_G):
        raise ValueError("aditivos!G1 fora do cabeçalho homologado; orientação não aplicada.")
    for aba, faixa, titulo, texto in ORIENTACOES:
        if len(titulo) > 32 or len(texto) > 255:
            raise ValueError(f"Orientação de {aba}!{faixa} excede o limite do Excel.")
        dv = _validacao(wb[aba], faixa)
        if dv is None:  # nunca cria validação: a orientação usa só as existentes
            raise ValueError(f"{aba}!{faixa}: validação homologada ausente; orientação não aplicada.")
        dv.showInputMessage = True
        dv.promptTitle, dv.prompt = titulo, texto
    ad["G1"] = TITULO_ADITIVOS_G

    fin = wb["financeiro"]
    inicio = CAIXA_FINANCEIRO.split(":")[0]
    if fin[inicio].value not in (None, TEXTO_FINANCEIRO):
        raise ValueError(f"financeiro!{inicio} ocupada; orientação não aplicada.")
    if fin[inicio].value is None:
        if any(c.value is not None for row in fin[CAIXA_FINANCEIRO] for c in row):
            raise ValueError("Área da orientação do Financeiro ocupada.")
        fin.merge_cells(CAIXA_FINANCEIRO)
    c = fin[inicio]
    c.value = TEXTO_FINANCEIRO
    c.font = Font(name="Calibri", size=10, color="25465C")
    c.alignment = Alignment(wrap_text=True, vertical="top")
    lado = Side(style="thin", color="BF9000")
    for row in fin[CAIXA_FINANCEIRO]:
        for cel in row:
            cel.fill = PatternFill("solid", fgColor="FFF2CC")
            cel.border = Border(left=lado, right=lado, top=lado, bottom=lado)
