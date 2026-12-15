"""R7 (Cl8us 12.37 / Coleta 12.18): terminologia das deduções.

Superfícies visíveis passam a usar "Dedução definitiva", "Valor da dedução" e
"Pago + dedução + pendência". Identificadores técnicos (cabeçalhos em
MAIÚSCULAS_COM_SUBLINHADO, chaves internas como ``glosa``) são preservados,
e as fórmulas continuam aceitando os rótulos antigos ("Outros", "Glosa",
"Pago + outros + pendência", "Pago + glosa + pendência") para ler Coletas
anteriores. Usos de "Outros" sem relação com deduções não são tocados: a
reescrita só alcança comparações com a coluna AJUSTE_TIPO (Z) de
itens_Consumidos e as mensagens de validação dessa área.
"""
import re

DEDUCAO_DEFINITIVA = "Dedução definitiva"
VALOR_DA_DEDUCAO = "Valor da dedução"
PAGO_DEDUCAO_PENDENCIA = "Pago + dedução + pendência"
ROTULOS_LEGADOS_DEDUCAO = ("Outros", "Glosa")
ROTULOS_LEGADOS_MISTO = ("Pago + outros + pendência", "Pago + glosa + pendência")

LIMITE_FORMULA = 8192

_MENSAGENS = (
    ("REVISAR: OUTROS AUSENTES NO TIPO MISTO", "REVISAR: VALOR DA DEDUCAO AUSENTE NO TIPO MISTO"),
    ("REVISAR: OUTROS NAO NUMERICOS", "REVISAR: VALOR DA DEDUCAO NAO NUMERICO"),
    ("REVISAR: OUTROS NEGATIVOS", "REVISAR: VALOR DA DEDUCAO NEGATIVO"),
    ("REVISAR: OUTROS FORA DO TIPO MISTO", "REVISAR: VALOR DA DEDUCAO FORA DO TIPO MISTO"),
    ("REVISAR: PAGO MAIS OUTROS SUPERA A BASE", "REVISAR: PAGO MAIS DEDUCAO SUPERA A BASE"),
    ("REVISAR: OUTROS INFORMADOS FORA DO TIPO MISTO", "REVISAR: VALOR DA DEDUCAO INFORMADO FORA DO TIPO MISTO"),
    ("REVISAR: OUTROS MAIORES QUE O CALCULADO", "REVISAR: VALOR DA DEDUCAO MAIOR QUE O CALCULADO"),
    ("REVISAR: GLOSA NEGATIVA", "REVISAR: VALOR DA DEDUCAO NEGATIVO"),
    ("REVISAR: GLOSA MAIOR QUE O CALCULADO", "REVISAR: VALOR DA DEDUCAO MAIOR QUE O CALCULADO"),
)
# "Outros R$" de RESULTADOS!D18 (potencial de PCs já contemplado, RP-1) não é
# dedução: fica intacto (R7 — "Outros" sem relação com deduções não muda).

# Coluna Z (AJUSTE_TIPO) de itens_Consumidos, com ou sem a aba e os "$".
_Z = r"(?<![A-Za-z_])((?:itens_Consumidos!)?\$?Z\$?\d+)"
_REGRAS = (
    (re.compile(_Z + r'="Pago \+ outros \+ pendência"'),
     r'OR(\1="Pago + outros + pendência",\1="' + PAGO_DEDUCAO_PENDENCIA + '")'),
    (re.compile(_Z + r'="Outros"'),
     r'OR(\1="Outros",\1="' + DEDUCAO_DEFINITIVA + '")'),
    (re.compile(_Z + r'<>"Outros"'),
     r'AND(\1<>"Outros",\1<>"' + DEDUCAO_DEFINITIVA + '")'),
    (re.compile(r'COUNTIF\((itens_Consumidos!\$Z\$\d+:\$Z\$\d+),"Pago \+ outros \+ pendência"\)'),
     r'(COUNTIF(\1,"Pago + outros + pendência")+COUNTIF(\1,"' + PAGO_DEDUCAO_PENDENCIA + '"))'),
    (re.compile(r'COUNTIF\((itens_Consumidos!\$Z\$\d+:\$Z\$\d+),"Outros"\)'),
     r'(COUNTIF(\1,"Outros")+COUNTIF(\1,"' + DEDUCAO_DEFINITIVA + '"))'),
)

# Textos de orientação (somente prosa visível; identificadores preservados).
TEXTOS = {
    ("financeiro", "M75"): (
        "Principal não pago na base de preço anterior ao efeito. Dedução definitiva não é paga "
        "nem reajustada. Comprometido é parte do saldo atual, não soma ao VTA."),
    ("financeiro", "M76"): (
        "Confirmo: parcelas no mesmo corte, sem sobreposição. Após pagamento parcial ou total, "
        "atualizar C e reduzir M da competência original. Comprometido dentro do saldo; dedução "
        "definitiva fora do principal."),
    ("itens_Consumidos", "X8"): (
        "AJUSTE OPCIONAL — preencher somente quando necessário (valor pago / dedução definitiva)"),
    ("itens_Consumidos", "X10"): (
        "AJUSTE_TIPO vazio = comportamento normal. Escolha 'Valor pago' para informar o valor bruto "
        "reconhecido após a dedução, ou 'Dedução definitiva' para informar o valor da dedução no ciclo."),
    ("itens_Consumidos", "X11"): (
        "Valor pago = valor bruto da execução economicamente reconhecida, ANTES do reajuste que está "
        "sendo apurado neste ciclo mas JÁ com os reajustes anteriores já formalizados. Não é valor "
        "líquido: IR, ISS, INSS e demais retenções tributárias não são dedução definitiva."),
    ("itens_Consumidos", "X13"): (
        "A dedução definitiva é financeira: não altera quantidade consumida nem devolve saldo ao "
        "remanescente. Uma dedução que alcance dois ciclos deve ser segregada entre eles."),
    ("itens_Consumidos", "AM9"): (
        "Valor pago: regra histórica; diferença excluída. Dedução definitiva: valor da dedução."),
    ("itens_Consumidos", "AM11"): (
        "Pago + dedução + pendência: informe em AM o valor da dedução, positivo, inclusive zero."),
    ("itens_Consumidos", "AM12"): (
        "Valor da dedução calculado: sinal negativo apenas visual; não confundir com saldo físico."),
    ("MEMORIA_RESULTADOS", "S69"): "AJUSTES DA EXECUÇÃO — VALOR PAGO / DEDUÇÃO DEFINITIVA (Itens)",
    ("MEMORIA_RESULTADOS", "S71"): "Valor da dedução — total de deduções definitivas",
}


def reescrever_formula(formula):
    """Aceita os rótulos novos sem deixar de aceitar os antigos."""
    if not isinstance(formula, str) or not formula.startswith("="):
        return formula
    if DEDUCAO_DEFINITIVA in formula or PAGO_DEDUCAO_PENDENCIA in formula:
        return formula  # já migrada (idempotência)
    novo = formula
    for padrao, troca in _REGRAS:
        novo = padrao.sub(troca, novo)
    for antigo, atual in _MENSAGENS:
        novo = novo.replace(antigo, atual)
    if len(novo) > LIMITE_FORMULA:
        raise ValueError("Fórmula migrada excede o limite do Excel.")
    return novo


def aplicar_terminologia_deducao(wb):
    """Última etapa da geração: rótulos, mensagens e orientações visíveis."""
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cel in row:
                v = cel.value
                if isinstance(v, str) and v.startswith("="):
                    novo = reescrever_formula(v)
                    if novo != v:
                        cel.value = novo
    for (aba, ref), texto in TEXTOS.items():
        if aba in wb.sheetnames and isinstance(wb[aba][ref].value, str):
            wb[aba][ref].value = texto
