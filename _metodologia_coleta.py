"""Configuração contratual declarada na Coleta e reconhecida no upload."""
from __future__ import annotations

from copy import copy

from _versao import COLETA_VERSOES_ACEITAS


NATUREZA_FIXA = "Remuneração mensal fixa"
NATUREZA_DEMANDA = "Fornecimento ou serviço sob demanda"
INTEGRAL = "Integral — mês cheio"
PRO_RATA = "Pro rata — dias corridos"
EFETIVOS = "Valores efetivamente informados"
NATUREZAS = (NATUREZA_FIXA, NATUREZA_DEMANDA)
CRITERIOS = (INTEGRAL, PRO_RATA, EFETIVOS)


def instalar_metodologia_coleta(wb):
    """Usa espaços livres do resumo e da coluna auxiliar já oculta."""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    controle = wb["CONTROLE"]
    apoio = ("L56", "L57", "L58")
    for ref in ("A18", "B18", "A19", "B19", *apoio):
        if (controle[ref].value is not None or ref in controle.merged_cells
                or any(ref in dv for dv in controle.data_validations.dataValidation)):
            raise ValueError(f"Espaço reservado à metodologia ocupado em CONTROLE!{ref}.")

    for ref, criterio in zip(apoio, CRITERIOS, strict=True):
        controle[ref] = criterio

    for linha, titulo, lista in (
        (18, "Natureza da remuneração", '"' + ",".join(NATUREZAS) + '"'),
        (19, "Critério de cálculo", f'IF($B$18="{NATUREZA_DEMANDA}",$L$58:$L$58,$L$56:$L$58)'),
    ):
        rotulo, entrada = controle[f"A{linha}"], controle[f"B{linha}"]
        rotulo.value = titulo
        rotulo._style = copy(controle["A14"]._style)
        entrada._style = copy(controle["B1"]._style)
        alinhamento = copy(entrada.alignment)
        alinhamento.wrap_text = True
        entrada.alignment = alinhamento

        validacao = DataValidation(
            type="list", formula1=lista, allow_blank=True, errorStyle="stop",
            showErrorMessage=True, errorTitle="Escolha uma opção da lista",
            error=("Selecione um critério da lista. Para contratos sob demanda, use Valores efetivamente informados."
                   if linha == 19 else "Selecione a natureza da remuneração na lista."),
        )
        controle.add_data_validation(validacao)
        validacao.add(entrada)

    # Se a natureza mudar depois do critério, o Excel conserva a escolha anterior.
    # Sinaliza a incompatibilidade, inclusive quando os dados são colados.
    controle.conditional_formatting.add(
        "B19",
        FormulaRule(
            formula=[f'AND($B$18="{NATUREZA_DEMANDA}",$B$19<>"",$B$19<>"{EFETIVOS}")'],
            fill=PatternFill(fill_type="solid", fgColor="FFFFC7CE"),
        ),
    )


def _opcao(valor, opcoes):
    if isinstance(valor, str):
        return next((opcao for opcao in opcoes if opcao.casefold() == valor.strip().casefold()), None)
    return None


def ler_metodologia_coleta(controle, versao):
    """Coletas anteriores mantêm a metodologia original e dispensam os campos."""
    versoes_com_metodologia = COLETA_VERSOES_ACEITAS[COLETA_VERSOES_ACEITAS.index("12.21"):]
    if versao not in versoes_com_metodologia:
        return None

    natureza = _opcao(controle["B18"].value, NATUREZAS)
    criterio = _opcao(controle["B19"].value, CRITERIOS)
    aviso = ""
    if natureza is None:
        aviso = "Selecione a natureza da remuneração em CONTROLE!B18."
        criterio = None
    elif natureza == NATUREZA_DEMANDA:
        if criterio != EFETIVOS:
            aviso = "Para contratos sob demanda, selecione Valores efetivamente informados em CONTROLE!B19."
        criterio = EFETIVOS
    elif criterio is None:
        aviso = "Selecione o critério de cálculo em CONTROLE!B19."

    return {
        "natureza": natureza,
        "criterio": criterio,
        "aviso": aviso,
    }
