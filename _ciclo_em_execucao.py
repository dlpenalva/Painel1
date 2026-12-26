"""Posição itemizada do remanescente no ciclo em execução.

Este módulo é deliberadamente isolado do VTA oficial. Ele concentra:

* o motor puro da posição física por data;
* a criação idempotente da aba ``CICLO_EM_EXECUCAO``;
* a leitura compatível (ausente, legado agregado e layout itemizado);
* a validação e a reconciliação apenas diagnóstica com ``itens_Consumidos``.

Nenhuma função deste arquivo altera RESULTADOS, MEMORIA_RESULTADOS ou qualquer
parcela usada pelo cálculo homologado do VTA.
"""
from __future__ import annotations

import math
import re
from datetime import date, datetime
from decimal import Decimal
from typing import Any, Iterable, Mapping

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName

from _classificacao_economica import moeda
from _layout_aditivos import COLUNAS_ADITIVOS_12_1, colunas_aditivos_do_workbook
from _precisao_quantidades import (
    CASAS_QTD, FORMATO_QTD, RESIDUO_QTD, texto_quantidade, tolerancia_quantidade,
)


ABA_CICLO_EM_EXECUCAO = "CICLO_EM_EXECUCAO"
MARCADOR_LAYOUT = "CICLO_EM_EXECUCAO_LAYOUT_VERSION"
VERSAO_LAYOUT_ITEMIZADO = "2_ITEMIZADO"

LINHA_CABECALHO = 12
PRIMEIRA_LINHA_ITEM = 13
ULTIMA_LINHA_ITEM = 211  # espelha itens_Remanesc!2:200
CELULA_CICLO = "C3"
CELULA_INICIO_CICLO = "F3"
CELULA_FIM_CICLO_TECNICA = "H3"
CELULA_DATA_POSICAO = "D5"
# Coleta 12.15: declaracao explicita "Houve consumo no ciclo em execucao?".
# "Nao" preenche C13:C211 com B+I (inicio do ciclo + alteracoes liquidas),
# somente para itens cuja referencia fisica e a abertura do ciclo atual (R).
# Vazio = comportamento anterior (digitar C). Nunca ha valor padrao.
CELULA_SEM_CONSUMO = "D6"
OPCOES_SEM_CONSUMO = ("Sim", "Não")
_SEM_CONSUMO = 'OR($D$6="Não",$D$6="Nao")'


def formula_qtd_sem_consumo(linha: int) -> str:
    """C{linha}: copia B+I so com "Nao" declarado e referencia do ciclo atual."""
    return (
        f'=IF(AND({_SEM_CONSUMO},A{linha}<>"",R{linha}=TRUE,'
        f'ISNUMBER(B{linha}),ISNUMBER(I{linha})),ROUND(B{linha}+I{linha},{CASAS_QTD}),"")'
    )
CELULA_TOTAL = "A9"
CELULA_VALIDACAO_TEMPORAL = "A11"
CELULA_VERSAO = "H2"

COLUNAS_VISIVEIS = (
    "ITEM (AUTO)",
    "QTD REMANESCENTE NA ÚLTIMA REFERÊNCIA CONHECIDA (AUTO)",
    "QTD REMANESCENTE NA DATA DA POSIÇÃO (PREENCHER)",
    "QTD CONSUMIDA DESDE A REFERÊNCIA (AUTO)",
    "VU ATUALIZADO (AUTO)",
    "VALOR CONSUMIDO (AUTO)",
    "VALOR REMANESCENTE ATUALIZADO (AUTO)",
)

COLUNAS_VISIVEIS_LAYOUT_2 = (
    "ITEM (AUTO)",
    "QTD REMANESCENTE NO INÍCIO DO CICLO (AUTO)",
    "QTD REMANESCENTE NA DATA DA POSIÇÃO (PREENCHER)",
    "QTD CONSUMIDA NO CICLO ATÉ A DATA (AUTO)",
    "VU ATUALIZADO (AUTO)",
    "VALOR CONSUMIDO (AUTO)",
    "VALOR REMANESCENTE ATUALIZADO (AUTO)",
)

COLUNAS_TECNICAS = (
    "ALTERACOES_LIQUIDAS_NO_PERIODO",
    "CHECK_FISICO",
    "STATUS_POSICAO",
    "CONSUMO_ITENS_CONFERENCIA",
    "DIVERGENCIA_CONSUMO",
    "QTD_REGISTROS_CONSUMO",
    "QTD_EVENTOS_POSITIVOS_ATE_DATA",
    "CICLO_REFERENCIA_FISICA",
    "DATA_REFERENCIA_FISICA",
    "REFERENCIA_NO_CICLO_ATUAL",
)

# Cor unica das abas que exigem (ou podem exigir) preenchimento manual.
COR_ABA_ENTRADA = "FFFFC000"

FORMATO_MOEDA = "R$ #,##0.00"
FORMATO_DATA = "dd/mm/yyyy"
# Quantidades conservam a precisão informada; a folga cobre só resíduo binário.
TOLERANCIA = RESIDUO_QTD
# Consumido + remanescente - disponível: três valores já fechados em centavos.
# Cada arredondamento desvia até 0,005; a soma, até 0,015. Como o resultado é
# múltiplo de 0,01, o maior desvio possível é 0,01. O 0,0000001 cobre só a
# representação binária dessa subtração (RP-10); não é folga econômica.
TOLERANCIA_CENTAVO = 0.0100001


def _valor_da_quantidade(quantidade, preco):
    return float(moeda(Decimal(str(quantidade)) * Decimal(str(preco))))


def _saldo_supera_disponivel(atual, disponivel, tolerancia):
    # Na Coleta 12.24, K e a validação de C comparam diretamente o saldo
    # informado ao disponível já arredondado a dez casas.
    if tolerancia == RESIDUO_QTD:
        return atual > disponivel
    return atual - disponivel > tolerancia


def _data(valor: Any) -> date | None:
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto = str(valor or "").strip()
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            continue
    return None


def _numero(valor: Any) -> float | None:
    if valor in (None, "") or isinstance(valor, bool):
        return None
    try:
        numero = float(valor)
    except (TypeError, ValueError):
        return None
    return numero if math.isfinite(numero) else None


def _item(valor: Any) -> str:
    return str(valor or "").strip()


def _chave_item(valor: Any) -> str:
    return _item(valor).casefold()


def _delta_movimento(registro: Mapping[str, Any]) -> float | None:
    for chave in ("delta_quantidade", "delta_qtd", "delta", "quantidade"):
        numero = _numero(registro.get(chave))
        if numero is not None:
            if chave != "quantidade":
                return numero
            tipo = str(
                registro.get("tipo")
                or registro.get("tipo_movimento")
                or registro.get("tipo_alteracao")
                or ""
            ).strip().upper()
            if tipo.startswith(("SUPR", "DECR")):
                return -abs(numero)
            if tipo.startswith("ACR"):
                return abs(numero)
            return numero
    return None


def calcular_posicao_ciclo_por_data(
    *,
    ciclo: str,
    data_inicio: Any,
    data_fim: Any,
    data_posicao: Any,
    itens: Iterable[Mapping[str, Any]],
    movimentos: Iterable[Mapping[str, Any]] = (),
    consumo_registrado: Mapping[str, Any] | None = None,
    tolerancia: float = TOLERANCIA,
) -> dict[str, Any]:
    """Calcula a posição física/monetária na data ``D`` sem ler ou escrever XLS.

    O remanescente atual declarado é sempre autoritativo. Movimentos com
    ``data_efeito <= t0`` são considerados já refletidos na abertura; apenas
    ``t0 < data_efeito <= D`` integra o balanço do ciclo. Movimentos posteriores
    a ``D`` são ignorados nesta fotografia.
    """
    inicio = _data(data_inicio)
    fim = _data(data_fim)
    posicao = _data(data_posicao)
    erros: list[str] = []
    alertas: list[str] = []

    if inicio is None or fim is None or fim < inicio:
        erros.append("PERIODO_DO_CICLO_INVALIDO")
    if posicao is None:
        erros.append("DATA_DA_POSICAO_INVALIDA")
    elif inicio is not None and fim is not None and not (inicio <= posicao <= fim):
        erros.append("DATA_DA_POSICAO_FORA_DO_CICLO")

    movimentos_validos: list[dict[str, Any]] = []
    eventos_vistos: set[tuple[Any, ...]] = set()
    for bruto in movimentos or ():
        ident_item = _item(bruto.get("item"))
        efeito = _data(
            bruto.get("data_efeito")
            or bruto.get("data_aditivo")
            or bruto.get("data")
        )
        delta = _delta_movimento(bruto)
        if not ident_item or efeito is None or delta is None:
            erros.append("MOVIMENTO_QUANTITATIVO_INVALIDO")
            continue
        id_evento = _item(bruto.get("id_evento") or bruto.get("id"))
        chave_evento = (
            ("id", id_evento.casefold())
            if id_evento
            else ("conteudo", _chave_item(ident_item), efeito, round(delta, 8))
        )
        if chave_evento in eventos_vistos:
            erros.append(f"EVENTO_QUANTITATIVO_DUPLICADO:{ident_item}")
            continue
        eventos_vistos.add(chave_evento)
        movimentos_validos.append({
            "item": ident_item,
            "chave": _chave_item(ident_item),
            "data_efeito": efeito,
            "delta": delta,
            "vu_atualizado": _numero(
                bruto.get("vu_atualizado") or bruto.get("valor_unitario")
            ),
        })

    cadastros: dict[str, dict[str, Any]] = {}
    ordem: list[str] = []
    for bruto in itens or ():
        ident_item = _item(bruto.get("item"))
        chave = _chave_item(ident_item)
        if not ident_item:
            erros.append("ITEM_SEM_IDENTIFICADOR")
            continue
        if chave in cadastros:
            erros.append(f"ITEM_DUPLICADO:{ident_item}")
            continue
        referencia_explicita = any(
            campo in bruto
            for campo in (
                "remanescente_referencia", "data_referencia", "ciclo_referencia"
            )
        )
        cadastros[chave] = {
            "item": ident_item,
            "remanescente_inicio": _numero(
                bruto.get("remanescente_referencia")
                if "remanescente_referencia" in bruto
                else (
                    bruto.get("remanescente_inicio")
                    if "remanescente_inicio" in bruto
                    else bruto.get("qtd_remanescente_inicio")
                )
            ),
            "data_referencia": _data(
                bruto.get("data_referencia")
                if referencia_explicita
                else data_inicio
            ),
            "ciclo_referencia": str(
                (
                    bruto.get("ciclo_referencia")
                    if referencia_explicita
                    else ciclo
                )
                or ""
            ).strip().upper(),
            "remanescente_atual": _numero(
                bruto.get("remanescente_atual")
                if "remanescente_atual" in bruto
                else bruto.get("qtd_remanescente_atual")
            ),
            "remanescente_atual_fornecido": (
                bruto.get("remanescente_atual") not in (None, "")
                if "remanescente_atual" in bruto
                else bruto.get("qtd_remanescente_atual") not in (None, "")
            ),
            "vu_atualizado": _numero(
                bruto.get("vu_atualizado") or bruto.get("vu")
            ),
            "novo_item": bool(bruto.get("novo_item")),
        }
        ordem.append(chave)

    # Movimento sem cadastro ainda aparece no motor puro, mas o VU ausente
    # permanece bloqueante. No XLS oficial, novos itens seguem cadastrados em
    # itens_Remanesc (N001, N002...) para manter a fonte oficial do VU.
    for mov in movimentos_validos:
        chave = mov["chave"]
        if chave in cadastros:
            continue
        cadastros[chave] = {
            "item": mov["item"],
            "remanescente_inicio": 0.0,
            "data_referencia": None,
            "ciclo_referencia": "",
            "remanescente_atual": None,
            "remanescente_atual_fornecido": False,
            "vu_atualizado": mov.get("vu_atualizado"),
            "novo_item": True,
        }
        ordem.append(chave)

    if erros and (inicio is None or fim is None or posicao is None):
        return {
            "ciclo": str(ciclo or "").strip().upper(),
            "data_inicio": inicio,
            "data_fim": fim,
            "data_posicao": posicao,
            "itens": [],
            "completo": False,
            "valido": False,
            "erros": erros,
            "alertas": alertas,
            "total_valor_consumido": None,
            "total_valor_remanescente": None,
            "total_base_fisica_atualizada": None,
        }

    consumo_por_item = {
        _chave_item(k): _numero(v) for k, v in (consumo_registrado or {}).items()
    }
    linhas: list[dict[str, Any]] = []
    total_consumido = 0.0
    total_remanescente = 0.0
    total_base = 0.0
    completo = True

    for chave in ordem:
        cadastro = cadastros[chave]
        movs_item = [m for m in movimentos_validos if m["chave"] == chave]
        nascimentos = [m["data_efeito"] for m in movs_item if m["delta"] > 0]
        nascimento = min(nascimentos) if nascimentos else None
        novo = cadastro["novo_item"] or (
            cadastro["remanescente_inicio"] in (None, 0.0) and nascimento is not None
        )

        # Item novo posterior à fotografia ainda não compõe esta posição.
        if novo and nascimento is not None and nascimento > posicao:
            continue

        # A referencia e item a item. Tudo com efeito ate a data da fotografia
        # ja esta incorporado no saldo informado; somente movimentos
        # estritamente posteriores entram no intervalo. Para item novo que
        # ainda nao existia nessa fotografia, a base fisica e zero e o evento
        # de inclusao entra exatamente uma vez.
        abertura = cadastro["remanescente_inicio"]
        referencia = cadastro["data_referencia"]
        ciclo_referencia = cadastro["ciclo_referencia"]
        if novo and nascimento is not None and referencia is not None and nascimento > referencia:
            abertura = 0.0
        delta_periodo = (
            round(sum(
                m["delta"]
                for m in movs_item
                if referencia < m["data_efeito"] <= posicao
            ), CASAS_QTD)
            if referencia is not None
            else None
        )
        disponivel = (
            round(abertura + delta_periodo, CASAS_QTD)
            if abertura is not None and delta_periodo is not None
            else None
        )
        atual = cadastro["remanescente_atual"]
        vu = cadastro["vu_atualizado"]
        erros_item: list[str] = []
        alertas_item: list[str] = []

        mensuravel = abertura is not None and referencia is not None
        if referencia is not None and referencia > posicao:
            erros_item.append("REFERENCIA_FISICA_POSTERIOR_A_POSICAO")
        if not mensuravel:
            alertas_item.append("CONSUMO_NAO_CALCULAVEL_SEM_REFERENCIA")
            alertas.append(
                f"{cadastro['item']}: posição atual informável; consumo não "
                "calculável por ausência de referência física anterior."
            )
        if not cadastro["remanescente_atual_fornecido"]:
            completo = False
            erros_item.append("REMANESCENTE_ATUAL_NAO_INFORMADO")
        elif atual is None or atual < 0:
            erros_item.append("REMANESCENTE_ATUAL_INVALIDO")
        if disponivel is not None and disponivel < -tolerancia:
            erros_item.append("BASE_FISICA_DISPONIVEL_NEGATIVA")
        if atual is not None and disponivel is not None and _saldo_supera_disponivel(atual, disponivel, tolerancia):
            erros_item.append("REMANESCENTE_ATUAL_SUPERA_DISPONIVEL")
        if vu is None or vu < 0:
            erros_item.append("VU_ATUALIZADO_INVALIDO")

        consumida = None
        valor_consumido = None
        valor_remanescente = None
        valor_base = None
        check = None
        if atual is not None and disponivel is not None:
            consumida = round(disponivel - atual, CASAS_QTD)
            if consumida < -tolerancia:
                erros_item.append("CONSUMO_NEGATIVO")
            check = round(abertura + delta_periodo - consumida - atual, CASAS_QTD)
            if abs(check) > tolerancia:
                erros_item.append("CHECK_FISICO_DIVERGENTE")
        if atual is not None and vu is not None:
            valor_remanescente = _valor_da_quantidade(atual, vu)
        if consumida is not None and vu is not None:
            valor_consumido = _valor_da_quantidade(consumida, vu)
            valor_base = _valor_da_quantidade(disponivel, vu)
            if abs(valor_consumido + valor_remanescente - valor_base) > TOLERANCIA_CENTAVO:
                erros_item.append("RECONCILIACAO_MONETARIA_DIVERGENTE")

        registrado = consumo_por_item.get(chave)
        divergencia = None
        if registrado is not None and consumida is not None:
            divergencia = round(consumida - registrado, CASAS_QTD)
            if abs(divergencia) > tolerancia:
                alertas_item.append("DIVERGENCIA_COM_ITENS_CONSUMIDOS")
                alertas.append(
                    f"{cadastro['item']}: consumo do balanço ({texto_quantidade(consumida)}) "
                    f"diverge de itens_Consumidos ({texto_quantidade(registrado)})."
                )

        if erros_item:
            erros.extend(f"{cadastro['item']}:{e}" for e in erros_item)
        elif valor_consumido is not None and valor_remanescente is not None:
            total_consumido += valor_consumido
            total_remanescente += valor_remanescente
            total_base += valor_base or 0.0

        linhas.append({
            "item": cadastro["item"],
            "remanescente_inicio": abertura,
            "ciclo_referencia": ciclo_referencia or None,
            "data_referencia": referencia,
            "alteracoes_liquidas_periodo": delta_periodo,
            "remanescente_atual": atual,
            "quantidade_consumida": consumida,
            "vu_atualizado": vu,
            "valor_consumido": valor_consumido,
            "valor_remanescente_atualizado": valor_remanescente,
            "valor_base_fisica_atualizada": valor_base,
            "check_fisico": check,
            "data_nascimento": nascimento,
            "consumo_mensuravel": mensuravel,
            "suprimido_integralmente": (
                disponivel is not None and abs(disponivel) <= tolerancia
            ),
            "consumo_itens_conferencia": registrado,
            "divergencia_consumo": divergencia,
            "completo": not erros_item,
            "valido": not erros_item,
            "erros": erros_item,
            "alertas": alertas_item,
        })

    mensuravel = bool(linhas) and all(
        bool(item.get("consumo_mensuravel")) for item in linhas
    )
    valido = completo and mensuravel and not erros and bool(linhas)
    return {
        "ciclo": str(ciclo or "").strip().upper(),
        "data_inicio": inicio,
        "data_fim": fim,
        "data_posicao": posicao,
        "itens": linhas,
        "completo": completo and all(i["completo"] for i in linhas),
        "consumo_mensuravel": mensuravel,
        "valido": valido,
        "erros": list(dict.fromkeys(erros)),
        "alertas": list(dict.fromkeys(alertas)),
        "total_valor_consumido": round(total_consumido, 2) if valido else None,
        "total_valor_remanescente": round(total_remanescente, 2) if valido else None,
        "total_base_fisica_atualizada": round(total_base, 2) if valido else None,
    }


def identificar_layout_ciclo_em_execucao(wb) -> dict[str, Any]:
    """Distingue ausência, agregado legado e layout 2 itemizado."""
    if ABA_CICLO_EM_EXECUCAO not in wb.sheetnames:
        return {"tipo": "ausente", "versao": None}
    ws = wb[ABA_CICLO_EM_EXECUCAO]
    # ``ws[coord]`` materializa uma celula vazia no openpyxl. Consultar o mapa
    # existente evita qualquer mutacao estrutural ao apenas inspecionar uma aba
    # agregada legada.
    marcador_cell = ws._cells.get((2, 8))
    rotulo_cell = ws._cells.get((1, 8))
    marcador = str(marcador_cell.value if marcador_cell else "").strip()
    rotulo = str(rotulo_cell.value if rotulo_cell else "").strip()
    if marcador == VERSAO_LAYOUT_ITEMIZADO and rotulo == MARCADOR_LAYOUT:
        return {"tipo": "itemizado", "versao": marcador}
    return {"tipo": "legado", "versao": None}


# Cronologia FIXA da execucao em formula — espelho de
# _motor_posicao_contratual.calendario_execucao_por_ciclo: ancora = inicio
# (dia 1) do ciclo mais antigo com DATA_INICIO real em parametros!C2:C6 e
# blocos contiguos de 12 meses. As janelas de reajuste (parametros!C:D) podem
# ter intervalo intencional e NAO enquadram a execucao.
_INDICE_ANCORA = '(MATCH(TRUE,INDEX(ISNUMBER(parametros!$C$2:$C$6),0),0)-1)'
_ANCORA_EXECUCAO = (
    f'DATE(YEAR(INDEX(parametros!$C$2:$C$6,{_INDICE_ANCORA}+1)),'
    f'MONTH(INDEX(parametros!$C$2:$C$6,{_INDICE_ANCORA}+1)),1)'
)


def formula_inicio_execucao(k: str) -> str:
    """Inicio do ciclo ``k`` (0..5, expressao Excel) na cronologia da execucao."""
    return f'EDATE({_ANCORA_EXECUCAO},12*(({k})-{_INDICE_ANCORA}))'


_REFERENCIAS_FISICAS = (
    ("C0", "F", 2, 0),
    ("C1", "J", 3, 1),
    ("C2", "N", 4, 2),
    ("C3", "R", 5, 3),
    ("C4", "V", 6, 4),
)
_CICLOS_REFERENCIA = '{"C0","C1","C2","C3","C4"}'


def _faixa_aditivos(adt: Mapping[str, Any], chave: str) -> str:
    """Faixa absoluta 2:200 da coluna ``chave`` de aditivos no layout ``adt``.

    Coleta 12.1: DELTA_QTD_CONTRATUAL em N e o indice da base economica em P
    (L e O ate a 12.0). A aba e criada sobre o proprio workbook, entao segue
    o layout de aditivos que ele traz (_layout_aditivos).
    """
    letra = adt[chave]
    return f"aditivos!${letra}$2:${letra}$200"


def _data_abertura_atual() -> str:
    """Data da fotografia, independente do calendário mensal F3:H3.

    O modelo com DATA_ABERTURA_FISICA_EXATA não inventa fotografia para
    ciclo futuro. F3 permanece fallback somente no layout legado sem I1.
    """
    ref = f'INDEX(parametros!$I$2:$I$6,MATCH($C$3,{_CICLOS_REFERENCIA},0))'
    return (
        f'IFERROR(IF(AND(ISNUMBER({ref}),{ref}>0),{ref},'
        'IF(parametros!$I$1="DATA_ABERTURA_FISICA_EXATA","",$F$3)),"")'
    )


def _abertura_ciclo_atual(
    linha: int, origem: int, adt: Mapping[str, Any] = COLUNAS_ADITIVOS_12_1,
) -> str:
    """Fotografia de abertura do ciclo em execucao — regra da Coleta 11.5.

    A regra de saldo e aditivos permanece, mas usa a data física exata
    (parametros!I) também no ciclo atual, não o início mensal F3.
    Aditivos até a fotografia entram aqui; os posteriores entram em I,
    uma única vez. Sem data declarada no modelo novo, recua à referência
    anterior ou mantém o consumo indisponível.
    """
    foto = _data_abertura_atual()
    escolha = "\"\""
    for ciclo, coluna, _linha, _indice in reversed(_REFERENCIAS_FISICAS):
        ref = f"posicao_contratual!${coluna}{origem}"
        escolha = f'IF($C$3="{ciclo}",{ref},{escolha})'
    delta = _faixa_aditivos(adt, "delta")
    delta_abertura = (
        f'ROUND(SUMIFS({delta},'
        f'aditivos!$A$2:$A$200,A{linha},'
        f'aditivos!$C$2:$C$200,$C$3,'
        f'aditivos!$B$2:$B$200,"<"&(INT({foto})+1)),{CASAS_QTD})'
    )
    return (
        f'IF(NOT(ISNUMBER({foto})),"",IF(AND(posicao_contratual!$Z{origem},'
        f'COUNTIFS(aditivos!$A$2:$A$200,itens_Remanesc!$A{origem},'
        f'aditivos!$B$2:$B$200,"<"&(INT({foto})+1),'
        f'{delta},">0")=0),0,'
        f'IF(ISNUMBER({escolha}),ROUND({escolha}+{delta_abertura},{CASAS_QTD}),'
        f'IF({delta_abertura}>0,{delta_abertura},""))))'
    )


def _formula_ciclo_referencia(
    linha: int, origem: int, adt: Mapping[str, Any] = COLUNAS_ADITIVOS_12_1,
) -> str:
    """Ciclo da ultima referencia fisica conhecida do item (coluna P).

    O ciclo em execucao prevalece sempre que a regra da 11.5 produz numero.
    So na falta dele recua-se a C(n-1)..C0, exigindo saldo numerico e data
    exata da fotografia (parametros!I) — nada e inventado.
    """
    numero_atual = f'(MATCH($C$3,{_CICLOS_REFERENCIA},0)-1)'
    anterior = '""'
    for ciclo, coluna, linha_param, indice in _REFERENCIAS_FISICAS:
        anterior = (
            f'IF(AND({numero_atual}>{indice},'
            f'ISNUMBER(posicao_contratual!${coluna}{origem}),'
            f'ISNUMBER(parametros!$I${linha_param})),"{ciclo}",{anterior})'
        )
    atual = _abertura_ciclo_atual(linha, origem, adt)
    return (
        f'=IF(A{linha}="","",IFERROR(IF(ISNUMBER({atual}),$C$3,'
        f'{anterior}),""))'
    )


def _formula_data_referencia(linha: int) -> str:
    """Data da fotografia de P; F3 é apenas fallback de layout legado."""
    return (
        f'=IF(OR(A{linha}="",P{linha}=""),"",IF(P{linha}=$C$3,{_data_abertura_atual()},'
        f'IFERROR(INDEX(parametros!$I$2:$I$6,'
        f'MATCH(P{linha},{_CICLOS_REFERENCIA},0)),"")))'
    )


def _formula_abertura(
    linha: int, origem: int, adt: Mapping[str, Any] = COLUNAS_ADITIVOS_12_1,
) -> str:
    """Saldo na ultima referencia conhecida (coluna B).

    Referencia anterior Ck segue a mesma convencao de QTD_REM_ABERTURA da
    posicao_contratual: QTD_REM_BASE_Ck + aditivos do proprio Ck com efeito ate
    a data da fotografia, uma unica vez.
    """
    saldo_anterior = (
        f'CHOOSE(MATCH(P{linha},{_CICLOS_REFERENCIA},0),'
        + ",".join(
            f"posicao_contratual!${coluna}{origem}"
            for _ciclo, coluna, _linha, _indice in _REFERENCIAS_FISICAS
        )
        + ")"
    )
    delta_anterior = (
        f'ROUND(SUMIFS({_faixa_aditivos(adt, "delta")},'
        f'aditivos!$A$2:$A$200,A{linha},'
        f'aditivos!$C$2:$C$200,P{linha},'
        f'aditivos!$B$2:$B$200,"<"&(INT(Q{linha})+1)),{CASAS_QTD})'
    )
    return (
        f'=IF(OR(A{linha}="",P{linha}=""),"",IF(P{linha}=$C$3,'
        f'{_abertura_ciclo_atual(linha, origem, adt)},'
        f'IFERROR(ROUND({saldo_anterior}+{delta_anterior},{CASAS_QTD}),"")))'
    )


def _formula_vu(
    linha: int, origem: int, adt: Mapping[str, Any] = COLUNAS_ADITIVOS_12_1,
) -> str:
    por_ciclo = {
        "C0": f"historico_VU!$C{origem}",
        "C1": f"historico_VU!$D{origem}",
        "C2": f"historico_VU!$E{origem}",
        "C3": f"historico_VU!$F{origem}",
        "C4": f"historico_VU!$G{origem}",
    }
    escolha = "\"\""
    for ciclo, ref in reversed(tuple(por_ciclo.items())):
        escolha = f'IF($C$3="{ciclo}",{ref},{escolha})'
    # Coleta 11.4: o ciclo em execucao pode ser posterior ao ultimo ciclo com
    # fator (ex.: so C1 apurado, corte em C4) e o historico_VU fica vazio.
    # Mesmo encadeamento do historico_VU com o ultimo fator conhecido de
    # parametros!F (o carregamento da MEMORIA DO FATOR APLICAVEL); nunca
    # reajusta antes do nascimento do item (posicao_contratual!Y).
    # Coleta 11.7: a base do fator e a base economica do VU (indice em
    # aditivos!P na 12.1; O ate a 12.0), nunca posterior ao nascimento; sem
    # ela, o proprio nascimento (como antes).
    n = '(MATCH($C$3,{"C0","C1","C2","C3","C4"},0)-1)'
    y = f'posicao_contratual!$Y{origem}'
    vu = f'itens_Remanesc!$C{origem}'
    indice_base = (
        f'INDEX({_faixa_aditivos(adt, "indice_base")},'
        f'MATCH(itens_Remanesc!$A{origem},aditivos!$A$2:$A$200,0))'
    )
    base = f'IFERROR(IF(ISNUMBER({indice_base}),MIN({indice_base},{y}),{y}),{y})'
    # Nxxx criado por mais de uma linha "novo item": base ambigua, VU vazio
    # (fail-closed) em vez de cair no nascimento.
    ambigua = (
        f'AND({y}>0,COUNTIFS(aditivos!$A$2:$A$200,itens_Remanesc!$A{origem},'
        f'aditivos!$D$2:$D$200,"*novo*")>1)'
    )

    def fator(k: str) -> str:
        return f'INDEX(parametros!$F$2:$F$6,MIN({k}+1,COUNT(parametros!$F$2:$F$6)))'

    carregado = (
        f'IFERROR(IF(OR(NOT(ISNUMBER({vu})),NOT(ISNUMBER({y})),{y}>{n},{ambigua}),"",'
        f'IF({base}={n},{vu},ROUND({vu}*{fator(n)}/{fator(base)},2))),"")'
    )
    return f'=IF(A{linha}="","",IF(ISNUMBER({escolha}),{escolha},{carregado}))'


def _formula_conferencia(linha: int, *, contar: bool) -> str:
    colunas = {"C0": "E", "C1": "G", "C2": "I", "C3": "K", "C4": "M"}
    escolha = "\"\""
    for ciclo, coluna in reversed(tuple(colunas.items())):
        if contar:
            expr = (
                f'COUNTIFS(itens_Consumidos!$A$2:$A$200,A{linha},'
                f'itens_Consumidos!${coluna}$2:${coluna}$200,"<>")'
            )
        else:
            expr = (
                f'SUMIFS(itens_Consumidos!${coluna}$2:${coluna}$200,'
                f'itens_Consumidos!$A$2:$A$200,A{linha})'
            )
        escolha = f'IF($C$3="{ciclo}",{expr},{escolha})'
    return f'=IF(A{linha}="","",{escolha})'


def _registrar_nome_layout(wb) -> None:
    if MARCADOR_LAYOUT in wb.defined_names:
        del wb.defined_names[MARCADOR_LAYOUT]
    wb.defined_names.add(DefinedName(
        MARCADOR_LAYOUT,
        attr_text=f"'{ABA_CICLO_EM_EXECUCAO}'!${CELULA_VERSAO[0]}${CELULA_VERSAO[1:]}",
    ))


def _criar_aba_itemizada(wb):
    adt = colunas_aditivos_do_workbook(wb)
    delta = _faixa_aditivos(adt, "delta")
    indice = (
        wb.sheetnames.index("posicao_referencia") + 1
        if "posicao_referencia" in wb.sheetnames
        else len(wb.sheetnames)
    )
    ws = wb.create_sheet(ABA_CICLO_EM_EXECUCAO, indice)
    # Dourado/amarelo: mesma cor das demais abas que exigem preenchimento.
    ws.sheet_properties.tabColor = COR_ABA_ENTRADA
    ws.sheet_view.showGridLines = False
    # Sem congelamento de paineis: navegacao livre pela planilha. As celulas
    # automaticas seguem protegidas (locked); somente D5 e C13:C211 sao editaveis.
    ws.freeze_panes = None
    ws.sheet_view.topLeftCell = "A1"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:G{ULTIMA_LINHA_ITEM}"
    ws.print_title_rows = f"1:{LINHA_CABECALHO}"

    # Coleta 12.2: mesma linguagem visual de aditivos/RESULTADOS (fundos claros,
    # fontes escuras, bordas leves). Amarelo claro = entrada do usuario; cinza
    # claro = calculo automatico; azul claro = identificacao/contexto/cabecalho;
    # verde claro = resultado/situacao validada.
    fonte = "Calibri"
    texto = "FF1F1F1F"
    texto_titulo = "FF1F4E79"
    texto_calculo = "FF404040"
    texto_entrada = "FF7F6000"
    texto_resultado = "FF375623"
    azul_claro = "FFDDEBF7"
    azul_suave = "FFF2F7FC"
    cinza_claro = "FFEDEDED"
    amarelo_claro = "FFFFF2CC"
    verde_claro = "FFE2EFDA"
    vermelho_claro = "FFFFC7CE"
    ambar = "FFBF9000"

    fina = Side(style="thin", color="FFBFBFBF")
    fina_dados = Side(style="thin", color="FFD9D9D9")
    fina_entrada = Side(style="thin", color=ambar)
    borda = Border(left=fina, right=fina, top=fina, bottom=fina)
    borda_dados = Border(left=fina_dados, right=fina_dados, top=fina_dados, bottom=fina_dados)
    borda_entrada = Border(
        left=fina_entrada, right=fina_entrada, top=fina_entrada, bottom=fina_entrada
    )

    def _contornar(faixa: str, lado: Side) -> None:
        # Celula mesclada: o Excel desenha a moldura pelas celulas da borda.
        linhas = ws[faixa] if ":" in faixa else ((ws[faixa],),)
        for linha_celulas in linhas:
            for celula in linha_celulas:
                celula.border = Border(
                    left=lado if celula.column == linha_celulas[0].column else None,
                    right=lado if celula.column == linha_celulas[-1].column else None,
                    top=lado if celula.row == linhas[0][0].row else None,
                    bottom=lado if celula.row == linhas[-1][0].row else None,
                )

    ws.merge_cells("A1:G1")
    ws["A1"] = "POSIÇÃO FÍSICA ATUAL DO REMANESCENTE NO CICLO EM EXECUÇÃO"
    ws["A1"].font = Font(name=fonte, size=14, bold=True, color=texto_titulo)
    ws["A1"].fill = PatternFill("solid", fgColor=azul_claro)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    _contornar("A1:G1", fina)
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A3:B3")
    ws["A3"] = "CICLO EM EXECUÇÃO (AUTO)"
    ws["C3"] = "=CONTROLE!$B$2"
    ws.merge_cells("D3:E3")
    ws["D3"] = "DATA DE INÍCIO DO CICLO (AUTO)"
    ws.merge_cells("F3:G3")
    # Coleta 11.4: inicio/fim do ciclo em execucao na CRONOLOGIA DA EXECUCAO
    # (mesma regra de CONTROLE!B2), nunca a janela de reajuste deslocada: a
    # data classificada em B2 cabe sempre em F3:H3.
    ciclo_c3 = '(MATCH($C$3,{"C0","C1","C2","C3","C4"},0)-1)'
    ws["F3"] = f'=IFERROR({formula_inicio_execucao(ciclo_c3)},"")'
    ws["H3"] = '=IF(ISNUMBER($F$3),EDATE($F$3,12)-1,"")'
    ws["H3"].number_format = FORMATO_DATA
    for coord in ("A3", "D3"):
        ws[coord].fill = PatternFill("solid", fgColor=azul_claro)
        ws[coord].font = Font(name=fonte, size=10, bold=True, color=texto)
        ws[coord].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for coord in ("C3", "F3"):
        ws[coord].fill = PatternFill("solid", fgColor=cinza_claro)
        ws[coord].font = Font(name=fonte, size=11, bold=True, color=texto_calculo)
        ws[coord].alignment = Alignment(horizontal="center", vertical="center")
    for faixa in ("A3:B3", "C3", "D3:E3", "F3:G3"):
        _contornar(faixa, fina)
    ws["F3"].number_format = FORMATO_DATA
    ws.row_dimensions[3].height = 28

    ws.merge_cells("A5:C5")
    ws["A5"] = "DATA DA POSIÇÃO FÍSICA (PREENCHER)"
    ws.merge_cells("D5:G5")
    ws["D5"] = None
    ws["A5"].fill = PatternFill("solid", fgColor=azul_claro)
    ws["A5"].font = Font(name=fonte, size=12, bold=True, color=texto)
    ws["D5"].fill = PatternFill("solid", fgColor=amarelo_claro)
    ws["D5"].font = Font(name=fonte, size=14, bold=True, color=texto_entrada)
    for coord in ("A5", "D5"):
        ws[coord].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    _contornar("A5:C5", fina)
    # Unica moldura media da aba: o campo de entrada principal.
    _contornar("D5:G5", Side(style="medium", color=ambar))
    ws["D5"].number_format = FORMATO_DATA
    ws["D5"].protection = Protection(locked=False)
    ws.row_dimensions[5].height = 34

    # Coleta 12.15: pergunta explicita sobre consumo no ciclo em execucao.
    ws.merge_cells("A6:C6")
    ws["A6"] = "HOUVE CONSUMO NO CICLO EM EXECUÇÃO ATÉ A DATA DA POSIÇÃO? (ESCOLHA NA LISTA ▼)"
    ws.merge_cells("D6:G6")
    ws["A6"].fill = PatternFill("solid", fgColor=azul_claro)
    ws["A6"].font = Font(name=fonte, size=11, bold=True, color=texto)
    ws["D6"].fill = PatternFill("solid", fgColor=amarelo_claro)
    ws["D6"].font = Font(name=fonte, size=12, bold=True, color=texto_entrada)
    for coord in ("A6", "D6"):
        ws[coord].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    _contornar("A6:C6", fina)
    _contornar("D6:G6", fina_entrada)
    ws["D6"].protection = Protection(locked=False)
    ws.row_dimensions[6].height = 30

    ws.merge_cells("A7:G7")
    ws["A7"] = "VALOR TOTAL ATUALIZADO REMANESCENTE NA DATA DA POSIÇÃO (AUTO)"
    ws.merge_cells("A8:G8")
    ws["A8"] = (
        '=IF($D$5="","Data da posicao fisica: [PREENCHER]",'
        '"Data da posicao fisica: "&RIGHT("0"&DAY($D$5),2)&"/"&'
        'RIGHT("0"&MONTH($D$5),2)&"/"&YEAR($D$5))'
    )
    ws.merge_cells("A9:G10")
    # Coleta 11.8: o total e a posicao remanescente medida na data, qualquer
    # que seja a ultima referencia fisica do item (P). A referencia so define o
    # consumo desde ela (F), que o VTA nao soma quando a referencia e anterior
    # ao ciclo (MEMORIA_RESULTADOS!T49/T50).
    ws["A9"] = (
        '=IF(OR($D$5="",COUNTIF($A$13:$A$211,"<>")=0,'
        'COUNTIF($K$13:$K$211,"ERRO:*")>0,'
        'COUNTIF($K$13:$K$211,"INCOMPLETO:*")>0),"",'
        'ROUND(SUM($G$13:$G$211),2))'
    )
    ws["A7"].fill = PatternFill("solid", fgColor=azul_claro)
    ws["A7"].font = Font(name=fonte, size=12, bold=True, color=texto_titulo)
    ws["A8"].fill = PatternFill("solid", fgColor=azul_suave)
    ws["A8"].font = Font(name=fonte, size=11, color=texto_titulo)
    # O total so aparece com a posicao completa e sem erro: resultado validado.
    ws["A9"].fill = PatternFill("solid", fgColor=verde_claro)
    ws["A9"].font = Font(name=fonte, size=20, bold=True, color=texto_resultado)
    for coord in ("A7", "A8", "A9"):
        ws[coord].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for faixa in ("A7:G7", "A8:G8", "A9:G10"):
        _contornar(faixa, fina)
    ws["A9"].number_format = FORMATO_MOEDA
    ws.row_dimensions[7].height = 28
    ws.row_dimensions[8].height = 23
    ws.row_dimensions[9].height = 26
    ws.row_dimensions[10].height = 26

    # Validacao temporal da fotografia contra a DATA DE CORTE DA APURACAO
    # (CONTROLE!B3). A data de corte nunca e alterada em silencio: a posicao
    # posterior ao corte apenas deixa de representar a apuracao encerrada.
    ws.merge_cells("A11:G11")
    ws[CELULA_VALIDACAO_TEMPORAL] = (
        '=IF($D$5="","",'
        'IF(NOT(ISNUMBER(CONTROLE!$B$3)),'
        '"DATA DE CORTE DA APURACAO NAO INFORMADA EM CONTROLE!B3.",'
        'IF($D$5>CONTROLE!$B$3,"POSICAO FISICA POSTERIOR A DATA DE CORTE.",'
        'IF($D$5=CONTROLE!$B$3,'
        '"POSICAO FISICA NA DATA DE CORTE - REFERENCIA VALIDADA.",'
        '"POSICAO FISICA ANTERIOR A DATA DE CORTE - REFERENCIA ESTIMADA."))))'
    )
    ws[CELULA_VALIDACAO_TEMPORAL].font = Font(
        name=fonte, size=10, bold=True, color=texto_calculo
    )
    ws[CELULA_VALIDACAO_TEMPORAL].fill = PatternFill("solid", fgColor=cinza_claro)
    ws[CELULA_VALIDACAO_TEMPORAL].alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )
    _contornar("A11:G11", fina)
    ws.row_dimensions[11].height = 22

    # Cabecalhos em azul claro; C (unica entrada itemizada) em amarelo claro.
    for coluna, rotulo in enumerate(COLUNAS_VISIVEIS, start=1):
        celula = ws.cell(LINHA_CABECALHO, coluna, rotulo)
        entrada = coluna == 3
        celula.fill = PatternFill("solid", fgColor=amarelo_claro if entrada else azul_claro)
        celula.font = Font(
            name=fonte, size=10, bold=True, color=texto_entrada if entrada else texto
        )
        celula.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celula.border = borda
    ws.row_dimensions[LINHA_CABECALHO].height = 58

    ws["H1"] = MARCADOR_LAYOUT
    ws["H2"] = VERSAO_LAYOUT_ITEMIZADO
    for idx, rotulo in enumerate(COLUNAS_TECNICAS, start=9):
        ws.cell(LINHA_CABECALHO, idx, rotulo)

    for linha in range(PRIMEIRA_LINHA_ITEM, ULTIMA_LINHA_ITEM + 1):
        origem = linha - PRIMEIRA_LINHA_ITEM + 2
        ws.cell(linha, 15).value = (
            f'=IF(itens_Remanesc!$A{origem}="","",'
            f'COUNTIFS(aditivos!$A$2:$A$200,itens_Remanesc!$A{origem},'
            f'aditivos!$B$2:$B$200,"<="&$D$5,'
            f'{delta},">0"))'
        )
        ws.cell(linha, 1).value = (
            f'=IF(itens_Remanesc!$A{origem}="","",'
            f'IF(NOT(posicao_contratual!$Z{origem}),itens_Remanesc!$A{origem},'
            f'IF(AND(ISNUMBER($D$5),$O{linha}>0),'
            f'itens_Remanesc!$A{origem},"")))'
        )
        ws.cell(linha, 2).value = _formula_abertura(linha, origem, adt)
        ws.cell(linha, 3).value = None  # vazio real; zero somente quando confirmado
        ws.cell(linha, 4).value = (
            f'=IF(OR(A{linha}="",$D$5="",C{linha}=""),"",'
            f'IF(OR(NOT(ISNUMBER(B{linha})),NOT(ISNUMBER(I{linha}))),"",ROUND(B{linha}+I{linha}-C{linha},{CASAS_QTD})))'
        )
        ws.cell(linha, 5).value = _formula_vu(linha, origem, adt)
        ws.cell(linha, 6).value = (
            f'=IF(OR(D{linha}="",E{linha}=""),"",ROUND(D{linha}*E{linha},2))'
        )
        ws.cell(linha, 7).value = (
            f'=IF(OR(C{linha}="",E{linha}=""),"",ROUND(C{linha}*E{linha},2))'
        )
        ws.cell(linha, 9).value = (
            f'=IF(OR(A{linha}="",$D$5="",NOT(ISNUMBER(Q{linha})),Q{linha}>$D$5),"",'
            f'ROUND(SUMIFS({delta},'
            f'aditivos!$A$2:$A$200,A{linha},'
            f'aditivos!$B$2:$B$200,">="&(INT(Q{linha})+1),'
            f'aditivos!$B$2:$B$200,"<="&$D$5),{CASAS_QTD}))'
        )
        ws.cell(linha, 10).value = (
            f'=IF(OR(A{linha}="",D{linha}="",C{linha}="",I{linha}=""),"",'
            f'ROUND(B{linha}+I{linha}-D{linha}-C{linha},{CASAS_QTD}))'
        )
        ws.cell(linha, 11).value = (
            f'=IF(A{linha}="","",IF(OR(NOT(ISNUMBER($D$5)),'
            f'NOT(ISNUMBER($F$3)),NOT(ISNUMBER($H$3)),$D$5<$F$3,$D$5>$H$3),'
            f'"ERRO: DATA FORA DO CICLO",IF(AND(ISNUMBER(Q{linha}),Q{linha}>$D$5),'
            f'"ERRO: REFERENCIA FISICA POSTERIOR A POSICAO",IF(COUNTIF($A$13:$A$211,A{linha})>1,'
            f'"ERRO: ITEM DUPLICADO",IF(C{linha}="",'
            f'"INCOMPLETO: QTD ATUAL",IF(OR(NOT(ISNUMBER(C{linha})),C{linha}<0),'
            f'"ERRO: QTD INVALIDA",IF(NOT(ISNUMBER(B{linha})),'
            f'"POSICAO ATUAL INFORMADA; CONSUMO NAO CALCULAVEL: SEM REFERENCIA",'
            f'IF(NOT(ISNUMBER(I{linha})),'
            f'"INCOMPLETO: ADITIVOS",IF(C{linha}>ROUND(B{linha}+I{linha},{CASAS_QTD}),'
            f'"ERRO: REMANESCENTE SUPERA DISPONIVEL",IF(D{linha}<0,'
            f'"ERRO: CONSUMO NEGATIVO",IF(AND({_SEM_CONSUMO},R{linha}=TRUE,ABS(D{linha})>{RESIDUO_QTD:.7f}),'
            f'"ERRO: DECLARADO SEM CONSUMO, MAS A QTD DIFERE DA REFERENCIA",'
            f'IF(NOT(ISNUMBER(E{linha})),'
            f'"INCOMPLETO: VU",IF(ABS(J{linha})>{RESIDUO_QTD:.7f},'
            f'"ERRO: CHECK FISICO","OK")))))))))))))'
        )
        ws.cell(linha, 12).value = _formula_conferencia(linha, contar=False)
        ws.cell(linha, 13).value = (
            f'=IF(OR(A{linha}="",D{linha}="",N{linha}=0),"",'
            f'ROUND(D{linha}-L{linha},{CASAS_QTD}))'
        )
        ws.cell(linha, 14).value = _formula_conferencia(linha, contar=True)
        ws.cell(linha, 16).value = _formula_ciclo_referencia(linha, origem, adt)
        ws.cell(linha, 17).value = _formula_data_referencia(linha)
        ws.cell(linha, 17).number_format = FORMATO_DATA
        ws.cell(linha, 3).value = formula_qtd_sem_consumo(linha)
        ws.cell(linha, 18).value = (
            f'=IF(A{linha}="","",AND(P{linha}<>"",P{linha}=$C$3))'
        )

        for coluna in range(1, 8):
            celula = ws.cell(linha, coluna)
            entrada = coluna == 3
            celula.font = Font(name=fonte, size=10, color=texto if entrada else texto_calculo)
            celula.alignment = Alignment(
                horizontal="left" if coluna == 1 else "right",
                vertical="center",
            )
            celula.border = borda_entrada if entrada else borda_dados
            celula.fill = PatternFill("solid", fgColor=amarelo_claro if entrada else cinza_claro)
            if entrada:
                celula.protection = Protection(locked=False)
            if coluna in (2, 3, 4):
                celula.number_format = FORMATO_QTD
            elif coluna in (5, 6, 7):
                celula.number_format = FORMATO_MOEDA
        ws.row_dimensions[linha].height = 20

    larguras = {"A": 20, "B": 26, "C": 26, "D": 26, "E": 20, "F": 22, "G": 28}
    for coluna, largura in larguras.items():
        ws.column_dimensions[coluna].width = largura
    for coluna in range(8, 19):
        ws.column_dimensions[get_column_letter(coluna)].hidden = True

    dv_data = DataValidation(
        type="custom",
        formula1='=AND(ISNUMBER($D$5),ISNUMBER($F$3),ISNUMBER($H$3),$D$5>=$F$3,$D$5<=$H$3)',
        allow_blank=True,
    )
    dv_data.errorTitle = "Data fora do ciclo"
    dv_data.error = "Informe uma data válida dentro do ciclo em execução."
    dv_data.promptTitle = "Data da posição física"
    # Coleta 12.9: orientacao textual (limite do Excel: 255 caracteres).
    dv_data.prompt = (
        "Informe a data a que correspondem as quantidades de cada item. "
        "Se representam a situação de 27/10/2026, use essa data, mesmo que a "
        "planilha seja enviada em novembro. Se as quantidades foram atualizadas "
        "depois, informe a data real dessa nova posição."
    )
    dv_data.showErrorMessage = True
    dv_data.showInputMessage = True
    ws.add_data_validation(dv_data)
    dv_data.add(ws[CELULA_DATA_POSICAO])

    dv_consumo = DataValidation(
        type="list", formula1=f'"{",".join(OPCOES_SEM_CONSUMO)}"', allow_blank=True,
    )
    dv_consumo.errorTitle = "Resposta inválida"
    dv_consumo.error = "Escolha Sim ou Não."
    dv_consumo.promptTitle = "Consumo no ciclo em execução"
    dv_consumo.prompt = (
        "Não: as quantidades da coluna C são preenchidas com o remanescente do "
        "início do ciclo mais as alterações de aditivos. Sim: digite a quantidade "
        "de cada item na coluna C. Itens com referência de ciclo anterior "
        "continuam exigindo digitação."
    )
    dv_consumo.showErrorMessage = True
    dv_consumo.showInputMessage = True
    ws.add_data_validation(dv_consumo)
    dv_consumo.add(ws[CELULA_SEM_CONSUMO])

    dv_qtd = DataValidation(
        type="custom",
        formula1=(
            '=OR(C13="",AND(A13<>"",ISNUMBER(C13),C13>=0,'
            'OR(NOT(ISNUMBER(B13)),'
            f'IFERROR(C13<=ROUND(B13+I13,{CASAS_QTD}),FALSE))))'
        ),
        allow_blank=True,
    )
    dv_qtd.errorTitle = "Quantidade incompatível"
    dv_qtd.error = (
        "Informe zero ou uma quantidade não negativa. Quando houver referência "
        "física, o valor não pode superar a referência acrescida das alterações."
    )
    dv_qtd.promptTitle = "Remanescente na data da posição"
    dv_qtd.prompt = (
        "Fonte única da posição física: esta quantidade alimenta automaticamente "
        "posicao_referencia. Vazio = não confirmado; zero = saldo confirmado em zero."
    )
    dv_qtd.showErrorMessage = True
    dv_qtd.showInputMessage = True
    ws.add_data_validation(dv_qtd)
    dv_qtd.add(f"C{PRIMEIRA_LINHA_ITEM}:C{ULTIMA_LINHA_ITEM}")

    ws.conditional_formatting.add(
        CELULA_DATA_POSICAO,
        FormulaRule(
            formula=['$D$5=""'],
            fill=PatternFill("solid", fgColor="FFFFE699"),
            font=Font(name=fonte, size=14, bold=True, color="FF9C0006"),
        ),
    )
    # Coleta 12.2: so a COR acompanha a mensagem ja calculada em A11.
    ws.conditional_formatting.add(
        "A11:G11",
        FormulaRule(
            formula=['$A$11="POSICAO FISICA NA DATA DE CORTE - REFERENCIA VALIDADA."'],
            # Em formatacao condicional o Excel pinta pelo bgColor.
            fill=PatternFill("solid", fgColor=verde_claro, bgColor=verde_claro),
            font=Font(color=texto_resultado),
        ),
    )
    ws.conditional_formatting.add(
        "A11:G11",
        FormulaRule(
            formula=[
                'OR($A$11="POSICAO FISICA POSTERIOR A DATA DE CORTE.",'
                '$A$11="DATA DE CORTE DA APURACAO NAO INFORMADA EM CONTROLE!B3.")'
            ],
            fill=PatternFill("solid", fgColor="FFFBE5E8", bgColor="FFFBE5E8"),
            font=Font(color="FF9B2C3F"),
        ),
    )
    ws.conditional_formatting.add(
        f"A{PRIMEIRA_LINHA_ITEM}:G{ULTIMA_LINHA_ITEM}",
        FormulaRule(
            formula=[
                f'AND($A{PRIMEIRA_LINHA_ITEM}<>"",ISNUMBER($B{PRIMEIRA_LINHA_ITEM}),'
                f'ISNUMBER($I{PRIMEIRA_LINHA_ITEM}),ROUND($B{PRIMEIRA_LINHA_ITEM}+'
                f'$I{PRIMEIRA_LINHA_ITEM},{CASAS_QTD})=0)'
            ],
            fill=PatternFill("solid", fgColor="FFD9D9D9"),
            font=Font(name=fonte, size=10, color="FF7F7F7F"),
        ),
    )
    ws.conditional_formatting.add(
        f"C{PRIMEIRA_LINHA_ITEM}:C{ULTIMA_LINHA_ITEM}",
        FormulaRule(
            formula=[
                f'AND($A{PRIMEIRA_LINHA_ITEM}<>"",$C{PRIMEIRA_LINHA_ITEM}<>"",'
                f'OR(NOT(ISNUMBER($C{PRIMEIRA_LINHA_ITEM})),'
                f'$C{PRIMEIRA_LINHA_ITEM}<0,'
                f'AND(ISNUMBER($B{PRIMEIRA_LINHA_ITEM}),'
                f'$C{PRIMEIRA_LINHA_ITEM}>ROUND($B{PRIMEIRA_LINHA_ITEM}+$I{PRIMEIRA_LINHA_ITEM},{CASAS_QTD}))))'
            ],
            fill=PatternFill("solid", fgColor=vermelho_claro),
        ),
    )
    # Coleta 11.8: fonte verde dos itens Nxxx, como em itens_Remanesc. Ultima
    # regra (menor prioridade) e fora de J:K (CHECK/STATUS): alertas prevalecem.
    from _coleta_oficial import _COR_FONTE_NOVOS_ITENS, formula_destaque_novo_item

    ws.conditional_formatting.add(
        f"A{PRIMEIRA_LINHA_ITEM}:I{ULTIMA_LINHA_ITEM}",
        FormulaRule(
            formula=[formula_destaque_novo_item(PRIMEIRA_LINHA_ITEM)],
            font=Font(color="FF" + _COR_FONTE_NOVOS_ITENS),
        ),
    )

    # Protecao com celulas manuais editaveis. ATENCAO: em OOXML os atributos
    # selectLockedCells/selectUnlockedCells sao flags de DESABILITAR selecao.
    # O valor True em selectUnlockedCells impedia SELECIONAR (e portanto editar)
    # exatamente as celulas de entrada (D5 e C13:C211), embora estivessem
    # unlocked. Correcao: selectUnlockedCells=False -> os campos manuais ficam
    # selecionaveis e editaveis; as formulas seguem protegidas por locked=True.
    ws.protection.sheet = True
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = False
    _registrar_nome_layout(wb)
    return ws


def garantir_aba_ciclo_em_execucao(wb, *, limpar_entradas: bool = False) -> dict[str, Any]:
    """Cria a aba itemizada sem substituir uma aba agregada legada homônima."""
    layout = identificar_layout_ciclo_em_execucao(wb)
    if layout["tipo"] == "legado":
        return {"criada": False, "legado_preservado": True, **layout}
    if layout["tipo"] == "ausente":
        ws = _criar_aba_itemizada(wb)
        criada = True
    else:
        ws = wb[ABA_CICLO_EM_EXECUCAO]
        _registrar_nome_layout(wb)
        criada = False
    if limpar_entradas:
        ws[CELULA_DATA_POSICAO] = None
        ws[CELULA_DATA_POSICAO].protection = Protection(locked=False)
        sem_consumo_disponivel = ws[CELULA_SEM_CONSUMO].protection.locked is False
        if sem_consumo_disponivel:
            ws[CELULA_SEM_CONSUMO] = None
        for linha in range(PRIMEIRA_LINHA_ITEM, ULTIMA_LINHA_ITEM + 1):
            # Coleta 12.15: limpar devolve a formula da declaracao "Nao" (vazia
            # enquanto D6 estiver vazio); abas anteriores voltam a ficar vazias.
            ws.cell(linha, 3).value = (
                formula_qtd_sem_consumo(linha) if sem_consumo_disponivel else None
            )
            ws.cell(linha, 3).protection = Protection(locked=False)
    return {
        "criada": criada,
        "legado_preservado": False,
        "tipo": "itemizado",
        "versao": VERSAO_LAYOUT_ITEMIZADO,
    }


def _calendario_execucao(wb) -> dict[str, dict[str, date]]:
    """Cronologia fixa da execucao a partir das janelas gravadas em parametros."""
    if "parametros" not in wb.sheetnames:
        return {}
    from _motor_posicao_contratual import calendario_execucao_por_ciclo

    ws = wb["parametros"]
    return calendario_execucao_por_ciclo([
        {
            "ciclo": str(ws.cell(linha, 2).value or "").strip().upper(),
            "data_inicio": _data(ws.cell(linha, 3).value),
            "data_fim": _data(ws.cell(linha, 4).value),
        }
        for linha in range(2, 7)
    ])


def ciclo_em_execucao_por_data_corte(wb) -> str:
    """Espelho Python da formula de CONTROLE!B2 (Coleta 11.4).

    Ciclo em execucao = ciclo da CRONOLOGIA FIXA DA EXECUCAO
    (calendario_execucao_por_ciclo) que contem a data de corte (CONTROLE!B3).
    As janelas de reajuste nao enquadram a execucao. Usado quando o arquivo
    nao tem o cache da formula. Sem data ou fora de C0..C4: "".
    """
    if "CONTROLE" not in wb.sheetnames:
        return ""
    corte = _data(wb["CONTROLE"]["B3"].value)
    if corte is None:
        return ""
    for nome, janela in _calendario_execucao(wb).items():
        if janela["data_inicio"] <= corte <= janela["data_fim"]:
            return nome
    return ""


def _periodo_por_ciclo(wb, ciclo: str) -> tuple[date | None, date | None]:
    """Inicio/fim do ciclo na cronologia da execucao (espelho de F3/H3)."""
    janela = _calendario_execucao(wb).get(ciclo)
    if not janela:
        return None, None
    return janela["data_inicio"], janela["data_fim"]


def validar_posicao_ciclo_lida(
    *,
    ciclo: str,
    data_inicio: Any,
    data_fim: Any,
    data_posicao: Any,
    itens: list[dict[str, Any]],
    tolerancia: float = TOLERANCIA,
    sem_consumo: bool = False,
    nascimentos_pc: frozenset[int] = frozenset(),
) -> dict[str, Any]:
    """Validação Python independente dos resultados materializados pelo Excel."""
    inicio, fim, posicao = _data(data_inicio), _data(data_fim), _data(data_posicao)
    erros: list[str] = []
    alertas: list[str] = []
    if posicao is None:
        erros.append("DATA_DA_POSICAO_INVALIDA")
    elif inicio is None or fim is None or not (inicio <= posicao <= fim):
        erros.append("DATA_DA_POSICAO_FORA_DO_CICLO")

    chaves: set[str] = set()
    total_consumido = 0.0
    total_remanescente = 0.0
    total_base = 0.0
    completo = bool(itens)
    consumo_mensuravel = bool(itens)
    referencias_no_ciclo_atual = bool(itens)
    for registro in itens:
        ident = _item(registro.get("item"))
        chave = _chave_item(ident)
        if chave in chaves:
            erros.append(f"{ident}:ITEM_DUPLICADO")
        chaves.add(chave)
        abertura = _numero(registro.get("remanescente_inicio"))
        delta = _numero(registro.get("alteracoes_liquidas_periodo"))
        ciclo_referencia = str(
            registro.get("ciclo_referencia") or ciclo or ""
        ).strip().upper()
        data_referencia = _data(registro.get("data_referencia"))
        atual_fornecido = registro.get("remanescente_atual") not in (None, "")
        atual = _numero(registro.get("remanescente_atual"))
        consumida = _numero(registro.get("quantidade_consumida"))
        vu = _numero(registro.get("vu_atualizado"))
        check = _numero(registro.get("check_fisico"))
        erros_item: list[str] = []
        status_xls = str(registro.get("status_xls") or "").strip()
        status_xls_normalizado = status_xls.upper()
        if status_xls_normalizado.startswith("INCOMPLETO:"):
            completo = False
            erros_item.append(f"STATUS_XLS_{status_xls_normalizado}")
        elif status_xls_normalizado.startswith("ERRO:"):
            erros_item.append(f"STATUS_XLS_{status_xls_normalizado}")
        if data_referencia is not None and posicao is not None and data_referencia > posicao:
            erros_item.append("REFERENCIA_FISICA_POSTERIOR_A_POSICAO")
        referencia_conhecida = abertura is not None and (
            data_referencia is not None or "data_referencia" not in registro
        )
        if not referencia_conhecida:
            consumo_mensuravel = False
            alertas.append(
                f"{ident}: posição atual informada; consumo não calculável "
                "por ausência de referência física anterior."
            )
        # O item comprovadamente inexistente na abertura não carrega
        # consumo de ciclos anteriores. Preservar P/Q e as demais validações.
        elif ciclo_referencia != ciclo and registro.get("origem_linha") not in nascimentos_pc:
            referencias_no_ciclo_atual = False
            alertas.append(
                f"{ident}: referência física {ciclo_referencia or 'anterior'} "
                "usada somente no diagnóstico; cálculo oficial preservado."
            )
        if referencia_conhecida and delta is None:
            erros_item.append("ALTERACOES_DO_PERIODO_INDISPONIVEIS")
        if not atual_fornecido:
            completo = False
            erros_item.append("REMANESCENTE_ATUAL_NAO_INFORMADO")
        elif atual is None or atual < 0:
            erros_item.append("REMANESCENTE_ATUAL_INVALIDO")
        if vu is None or vu < 0:
            erros_item.append("VU_ATUALIZADO_INVALIDO")
        if referencia_conhecida and delta is not None and atual is not None:
            disponivel = round(abertura + delta, CASAS_QTD)
            esperado = round(disponivel - atual, CASAS_QTD)
            if sem_consumo and ciclo_referencia == ciclo and abs(esperado) > tolerancia:
                erros_item.append("DECLARADO_SEM_CONSUMO_MAS_QTD_DIVERGE")
            if _saldo_supera_disponivel(atual, disponivel, tolerancia):
                erros_item.append("REMANESCENTE_ATUAL_SUPERA_DISPONIVEL")
            if consumida is None or abs(consumida - esperado) > tolerancia:
                erros_item.append("CONSUMO_DIVERGENTE_DO_BALANCO")
            if esperado < -tolerancia:
                erros_item.append("CONSUMO_NEGATIVO")
            if check is None or abs(check) > tolerancia:
                erros_item.append("CHECK_FISICO_DIVERGENTE")
            if vu is not None and not erros_item:
                valor_consumido = _valor_da_quantidade(esperado, vu)
                valor_remanescente = _valor_da_quantidade(atual, vu)
                valor_base = _valor_da_quantidade(disponivel, vu)
                if abs(valor_consumido + valor_remanescente - valor_base) > TOLERANCIA_CENTAVO:
                    erros_item.append("RECONCILIACAO_MONETARIA_DIVERGENTE")
                else:
                    total_consumido += valor_consumido
                    total_remanescente += valor_remanescente
                    total_base += valor_base
        erros.extend(f"{ident}:{e}" for e in erros_item)

    elegivel_calculo_oficial = consumo_mensuravel and referencias_no_ciclo_atual
    valido = completo and bool(itens) and not erros and elegivel_calculo_oficial
    return {
        "ciclo": ciclo,
        "data_inicio": inicio,
        "data_fim": fim,
        "data_posicao": posicao,
        "completo": completo and not any("NAO_INFORMADO" in e for e in erros),
        "consumo_mensuravel": consumo_mensuravel,
        "elegivel_calculo_oficial": elegivel_calculo_oficial,
        "valido": valido,
        "erros": list(dict.fromkeys(erros)),
        "alertas": alertas,
        "total_valor_consumido": round(total_consumido, 2) if valido else None,
        "total_valor_remanescente": round(total_remanescente, 2) if valido else None,
        "total_base_fisica_atualizada": round(total_base, 2) if valido else None,
    }


def reconciliar_com_itens_consumidos(
    posicao: Mapping[str, Any],
    itens_consumidos: Mapping[str, Any] | None,
    *,
    tolerancia: float = TOLERANCIA,
) -> list[dict[str, Any]]:
    """Compara consumos sem substituir a fotografia declarada pelo fiscal."""
    ciclo = str(posicao.get("ciclo") or "").strip().upper()
    registrados: dict[str, float] = {}
    for registro in (itens_consumidos or {}).get("itens") or []:
        quantidade = _numero(((registro.get("consumos") or {}).get(ciclo) or {}).get("qtd"))
        if quantidade is not None:
            registrados[_chave_item(registro.get("item"))] = quantidade
    divergencias: list[dict[str, Any]] = []
    for registro in posicao.get("itens") or []:
        chave = _chave_item(registro.get("item"))
        calculado = _numero(registro.get("quantidade_consumida"))
        if chave not in registrados or calculado is None:
            continue
        divergencia = round(calculado - registrados[chave], CASAS_QTD)
        if abs(divergencia) > tolerancia:
            divergencias.append({
                "item": registro.get("item"),
                "ciclo": ciclo,
                "consumo_balanco": calculado,
                "consumo_itens_consumidos": registrados[chave],
                "divergencia": divergencia,
                "natureza": "DIAGNOSTICO_NAO_SUBSTITUTIVO",
            })
    return divergencias


def ler_ciclo_em_execucao(
    wb,
    *,
    itens_consumidos: Mapping[str, Any] | None = None,
    nascimentos_pc: frozenset[int] = frozenset(),
) -> dict[str, Any]:
    """Lê o layout itemizado atual e a nomenclatura anterior compatível.

    Aba ausente, aba vazia e agregado legado não interferem nos cálculos atuais.
    """
    layout = identificar_layout_ciclo_em_execucao(wb)
    resultado: dict[str, Any] = {
        "disponivel": layout["tipo"] == "itemizado",
        "utilizado": False,
        "layout_tipo": layout["tipo"],
        "layout_version": layout.get("versao"),
        "legado_ignorado": layout["tipo"] == "legado",
        "itens": [],
        "diagnosticos": [],
        "alertas": [],
        "erros": [],
        "completo": False,
        "valido": False,
    }
    if layout["tipo"] != "itemizado":
        return resultado

    ws = wb[ABA_CICLO_EM_EXECUCAO]
    encontrados = tuple(ws.cell(LINHA_CABECALHO, c).value for c in range(1, 8))
    layout_ultima_referencia = encontrados == COLUNAS_VISIVEIS
    if encontrados not in (COLUNAS_VISIVEIS, COLUNAS_VISIVEIS_LAYOUT_2):
        resultado["erros"].append("CABECALHOS_DO_LAYOUT_ITEMIZADO_INVALIDOS")
        return resultado

    ciclo = str(ws[CELULA_CICLO].value or "").strip().upper()
    if not re.fullmatch(r"C[0-4]", ciclo) and "CONTROLE" in wb.sheetnames:
        ciclo = str(wb["CONTROLE"]["B2"].value or "").strip().upper()
    if not re.fullmatch(r"C[0-4]", ciclo):
        ciclo = ciclo_em_execucao_por_data_corte(wb)
    inicio = _data(ws[CELULA_INICIO_CICLO].value)
    fim = _data(ws[CELULA_FIM_CICLO_TECNICA].value)
    if inicio is None or fim is None:
        inicio_fallback, fim_fallback = _periodo_por_ciclo(wb, ciclo)
        inicio = inicio or inicio_fallback
        fim = fim or fim_fallback
    data_posicao = _data(ws[CELULA_DATA_POSICAO].value)

    itens_lidos: list[dict[str, Any]] = []
    entrada_quantitativa_presente = False
    for linha in range(PRIMEIRA_LINHA_ITEM, ULTIMA_LINHA_ITEM + 1):
        item_bruto = ws.cell(linha, 1).value
        # O leitor publico normalmente recebe data_only=True. Este guard torna
        # a funcao segura tambem em inspecoes estruturais data_only=False: uma
        # formula ainda sem cache nao e um identificador de item.
        ident = "" if isinstance(item_bruto, str) and item_bruto.startswith("=") else _item(item_bruto)
        atual_bruto = ws.cell(linha, 3).value
        # Coleta 12.15: C pode trazer a formula da declaracao "Nao". Sem cache
        # (inspecao data_only=False) ela nao e quantidade informada.
        if isinstance(atual_bruto, str) and atual_bruto.startswith("="):
            atual_bruto = None
        if atual_bruto not in (None, ""):
            entrada_quantitativa_presente = True
        if not ident and atual_bruto not in (None, "") and "itens_Remanesc" in wb.sheetnames:
            origem = linha - PRIMEIRA_LINHA_ITEM + 2
            ident = _item(wb["itens_Remanesc"].cell(origem, 1).value)
        if not ident:
            continue
        abertura_bruta = ws.cell(linha, 2).value
        ciclo_referencia = (
            ws.cell(linha, 16).value if layout_ultima_referencia else ciclo
        )
        data_referencia = (
            ws.cell(linha, 17).value if layout_ultima_referencia else inicio
        )
        if isinstance(ciclo_referencia, str) and ciclo_referencia.startswith("="):
            ciclo_referencia = None
        if isinstance(data_referencia, str) and data_referencia.startswith("="):
            data_referencia = None
        # Compatibilidade com inspeções/manipulações sem recálculo do Excel:
        # se B foi materializada mas as novas colunas técnicas ainda não têm
        # cache, a semântica anterior era referência no próprio ciclo.
        status_xls = ws.cell(linha, 11).value
        if abertura_bruta not in (None, ""):
            ciclo_referencia = ciclo_referencia or ciclo
            par = wb["parametros"] if "parametros" in wb.sheetnames else None
            usa_foto_exata = (layout_ultima_referencia and par is not None
                              and par["I1"].value == "DATA_ABERTURA_FISICA_EXATA")
            if usa_foto_exata:
                cr = str(ciclo_referencia or "").strip().upper()
                declarada = (_data(par.cell(int(cr[1]) + 2, 9).value)
                             if re.fullmatch(r"C[0-4]", cr) else None)
                # Não substituir a data em cache: o saldo e os deltas podem
                # ter sido apurados em outro intervalo. Exigir novo recálculo.
                if declarada is None or _data(data_referencia) != declarada:
                    status_xls = "ERRO: REFERENCIA FISICA DIVERGENTE DE PARAMETROS"
            else:
                data_referencia = data_referencia or inicio
        itens_lidos.append({
            "origem_linha": linha,
            "item": ident,
            "remanescente_inicio": abertura_bruta,
            "ciclo_referencia": ciclo_referencia,
            "data_referencia": data_referencia,
            "referencia_no_ciclo_atual": (
                ws.cell(linha, 18).value if layout_ultima_referencia else True
            ),
            "remanescente_atual": atual_bruto,
            "quantidade_consumida": ws.cell(linha, 4).value,
            "vu_atualizado": ws.cell(linha, 5).value,
            "valor_consumido": ws.cell(linha, 6).value,
            "valor_remanescente_atualizado": ws.cell(linha, 7).value,
            "alteracoes_liquidas_periodo": ws.cell(linha, 9).value,
            "check_fisico": ws.cell(linha, 10).value,
            "status_xls": status_xls,
            "consumo_itens_conferencia_xls": ws.cell(linha, 12).value,
            "divergencia_consumo_xls": ws.cell(linha, 13).value,
            "qtd_eventos_positivos_ate_data": ws.cell(linha, 15).value,
        })

    utilizado = data_posicao is not None or entrada_quantitativa_presente
    resultado.update({
        "utilizado": utilizado,
        "ciclo": ciclo,
        "data_inicio": inicio,
        "data_fim": fim,
        "data_posicao": data_posicao,
        "itens": itens_lidos,
        "total_xls": ws[CELULA_TOTAL].value,
    })
    if not utilizado:
        return resultado

    # Coletas anteriores à 12.24 trazem quantidades em cache com duas casas.
    tolerancia = tolerancia_quantidade(wb)
    validacao = validar_posicao_ciclo_lida(
        ciclo=ciclo,
        data_inicio=inicio,
        data_fim=fim,
        data_posicao=data_posicao,
        itens=itens_lidos,
        nascimentos_pc=nascimentos_pc,
        sem_consumo=ws[CELULA_SEM_CONSUMO].value in ("Não", "Nao"),
        tolerancia=tolerancia,
    )
    resultado.update({
        "completo": validacao["completo"],
        "valido": validacao["valido"],
        "erros": validacao["erros"],
        "alertas": validacao["alertas"],
        "total_valor_consumido": validacao["total_valor_consumido"],
        "total_valor_remanescente": validacao["total_valor_remanescente"],
        "total_base_fisica_atualizada": validacao["total_base_fisica_atualizada"],
    })
    divergencias = reconciliar_com_itens_consumidos(
        resultado, itens_consumidos, tolerancia=tolerancia)
    resultado["diagnosticos"] = divergencias
    for divergencia in divergencias:
        resultado["alertas"].append(
            f"CICLO_EM_EXECUCAO: item {divergencia['item']} diverge de "
            "itens_Consumidos; a declaração atual foi preservada."
        )
    return resultado
