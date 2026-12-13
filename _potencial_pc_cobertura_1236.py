"""Cobertura econômica do retroativo potencial de PCs — Cl8us 12.36 / Coleta 12.17.

REGRA PRIMÁRIA (docs/REGRAS_PRIMARIAS_CL8US.md, RP-1): o retroativo potencial
dos Pedidos de Compra é SEMPRE apurado, demonstrado e destacado, e integra o
VTA por critério prudencial — uma única vez. Esta camada não elimina a
parcela: elimina a dupla contagem.

Causa raiz corrigida
--------------------
A regra PC-VTA-POT-TOTAL-1 somava ao VTA (``MEMORIA_RESULTADOS!T39``) o
potencial positivo de TODOS os PCs até o corte, inclusive os do ciclo
vigente. Só que o ciclo vigente nunca é valorizado pelos PCs: ele entra pela
abertura (``T23 = ΣY``), pela posição física (``T50 = ΣCICLO_EM_EXECUCAO!F``),
pela E3 (``ΣBJ``/``ΣBK``) ou pela fonte temporal comum (``AY201``/``AL11``),
sempre ao VU ATUALIZADO. O consumo de um PC não pago do ciclo vigente já está,
portanto, no valor atualizado (base + reajuste); somar o potencial dele de
novo conta o reajuste duas vezes. Ex.: PC-011 (R$ 700,00 x 1,32): R$ 924,00 já
na execução física + R$ 224,00 de potencial = R$ 1.148,00.

Regra corrigida (por PC elegível: dentro do corte, no cálculo, ciclo
identificado, potencial ``itens_PC!J`` positivo)
--------------------------------------------------------------------------
* PC de ciclo ANTERIOR ao vigente: a execução (``T21``/``T22``) leva só a
  base + o reconhecido (``itens_PC!O+Q``) — o potencial NÃO está em parcela
  nenhuma e é incorporado (parcela adicional).
* PC do ciclo VIGENTE com data a partir da abertura física de referência
  (``parametros!I`` do ciclo): o consumo está na valorização atualizada do
  ciclo — o potencial fica "já contemplado" e não é somado de novo.
* Exceção do ramo homologado "posição atual sem fotografia" (``T26 > 0``,
  ``T49 = 1``): ali ``T50`` soma os PCs do ciclo vigente até a data da posição
  pelo valor ORIGINAL + reconhecido; o potencial desses PCs não está em
  parcela nenhuma e é incorporado. Só os PCs posteriores à posição (dentro do
  saldo atualizado) ficam contemplados.
* PC do ciclo vigente com data anterior à abertura de referência: o consumo
  dele é anterior à fotografia, logo NÃO está na abertura/posição valorizada
  nem nos ciclos anteriores. A base + o reconhecido entram na execução
  (``BP8``, somado em ``T25``/``T40``/``RESULTADOS_DETALHE!B83``) e o potencial
  é incorporado como parcela adicional — cada parcela uma única vez. Antes da
  12.36 a base desses PCs ficava fora do VTA (defeito corrigido); ``BP6``
  continua contando os que têm potencial, para demonstração.

Potencial negativo: inalterado. Nunca reduz o VTA nem compensa positivo;
``T47`` continua sendo apurado líquido − soma das parcelas POSITIVAS.

Área reservada ``MEMORIA_RESULTADOS!BP`` (oculta):
    BP1 marcador · BP2 potencial POSITIVO apurado (todos os ciclos, = ΣT42:T46)
    BP3 1 = ciclo vigente valorizado pelos PCs até a posição (ramo sem foto)
    BP4 potencial positivo JÁ CONTEMPLADO na execução/saldo atualizados
    BP5 parcela ADICIONAL incorporada ao VTA (= BP2 − BP4; ``T39`` passa a lê-la)
    BP6 PCs do ciclo vigente com potencial anteriores à abertura · BP7 data da
        abertura física de referência (0 = n/d) · BP8 base + reconhecido dos PCs
        do ciclo vigente anteriores à abertura (execução fora da valorização)

Prova dupla: o Python reproduz a cobertura a partir das entradas
(``_motor_composicao_vta``) e compara com ``BP4``; divergência fecha a
composição (VTA não emitido).
"""
from __future__ import annotations

from datetime import date, datetime
from typing import Any

MARCADOR = "POTENCIAL_PC_COBERTURA_1236"
COLUNA = "BP"
TOL = 0.0100001

_FOTO = "INDEX(parametros!$I$2:$I$6,MATCH(CONTROLE!$B$2,parametros!$B$2:$B$6,0))"
_D5 = "CICLO_EM_EXECUCAO!$D$5"
_PC_VIGENTE = ('itens_PC!$J$2:$J$5001,itens_PC!$C$2:$C$5001,"C"&$T$20,'
               'itens_PC!$J$2:$J$5001,">0",itens_PC!$B$2:$B$5001,"<="&$T$31')

_PC_ANTES_FOTO = ('itens_PC!$C$2:$C$5001,"C"&$T$20,itens_PC!$B$2:$B$5001,"<"&$BP$7,'
                  'itens_PC!$B$2:$B$5001,"<="&$T$31')

T39_ANTIGO = "=ROUND(SUM($T$42:$T$46),2)"
T47_ANTIGO = "=ROUND($T$41-$T$39,2)"


def formulas_memoria() -> dict[str, str]:
    return {
        "BP1": MARCADOR,
        "BP2": "=ROUND(SUM($T$42:$T$46),2)",
        # Mesmo seletor de T50: E3, fonte temporal e posição com abertura
        # completa valorizam o ciclo; o ramo restante (T49 = 1) soma PCs.
        "BP3": ('=IFERROR(IF(AND($B$4="PCs",$T$49=1,NOT($BI$2=TRUE),NOT(CONTROLE!$G$29="Sim"),'
                'NOT(AND(ISNUMBER($T$26),$T$26=0))),1,0),0)'),
        "BP4": (f'=IF(OR($T$20="",$B$4<>"PCs"),0,IF(AND($BP$3=1,NOT(ISNUMBER({_D5}))),0,'
                f'IFERROR(ROUND(SUMIFS({_PC_VIGENTE},itens_PC!$B$2:$B$5001,'
                f'IF($BP$3=1,">"&{_D5},">="&$BP$7)),2),0)))'),
        "BP5": "=ROUND($BP$2-$BP$4,2)",
        "BP6": ('=IF(OR($T$20="",$B$4<>"PCs",$BP$3=1,N($BP$7)=0),0,'
                'COUNTIFS(itens_PC!$C$2:$C$5001,"C"&$T$20,itens_PC!$J$2:$J$5001,">0",'
                'itens_PC!$B$2:$B$5001,"<"&$BP$7,itens_PC!$B$2:$B$5001,"<="&$T$31))'),
        "BP7": (f'=IFERROR(IF(parametros!$I$1="DATA_ABERTURA_FISICA_EXATA",'
                f'IF(ISNUMBER({_FOTO}),{_FOTO},0),0),0)'),
        # Sem IFERROR: erro em itens_PC fecha o VTA (como T21/T22), nunca vira zero.
        "BP8": (f'=IF(OR($T$20="",$B$4<>"PCs",$BP$3=1,N($BP$7)=0),0,ROUND('
                f'SUMIFS(itens_PC!$D$2:$D$5001,{_PC_ANTES_FOTO})+SUMIFS(itens_PC!$H$2:$H$5001,{_PC_ANTES_FOTO}),2))'),
    }


# ------------------------------------------------------------- apresentação
_M = "MEMORIA_RESULTADOS!"
_BP2, _BP4, _T39, _T47 = (f"N({_M}$BP$2)", f"N({_M}$BP$4)", f"N({_M}$T$39)", f"N({_M}$T$47)")


def _moeda(expr: str) -> str:
    return f'TEXT({expr},"#.##0,00")'


_TEXTO_CONTEMPLADO = (
    f'"Potencial positivo apurado R$ "&{_moeda(_BP2)}&": R$ "&{_moeda(_BP4)}&'
    '" já contemplado na execução/saldo atualizados do ciclo vigente (não somado de novo); R$ "&'
    f'{_moeda(_T39)}&" incorporado como parcela adicional. Sujeito à confirmação da área '
    'gestora; não é valor reconhecido nem autorizado para pagamento."'
)

_DET_CONTEMPLADO = f'AND({_M}$B$4="PCs",{_BP4}>0)'
_SEM_PENDENCIA = f'{_M}$BF$8<>"INCREMENTAL",N({_M}$AL$2)=0'

# Envoltórios externos (padrão das travas 12.33): =IF(condição, novo, fórmula
# homologada). Só atuam quando há potencial JÁ CONTEMPLADO; em qualquer outro
# caso a fórmula homologada responde intacta.
ENVOLTORIOS = {
    # Card "RETROATIVO POTENCIAL": mostra o positivo APURADO (adicional + já
    # contemplado = BP2) — o potencial nunca some do card por não gerar parcela
    # nova. Só espelha a memória: RESULTADOS não calcula (contrato homologado).
    ("RESULTADOS", "D9"): (
        f'AND(METODO_RETROATIVO="PCs",NOT(N({_M}$AL$2)>0),ISNUMBER(RETROATIVO_POTENCIAL_VTA),{_BP4}>0)',
        f'{_M}$BP$2'),
    ("RESULTADOS", "B10"): (
        f'AND(METODO_RETROATIVO="PCs",N(RETROATIVO_POTENCIAL_VTA)=0,{_BP4}>0)',
        '"O retroativo POTENCIAL (card âmbar) já está contemplado na execução atualizada do ciclo '
        'vigente; não é somado de novo."'),
    ("RESULTADOS", "D10"): (
        f'AND(METODO_RETROATIVO="PCs",N({_M}$AL$2)=0,{_BP4}>0)', _TEXTO_CONTEMPLADO),
    ("RESULTADOS", "D18"): (
        f'AND(METODO_RETROATIVO="PCs",{_SEM_PENDENCIA},{_BP4}>0)',
        f'"Parcela POTENCIAL adicional (PCs fora da valorização do ciclo vigente). Outros R$ "&'
        f'{_moeda(_BP4)}&" de potencial de PCs do ciclo vigente já estão na execução/saldo '
        'atualizados e não são somados de novo. Não é retroativo reconhecido nem valor a pagar."'),
    ("RESULTADOS_DETALHE", "A6"): (_DET_CONTEMPLADO, _TEXTO_CONTEMPLADO),
    ("RESULTADOS_DETALHE", "A8"): (
        _DET_CONTEMPLADO, '"RETROATIVO POTENCIAL — POTENCIAL (parcela adicional incorporada ao VTA)"'),
    ("RESULTADOS_DETALHE", "A84"): (
        f'AND({_M}$B$4="PCs",{_SEM_PENDENCIA},{_BP4}>0)',
        '"(+) Retroativo potencial adicional — POTENCIAL"'),
    ("RESULTADOS_DETALHE", "C84"): (
        f'AND({_M}$B$4="PCs",{_SEM_PENDENCIA},{_BP4}>0)',
        f'"Parcela adicional: potencial dos PCs ainda não contemplado na execução/saldo. "&'
        f'{_TEXTO_CONTEMPLADO}'),
    ("RESULTADOS_DETALHE", "C86"): (
        f'AND({_M}$B$4="PCs",ISNUMBER({_M}$T$40),ISNUMBER({_M}$T$39),{_BP4}>0)',
        f'"VTA antes da parcela potencial adicional: R$ "&{_moeda(_M + "$T$40")}&"  +  Parcela '
        f'potencial adicional no VTA: R$ "&{_moeda(_T39)}&"  =  VALOR TOTAL ATUALIZADO — VTA.  '
        f'Potencial positivo apurado: R$ "&{_moeda(_BP2)}&", dos quais R$ "&{_moeda(_BP4)}&'
        '" já contemplados na execução/saldo atualizados do ciclo vigente (não somados de novo)."&'
        f'IF({_T47}<0,"  Há ainda R$ "&{_moeda("-" + _T47)}&" de parcela potencial negativa '
        'apurada: ela permanece visível, não reduz o VTA e não compensa a parcela positiva.",'
        '"  O retroativo potencial permanece sujeito à confirmação pela área gestora e não '
        'representa valor reconhecido nem autorizado para pagamento.")'),
    ("RESULTADOS_DETALHE", "A61"): (
        _DET_CONTEMPLADO,
        f'"7. Retroativo potencial — parcela adicional (R$ "&{_moeda(_BP4)}&'
        '" já contemplado na execução atualizada)"'),
}

# Trocas internas (mesma fórmula, um termo a mais) — cada trecho deve existir
# exatamente uma vez; fora do formato, a instalação falha (fail-closed).
_TROCAS = (
    # "Retroativo considerado no VTA": o reconhecido e o potencial positivo
    # apurado estão no VTA uma vez cada — o contemplado pela valorização do
    # ciclo vigente, o restante pela parcela adicional.
    ("RESULTADOS_DETALHE", "E8", "ROUND(N($D$22)+N(RETROATIVO_POTENCIAL_VTA),2)",
     f"ROUND(N($D$22)+N(RETROATIVO_POTENCIAL_VTA)+{_BP4},2)"),
    ("RESULTADOS_DETALHE", "B62", "ROUND(N($D$22)+N(RETROATIVO_POTENCIAL_VTA),2)",
     f"ROUND(N($D$22)+N(RETROATIVO_POTENCIAL_VTA)+{_BP4},2)"),
    # Situação da apuração: o potencial apurado continua citado mesmo quando
    # nenhuma parcela adicional precisa ser somada.
    ("MEMORIA_RESULTADOS", "T67", '"&FIXED(RETROATIVO_POTENCIAL_VTA,2)&', '"&FIXED(N($BP$2),2)&'),
    ("MEMORIA_RESULTADOS", "T67", "IF(RETROATIVO_POTENCIAL_VTA>0,",
     "IF(OR(RETROATIVO_POTENCIAL_VTA>0,N($BP$2)>0),"),
    # Card "RETRO. RECONHECIDO + POTENCIAL" (RESULTADOS!E9 lê T66).
    ("MEMORIA_RESULTADOS", "T66", "ROUND(RESULTADOS_DETALHE!$D$22+RETROATIVO_POTENCIAL_VTA,2)",
     "ROUND(RESULTADOS_DETALHE!$D$22+RETROATIVO_POTENCIAL_VTA+N($BP$4),2)"),
    # PCs do ciclo vigente anteriores à fotografia (BP8): execução fora da
    # abertura/posição valorizada — somados uma única vez ao VTA e à execução.
    ("MEMORIA_RESULTADOS", "T25", "ROUND($T$21+$T$22+$T$50+$T$23+$T$39,2)",
     "ROUND($T$21+$T$22+$BP$8+$T$50+$T$23+$T$39,2)"),
    ("MEMORIA_RESULTADOS", "T40", "ROUND($T$21+$T$22+$T$50+$T$23,2)",
     "ROUND($T$21+$T$22+$BP$8+$T$50+$T$23,2)"),
    ("RESULTADOS_DETALHE", "B83", "MEMORIA_RESULTADOS!$T$21+MEMORIA_RESULTADOS!$T$22+IF(",
     "MEMORIA_RESULTADOS!$T$21+MEMORIA_RESULTADOS!$T$22+MEMORIA_RESULTADOS!$BP$8+IF("),
)


# Toda célula que esta camada escreve (contrato verificado nos testes).
CELULAS_DECLARADAS = frozenset(
    {("MEMORIA_RESULTADOS", f"{COLUNA}{r}") for r in range(1, 9)}
    | {("MEMORIA_RESULTADOS", c) for c in ("T39", "T47", "S39", "S40", "AG33", "T67")}
    | {("itens_PC", "M19"), ("itens_PC", "S19")}
    | {(aba, addr) for aba, addr, _a, _n in _TROCAS}
    | set(ENVOLTORIOS)
)


def envolver(aba: str, addr: str, formula: str) -> str:
    """Fórmula homologada envolvida pela camada RP-1 (usada também nos testes)."""
    cond, novo = ENVOLTORIOS[(aba, addr)]
    corpo = formula[1:] if isinstance(formula, str) and formula.startswith("=") else (
        '"' + str(formula).replace('"', '""') + '"')
    return f"=IF({cond},{novo},{corpo})"


_M19 = (
    '="RETROATIVO CONSIDERADO NO VTA = RECONHECIDO R$ "&TEXT(N($Q$18),"#.##0,00")&'
    '"  +  POTENCIAL POSITIVO R$ "&TEXT(N(MEMORIA_RESULTADOS!$BP$2),"#.##0,00")&'
    'IF(N(MEMORIA_RESULTADOS!$BP$4)>0,"  (R$ "&TEXT(N(MEMORIA_RESULTADOS!$BP$4),"#.##0,00")&'
    '" já contemplado na execução/saldo do ciclo vigente; R$ "&'
    'TEXT(N(MEMORIA_RESULTADOS!$T$39),"#.##0,00")&" incorporado como parcela adicional)","")&'
    'IF(N(MEMORIA_RESULTADOS!$T$47)<0,"   (há ainda R$ "&TEXT(-N(MEMORIA_RESULTADOS!$T$47),"#.##0,00")&'
    '" de potencial negativo: permanece visível e não reduz o VTA)",'
    '"   (todo o potencial positivo apurado até a data de corte integra o VTA uma única vez)")'
)
_S19 = "=ROUND(N($Q$18)+N(MEMORIA_RESULTADOS!$T$39)+N(MEMORIA_RESULTADOS!$BP$4),2)"
_ROTULOS = {
    "S39": ("Retroativo potencial INCORPORADO ao VTA como parcela ADICIONAL (parcelas POSITIVAS, "
            "PC a PC, ainda nao contempladas na execucao/saldo valorizados; ver BP1:BP8)"),
    "S40": "VTA-PC antes da parcela potencial adicional",
    "AG33": "VTA antes da parcela potencial adicional (referência)",
}


def instalar_cobertura_potencial_pc(wb) -> None:
    """Instala a cobertura do potencial na Coleta gerada (idempotente)."""
    m = wb["MEMORIA_RESULTADOS"]
    if m["BI1"].value != "TRAVAS_TEMPORAIS_1236":
        raise ValueError("Camada 12.36 (E3) ausente; cobertura do potencial não aplicada.")
    if m["BP1"].value == MARCADOR:
        return
    if any(m[f"{COLUNA}{r}"].value is not None for r in range(1, 201)):
        raise ValueError("Área MEMORIA_RESULTADOS!BP ocupada.")
    if m["T39"].value != T39_ANTIGO or m["T47"].value != T47_ANTIGO:
        raise ValueError("MEMORIA_RESULTADOS!T39/T47 fora do formato PC-VTA-POT-TOTAL-1.")
    pcs = wb["itens_PC"]
    if "MEMORIA_RESULTADOS!$T$39" not in str(pcs["M19"].value) or pcs["S19"].value != (
            "=ROUND(N($Q$18)+N(MEMORIA_RESULTADOS!$T$39),2)"):
        raise ValueError("itens_PC!M19/S19 fora do formato homologado.")
    # Validar tudo antes de escrever qualquer célula (trocas na mesma célula
    # são validadas em sequência sobre o texto já substituído).
    simulado: dict[tuple[str, str], Any] = {}
    for aba, addr, antigo, novo in _TROCAS:
        valor = simulado.get((aba, addr), wb[aba][addr].value)
        if not isinstance(valor, str) or valor.count(antigo) != 1:
            raise ValueError(f"{aba}!{addr} fora do formato homologado (cobertura do potencial).")
        simulado[(aba, addr)] = valor.replace(antigo, novo)
    for (aba, addr) in ENVOLTORIOS:
        valor = wb[aba][addr].value
        if not isinstance(valor, str) or not valor.strip() or "BP$4" in valor:
            raise ValueError(f"{aba}!{addr} fora do formato homologado (cobertura do potencial).")
    for addr, formula in formulas_memoria().items():
        m[addr] = formula
    m.column_dimensions[COLUNA].hidden = True
    m["T39"] = "=ROUND($BP$5,2)"
    m["T47"] = "=ROUND($T$41-$BP$2,2)"
    for addr, texto in _ROTULOS.items():
        m[addr] = texto
    pcs["M19"], pcs["S19"] = _M19, _S19
    for (aba, addr), valor in simulado.items():
        wb[aba][addr] = valor
    for (aba, addr) in ENVOLTORIOS:
        wb[aba][addr] = envolver(aba, addr, wb[aba][addr].value)


# =============================================================== Python
def _data(v: Any) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        try:
            return date.fromisoformat(v.strip()[:10])
        except ValueError:
            return None
    return None


def _num(v: Any) -> float | None:
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return None
    return float(v)


def ler_referencia_abertura_pc(wb) -> dict[str, Any]:
    """Data da abertura física de referência do ciclo vigente (parametros!I)."""
    if "parametros" not in wb.sheetnames or "CONTROLE" not in wb.sheetnames:
        return {"data": None}
    par = wb["parametros"]
    ciclo = str(wb["CONTROLE"]["B2"].value or "").strip().upper()
    if par["I1"].value != "DATA_ABERTURA_FISICA_EXATA" or ciclo not in ("C0", "C1", "C2", "C3", "C4"):
        return {"data": None, "ciclo": ciclo or None}
    return {"data": _data(par.cell(int(ciclo[1]) + 2, 9).value), "ciclo": ciclo}


def ler_cobertura_excel(wb) -> dict[str, Any]:
    """Valores em cache da área BP (somente quando a camada está instalada)."""
    if "MEMORIA_RESULTADOS" not in wb.sheetnames:
        return {"instalado": False}
    m = wb["MEMORIA_RESULTADOS"]
    if m["BP1"].value != MARCADOR:
        return {"instalado": False}
    return {"instalado": True, "positivo": _num(m["BP2"].value), "ramo_pcs": _num(m["BP3"].value),
            "contemplado": _num(m["BP4"].value), "incorporado": _num(m["BP5"].value),
            "antes_referencia": _num(m["BP6"].value), "execucao_antes_referencia": _num(m["BP8"].value)}


def execucao_antes_referencia(
    vigentes: list[tuple[Any, float]],
    *,
    vigente_valorizado: bool,
    referencia: Any,
) -> tuple[float, int]:
    """Base + reconhecido dos PCs do ciclo vigente anteriores à abertura (BP8).

    Recebe ``(data_pc, valor_considerado)`` de cada PC elegível do ciclo
    vigente. Só há parcela quando o ciclo vigente é valorizado a partir da
    fotografia (abertura/posição): o consumo anterior a ela não está em parcela
    nenhuma. Devolve ``(valor, quantidade)``.
    """
    ref = _data(referencia)
    if not vigente_valorizado or ref is None:
        return 0.0, 0
    total, n = 0.0, 0
    for data_pc, valor in vigentes:
        d = _data(data_pc)
        if d and d < ref:
            total += valor
            n += 1
    return round(total, 2), n


def cobrir_potencial_vigente(
    positivos_vigente: list[tuple[Any, float]],
    *,
    vigente_valorizado: bool,
    referencia: Any,
) -> tuple[float, int]:
    """Potencial positivo do ciclo vigente já contemplado na valorização.

    Recebe ``(data_pc, potencial)`` de cada PC elegível do ciclo vigente com
    potencial positivo. Devolve ``(contemplado, qtd_antes_da_referencia)``.
    Sem valorização do ciclo vigente nada está contemplado.
    """
    if not vigente_valorizado:
        return 0.0, 0
    ref = _data(referencia)
    contemplado, antes = 0.0, 0
    for data_pc, valor in positivos_vigente:
        d = _data(data_pc)
        if ref and d and d < ref:
            antes += 1
            continue
        contemplado += valor
    return round(contemplado, 2), antes
