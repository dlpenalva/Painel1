"""Preservação dos reajustes anteriores quando o ciclo não adquire reajuste próprio.

Regra (Cl8us 12.33 / Coleta 12.14): a preclusão — e, do mesmo modo, a
competência anterior ao início do efeito financeiro do ciclo — impede apenas a
aquisição do reajuste PRÓPRIO do ciclo. Os reajustes de ciclos anteriores
computados nesta apuração continuam devidos sobre a parcela. Exemplo: C1 = 5%,
C2 = 4%, C3/C4 preclusos ⇒ 100,00 → 105,00 → 109,20 → 109,20 → 109,20.

Semântica das marcas:

* ``financeiro!G`` / ``itens_PC!L`` = efeito do reajuste próprio do ciclo da
  competência (ou do PC). "Sim" ⇒ fator acumulado do ciclo (inalterado).
  Qualquer outra marca preenchida ⇒ fator acumulado ANTERIOR: o dos reajustes
  já ADQUIRIDOS na data da parcela, isto é, do último ciclo cujo início do
  efeito financeiro (``parametros!H``) é anterior ou igual à data
  (``parametros!E11:E15`` indexado por esse ciclo). Ciclo precluso não tem
  início do efeito e nunca é o ciclo de referência; o fim da janela não é
  usado, porque o início do efeito pode deslocar as janelas seguintes.
* Ciclos já formalizados em apuração anterior (COMPUTAR = "Nao") não entram no
  fator: o pagamento já os incorpora — nada é reaplicado sobre preço pago já
  atualizado.
* Com fator anterior igual a 1 as fórmulas reproduzem exatamente a forma
  homologada (E = C, delta 0), o que preserva a compatibilidade dos cenários
  sem ciclo anterior computado.

O módulo instala as fórmulas na Coleta gerada (troca literal com conferência
exata do texto homologado; texto inesperado aborta) e oferece o espelho Python
e a detecção de Coletas antigas que ainda carregam o defeito.
"""
from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from typing import Any

PRIMEIRA_LINHA_FIN, ULTIMA_LINHA_FIN = 2, 73
PRIMEIRA_LINHA_PC, ULTIMA_LINHA_PC = 2, 5001

MENSAGEM_COLETA_SEM_FATOR_ANTERIOR = (
    "Esta Coleta foi gerada antes da correção que preserva os reajustes "
    "anteriores em parcelas sem reajuste próprio (ciclo precluso ou competência "
    "anterior ao início do efeito financeiro). Há parcelas avaliadas pelo preço "
    "sem os reajustes já adquiridos, o que subestima a execução, o retroativo e "
    "o Valor Total Atualizado; o resultado não foi apurado. Gere uma nova Coleta "
    "no Cl8us e transcreva os dados."
)


def expressao_fator_anterior(celula_data: str, celula_ciclo: str | None = None) -> str:
    """Fator acumulado dos reajustes já adquiridos na data.

    ``parametros!E11:E15`` é o FATOR_ACUMULADO_APURACAO de C0..C4 (só ciclos
    com COMPUTA? = "Sim"). O índice é o do último ciclo com início do efeito
    financeiro (``parametros!H2:H6``) numérico e <= data; sem nenhum, C0 (E11)
    vale 1. Com ``celula_ciclo`` (rótulo cK da linha) o índice não passa do
    ciclo anterior ao da linha: "Nao" nunca aplica o reajuste PRÓPRIO, nem
    quando a marca é trocada depois do início do efeito (regra homologada
    "o cálculo respeita G").
    """
    # Forma escalar (sem matriz): fórmula gravada pelo openpyxl é avaliada
    # com interseção implícita no Excel; uma expressão matricial sobre H2:H6
    # leria só a linha corrente (comprovado no Excel nativo).
    # Os dois testes escalares produzem 1 ou 0 na multiplicação. Assim
    # preservamos a guarda da data e o índice, com menos XML nas 5.000
    # linhas de PCs gravadas de novo pelo LibreOffice.
    termos = ",".join(
        f"{r - 1}*ISNUMBER(parametros!$H${r})*(parametros!$H${r}<={celula_data})"
        for r in range(3, 7)
    )
    if celula_ciclo is None:
        return f"INDEX(parametros!$E$11:$E$15,MAX(1,{termos}))"
    limite = f"IFERROR(VALUE(RIGHT({celula_ciclo},1)),5)"
    return f"INDEX(parametros!$E$11:$E$15,MAX(1,MIN({limite},MAX({termos}))))"


# ------------------------------------------------------------------ financeiro
def formula_financeiro_e_homologada(r: int) -> str:
    return (f'=IF(C{r}="","",IF(G{r}="","",IF(G{r}="Sim",IF(NOT(ISNUMBER(D{r})),"",'
            f'ROUND(C{r}*D{r},2)),C{r})))')


def formula_financeiro_f_homologada(r: int) -> str:
    return (f'=IF(C{r}="","",IF(G{r}="","",IF(G{r}="Sim",IF(E{r}="","",'
            f'ROUND(E{r}-C{r},2)),0)))')


def formula_financeiro_e(r: int) -> str:
    anterior = expressao_fator_anterior(f"A{r}", f"B{r}")
    return (f'=IF(C{r}="","",IF(G{r}="","",IF(G{r}="Sim",IF(NOT(ISNUMBER(D{r})),"",'
            f'ROUND(C{r}*D{r},2)),IF({anterior}=1,C{r},ROUND(C{r}*{anterior},2)))))')


def formula_financeiro_f(r: int) -> str:
    return (f'=IF(C{r}="","",IF(G{r}="","",IF(G{r}="Sim",IF(E{r}="","",'
            f'ROUND(E{r}-C{r},2)),IF(E{r}=C{r},0,ROUND(E{r}-C{r},2)))))')


# Retroativo por ciclo (MEMORIA_RESULTADOS!B10:B14): o delta das competências
# sem reajuste próprio deixa de ser zero quando há fator anterior; o filtro
# G="Sim" o descartaria. A prova de completude (G e F por linha) é mantida.
def _trecho_retro_homologado(ciclo: int) -> str:
    return (f'ROUND(SUMIFS(financeiro!$F$2:$F$73,financeiro!$B$2:$B$73,"c{ciclo}",'
            'financeiro!$G$2:$G$73,"Sim"),2)')


def _trecho_retro(ciclo: int) -> str:
    return f'ROUND(SUMIFS(financeiro!$F$2:$F$73,financeiro!$B$2:$B$73,"c{ciclo}"),2)'


def forma_retro_ciclo_1214(celula: str, formula_126: str) -> str:
    """Forma 12.14 de MEMORIA_RESULTADOS!B10:B14 a partir da forma 12.6."""
    ciclo = int(celula[1:]) - 10
    assert formula_126.count(_trecho_retro_homologado(ciclo)) == 1
    return formula_126.replace(_trecho_retro_homologado(ciclo), _trecho_retro(ciclo))


# -------------------------------------------------------------------- itens_PC
def formula_pc_h_homologada(r: int) -> str:
    return (f'=IF(AD{r}="Sim",IF(OR(F{r}="",D{r}="",L{r}=""),"",'
            f'IF(L{r}="Sim",ROUND(F{r}-D{r},2),0)),0)')


def formula_pc_j_homologada(r: int) -> str:
    return (f'=IF(AD{r}="Sim",0,IF(OR(F{r}="",D{r}="",L{r}=""),"",'
            f'IF(L{r}="Sim",ROUND(F{r}-D{r},2),0)))')


def _delta_anterior_pc(r: int) -> str:
    anterior = expressao_fator_anterior(f"B{r}", f"C{r}")
    return f'IF({anterior}=1,0,ROUND(ROUND(D{r}*{anterior},2)-D{r},2))'


def formula_pc_h(r: int) -> str:
    return (f'=IF(AD{r}="Sim",IF(OR(F{r}="",D{r}="",L{r}=""),"",'
            f'IF(L{r}="Sim",ROUND(F{r}-D{r},2),{_delta_anterior_pc(r)})),0)')


def formula_pc_j(r: int) -> str:
    return (f'=IF(AD{r}="Sim",0,IF(OR(F{r}="",D{r}="",L{r}=""),"",'
            f'IF(L{r}="Sim",ROUND(F{r}-D{r},2),{_delta_anterior_pc(r)})))')


def _trocar(ws, celula: str, homologada: str, nova: str) -> None:
    atual = ws[celula].value
    if atual == nova:
        return
    if atual != homologada:
        raise ValueError(f"{ws.title}!{celula} fora do formato homologado; "
                         "a preservação do fator anterior não foi aplicada.")
    ws[celula].value = nova


def instalar_fator_anterior(wb) -> None:
    """Instala a regra na Coleta gerada (idempotente, fail-closed)."""
    fin = wb["financeiro"]
    mem = wb["MEMORIA_RESULTADOS"]
    from _pro_rata_financeiro import formula_com_pro_rata
    for r in range(PRIMEIRA_LINHA_FIN, ULTIMA_LINHA_FIN + 1):
        for col, homologada, atual in (
            ("E", formula_financeiro_e_homologada(r), formula_financeiro_e(r)),
            ("F", formula_financeiro_f_homologada(r), formula_financeiro_f(r)),
        ):
            ref = f"{col}{r}"
            if mem["BT1"].value == "PRO_RATA_FINANCEIRO_1221" and fin[ref].value == formula_com_pro_rata(r, col, atual):
                continue
            _trocar(fin, ref, homologada, atual)
    for ciclo in range(5):
        celula = f"B{10 + ciclo}"
        atual = str(mem[celula].value or "")
        antigo, novo = _trecho_retro_homologado(ciclo), _trecho_retro(ciclo)
        if novo in atual and antigo not in atual:
            continue
        if atual.count(antigo) != 1:
            raise ValueError(f"MEMORIA_RESULTADOS!{celula} fora do formato homologado.")
        mem[celula].value = atual.replace(antigo, novo)
    pc = wb["itens_PC"]
    for r in range(PRIMEIRA_LINHA_PC, ULTIMA_LINHA_PC + 1):
        _trocar(pc, f"H{r}", formula_pc_h_homologada(r), formula_pc_h(r))
        _trocar(pc, f"J{r}", formula_pc_j_homologada(r), formula_pc_j(r))
    for indice, col in enumerate("TUVW", start=1):
        _trocar(mem, f"{col}89", formula_diferenca_sem_efeito_homologada(col),
                formula_diferenca_sem_efeito(col, indice))


# "3. EXECUÇÃO SEM EFEITO FINANCEIRO" (MEMORIA_RESULTADOS!T89:W89) é
# informativa: o que a parcela teria com o fator integral do ciclo e não foi
# reconhecido. A parte do fator anterior agora é reconhecida (E/F, H/J) e sai da
# diferença — senão a mesma parcela apareceria como retroativo e como "sem
# efeito". Sem fator anterior o reconhecido é zero e a forma homologada se mantém.
def formula_diferenca_sem_efeito_homologada(col: str) -> str:
    return f'=IF(OR({col}87="",{col}88=""),"",ROUND({col}88-{col}87,2))'


def formula_diferenca_sem_efeito(col: str, ciclo: int) -> str:
    fin = (f'SUMIFS(financeiro!$F$2:$F$73,financeiro!$B$2:$B$73,"c{ciclo}",'
           f'financeiro!$A$2:$A$73,"<"&{col}83,financeiro!$G$2:$G$73,"Nao",'
           'financeiro!$C$2:$C$73,">0")')
    filtro_pc = (f'itens_PC!$C$2:$C$5001,"C{ciclo}",itens_PC!$D$2:$D$5001,">0",'
                 f'itens_PC!$B$2:$B$5001,"<"&{col}82,itens_PC!$L$2:$L$5001,"Nao"')
    pc = (f'SUMIFS(itens_PC!$H$2:$H$5001,{filtro_pc})'
          f'+SUMIFS(itens_PC!$J$2:$J$5001,{filtro_pc})')
    reconhecido = f'IF($B$4="Financeiro",{fin},IF($B$4="PCs",{pc},0))'
    return (f'=IF(OR({col}87="",{col}88=""),"",'
            f'ROUND({col}88-{col}87-{reconhecido},2))')


# ---------------------------------------------------------------- espelho Python
def _data(valor: Any) -> date | None:
    if isinstance(valor, datetime):
        return valor.date()
    return valor if isinstance(valor, date) else None


def _numero(valor: Any) -> float | None:
    if isinstance(valor, bool) or not isinstance(valor, (int, float, Decimal)):
        return None
    return float(valor)


def fatores_da_apuracao(wb) -> tuple[list[date | None], list[float | None]] | None:
    """(INÍCIO DO EFEITO de C0..C4, FATOR_ACUMULADO_APURACAO de C0..C4) do cache.

    ``None`` quando o arquivo não tem o quadro oficial (layouts anteriores).
    """
    if "parametros" not in wb.sheetnames:
        return None
    p = wb["parametros"]
    if (str(p["A10"].value or "").strip().upper() != "CICLO"
            or str(p["A11"].value or "").strip().upper() != "C0"):
        return None
    inicios = [_data(p.cell(r, 8).value) for r in range(2, 7)]
    fatores = [_numero(p.cell(r, 5).value) for r in range(11, 16)]
    if any(f is None for f in fatores):
        # Sem cache (arquivo não recalculado): mesma regra do quadro, a partir
        # das entradas — produto de (1 + E) dos ciclos com COMPUTAR = "Sim".
        fator, fatores = 1.0, [1.0]
        for r in range(3, 7):
            if str(p.cell(r, 1).value or "").strip().casefold() == "sim":
                pct = _numero(p.cell(r, 5).value)
                if pct is None:
                    fatores = [None] * 5
                    break
                fator = round(fator * (1 + pct), 12)
            fatores.append(fator)
    return inicios, fatores


def _numero_ciclo(ciclo: Any) -> int:
    texto = str(ciclo or "").strip()
    return int(texto[-1]) if texto[-1:].isdigit() else 5


def fator_anterior(base, data_parcela: Any, ciclo: Any = None) -> float | None:
    """Espelho de :func:`expressao_fator_anterior` (``base`` de
    :func:`fatores_da_apuracao`). Sem o quadro oficial (``base`` None,
    layouts anteriores) vale a forma homologada: fator 1. ``None`` quando a
    data da parcela falta."""
    if base is None:
        return 1.0
    d = _data(data_parcela)
    if d is None:
        return None
    inicios, fatores = base
    adquiridos = [k for k, inicio in enumerate(inicios, 1) if inicio is not None and inicio <= d]
    return fatores[max(1, min(_numero_ciclo(ciclo), max([0, *adquiridos]))) - 1]


def _centavos(valor: float) -> Decimal:
    return Decimal(str(valor)).quantize(Decimal(".01"), rounding=ROUND_HALF_UP)


def valor_com_fator_anterior(pago: Any, fator: float | None) -> Decimal | None:
    """Espelho de ``financeiro!E`` sem reajuste próprio (fator 1 ⇒ valor pago)."""
    numero = _numero(pago)
    if numero is None or fator is None:
        return None
    if fator == 1:
        return Decimal(str(numero))
    return (Decimal(str(numero)) * Decimal(str(fator))).quantize(
        Decimal(".01"), rounding=ROUND_HALF_UP)


def _marca_sim(valor: Any) -> bool:
    return str(valor or "").strip().casefold() == "sim"


def detectar_coleta_sem_fator_anterior(wb) -> list[str]:
    """Parcelas que uma Coleta anterior à correção avaliou sem o fator anterior.

    Lê somente valores em cache (o upload não recalcula). Uma linha só é
    apontada quando há fator anterior diferente de 1, o valor reajustado
    difere do pago e o cache ainda traz o valor sem reajuste (E = C no
    Financeiro; retroativo ou potencial 0 em PCs). Sem o quadro oficial de
    fatores o arquivo não é avaliado por esta regra.
    """
    base = fatores_da_apuracao(wb)
    if base is None:
        return []
    apontadas: list[str] = []
    from _pro_rata_financeiro import criterio_financeiro_mensal
    if "financeiro" in wb.sheetnames and not criterio_financeiro_mensal(wb):
        f = wb["financeiro"]
        for r in range(PRIMEIRA_LINHA_FIN, ULTIMA_LINHA_FIN + 1):
            pago, atualizado, marca = (f.cell(r, k).value for k in (3, 5, 7))
            if marca in (None, "") or _marca_sim(marca) or not _numero(pago):
                continue
            esperado = valor_com_fator_anterior(pago, fator_anterior(base, f.cell(r, 1).value, f.cell(r, 2).value))
            if esperado is None or esperado == _centavos(_numero(pago)):
                continue
            atual = _numero(atualizado)
            if atual is not None and abs(atual - _numero(pago)) <= 0.005:
                apontadas.append(f"financeiro linha {r}")
    if "itens_PC" in wb.sheetnames:
        pc = wb["itens_PC"]
        for r in range(PRIMEIRA_LINHA_PC, ULTIMA_LINHA_PC + 1):
            valor = pc.cell(r, 4).value
            marca = pc.cell(r, 12).value
            if not _numero(valor) or marca in (None, "") or _marca_sim(marca):
                continue
            esperado = valor_com_fator_anterior(valor, fator_anterior(base, pc.cell(r, 2).value, pc.cell(r, 3).value))
            if esperado is None or esperado == _centavos(_numero(valor)):
                continue
            coluna = 8 if _marca_sim(pc.cell(r, 30).value) else 10
            delta = _numero(pc.cell(r, coluna).value)
            if delta is not None and abs(delta) <= 0.005:
                apontadas.append(f"itens_PC linha {r}")
    return apontadas
