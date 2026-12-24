"""Conferências que sustentam o VTA a partir do último valor formalizado (12.43).

O cálculo incremental já falha fechado quando falta informação. Aqui se decide se o
valor calculado pode ser OFICIAL: MEMORIA_RESULTADOS!CH6 (Excel) e
``conferir_incremental`` (Python) chegam à conclusão separadamente e precisam coincidir.

O histórico dos ciclos anteriores nunca é exigido. Quando está completo, porém, tem
de chegar ao mesmo valor. Histórico incompleto não serve de prova nem de impedimento.
"""
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

MODO = "Último VTA formalizado"
OK, INATIVO, INDISPONIVEL = "OK", "INATIVO", "INDISPONIVEL"
BASE, EXECUCAO, HISTORICO, REVISAR = "BASE", "EXECUCAO", "HISTORICO", "REVISAR"
MOTIVOS = {
    BASE: "O saldo elegível, aos preços anteriores, supera o último VTA formalizado. Confira a base e as quantidades.",
    EXECUCAO: "A execução informada no ciclo supera o valor elegível na data do efeito. Confira a execução e as quantidades.",
    HISTORICO: "O histórico completo informado chega a um VTA diferente do calculado pelo último valor formalizado.",
    REVISAR: "As conferências do cálculo pelo último VTA formalizado não coincidem entre o Excel e o Cl8us.",
}
TOLERANCIA = Decimal("0.005")
_COL_CONSUMO = {0: "E", 1: "G", 2: "I", 3: "K"}


def formula_conferencia() -> str:
    """MEMORIA_RESULTADOS!CH6: conclusão das conferências da modalidade."""
    precos = ",".join(f"historico_VU!${c}$2:${c}$200" for c in "CDEF")
    elegivel = f"SUMPRODUCT(itens_Remanesc!$BK$2:$BK$200,CHOOSE($T$20,{precos}))"
    acrescimo = "MAX(0,N(CONTROLE!$G$19))"
    pcs_ciclo = ('SUMIFS(itens_PC!$D$2:$D$5001,itens_PC!$B$2:$B$5001,">="&INDEX(parametros!$H$2:$H$6,$T$20+1),'
                 'itens_PC!$B$2:$B$5001,"<="&CONTROLE!$B$3)')
    pago = ('SUMIFS(financeiro!$C$2:$C$73,financeiro!$B$2:$B$73,"c"&$T$20,'
            'financeiro!$A$2:$A$73,">="&INDEX(parametros!$H$2:$H$6,$T$20+1),'
            'financeiro!$A$2:$A$73,"<="&CONTROLE!$B$3)')
    pcs = ",".join(f'OR($T$20<={k},SUMIFS(itens_PC!$D$2:$D$5001,itens_PC!$C$2:$C$5001,"C{k}")>0)' for k in range(4))
    itens = ",".join(f"OR($T$20<={k},SUM(itens_Consumidos!${c}$2:${c}$200)>0)" for k, c in _COL_CONSUMO.items())
    abertura = ('ISNUMBER($W$48),$W$46=$T$20,'
                'INDEX(parametros!$H$2:$H$6,$T$20+1)=INDEX(parametros!$I$2:$I$6,$T$20+1)')
    completo = (f'IF($T$26<>0,FALSE,IF($B$4="Itens",AND(ISNUMBER($AT$3),{itens}),'
                f'AND({abertura},IF($B$4="PCs",AND({pcs}),ISNUMBER($BT$3)))))')
    # AT3 soma a execução do ciclo ao saldo da abertura quando a posição atual não é
    # usada (caso desta modalidade). W48 é a posição na própria data do efeito; no
    # Financeiro ela inclui a competência do mês de abertura, por isso W66 (só anteriores).
    referencia = ('IF($B$4="Itens",$AT$3,IF($B$4="Financeiro",$W$66+$W$53+$W$54,$W$48)'
                  '+ROUND(N(CONTROLE!$G$19),2))')
    return (f'=IF(CONTROLE!$G$17<>"{MODO}","{INATIVO}",IF($AT$4<>"OK","{INDISPONIVEL}",IFERROR('
            f'IF(ROUND({elegivel}-N(CONTROLE!$G$8)-{acrescimo},2)>0,"{BASE}",'
            f'IF(AND($B$4<>"Itens",ROUND(IF($B$4="PCs",{pcs_ciclo},{pago})-{elegivel}-{acrescimo},2)>0),"{EXECUCAO}",'
            f'IF({completo},IF(ABS({referencia}-$AT$2)>0.005,"{HISTORICO}","{OK}"),"{OK}"))),"{REVISAR}")))')


def _num(v) -> Decimal | None:
    return Decimal(str(v)) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _data(v):
    return v.date() if isinstance(v, datetime) else v if isinstance(v, date) else None


def _soma(ws, coluna, ultima) -> Decimal:
    return sum((_num(ws[f"{coluna}{r}"].value) or Decimal(0) for r in range(2, ultima + 1)), Decimal(0))


def _historico(wb, n, movimentos) -> Decimal | None:
    """VTA pelo histórico, na data do efeito; None se algum ciclo não está comprovado."""
    m = wb["MEMORIA_RESULTADOS"]
    metodo = m["B4"].value
    if m["T26"].value != 0:
        return None
    if metodo == "Itens":
        completo = all(_soma(wb["itens_Consumidos"], _COL_CONSUMO[k], 200) > 0 for k in range(n))
        return _num(m["AT3"].value) if completo else None
    p = wb["parametros"]
    abertura, efeito = _data(p.cell(n + 2, 9).value), _data(p.cell(n + 2, 8).value)
    na_abertura = _num(m["W48"].value)
    if na_abertura is None or m["W46"].value != n or abertura != efeito:
        return None
    if metodo == "Financeiro":
        partes = [_num(m[c].value) for c in ("W66", "W53", "W54")]
        completo = None not in (*partes, _num(m["BT3"].value))
        na_abertura = sum(partes) if completo else None
    elif metodo == "PCs":
        ws = wb["itens_PC"]
        com_pc = {str(ws.cell(r, 3).value or "").upper() for r in range(2, 5002)
                  if (_num(ws.cell(r, 4).value) or 0) > 0}
        completo = all(f"C{k}" in com_pc for k in range(n))
    else:
        completo = False
    return na_abertura + Decimal(movimentos) if completo else None


def conferir_incremental(wb, *, n, valor, base, movimentos, parcelas, efeito, corte) -> dict:
    """Refaz as conferências com os dados lidos; só homologa se CH6 disser o mesmo.

    Coleta gerada antes desta conferência não tem CH6: permanece como estava,
    em homologação e com a formalização bloqueada.
    """
    m = wb["MEMORIA_RESULTADOS"]
    gravado = m["CH6"].value
    if gravado in (None, ""):
        return {"homologada": False, "divergencia": None}
    centavo = Decimal("0.01")
    elegivel = sum((_num(p["quantidade"]) * _num(p["vu_anterior"]) for p in parcelas), Decimal(0))
    limite = max(Decimal(0), Decimal(movimentos))
    conclusao = OK
    if (elegivel - Decimal(base) - limite).quantize(centavo, ROUND_HALF_UP) > 0:
        conclusao = BASE
    else:
        metodo = m["B4"].value
        # (aba, coluna da data, coluna do valor, última linha)
        fonte = {"Financeiro": ("financeiro", 1, 3, 73), "PCs": ("itens_PC", 2, 4, 5001)}.get(metodo)
        pago = Decimal(0)
        if fonte:
            ws = wb[fonte[0]]
            for r in range(2, fonte[3] + 1):
                quando = _data(ws.cell(r, fonte[1]).value)
                if quando and efeito <= quando <= corte and (
                        metodo == "PCs" or str(ws.cell(r, 2).value or "").lower() == f"c{n}"):
                    pago += _num(ws.cell(r, fonte[2]).value) or Decimal(0)
        if (pago - elegivel - limite).quantize(centavo, ROUND_HALF_UP) > 0:
            conclusao = EXECUCAO
        else:
            historico = _historico(wb, n, movimentos)
            if historico is not None and abs(historico - Decimal(valor)) > TOLERANCIA:
                conclusao = HISTORICO
    if gravado != conclusao:
        conclusao = REVISAR
    return {"homologada": conclusao == OK, "divergencia": MOTIVOS.get(conclusao)}


def incremental_comprovado(resultado, vta) -> bool:
    """O valor exibido é o do cálculo incremental aprovado em todas as conferências."""
    previa = (resultado or {}).get("previa_vta_formalizado") or {}
    a, b = _num(previa.get("valor")), _num(vta)
    return (previa.get("modo_integrado") is True and previa.get("disponivel") is True
            and previa.get("oficial") is True and previa.get("homologada") is True
            and None not in (a, b) and abs(a - b) <= TOLERANCIA)
