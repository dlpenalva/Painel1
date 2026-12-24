"""Abertura de ciclo no meio do mês — Financeiro, Cl8us 12.43 / Coleta 12.24.

Os pagamentos são mensais. Quando a fotografia de abertura cai no meio do mês, o
pagamento daquele mês reúne execução anterior e posterior a ela e não pode ser
repartido (nenhum rateio é admitido). Isso não é erro econômico: torna indisponível
só a comparação "desde a abertura", que é auxiliar.

Prova usada nesse caso, quando todos os pagamentos estão a preços originais
(``BE201 = 1``: nenhum reajuste anterior formalizado):

    pago até o corte + saldo físico no corte x preço original
        = (quantidade original + movimentos até o corte) x preço original

É a identidade já exigida no C1 (``BT5``), que não depende da data de abertura e
alcança também os ciclos anteriores. Igualdade ao centavo. Movimentos continuam
exigindo a prova própria (``BH3``). Com reajuste anterior já formalizado, os
pagamentos têm mais de uma base de preço e a soma não é comparável: segue a
comparação do ciclo e, se o mês da abertura impedir a separação, a mensagem diz
qual valor falta e indica a referência já admitida (último VTA formalizado).
"""
from __future__ import annotations

from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from typing import Any

MARCADOR = "ABERTURA_INTERMEDIARIA_1243"
FOTO = "INDEX(parametros!$I$2:$I$6,$T$20+1)"
CORTE = "CONTROLE!$B$3"


def movimentos_a_precos_originais(sinal=None) -> str:
    filtro = f',aditivos!$N$2:$N$200,"{sinal}0"' if sinal in ("<", ">") else ""
    return ('SUMPRODUCT(SUMIFS(aditivos!$N$2:$N$200,aditivos!$A$2:$A$200,itens_Remanesc!$A$2:$A$200,'
            f'aditivos!$B$2:$B$200,"<="&{CORTE}{filtro}),itens_Remanesc!$C$2:$C$200)')


def _reais(ref: str) -> str:
    return f'"R$ "&TEXT({ref},"#.##0,00")'


def instalar_abertura_intermediaria(wb) -> None:
    m, rs = wb["MEMORIA_RESULTADOS"], wb["RESULTADOS"]
    if m["CG1"].value == MARCADOR:
        return
    if any(m[f"CG{r}"].value is not None for r in range(1, 201)):
        raise ValueError("Área técnica da abertura intermediária ocupada.")
    mes = f"DATE(YEAR({FOTO}),MONTH({FOTO}),1)"
    fim = f"EDATE(DATE(YEAR({CORTE}),MONTH({CORTE}),1),1)"
    a, c = "financeiro!$A$2:$A$73", "financeiro!$C$2:$C$73"
    desde = f"IF(DAY({FOTO})=1,{mes},EDATE({mes},1))"
    formulas = {
        "CG1": MARCADOR,
        "CG2": (f'=IFERROR(AND($B$4="Financeiro",$BT$2<>TRUE,$T$20>=1,ISNUMBER({FOTO}),DAY({FOTO})<>1,$BE$201=1,$AL$2=0,'
                'CONTROLE!$G$17<>"Último VTA formalizado",$B$24="",$B$25="",N($N$263)=0,$T$48=0,OR($BH$2=0,$BH$3=TRUE)),FALSE)'),
        "CG3": f'=IF($CG$2,ROUND($B$20+{movimentos_a_precos_originais()},2),"")',
        "CG4": '=IF($CG$2,ROUND(SUMPRODUCT(CICLO_EM_EXECUCAO!$C$13:$C$211,itens_Remanesc!$C$2:$C$200),2),"")',
        "CG5": '=IF($CG$2,ROUND($D$20+$CG$4-$CG$3,2),"")',
        # Comparação do ciclo: pagamentos após o mês da abertura, do mês e consumo físico.
        "CG6": f'=IF($BD$2="BLOQUEADO",IFERROR(ROUND(SUMIFS({c},{a},">="&{desde},{a},"<"&{fim}),2),""),"")',
        "CG7": f'=IF($BD$2="BLOQUEADO",IFERROR(IF(DAY({FOTO})=1,0,ROUND(SUMIF({a},{mes},{c}),2)),""),"")',
        "CG8": '=IF($BD$2="BLOQUEADO",IFERROR(ROUND(SUM($BE$2:$BE$200),2),""),"")',
        "CG9": (
            '=IF(OR($BD$2<>"BLOQUEADO",$BT$2=TRUE,$BT$9>0,NOT(ISNUMBER($BT$3)),$BD$8<>TRUE,$BD$9<>TRUE),"",IF($CG$2=TRUE,IF($CG$5=0,"",'
            f'"CORREÇÃO NECESSÁRIA — VTA indisponível. Pagamentos: "&{_reais("$D$20")}&". Saldo físico a preços originais: "&{_reais("$CG$4")}'
            f'&". Contrato e movimentos a preços originais: "&{_reais("$CG$3")}&". Diferença (soma menos contrato): "&{_reais("$CG$5")}'
            '&". Confira financeiro, aditivos e CICLO_EM_EXECUCAO para a mesma data de corte. O retroativo calculado permanece disponível para conferência."),'
            'IF(NOT(AND(ISNUMBER($CG$6),ISNUMBER($CG$7),ISNUMBER($CG$8))),"",IF($CG$6=$CG$8,"",IF(AND($CG$8>$CG$6,$CG$8<=$CG$6+$CG$7),'
            f'"INFORMAÇÃO INSUFICIENTE — VTA indisponível. O pagamento da competência "&TEXT({mes},"mm/aaaa")&", de "&{_reais("$CG$7")}'
            f'&", reúne execução anterior e posterior à abertura de "&TEXT({FOTO},"dd/mm/aaaa")&" e os pagamentos têm mais de uma base de preço. "&'
            '"Não é erro de preenchimento e nada foi rateado. Se houver VTA já formalizado, use essa referência em CONTROLE. '
            'O retroativo calculado permanece disponível para conferência.",'
            f'"CORREÇÃO NECESSÁRIA — VTA indisponível. Desde a abertura do ciclo, pagamentos: "&{_reais("$CG$6")}&"; consumo físico ao preço pago: "&{_reais("$CG$8")}'
            f'&". Diferença (pagamentos menos consumo): "&{_reais("$CG$6-$CG$8")}&". Confira financeiro e as quantidades em itens_Remanesc e CICLO_EM_EXECUCAO. '
            'O retroativo calculado permanece disponível para conferência.")))))'),
    }
    for addr, formula in formulas.items():
        if any(len(t) > 255 for t in formula.split('"')[1::2]):
            raise ValueError(f"Texto de {addr} excede o limite do Excel.")
        m[addr] = formula
    m.column_dimensions["CG"].hidden = True
    bd7 = m["BD7"].value
    if not isinstance(bd7, str) or not bd7.startswith("=IF($BT$2,"):
        raise ValueError("MEMORIA_RESULTADOS!BD7 fora do formato homologado.")
    m["BD7"] = f'=IF($CG$2,IFERROR(AND(ISNUMBER($BT$3),$CG$5=0,ROUND($D$20+$B$21-$BT$3,2)=0),FALSE),{bd7[1:]})'
    ref = "MEMORIA_RESULTADOS!$CG$9"
    rs["C13"] = f'=IF({ref}<>"",{ref},{rs["C13"].value[1:]})'


def _dec(v: Any) -> Decimal:
    if isinstance(v, bool) or not isinstance(v, (int, float, Decimal)):
        raise ValueError("valor ausente")
    return Decimal(str(v))


def contrato_a_precos_originais(wb, corte: date) -> Decimal:
    """Quantidade original + movimentos até o corte, a preços originais (entradas)."""
    from _conferencia_vta_financeiro import _data

    ir, ad = wb["itens_Remanesc"], wb["aditivos"]
    q = lambda v: v.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    ident = lambda v: str(v if v is not None else "").strip().casefold()
    precos, total = {}, Decimal(0)
    for r in range(2, 201):
        i = ident(ir.cell(r, 1).value)
        if not i or i == "total":
            continue
        precos[i] = _dec(ir.cell(r, 3).value)
        b = ir.cell(r, 2).value
        total += q((_dec(b) if b not in (None, "") else Decimal(0)) * precos[i])
    mov = Decimal(0)
    for r in range(2, 201):
        i, d = ident(ad.cell(r, 1).value), _data(ad.cell(r, 2).value)
        if i and d and d <= corte:
            mov += _dec(ad.cell(r, 14).value) * precos[i]
    return q(total + mov)
