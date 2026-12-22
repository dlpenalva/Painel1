"""Conferência econômica do bloco M:R do Financeiro — Cl8us 12.43 / Coleta 12.24.

Até a revisão b5b779a, qualquer preenchimento em ``financeiro!M:P`` (até um zero)
desligava as conferências do caminho principal (``BT2``/``BD2``) sem outra no
lugar: o VTA saía mesmo com pagamentos, saldo e contrato incompatíveis.

Composição das parcelas (nada é somado por analogia):

* pago (C), não pago (M) e dedução definitiva (O) são partes disjuntas da MESMA
  execução, no preço de pagamento, sem o reajuste em apuração: P + N + G = base
  executada. A dedução não integra o VTA, mas o serviço foi executado e saiu do
  saldo; por isso entra na conferência;
* saldo remanescente (posição física no corte) é o que não foi executado;
* saldo comprometido (P) é parte do saldo: não entra na soma;
* retroativo reconhecido e potencial são reajuste, não base: não entram;
* ajustes e complementos autorizados (``RESULTADOS_DETALHE``) são declarados em
  ``R77`` como não contidos no pago, no pendente nem no saldo: não entram. Se
  forem usados para explicar execução faltante, a conferência acusa a diferença.

Duas bases, as mesmas do caminho principal:

* CONTRATO — só C1, pagamentos a preços originais (BE201 = 1) e sem aditivos:
  execução + saldo físico a preços originais = contrato original (B20);
* PERIODO — demais casos: execução informada desde a abertura do ciclo vigente =
  consumo físico do período valorizado ao preço pago (``BE``, com os reajustes já
  formalizados). Aditivos já integram o consumo físico (B + I - C).

Sem elementos para comparar: INDISPONIVEL (o VTA não é emitido), com orientação.
Igualdade ao centavo; nenhuma tolerância. Não se aplica à fonte "Último VTA
formalizado" nem ao C0, como no caminho principal.
"""
from __future__ import annotations

from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any

MARCADOR = "MR_CONFERENCIA_1243"
MODO_FORMALIZADO = "Último VTA formalizado"
CENT = Decimal("0.01")


def _dinheiro(ref: str) -> str:
    return f'"R$ "&TEXT({ref},"#.##0,00")'


def _formulas() -> dict[str, str]:
    foto = "INDEX(parametros!$I$2:$I$6,$T$20+1)"
    corte = "CONTROLE!$B$3"
    a, c, m, o = (f"financeiro!${x}$2:${x}$73" for x in "ACMO")
    mes = f"DATE(YEAR({foto}),MONTH({foto}),1)"
    ini = f"IF(DAY({foto})=1,{mes},EDATE({mes},1))"
    fim = f"EDATE(DATE(YEAR({corte}),MONTH({corte}),1),1)"

    def somas(desde, ate, cols=(c, m, o)):
        return "+".join(f'SUMIFS({x},{a},">="&{desde},{a},"<"&{ate})' for x in cols)

    bo, vu = "itens_Remanesc!$BO$2:$BO$200", "itens_Remanesc!$C$2:$C$200"
    contrato, orientacao = '$CF$2="CONTRATO"', "Confira os pagamentos (C), o não pago (M), as deduções (O) e as quantidades em CICLO_EM_EXECUCAO, todos na mesma data de corte. "
    parcelas = (f'"Pagos: "&{_dinheiro("$AL$10")}&". Executado e não pago: "&{_dinheiro("$AL$4")}&". Deduções: "&{_dinheiro("$AL$7")}')
    return {
        "CF1": MARCADOR,
        "CF2": (f'=IF($AL$2=0,"",IF(OR($B$4<>"Financeiro",CONTROLE!$G$17="{MODO_FORMALIZADO}",$T$20=0),"NAO SE APLICA",'
                'IFERROR(IF(AND($T$20=1,$BE$201=1,$BH$2=0,$CF$10>0),"CONTRATO","PERIODO"),"PERIODO")))'),
        # Execução informada (pago + não pago + dedução), sem reajuste em apuração.
        "CF3": f'=IF($CF$2="","",IFERROR(IF({contrato},ROUND($AL$10+$AL$4+$AL$7,2),ROUND({somas(ini, fim)},2)),""))',
        "CF4": f'=IF({contrato},IFERROR(ROUND(SUMPRODUCT($AQ$2:$AQ$200,{vu}),2),""),"")',
        "CF5": (f'=IF($CF$2="","",IFERROR(IF({contrato},$B$20,ROUND(SUM($BE$2:$BE$200)+IF($BE$201=1,SUMPRODUCT({bo},{vu}),'
                f'SUMPRODUCT({bo},ROUND({vu}*$BE$201,2))),2)),""))'),
        "CF6": f'=IFERROR(IF(AND(ISNUMBER($CF$3),ISNUMBER($CF$5)),ROUND($CF$3+IF({contrato},$CF$4,0)-$CF$5,2),""),"")',
        "CF7": ('=IFERROR(AND($AL$19=1,ISNUMBER($AL$3),ISNUMBER($AL$10),ROUND($AL$10-N($D$20),2)=0,'
                f'ROUND({somas("parametros!$C$2", fim, (m, o))}-$AL$4-$AL$7,2)=0,ISNUMBER($CF$6),'
                f'OR({contrato},AND(ISNUMBER({foto}),{foto}<={corte},ISNUMBER($BE$201),$BD$9=TRUE))),FALSE)'),
        "CF8": ('=IF($CF$2="","",IF($CF$2="NAO SE APLICA","OK",IF($CF$7<>TRUE,"INDISPONIVEL",'
                'IF($CF$6=0,"OK","DIVERGENTE"))))'),
        "CF9": (f'=IF($CF$8="DIVERGENTE","CORREÇÃO NECESSÁRIA — VTA indisponível: as informações complementares do financeiro não fecham. "&{parcelas}&'
                f'IF({contrato},". Saldo físico a preços originais: "&{_dinheiro("$CF$4")}&". Contrato original: "&{_dinheiro("$CF$5")}&". Diferença (soma menos contrato): "&{_dinheiro("$CF$6")},'
                f'". Desde a abertura do ciclo, execução informada: "&{_dinheiro("$CF$3")}&"; consumo físico ao preço pago: "&{_dinheiro("$CF$5")}&". Diferença (informada menos física): "&{_dinheiro("$CF$6")})&'
                f'". {orientacao}"&"O saldo comprometido (P) já faz parte do saldo. O retroativo calculado permanece disponível para conferência.",'
                'IF(AND($CF$8="INDISPONIVEL",$AL$19=1,ISNUMBER($AL$3)),"CORREÇÃO NECESSÁRIA — VTA indisponível: não há elementos para comparar a execução informada com o consumo físico. "&'
                '"Confira a data da abertura física (parametros, coluna I), as quantidades de referência em itens_Remanesc, os reajustes anteriores em parametros e se há valores antes do início do contrato.",""))'),
        # Movimento financeiro desde o mês da abertura (mesma condição de BD2).
        "CF10": f'=IF($AL$2=0,0,IFERROR({somas(mes, fim)},0))',
    }


def instalar_conferencia_mr(wb) -> None:
    m, rs = wb["MEMORIA_RESULTADOS"], wb["RESULTADOS"]
    if m["CF1"].value == MARCADOR:
        return
    if any(m[f"CF{r}"].value is not None for r in range(1, 201)):
        raise ValueError("Área técnica da conferência M:R ocupada.")
    for addr, formula in _formulas().items():
        m[addr] = formula
    m.column_dimensions["CF"].hidden = True
    antes, gate = m["AL9"].value, '=IF($AL$2=0,"INATIVO",IFERROR(IF(AND('
    if not isinstance(antes, str) or not antes.startswith(gate):
        raise ValueError("MEMORIA_RESULTADOS!AL9 fora do formato homologado.")
    m["AL9"] = f'{gate}$CF$8="OK",{antes[len(gate):]}'
    # O retroativo reconhecido depende só dos pagamentos: não some com a divergência.
    if m["AL20"].value != '=IF($AL$9="OK",ROUND($AL$3-$AL$10,2),"")':
        raise ValueError("MEMORIA_RESULTADOS!AL20 fora do formato homologado.")
    m["AL20"] = '=IF(OR($AL$9="OK",$CF$8="DIVERGENTE"),ROUND($AL$3-$AL$10,2),"")'
    ref = "MEMORIA_RESULTADOS!$CF$9"
    rs["C13"] = f'=IF({ref}<>"",{ref},{rs["C13"].value[1:]})'


# --------------------------------------------------------------------- Python

def _data(v: Any) -> date | None:
    return v.date() if isinstance(v, datetime) else v if isinstance(v, date) else None


def _q(v: Decimal) -> Decimal:
    return v.quantize(CENT, rounding=ROUND_HALF_UP)


def _dec(v: Any) -> Decimal:
    if isinstance(v, bool) or not isinstance(v, (int, float, Decimal)):
        raise ValueError("valor ausente")
    d = Decimal(str(v))
    if not d.is_finite():
        raise ValueError("valor inválido")
    return d


def _reais(v: Decimal) -> str:
    return ("-" if v < 0 else "") + "R$ " + f"{abs(v):,.2f}".translate(str.maketrans(",.", ".,"))


def _id(v: Any) -> str:
    return str(v if v is not None else "").strip().casefold()


def conferir_mr(wb, pos: dict[str, Any], corte: date, linhas: list[dict[str, Any]],
                saldo_itens: dict[str, Decimal], *, tem_aditivos: bool) -> dict[str, Any]:
    """Recalcula a identidade a partir das entradas, sem ler o resultado do Excel.

    ``linhas``: competência, pago, principal e dedução. ``saldo_itens``: quantidade
    no corte por item. Vale também para Coletas anteriores à conferência."""
    from _conferencia_vta_financeiro import fator_base_pagamento

    c, p, ir = wb["CONTROLE"], wb["parametros"], wb["itens_Remanesc"]
    ciclo = str(c["B2"].value or "")
    if c["G17"].value == MODO_FORMALIZADO or ciclo == "C0":
        return {"status": "OK", "modo": "NAO SE APLICA", "diferenca": None, "motivo": ""}
    indisponivel = {"status": "INDISPONIVEL", "modo": "PERIODO", "diferenca": None, "motivo": (
        "VTA indisponível: não há elementos para comparar a execução informada com o consumo físico. Confira a data da "
        "abertura física, as quantidades de referência, os reajustes anteriores e as datas dos valores.")}
    try:
        foto = _data(p.cell(int(ciclo[1]) + 2, 9).value)
        fator = fator_base_pagamento(wb, ciclo, foto) if foto else None
        inicio = _data(p["C2"].value)
        if any(x["data"] is None or not inicio <= x["data"] <= corte for x in linhas if x["total"]):
            return indisponivel
        if foto is None or foto > corte or fator is None:
            return indisponivel
        mes = foto.replace(day=1)
        desde = mes if foto.day == 1 else (mes + timedelta(days=32)).replace(day=1)
        movimento = sum((x["total"] for x in linhas if x["total"] and x["data"] >= mes), Decimal(0))
        cadastro = {}
        for r in range(2, 201):
            if ir.cell(r, 1).value not in (None, "", "TOTAL"):
                cadastro[_id(ir.cell(r, 1).value)] = r
        if ciclo == "C1" and fator == 1 and not tem_aditivos and movimento > 0:
            modo = "CONTRATO"
            informado = _q(sum((x["total"] for x in linhas), Decimal(0)))
            saldo = _q(sum((q * _dec(ir.cell(cadastro[i], 3).value) for i, q in saldo_itens.items()), Decimal(0)))
            referencia = _q(sum((_q(_dec(ir.cell(r, 2).value) * _dec(ir.cell(r, 3).value)) for r in cadastro.values()), Decimal(0)))
        else:
            modo, saldo = "PERIODO", Decimal(0)
            informado = _q(sum((x["total"] for x in linhas if x["total"] and x["data"] >= desde), Decimal(0)))
            fisico = Decimal(0)
            from _vta_referencia_financeiro_segura import _nascido_apos_foto
            for item in pos.get("itens") or []:
                r = cadastro[_id(item["item"])]
                na_foto = item.get("ciclo_referencia") == ciclo and _data(item.get("data_referencia")) == foto
                if not na_foto and not ("CICLO_EM_EXECUCAO" in wb.sheetnames and "posicao_contratual" in wb.sheetnames
                                        and _nascido_apos_foto(wb, r, r + 11, int(ciclo[1]), foto, corte)):
                    return indisponivel
                preco = _dec(ir.cell(r, 3).value)
                preco = preco if fator == 1 else _q(preco * fator)
                bo = ir[f"BO{r}"].value
                consumo = (_dec(item.get("remanescente_inicio")) + _dec(item.get("alteracoes_liquidas_periodo"))
                           - _dec(item.get("remanescente_atual")) + (_dec(bo) if bo not in (None, "") else 0))
                fisico += consumo * preco
            referencia = _q(fisico)
        dif = informado + saldo - referencia
    except (ValueError, TypeError, KeyError, IndexError, ArithmeticError):
        return indisponivel
    motivo = "" if not dif else (
        "VTA indisponível: as informações complementares do financeiro não fecham. Execução informada (pago + não pago + "
        f"deduções): {_reais(informado)}. " + (
            f"Saldo físico a preços originais: {_reais(saldo)}. Contrato original: {_reais(referencia)}. "
            if modo == "CONTRATO" else f"Consumo físico desde a abertura do ciclo, ao preço pago: {_reais(referencia)}. ")
        + f"Diferença: {_reais(dif)}. Confira financeiro e CICLO_EM_EXECUCAO na mesma data de corte. O saldo comprometido "
          "já faz parte do saldo; o retroativo calculado permanece disponível para conferência.")
    return {"status": "DIVERGENTE" if dif else "OK", "modo": modo, "diferenca": float(dif), "motivo": motivo,
            "informado": float(informado), "saldo_original": float(saldo), "referencia": float(referencia)}
