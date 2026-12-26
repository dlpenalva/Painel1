"""Conferência econômica do bloco M:R do Financeiro — Cl8us 12.43 / Coleta 12.24.

Até a revisão b5b779a, qualquer preenchimento em ``financeiro!M:P`` (até um zero)
desligava as conferências do caminho principal (``BT2``/``BD2``) sem outra no
lugar: o VTA saía mesmo com pagamentos, saldo e contrato incompatíveis.

Composição das parcelas (nada é somado por analogia):

* pago (C) e não pago (M) são partes disjuntas da execução, no preço de
  pagamento, sem o reajuste em apuração. A dedução definitiva (O) só integra essa
  soma quando o fiscal confirma que o serviço foi executado e a quantidade já
  saiu do saldo (``financeiro!K11``); ela não integra o VTA em nenhum caso;
* saldo remanescente (posição física no corte) é o que não foi executado;
* saldo comprometido (P) é parte do saldo: não entra na soma;
* retroativo reconhecido e potencial são reajuste, não base: não entram;
* ajustes e complementos autorizados (``RESULTADOS_DETALHE``) são declarados em
  ``R77`` como não contidos no pago, no pendente nem no saldo: não entram. Se
  forem usados para explicar execução faltante, a conferência acusa a diferença.

Duas bases, as mesmas do caminho principal:

* CONTRATO — pagamentos a preços originais (BE201 = 1), no C1 sem movimentos ou
  em qualquer ciclo com abertura no meio do mês (ver ``_abertura_intermediaria_1243``):
  execução + saldo físico a preços originais = contrato (B20) + movimentos;
* PERIODO — demais casos: execução informada desde a abertura do ciclo vigente =
  consumo físico do período valorizado ao preço pago (``BE``, com os reajustes já
  formalizados). Aditivos já integram o consumo físico (B + I - C).

No modo PERIODO com abertura no meio do mês, o valor desse mês não é repartível:
se a falta cabe nele, é informação insuficiente, e não divergência.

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
TEXTO_NAO_SE_APLICA = "Conferência entre consumo e pagamentos não aplicável: a apuração parte do último VTA formalizado."
TEXTO_PERIODO = ("Conferência do ciclo vigente aprovada. A execução anterior à abertura vem do histórico financeiro informado e "
                 "não foi comparada ao consumo físico: ")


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

    from _abertura_intermediaria_1243 import movimentos_a_precos_originais
    bo, vu = "itens_Remanesc!$BO$2:$BO$200", "itens_Remanesc!$C$2:$C$200"
    contrato, orientacao = '$CF$2="CONTRATO"', "Confira os pagamentos (C), o não pago (M), as deduções (O) e as quantidades em CICLO_EM_EXECUCAO, todos na mesma data de corte. "
    inicio_contrato = "DATE(YEAR(parametros!$C$2),MONTH(parametros!$C$2),1)"
    parcelas = (f'"Pagos: "&{_dinheiro("$AL$10")}&". Executado e não pago: "&{_dinheiro("$AL$4")}&". Deduções: "&{_dinheiro("$AL$7")}')
    return {
        "CF1": MARCADOR,
        "CF2": (f'=IF($AL$2=0,"",IF(OR($B$4<>"Financeiro",CONTROLE!$G$17="{MODO_FORMALIZADO}",$T$20=0),"NAO SE APLICA",'
                f'IFERROR(IF(AND($BE$201=1,OR(DAY({foto})<>1,AND($T$20=1,$BH$2=0,$CF$10>0))),"CONTRATO","PERIODO"),"PERIODO")))'),
        # Execução informada (pago + não pago + dedução), sem reajuste em apuração.
        "CF3": f'=IF($CF$2="","",IFERROR(IF({contrato},ROUND($AL$10+$AL$4+$AL$7,2),ROUND({somas(ini, fim)},2)),""))',
        "CF4": f'=IF({contrato},IFERROR(ROUND(SUMPRODUCT($AQ$2:$AQ$200,{vu}),2),""),"")',
        "CF5": (f'=IF($CF$2="","",IFERROR(IF({contrato},ROUND($B$20+{movimentos_a_precos_originais()},2),ROUND(SUM($BE$2:$BE$200)+IF($BE$201=1,SUMPRODUCT({bo},{vu}),'
                f'SUMPRODUCT({bo},ROUND({vu}*$BE$201,2))),2)),""))'),
        "CF6": f'=IFERROR(IF(AND(ISNUMBER($CF$3),ISNUMBER($CF$5)),ROUND($CF$3+IF({contrato},$CF$4,0)-$CF$5,2),""),"")',
        "CF7": ('=IFERROR(AND($AL$19=1,ISNUMBER($AL$3),ISNUMBER($AL$10),ROUND($AL$10-N($D$20),2)=0,'
                f'ROUND({somas(inicio_contrato, fim, (m, o))}-$AL$4-$AL$7,2)=0,ISNUMBER($CF$6),'
                f'OR({contrato},AND(ISNUMBER({foto}),{foto}<={corte},ISNUMBER($BE$201),$BD$9=TRUE))),FALSE)'),
        "CF8": ('=IF($CF$2="","",IF($CF$2="NAO SE APLICA","OK",IF(OR($CF$7<>TRUE,$CF$12<>""),"INDISPONIVEL",'
                'IF($CF$6=0,"OK",IF(AND($CF$6<0,$CF$6+N($CF$11)>=0),"INDISPONIVEL","DIVERGENTE")))))'),
        "CF9": (f'=IF($CF$8="DIVERGENTE","CORREÇÃO NECESSÁRIA — VTA não validado: as informações complementares do financeiro não fecham. "&{parcelas}&'
                f'IF({contrato},". Saldo físico a preços originais: "&{_dinheiro("$CF$4")}&IF($BH$2=0,". Contrato original: ",". Contrato e movimentos a preços originais: ")&{_dinheiro("$CF$5")}&". Diferença (soma menos contrato): "&{_dinheiro("$CF$6")},'
                f'". Desde a abertura do ciclo, execução informada: "&{_dinheiro("$CF$3")}&"; consumo físico ao preço pago: "&{_dinheiro("$CF$5")}&". Diferença (informada menos física): "&{_dinheiro("$CF$6")})&'
                f'". {orientacao}"&"O saldo comprometido (P) já faz parte do saldo. O retroativo calculado permanece disponível para conferência.",'
                'IF(AND($CF$8="INDISPONIVEL",$CF$12<>""),IF($CF$12="NAO",'
                '"CORREÇÃO NECESSÁRIA — VTA indisponível: K11 não confirma a natureza da dedução. Preserve o valor e confira no documento se a quantidade saiu do saldo. O retroativo calculado permanece disponível.",'
                '"INFORMAÇÃO INSUFICIENTE — VTA indisponível: há dedução na coluna O do financeiro sem confirmação. Responda em financeiro!K11 se o serviço foi executado e a quantidade já saiu do saldo. O retroativo calculado permanece disponível."),'
                f'IF(AND($CF$8="INDISPONIVEL",$CF$7=TRUE),"INFORMAÇÃO INSUFICIENTE — VTA indisponível. Os valores da competência "&TEXT({mes},"mm/aaaa")&", de "&{_dinheiro("$CF$11")}&'
                f'", reúnem execução anterior e posterior à abertura de "&TEXT({foto},"dd/mm/aaaa")&" e há mais de uma base de preço. Não é erro de preenchimento e nada foi rateado. "&'
                '"Se houver VTA já formalizado, use essa referência em CONTROLE. O retroativo calculado permanece disponível para conferência.",'
                'IF(AND($CF$8="INDISPONIVEL",$AL$19=1,ISNUMBER($AL$3)),"CORREÇÃO NECESSÁRIA — VTA indisponível: não há elementos para comparar a execução informada com o consumo físico. "&'
                '"Confira a data da abertura física (parametros, coluna I), as quantidades de referência em itens_Remanesc, os reajustes anteriores em parametros e se há valores antes do início do contrato.",""))))'),
        # Movimento financeiro desde o mês da abertura (mesma condição de BD2).
        "CF10": f'=IF($AL$2=0,0,IFERROR({somas(mes, fim)},0))',
        # Valores do mês da abertura intermediária: não repartíveis (só PERIODO).
        "CF11": f'=IFERROR(IF(AND($CF$2="PERIODO",DAY({foto})<>1),ROUND({somas(mes, f"EDATE({mes},1)")},2),0),0)',
        # Dedução informada e ainda não confirmada, ou de serviço não executado.
        "CF12": ('=IF(OR($CF$2="",$CF$2="NAO SE APLICA",SUM(financeiro!$O$2:$O$73)=0,financeiro!$K$11="Sim"),"",'
                 'IF(OR(financeiro!$K$11="Nao",financeiro!$K$11="Não"),"NAO","PENDENTE"))'),
    }


def instalar_conferencia_mr(wb) -> None:
    m, rs = wb["MEMORIA_RESULTADOS"], wb["RESULTADOS"]
    if m["CF1"].value == MARCADOR:
        return
    if any(m[f"CF{r}"].value is not None for r in range(1, 201)):
        raise ValueError("Área técnica da conferência M:R ocupada.")
    for addr, formula in _formulas().items():
        if any(len(t) > 255 for t in formula.split('"')[1::2]):
            raise ValueError(f"Texto de {addr} excede o limite do Excel.")
        m[addr] = formula
    m.column_dimensions["CF"].hidden = True
    antes, gate = m["AL9"].value, '=IF($AL$2=0,"INATIVO",IFERROR(IF(AND('
    if not isinstance(antes, str) or not antes.startswith(gate):
        raise ValueError("MEMORIA_RESULTADOS!AL9 fora do formato homologado.")
    m["AL9"] = f'{gate}$CF$8="OK",{antes[len(gate):]}'
    # O retroativo reconhecido depende só dos pagamentos: não some com a divergência.
    if m["AL20"].value != '=IF($AL$9="OK",ROUND($AL$3-$AL$10,2),"")':
        raise ValueError("MEMORIA_RESULTADOS!AL20 fora do formato homologado.")
    m["AL20"] = '=IF(OR($AL$9="OK",$CF$8="DIVERGENTE",$CF$9<>""),ROUND($AL$3-$AL$10,2),"")'
    # W66 e a execução corrente consideram somente valores pagos. Na posição
    # do corte, acrescente o principal pendente e seu reajuste uma única vez.
    atual = m["W50"].value
    if not atual.endswith(",2))"):
        raise ValueError("Fórmula de posição atual W50 fora do formato homologado.")
    m["W50"] = (atual[:-4] + '+IF(AND($B$4="Financeiro",$AL$9="OK",'
                'CICLO_EM_EXECUCAO!$D$5=CONTROLE!$B$3),$AL$4+$AL$5,0),2))')
    ref = "MEMORIA_RESULTADOS!$CF$9"
    rs["C13"] = f'=IF({ref}<>"",{ref},{rs["C13"].value[1:]})'
    # Aviso "não foi possível conferir" (12.38) só quando nenhuma conferência
    # equivalente foi concluída; caso contrário, diz o que foi e o que não foi conferido.
    aviso = m["BQ22"].value
    if not isinstance(aviso, str) or not aviso.startswith("="):
        raise ValueError("MEMORIA_RESULTADOS!BQ22 fora do formato homologado.")
    from _conferencias_execucao import CE_MOTIVOS
    motivo = "".join(f'IF($BQ$17="{c}","{t}",' for c, t in CE_MOTIVOS.items()) + '""' + ")" * len(CE_MOTIVOS)
    m["CF13"] = ('=IF(OR($B$4<>"Financeiro",$BQ$16<>"NAO_CONFERIVEL"),"",IF(AND($AL$2>0,$AL$9="OK"),$CF$2,'
                 'IF($BD$2="ATUAL",IF(OR($BT$2=TRUE,$CG$2=TRUE),"CONTRATO","PERIODO"),"")))')
    m["BQ22"] = (f'=IF($CF$13="CONTRATO","",IF($CF$13="NAO SE APLICA","{TEXTO_NAO_SE_APLICA}",IF($CF$13="PERIODO",'
                 f'"{TEXTO_PERIODO}"&{motivo}&".",{aviso[1:]})))')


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
        inicio = _data(p["C2"].value).replace(day=1)
        from _confirmacao_deducao_1243 import confirmacao
        deducao, resposta = sum((x.get("deducao") or 0 for x in linhas), Decimal(0)), confirmacao(wb)
        if deducao and resposta in ("Nao", ""):
            return {**indisponivel, "motivo": (
                "VTA indisponível: K11 não confirma a natureza da dedução. Preserve o valor e confira se a quantidade "
                "continua no saldo ou já saiu dele, conforme o documento." if resposta == "Nao" else
                "VTA indisponível: há dedução na coluna O do financeiro sem confirmação. Responda em financeiro!K11 se o "
                "serviço foi executado e a quantidade já saiu do saldo.")}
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
        if fator == 1 and (foto.day != 1 or (ciclo == "C1" and not tem_aditivos and movimento > 0)):
            modo = "CONTRATO"
            informado = _q(sum((x["total"] for x in linhas), Decimal(0)))
            saldo = _q(sum((q * _dec(ir.cell(cadastro[i], 3).value) for i, q in saldo_itens.items()), Decimal(0)))
            from _abertura_intermediaria_1243 import contrato_a_precos_originais
            referencia = contrato_a_precos_originais(wb, corte)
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
        do_mes = sum((x["total"] for x in linhas if x["total"] and x["data"] == mes), Decimal(0))
        if modo == "PERIODO" and foto.day != 1 and dif < 0 <= dif + do_mes:
            return {**indisponivel, "motivo": (
                f"VTA indisponível por falta de informação: os valores da competência {mes:%m/%Y}, de {_reais(do_mes)}, reúnem "
                f"execução anterior e posterior à abertura de {foto:%d/%m/%Y} e há mais de uma base de preço. Nada foi "
                "rateado. Se houver VTA já formalizado, use essa referência em CONTROLE.")}
    except (ValueError, TypeError, KeyError, IndexError, ArithmeticError):
        return indisponivel
    motivo = "" if not dif else (
        "VTA não validado: as informações complementares do financeiro não fecham. Execução informada (pago + não pago + "
        f"deduções): {_reais(informado)}. " + (
            f"Saldo físico a preços originais: {_reais(saldo)}. Contrato e movimentos a preços originais: {_reais(referencia)}. "
            if modo == "CONTRATO" else f"Consumo físico desde a abertura do ciclo, ao preço pago: {_reais(referencia)}. ")
        + f"Diferença: {_reais(dif)}. Confira financeiro e CICLO_EM_EXECUCAO na mesma data de corte. O saldo comprometido "
          "já faz parte do saldo; o retroativo calculado permanece disponível para conferência.")
    return {"status": "DIVERGENTE" if dif else "OK", "modo": modo, "diferenca": float(dif), "motivo": motivo,
            "informado": float(informado), "saldo_original": float(saldo), "referencia": float(referencia)}


def situar_conferencia(wb, leitura: dict[str, Any]) -> None:
    """Web: não repetir "não foi possível conferir" onde a conferência aplicável ao
    caminho processado foi concluída. O estado técnico (prova dupla) não muda."""
    from _confirmacao_deducao_1243 import aviso_coleta_anterior
    aviso = aviso_coleta_anterior(wb)
    if aviso:
        leitura.setdefault("avisos", []).append(aviso)
    conf, m = leitura.get("conferencia_economica") or {}, wb["MEMORIA_RESULTADOS"]
    mr = (leitura.get("financeiro_pendente") or {}).get("conferencia_mr") or {}
    if mr.get("modo") == "CONTRATO" and mr.get("diferenca") is not None:
        fp = leitura["financeiro_pendente"]
        conf.update(quadro_fiscal=True, base_original=mr["referencia"], saldo_original=mr["saldo_original"],
                    fisico=round(mr["referencia"] - mr["saldo_original"], 2), execucao=mr["informado"],
                    diferenca=mr["diferenca"], pago=fp.get("pago"), pendente=fp.get("principal_pendente"),
                    deducao=fp.get("glosa"), comprometido=fp.get("saldo_comprometido"),
                    data_referencia=str(_data(wb["CICLO_EM_EXECUCAO"]["D5"].value) or ""),
                    corte=str(_data(wb["CONTROLE"]["B3"].value) or ""),
                    cobertura=str(_data(wb["CONTROLE"]["B3"].value) or ""))
        if mr["status"] == "DIVERGENTE":
            from _conferencia_fiscal_1243 import FISICO, FINANCEIRO
            conf.update(status="PENDENTE", impede_formalizacao=True, mensagem=mr["motivo"],
                        titulo="Conferência entre o consumo dos itens e o financeiro",
                        orientacao=FISICO if mr["diferenca"] < 0 else FINANCEIRO)
    temporal = (leitura.get("auditoria_c4_referencia") or {}).get("temporal") or {}
    if temporal.get("quadro_fiscal"):
        conf.update(temporal["quadro_fiscal"])
    if conf.get("status") != "NAO_CONFERIVEL" or m["B4"].value != "Financeiro" or m["CF1"].value != MARCADOR:
        return
    pendente = leitura.get("financeiro_pendente") or {}
    if pendente.get("ativo"):
        modo = (pendente.get("conferencia_mr") or {}).get("modo") if pendente.get("disponivel") else None
    elif ((leitura.get("auditoria_c4_referencia") or {}).get("temporal") or {}).get("status") == "ATUAL":
        modo = "CONTRATO" if m["BT2"].value is True or m["CG2"].value is True else "PERIODO"
    else:
        modo = None
    if modo is None:
        return
    conf["situacao"] = {"CONTRATO": "APROVADA", "PERIODO": "APROVADA_NO_CICLO"}.get(modo, "NAO_SE_APLICA")
    conf["texto_situacao"] = {
        "CONTRATO": "Conferência econômica aprovada: a execução e o saldo físico recompõem o contrato a preços originais.",
        "PERIODO": TEXTO_PERIODO + str(conf.get("motivo") or "").strip() + ".",
    }.get(modo, TEXTO_NAO_SE_APLICA)
