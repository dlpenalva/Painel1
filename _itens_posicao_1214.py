"""Itens Consumidos: posição de CICLO_EM_EXECUCAO na composição oficial (12.14).

Quando a posição do ciclo vigente é válida, completa e temporalmente
compatível com a data de corte, o saldo remanescente oficial do método passa a
ser o saldo MEDIDO no corte (``MEMORIA_RESULTADOS!AL11``: quantidade da
posição + aditivos posteriores − consumo comprovado até o corte, valorizada
pelo VU atualizado de cada item), em lugar do saldo derivado
(``D33`` = Σ (contratado − consumido) × VU original × fator vigente).

Ausência de dupla contagem: a execução continua sendo o consumo declarado em
itens_Consumidos até o corte (``F20``); o saldo medido só é adotado quando,
item a item, coincide com contratado − consumido declarado (|dif| ≤ 0,005).
Sem posição comparável, preserva-se o saldo derivado do consumo declarado.
Havendo contradição quantitativa comprovada, nenhuma das duas fontes é
promovida: A3N bloqueia saldo e VTA oficiais, mantendo ambas para auditoria. Financeiro, PCs e Itens não são forçados a coincidir:
cada método mantém sua base econômica.
"""
from __future__ import annotations

from datetime import date, datetime
from typing import Any
from _versao import COLETA_VERSOES_MOTOR_1214

COLUNA_DIFERENCA = "BA"
CELULA_PROVA = "BB2"
TOLERANCIA_QTD = 0.005
MOTIVO_A3N = ("VTA Itens Consumidos não emitido: posição física e saldo declarado "
              "divergem no corte, ou as provas Excel e Python divergem. "
              "Confira as quantidades por item e recalcule. Nenhum saldo é oficial.")
CAMPOS_A3N = frozenset({"QTD_REM_OFICIAL", "REM_BASE_OFICIAL", "REM_ATUALIZADO_OFICIAL", "VTA_FINAL"})


def _formula_diferenca(r: int) -> str:
    ident = f"itens_Remanesc!$A{r}"
    cons = "itens_Consumidos!$A$2:$A$200"
    declarado = (f"SUMIFS(itens_Consumidos!$B$2:$B$200,{cons},{ident})"
                 f"-SUMIFS(itens_Consumidos!$O$2:$O$200,{cons},{ident})")
    unico = (f'COUNTIF({cons},{ident})=1,'
             f'COUNTIFS({cons},{ident},itens_Consumidos!$Q$2:$Q$200,"OK")=1')
    return (f'=IFERROR(IF({ident}="","",IF(AND(ISNUMBER($AQ{r}),{unico}),'
            f'ROUND($AQ{r}-({declarado}),4),"INVALIDO")),"INVALIDO")')


def formula_prova_itens() -> str:
    col = COLUNA_DIFERENCA
    itens = 'COUNTIF(itens_Remanesc!$A$2:$A$200,"<>")'
    pos = "CICLO_EM_EXECUCAO!"
    return (
        '=IFERROR(IF(AND($B$4="Itens",$T$48=0,$AL$18=1,$AL$19=1,'
        f'{pos}$C$3=CONTROLE!$B$2,ISNUMBER({pos}$A$9),ISNUMBER({pos}$D$5),'
        f'ISNUMBER({pos}$F$3),ISNUMBER({pos}$H$3),{pos}$D$5>={pos}$F$3,'
        f'{pos}$D$5<=CONTROLE!$B$3,CONTROLE!$B$3<={pos}$H$3,'
        f'{itens}>0,COUNT(${col}$2:${col}$200)={itens},'
        f'COUNTIF(itens_Consumidos!$A$2:$A$200,"<>")={itens},'
        # Tolerância concatenada ao critério: o literal "<-0.005" seria lido
        # com o separador decimal do Excel (pt-BR: texto) e contaria as "".
        f'COUNTIF(${col}$2:${col}$200,">"&{TOLERANCIA_QTD})'
        f'+COUNTIF(${col}$2:${col}$200,"<"&-{TOLERANCIA_QTD})=0),1,0),0)'
    )


def formula_conflito_itens() -> str:
    """A3N: diferença real, nunca ausência ou falta de base comparável.

    Repete somente as precondições temporais e econômicas da prova BB2.
    BA contém a diferença por item (não a soma). Diferenças de sinais
    opostos não se anulam. Não se aplica à fonte incremental independente.
    """
    col = COLUNA_DIFERENCA
    pos = "CICLO_EM_EXECUCAO!"
    return (
        '=IF(AND($B$4="Itens",CONTROLE!$G$17<>"Último VTA formalizado"),'
        'IFERROR(IF(AND($T$48=0,$AL$18=1,$AL$19=1,'
        f'{pos}$C$3=CONTROLE!$B$2,ISNUMBER({pos}$A$9),ISNUMBER({pos}$D$5),'
        f'ISNUMBER({pos}$F$3),ISNUMBER({pos}$H$3),{pos}$D$5>={pos}$F$3,'
        f'{pos}$D$5<=CONTROLE!$B$3,CONTROLE!$B$3<={pos}$H$3,'
        f'COUNTIF(${col}$2:${col}$200,">"&{TOLERANCIA_QTD})'
        f'+COUNTIF(${col}$2:${col}$200,"<"&-{TOLERANCIA_QTD})>0),'
        '"BLOQUEADO","OK"),"BLOQUEADO"),"OK")'
    )


_D35_HOMOLOGADO = 'IF($B$4="Itens",D33,"")'
_D35_NOVO = 'IF($B$4="Itens",IF($BB$2=1,$AL$11,D33),"")'


def aplicar_prioridade_itens(wb) -> None:
    """Instala a prova e a seleção do saldo medido (idempotente, fail-closed)."""
    mem = wb["MEMORIA_RESULTADOS"]
    for celula in ("AL11", "AL18", "AL19", "AQ2"):
        if mem[celula].data_type != "f":
            raise ValueError("Reconstrução do saldo no corte ausente; integração de Itens não aplicada.")
    d35 = str(mem["D35"].value or "")
    if _D35_NOVO in d35:
        return
    if d35.count(_D35_HOMOLOGADO) != 1:
        raise ValueError("MEMORIA_RESULTADOS!D35 fora do formato homologado.")
    col = COLUNA_DIFERENCA
    if (any(mem[f"{col}{r}"].value is not None for r in range(1, 201))
            or mem["BB1"].value is not None or mem[CELULA_PROVA].value is not None):
        raise ValueError("Área técnica da posição de Itens ocupada.")
    mem[f"{col}1"] = "ITENS_DIF_QTD_CORTE_X_DECLARADO"
    for r in range(2, 201):
        mem[f"{col}{r}"] = _formula_diferenca(r)
    mem["BB1"] = "ITENS_POSICAO_OFICIAL"
    mem[CELULA_PROVA] = formula_prova_itens()
    for c in (col, "BB"):
        mem.column_dimensions[c].hidden = True
    mem["D35"] = d35.replace(_D35_HOMOLOGADO, _D35_NOVO)
    det = wb["RESULTADOS_DETALHE"]
    if det["A39"].data_type != "f":
        raise ValueError("Observação da posição física não reconhecida.")
    det["A39"] = ('=IF(AND(MEMORIA_RESULTADOS!$B$4="Itens",MEMORIA_RESULTADOS!$BB$2=1),'
                  '"Itens Consumidos: saldo remanescente oficial medido no corte (CICLO_EM_EXECUCAO), '
                  'coincidente item a item com o consumo declarado.",' + det["A39"].value[1:] + ')')


# ------------------------------------------------------------------ Python
def _data(v: Any) -> date | None:
    return v.date() if isinstance(v, datetime) else v if isinstance(v, date) else None


def ler_prova_posicao_itens(wb, leitura: dict) -> dict:
    """Espelho independente da prova BB2 e do saldo AL11.

    Devolve ``{}`` fora do método Itens/Coleta 12.14. ``oficial`` só é True
    quando a reconstrução Python confere a memória do Excel, a conferência
    item a item não aponta divergência e a prova gravada no Excel concorda;
    ``divergente`` marca Excel × Python discordantes (o VTA fecha).
    """
    if "CONTROLE" not in wb.sheetnames or "MEMORIA_RESULTADOS" not in wb.sheetnames:
        return {}
    c = wb["CONTROLE"]
    m = wb["MEMORIA_RESULTADOS"]
    if c["B16"].value not in COLETA_VERSOES_MOTOR_1214 or m["B4"].value != "Itens" or m["BB1"].value != "ITENS_POSICAO_OFICIAL":
        return {}
    excel = m[CELULA_PROVA].value
    saida: dict[str, Any] = {"ativo": True, "oficial": False, "excel": excel}

    def falha(motivo: str) -> dict:
        saida.update(motivo=motivo, divergente=excel == 1)
        return saida

    pos = leitura.get("ciclo_em_execucao") or {}
    corte = _data(c["B3"].value)
    foto = _data(pos.get("data_posicao"))
    inicio, fim = _data(pos.get("data_inicio")), _data(pos.get("data_fim"))
    if not (corte and foto and inicio and fim and inicio <= foto <= corte <= fim
            and pos.get("ciclo") == c["B2"].value and pos.get("completo")
            and pos.get("itens") and not pos.get("erros")):
        # Saldo medido não depende de o consumo desde a referência física ser
        # mensurável no ciclo (``valido``); exige posição completa e sem erro,
        # como CICLO_EM_EXECUCAO!A9/K na prova BB2.
        return falha("Posição do ciclo vigente ausente, incompleta ou fora da referência do corte.")
    if m["T48"].value != 0 or m["AL18"].value != 1 or m["AQ1"].value != "FIN_QTD_NO_CORTE":
        return falha("Aditivos ou movimentos do período sem comprovação.")
    try:
        from _movimentos_financeiro_pendente import ler_eventos_quantitativos
        from _saldo_financeiro_temporal import recompor_saldo_ao_corte
        from _saldo_temporal_comum import comparar_itens_corte
        from _precisao_quantidades import tolerancia_quantidade
        declarados = (leitura.get("itens_consumidos_v10") or {}).get("itens") or []
        # No próprio corte, a contradição quantitativa já é demonstrável
        # pelas entradas; não depende de AQ/BB2 recalculadas no Excel.
        if foto == corte:
            diretos = comparar_itens_corte(
                [dict(item=x["item"], quantidade_corte=x["remanescente_atual"])
                 for x in pos["itens"]], declarados, tolerancia_quantidade(wb))
            if any(x["status"] == "CONFERIR" for x in diretos):
                saida.update(conflito_dados=True, conferencia_itens=diretos)
        ler_eventos_quantitativos(wb, pos, corte)
        res = recompor_saldo_ao_corte(wb, pos, corte, confirmacao_comum=True, detalhar=True)
        conf = comparar_itens_corte(res["itens"], declarados, tolerancia_quantidade(wb))
    except (ValueError, TypeError, ArithmeticError, KeyError) as erro:
        return falha(MOTIVO_A3N if saida.get("conflito_dados") else str(erro))
    saida["conferencia_itens"] = conf
    saida["conflito_dados"] = bool(saida.get("conflito_dados")) or any(x["status"] == "CONFERIR" for x in conf)
    if saida["conflito_dados"]:
        # Valores separados, somente diagnósticos; não escolher a declaração
        # nem a fotografia em lugar do fiscal.
        saida["saldo_medido_diagnostico"] = res["saldo"]
        return falha(MOTIVO_A3N)
    if not conf or any(x["status"] != "OK" for x in conf):
        return falha("Posição sem base comparável completa; não foi adotada como saldo oficial.")
    if excel != 1:
        saida.update(motivo="Prova da posição divergente entre Excel e Python.", divergente=True)
        return saida
    saida.update(oficial=True, divergente=False, saldo=res["saldo"], saldo_base=res["saldo_base"],
                 quantidade=res["quantidade"], data_saldo=res["data_saldo"],
                 fonte_saldo=res["fonte_saldo"])
    return saida


def composicao_itens_canonica(memoria: dict, anterior: dict, ciclo: str,
                              preco_corte: str | None = None) -> dict | None:
    """Espelha parcelas já calculadas; não cria segundo motor de VTA.

    Aditivos já refletidos na quantidade contratada não entram de novo.
    Preserva qualquer bloqueio independente da composição anterior.
    """
    saldo = memoria.get("saldo_consumidos_oficial") or {}
    vta = memoria.get("vta") or {}
    if not saldo or vta.get("metodo") != "consumidos" or vta.get("valor_total_atualizado") is None:
        return None
    linhas = []
    # RP-4: com efeito do ciclo vigente posterior ao corte (preco_corte = ciclo anterior),
    # todo o consumo do vigente é valorado ao preço anterior; o fator exibido acompanha.
    fatores = {r.get("ciclo"): r.get("fator_acumulado") for r in memoria.get("ciclos") or []}
    for reg in memoria.get("ciclos") or []:
        parcela = (reg.get("retroativo") or {}).get("consumidos") or {}
        if not parcela.get("evidencias"):
            continue
        linhas.append(dict(tipo="execucao", ciclo=reg["ciclo"],
            descricao=reg["ciclo"]+" executado atualizado",
            valor_base=parcela["base_original"],
            valor_atualizado=parcela["valor_atualizado"],
            fator_acumulado=(fatores.get(preco_corte) if preco_corte and preco_corte != ciclo
                             and reg["ciclo"] == ciclo else reg.get("fator_acumulado")),
            fonte="itens_Consumidos"))
    execucao = round(sum(x["valor_atualizado"] for x in linhas), 2)
    base = round(sum(x["valor_base"] for x in linhas), 2)
    total = vta["valor_total_atualizado"]
    if (abs(execucao-vta["executado_atualizado"]) > .005
            or abs(round(execucao+saldo["valor_atualizado"], 2)-total) > .005):
        return None
    linha_saldo = dict(tipo="saldo_remanescente", ciclo=ciclo,
        descricao="Saldo remanescente atualizado no corte",
        valor_base=saldo["valor_original"], valor_atualizado=saldo["valor_atualizado"],
        fator_acumulado=(saldo["valor_atualizado"]/saldo["valor_original"]
                         if saldo["valor_original"] else None),
        fonte=saldo["fonte"])
    execucao_por_ciclo = list(linhas)
    linhas.append(linha_saldo)
    for i, linha in enumerate(linhas):
        linha["ref"] = chr(ord("A")+i)
    return dict(anterior, disponivel=True, metodo="consumidos",
        motivo="", execucao_por_ciclo=execucao_por_ciclo,
        saldo_remanescente=linha_saldo, linhas=linhas, aditivos=[],
        total_aditivos_atualizados=0.0, total_execucao_base=base,
        total_execucao_atualizada=execucao, retroativo_implicito=round(execucao-base,2),
        vta_composicao=total)
