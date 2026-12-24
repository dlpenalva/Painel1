"""Travas econômicas da publicação 12.33 (Coleta 12.14) — XLS e espelho Python.

Origem: auditoria econômica independente (E1, E3, E4; A2, A4). Cada trava só
IMPEDE a emissão de um VTA comprovadamente errado; nenhuma altera a fórmula
homologada de cálculo quando a condição de risco não está presente.

E1 — Financeiro ou PCs sem fonte de saldo (em PCs o motor já deixava B26 vazio,
     mas o Python ainda emitia VTA = execução; a trava alinha os dois). Sem fotografia completa do ciclo vigente
     (T26 > 0) e sem posição atual adotada (T49 <> 1), D35 caía em D32 = 0 e o
     VTA saía como "pago + retroativo", omitindo todo o saldo. Ausência de
     informação não é saldo zero: quantidade 0 informada continua válida
     (fotografia completa ou posição com 0 não aciona a trava).
E3 — PCs com consumo entre a fotografia do ciclo vigente e o início do efeito
     financeiro do próprio ciclo. A posição física (CICLO_EM_EXECUCAO!F) e o
     saldo de abertura são valorizados pelo VU já reajustado do ciclo; o
     consumo anterior ao efeito ficaria com um reajuste que não é devido.
     A aba não informa quanto foi consumido antes do efeito: VTA não emitido.
E4 — Itens Consumidos com ciclo computado cujo início do efeito é posterior ao
     início da janela e com consumo no ciclo. itens_Consumidos valoriza todo o
     consumo do ciclo pelo fator integral; não há separação antes/depois do
     efeito. VTA não emitido.

As travas não se aplicam à fonte "Último VTA formalizado" (impacto calculado
pela quantidade elegível na data do efeito) nem a VTA manual justificado.

A2 — Itens Consumidos sem modalidade de pagamento: a decomposição do reajuste
     por ciclo não é retroativo reconhecido (não há evidência de pagamento;
     regra VTA-C2 do Python). RESULTADOS deixa de rotulá-la como reconhecida.
A4 — Fonte "Último VTA formalizado": a composição em RESULTADOS passa a ser
     base formalizada + impacto elegível + movimentos, que fecha com o VTA.
"""
from __future__ import annotations

from datetime import date, datetime
from typing import Any

from _itens_posicao_1214 import MOTIVO_A3N, formula_conflito_itens

MARCADOR = "TRAVAS_ECONOMICAS_1233"
MODO_INCREMENTAL = "Último VTA formalizado"

MOTIVO_E1 = ("VTA não emitido (Financeiro/PCs): saldo remanescente sem fonte — falta a fotografia "
             "completa do ciclo vigente (itens_Remanesc) e não há posição atual válida "
             "(CICLO_EM_EXECUCAO) na data de corte. Ausência de informação não é saldo zero.")
ROTULO_SALDO_A3N = "Saldo nao emitido: fontes de posicao contraditorias (A3N)"
MOTIVO_E3 = ("VTA PCs não emitido: há consumo entre a fotografia do ciclo vigente e o início do "
             "efeito financeiro do próprio ciclo; a posição física aplicaria a esse consumo um "
             "reajuste ainda não devido. Informe a fotografia na data do início do efeito ou use "
             "a fonte Último VTA formalizado.")
MOTIVO_E4 = ("VTA Itens Consumidos não emitido: há ciclo com início do efeito financeiro "
             "posterior ao início da janela e consumo informado nesse ciclo; a aba não separa o "
             "consumo anterior ao efeito, que não recebe o reajuste próprio.")

MOTIVO_E6 = ("VTA e retroativo não emitidos: há novo item contratual com VU original já reajustado "
             "(base econômica posterior a C0). Pagamentos, PCs e consumos do método recebem o fator "
             "acumulado integral e reajustariam de novo os ciclos já incorporados ao VU. Em Financeiro "
             "e PCs o bloqueio cede só quando nenhum valor de execução pode conter o item novo: nenhum "
             "PC com data entre o nascimento do item e o corte, ou nenhuma competência com valor desde o "
             "mês do nascimento (zeros explícitos); sem subdividir PCs. "
             "Caso contrário, use a fonte Último VTA formalizado ou apuração específica do novo item.")
MOTIVO_E7 = ("VTA Itens Consumidos não emitido: a QTD_CONTRATADA de itens_Consumidos não corresponde "
             "à quantidade original + acréscimos/supressões registrados em aditivos até o corte; o saldo "
             "ignoraria (ou contaria em dobro) a alteração contratual.")
# 12.36 — efeito financeiro do ciclo vigente posterior ao corte (MEMORIA_RESULTADOS!BI13:BI15).
MOTIVO_PE = ("VTA não emitido: o início do efeito financeiro do ciclo vigente é posterior à data de "
             "corte e não foi possível valorizar a execução e o saldo pelos preços vigentes no corte — "
             "há outro reajuste com efeito também posterior ao corte ou item sem VU do ciclo anterior "
             "em historico_VU. Confira as datas de início do efeito (parametros!H) e os VUs; o "
             "reajuste futuro não é antecipado.")

# 12.43 — sem o preço, a parcela do item sumia da soma e o saldo saía menor ou zero.
MOTIVO_PRECO = ("Há item com quantidade e sem preço unitário original válido na coluna C de itens_Remanesc "
                "(ou de itens_Consumidos, no método Itens). O VTA não é calculado com preço presumido. "
                "Informe o preço; digite 0 somente quando o preço for realmente zero.")

# Colunas de quantidade consumida por ciclo em itens_Consumidos (C1..C4).
_COL_ITENS = {1: "G", 2: "I", 3: "K", 4: "M"}
_COL_ITENS_IDX = {1: 7, 2: 9, 3: 11, 4: 13}
# Coluna da fotografia de abertura (quantidade) em itens_Remanesc (C1..C4).
_COL_ABERTURA_IDX = {1: 5, 2: 7, 3: 9, 4: 11}

_ROTULO_INCREMENTAL = (
    ('A83', '"Último VTA formalizado"'),
    ('B83', 'ROUND(CONTROLE!$G$8,2)'),
    ('C83', '"Base formalizada informada em CONTROLE (G8)."'),
    ('A84', '"(+) Impacto elegível do reajuste"'),
    ('B84', 'ROUND(SUM(itens_Remanesc!$BL$2:$BL$200),2)'),
    ('C84', '"Quantidade elegível na data do efeito x (VU novo - VU anterior); já contém o retroativo."'),
    ('A85', '"(+) Movimentos líquidos não incorporados"'),
    ('B85', 'ROUND(N(CONTROLE!$G$19),2)'),
    ('C85', '"Alterações contratuais ainda não refletidas no último VTA (CONTROLE G19)."'),
)


# ------------------------------------------------------------------ XLS
def _formulas() -> dict[str, str]:
    sem_manual = 'MEMORIA_RESULTADOS!$B$25=""'
    fonte_hist = f'CONTROLE!$G$17<>"{MODO_INCREMENTAL}"'
    e1 = (f'=IFERROR(IF(AND(OR($B$4="Financeiro",$B$4="PCs"),{fonte_hist},{sem_manual},N($AL$2)=0,$T$49<>1,'
          'OR(NOT(ISNUMBER($T$26)),$T$26>0)),"BLOQUEADO","OK"),"BLOQUEADO")')
    efeito = 'INDEX(parametros!$H$2:$H$6,$T$20+1)'
    foto = 'INDEX(parametros!$I$2:$I$6,$T$20+1)'
    mes_ef = f'DATE(YEAR({efeito}),MONTH({efeito}),1)'
    pcs_pre = (f'COUNTIFS(itens_PC!$B$2:$B$5001,">="&{foto},itens_PC!$B$2:$B$5001,"<"&{mes_ef},'
               'itens_PC!$D$2:$D$5001,">0")')
    pcs_pos = f'COUNTIFS(itens_PC!$B$2:$B$5001,">="&{foto},itens_PC!$D$2:$D$5001,">0")'
    consumo_pos = 'SUM(CICLO_EM_EXECUCAO!$D$13:$D$211)'
    inicio = 'INDEX(parametros!$C$2:$C$6,$T$20+1)'
    base = f'IF(ISNUMBER({foto}),{foto},{inicio})'
    risco3 = (f'AND(ISNUMBER({efeito}),OR(NOT(ISNUMBER({base})),'
              f'YEAR({efeito})*12+MONTH({efeito})>YEAR({base})*12+MONTH({base})),'
              f'OR(NOT(ISNUMBER({foto})),{pcs_pre}>0,AND($T$49=1,{consumo_pos}>0,{pcs_pos}=0)))')
    e3 = (f'=IF(AND($B$4="PCs",{fonte_hist},{sem_manual},ISNUMBER($T$20),$T$20>=1),'
          # 12.36: efeito posterior ao corte (BI13) — todo o ciclo vigente é
          # valorizado pelo VU anterior; não há consumo a reajustar antes do efeito.
          f'IFERROR(IF(AND({risco3},$BI$13<>TRUE,$BI$2<>TRUE),"BLOQUEADO","OK"),"BLOQUEADO"),"OK")')
    termos = []
    for k, col in _COL_ITENS.items():
        r = k + 2
        termos.append(
            f'AND(parametros!$A${r}="Sim",ISNUMBER(parametros!$H${r}),ISNUMBER(parametros!$C${r}),'
            f'YEAR(parametros!$H${r})*12+MONTH(parametros!$H${r})>YEAR(parametros!$C${r})*12+MONTH(parametros!$C${r}),'
            f'SUM(itens_Consumidos!${col}$2:${col}$200)>0,$BI${k + 5}<>TRUE)')
    e4 = (f'=IF(AND($B$4="Itens",{fonte_hist},{sem_manual}),'
          f'IFERROR(IF(OR({",".join(termos)}),"BLOQUEADO","OK"),"BLOQUEADO"),"OK")')
    corte = 'CONTROLE!$B$3'
    e6 = (f'=IF(AND(OR($B$4="Financeiro",$B$4="PCs",$B$4="Itens"),{fonte_hist},{sem_manual}),'
          f'IFERROR(IF(AND(COUNTIFS(aditivos!$D$2:$D$200,"*novo*",aditivos!$P$2:$P$200,">0",'
          f'aditivos!$B$2:$B$200,"<="&{corte})>0,$BI$16<>TRUE,$BI$4<>TRUE),"BLOQUEADO","OK"),"BLOQUEADO"),"OK")')
    e7 = (f'=IF(AND($B$4="Itens",{fonte_hist},{sem_manual}),'
          'IFERROR(IF(COUNTIF($BG$2:$BG$200,"ERRO")>0,"BLOQUEADO","OK"),"BLOQUEADO"),"OK")')
    return {
        "BF1": MARCADOR,
        "BF2": e1, "BF3": e3, "BF4": e4,
        "BF5": ('=IF(OR(COUNTIF($BF$2:$BF$4,"BLOQUEADO")>0,$BF$9="BLOQUEADO",$BF$10="BLOQUEADO",'
                '$BF$11="BLOQUEADO",$BI$14=TRUE),"BLOQUEADO","OK")'),
        "BF6": (f'=TRIM(IF($BF$2="BLOQUEADO","{MOTIVO_E1} ","")&IF($BF$3="BLOQUEADO","{MOTIVO_E3} ","")'
                f'&IF($BF$4="BLOQUEADO","{MOTIVO_E4} ","")&IF($BF$9="BLOQUEADO","{MOTIVO_E6} ","")'
                f'&IF($BF$10="BLOQUEADO","{MOTIVO_E7} ","")'
          f'&IF($BF$11="BLOQUEADO","{MOTIVO_A3N} ","")&IF($BI$14=TRUE,"{MOTIVO_PE}",""))'),
        "BF11": formula_conflito_itens(),
        "BF9": e6, "BF10": e7,
        # A2: Itens sem modalidade de pagamento -> decomposição, não reconhecido.
        "BF7": ('=IF(AND($B$4="Itens",N($AL$2)=0,COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago*")=0),'
                '"DECOMPOSICAO","")'),
        # A4: composição incremental exibida quando a fonte incremental está válida.
        "BF8": f'=IF(AND(CONTROLE!$G$17="{MODO_INCREMENTAL}",$AT$4="OK"),"INCREMENTAL","")',
    }


def _formula_e7(r: int) -> str:
    """Linha r de itens_Consumidos: contratado = original + aditivos até o corte."""
    item = f'itens_Consumidos!$A${r}'
    aditivos = (f'SUMIFS(aditivos!$N$2:$N$200,aditivos!$A$2:$A$200,{item},'
                f'aditivos!$B$2:$B$200,"<="&CONTROLE!$B$3)')
    tem = (f'COUNTIFS(aditivos!$A$2:$A$200,{item},aditivos!$B$2:$B$200,"<="&CONTROLE!$B$3,'
           f'aditivos!$N$2:$N$200,"<>0")')
    original = f'SUMIFS(itens_Remanesc!$B$2:$B$200,itens_Remanesc!$A$2:$A$200,{item})'
    return (f'=IFERROR(IF(OR({item}="",{tem}=0),"",IF(ABS(N(itens_Consumidos!$B${r})-{original}-{aditivos})'
            f'>0.005,"ERRO","OK")),"ERRO")')


def _envolver(ws, addr: str, cond: str, novo: str) -> None:
    antigo = ws[addr].value
    if not isinstance(antigo, str) or not antigo.startswith("="):
        raise ValueError(f"Fórmula não reconhecida: {ws.title}!{addr}")
    envolvida = f"=IF({cond},{novo},{antigo[1:]})"
    if antigo == envolvida or antigo.startswith(f"=IF({cond},{novo},"):
        return  # idempotente
    ws[addr] = envolvida


def instalar_travas_economicas(wb) -> None:
    """Instala as travas na Coleta gerada (idempotente; área BF reservada)."""
    m = wb["MEMORIA_RESULTADOS"]
    from _precisao_quantidades import precisao_integral
    if m["BF1"].value == MARCADOR and precisao_integral(wb):
        return  # camada já instalada; a 12.43 ampliou a precisão por cima
    formulas = _formulas()
    for r in range(1, 30):
        atual = m[f"BF{r}"].value
        if atual is not None and atual != formulas.get(f"BF{r}"):
            raise ValueError("Área MEMORIA_RESULTADOS!BF ocupada")
    for addr, f in formulas.items():
        m[addr] = f
    m.column_dimensions["BF"].hidden = True
    from _travas_temporais_1236 import formula_e7 as _formula_e7_1236
    if any(m[f"BG{r}"].value not in ((None, _formula_e7(r), _formula_e7_1236(r)) if r > 1
                                     else (None, "E7_ITENS_CONTRATADO_1233"))
           for r in range(1, 201)):
        raise ValueError("Área MEMORIA_RESULTADOS!BG ocupada")
    m["BG1"] = "E7_ITENS_CONTRATADO_1233"
    for r in range(2, 201):
        if m[f"BG{r}"].value != _formula_e7_1236(r):  # 12.36 (RECONSTRUIDO) preservada
            m[f"BG{r}"] = _formula_e7(r)
    m.column_dimensions["BG"].hidden = True
    trava = 'MEMORIA_RESULTADOS!$BF$5="BLOQUEADO"'
    _envolver(m, "B26", '$BF$5="BLOQUEADO"', '""')
    _envolver(m, "E26", '$BF$5="BLOQUEADO"', '"REVISE - VTA BLOQUEADO (VER MEMORIA_RESULTADOS!BF6)"')
    # A3N: não apresentar como oficial o saldo de nenhuma fonte contraditória.
    # B33/C33/D33, AL11:AL13 e BA continuam disponíveis para conferência.
    for addr in ("B35", "C35", "D35"):
        _envolver(m, addr, '$BF$11="BLOQUEADO"', '""')
    det = wb["RESULTADOS_DETALHE"]
    # 12.37 (Coleta 12.18): o saldo da aba executiva (RESULTADOS!F9, G5 e B64 leem
    # SALDO_REMANESCENTE_ATUAL = B38) segue o mesmo bloqueio A3N do saldo canônico.
    # B36/B37 (executado e abertura) permanecem para conferência.
    a3n = 'MEMORIA_RESULTADOS!$BF$11="BLOQUEADO"'
    _envolver(det, "B38", a3n, '""')
    _envolver(det, "C38", a3n, f'"{ROTULO_SALDO_A3N}"')
    _envolver(det, "B3", trava, '"REVISE"')
    res = wb["RESULTADOS"]
    _envolver(res, "D20", trava, "MEMORIA_RESULTADOS!$BF$6")
    # E6 — retroativo reconhecido indisponível (novo item com VU já reajustado).
    e6 = 'MEMORIA_RESULTADOS!$BF$9="BLOQUEADO"'
    _envolver(res, "C9", e6, '"—"')
    _envolver(res, "E9", e6, '"—"')
    # A2 — Itens: decomposição não é retroativo reconhecido.
    a2 = 'MEMORIA_RESULTADOS!$BF$7="DECOMPOSICAO"'
    _envolver(res, "C9", a2, "MEMORIA_RESULTADOS!$AG$2")
    _envolver(res, "E9", a2, "MEMORIA_RESULTADOS!$AG$2")
    _envolver(res, "C10", a2, '"Itens consumidos: a decomposição do reajuste por ciclo não é retroativo '
                              'reconhecido (não há evidência de pagamento); ver RESULTADOS_DETALHE."')
    _envolver(res, "E10", a2, '"Sem retroativo reconhecido neste método sem evidência de pagamento."')
    # A4 — composição incremental (cálculo na aba técnica, não em RESULTADOS).
    a4 = 'MEMORIA_RESULTADOS!$BF$8="INCREMENTAL"'
    for addr, novo in _ROTULO_INCREMENTAL:
        _envolver(det, addr, a4, novo)
    for addr, txt in (("D17", "Base formalizada informada em CONTROLE (G8)."),
                      ("D18", "Impacto elegível do reajuste; já contém o retroativo."),
                      ("D19", "Movimentos líquidos ainda não incorporados ao último VTA.")):
        _envolver(res, addr, a4, f'"{txt}"')


_PREFIXO_D20 = '=IF(MEMORIA_RESULTADOS!$BF$5="BLOQUEADO",MEMORIA_RESULTADOS!$BF$6,'


def preservar_trava_d20(atual: Any, nova: str) -> str:
    """Reaplicação da observação de RESULTADOS!D20 mantém a trava 12.33."""
    if str(atual or "").startswith(_PREFIXO_D20):
        return f"{_PREFIXO_D20}{nova[1:]})"
    return nova


# --------------------------------------------------------------- Python
def _data(v: Any) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    return v if isinstance(v, date) else None


def _num(v: Any) -> float | None:
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return None
    return float(v)


def _mes(d: date) -> int:
    return d.year * 12 + d.month


def _metodo(texto: Any) -> str:
    t = str(texto or "").upper()
    if "FINANCEIRO" in t or "PRINCIPAL" in t:
        return "Financeiro"
    if "PEDIDO" in t or t.startswith("PC"):
        return "PCs"
    if "ITENS" in t or "CONSUMID" in t:
        return "Itens"
    return ""


def _itens_remanesc(ir) -> list[tuple[int, str]]:
    return [(r, str(ir.cell(r, 1).value).strip()) for r in range(2, 201)
            if str(ir.cell(r, 1).value or "").strip()]


def itens_sem_preco(wb, metodo: str, k: int | None) -> list[str]:
    """Itens com quantidade no ciclo vigente e preço original ausente, em texto ou negativo.

    Zero digitado é preço válido. Lê só as entradas; por isso alcança também Coletas anteriores.
    """
    def positivo(valor):
        return (_num(valor) or 0) > 0

    def preco_invalido(valor):
        numero = _num(valor)
        return numero is None or numero < 0

    if metodo == "Itens":
        if "itens_Consumidos" not in wb.sheetnames:
            return []
        it = wb["itens_Consumidos"]
        mem = wb["MEMORIA_RESULTADOS"] if "MEMORIA_RESULTADOS" in wb.sheetnames else None
        vigente = lambda r: mem[f"BN{r}"].value if mem is not None else None  # noqa: E731 — com aditivos
        return [str(it.cell(r, 1).value).strip() for r in range(2, 201)
                if str(it.cell(r, 1).value or "").strip() and preco_invalido(it.cell(r, 3).value)
                and (positivo(vigente(r))
                     or any(positivo(it.cell(r, c).value) for c in (2, 5, *_COL_ITENS_IDX.values())))]
    if metodo not in ("Financeiro", "PCs") or k is None:
        return []
    ir = wb["itens_Remanesc"]
    pos = wb["posicao_contratual"] if "posicao_contratual" in wb.sheetnames else None
    cee = wb["CICLO_EM_EXECUCAO"] if "CICLO_EM_EXECUCAO" in wb.sheetnames else None
    # posicao_contratual G/K/O/S/W: quantidade do ciclo já com os aditivos.
    quantidades = lambda r: (ir.cell(r, _COL_ABERTURA_IDX.get(k, 2)).value,  # noqa: E731
                             pos.cell(r, 7 + 4 * k).value if pos is not None else None,
                             cee.cell(r + 11, 3).value if cee is not None else None)
    return [item for r, item in _itens_remanesc(ir)
            if preco_invalido(ir.cell(r, 3).value) and any(positivo(q) for q in quantidades(r))]


def auditar_travas(wb, prova_itens: dict[str, Any] | None = None,
                   resolucoes: dict[str, Any] | None = None) -> dict[str, Any]:
    """Avaliação independente das travas a partir das ENTRADAS da Coleta.

    Também lê o resultado das travas no cache (BF2:BF5); qualquer um dos dois
    indicando bloqueio bloqueia (fail-closed, inclusive cache adulterado ou
    divergente).

    ``resolucoes`` (12.36, ``_travas_temporais_1236.avaliar_resolucoes``): uma
    trava E3/E4/E6/E7 só deixa de bloquear quando a evidência foi comprovada
    pelo Python E pelo Excel; qualquer divergência entre os dois bloqueia."""
    res = resolucoes or {}
    res_ok = bool(res.get("instalado")) and not res.get("divergencias")
    nomes = ("CONTROLE", "parametros", "MEMORIA_RESULTADOS", "itens_Remanesc")
    vazio = {"bloqueado": False, "travas": {}, "motivos": [], "cache": None}
    if not all(n in wb.sheetnames for n in nomes):
        return vazio
    c, p, m, ir = (wb[n] for n in nomes)
    instalado = m["BF1"].value == MARCADOR
    metodo = _metodo(c["B1"].value)
    incremental = str(c["G17"].value or "").strip() == MODO_INCREMENTAL
    det = wb["RESULTADOS_DETALHE"] if "RESULTADOS_DETALHE" in wb.sheetnames else None
    manual = bool(det is not None and str(det["G45"].value or "").strip().casefold() == "sim"
                  and det["C45"].value not in (None, ""))
    travas: dict[str, bool] = {"E1": False, "E3": False, "E4": False, "E6": False, "E7": False}
    sem_preco: list[str] = []
    if not incremental and not manual:
        ciclo = str(c["B2"].value or "").strip().upper()
        k = int(ciclo[1]) if len(ciclo) == 2 and ciclo[0] == "C" and ciclo[1] in "1234" else None
        corte = _data(c["B3"].value)
        itens = _itens_remanesc(ir)
        sem_preco = itens_sem_preco(wb, metodo, 0 if ciclo == "C0" else k)
        travas["PRECO"] = bool(sem_preco)
        cee = wb["CICLO_EM_EXECUCAO"] if "CICLO_EM_EXECUCAO" in wb.sheetnames else None
        pos_data = _data(cee["D5"].value) if cee is not None else None
        foto = _data(p.cell(k + 2, 9).value) if k else None
        efeito = _data(p.cell(k + 2, 8).value) if k else None
        pos_ok = bool(cee is not None and itens and pos_data and corte and pos_data <= corte
                      and (foto is None or pos_data >= foto)
                      and all(_num(cee.cell(r + 11, 3).value) is not None for r, _ in itens))
        pendente = _num(m["AL2"].value) or 0
        if metodo in ("Financeiro", "PCs") and k and not pendente:
            col = _COL_ABERTURA_IDX[k]
            abertura_ok = bool(itens) and all(_num(ir.cell(r, col).value) is not None for r, _ in itens)
            travas["E1"] = not abertura_ok and not pos_ok
        if metodo == "PCs" and k and efeito:
            # Sem data de fotografia, a referência é o início da janela do ciclo:
            # efeito no mesmo mês do início não gera risco (Coletas legadas).
            ref = foto or _data(p.cell(k + 2, 3).value)
            risco = ref is None or _mes(efeito) > _mes(ref)
            if risco:
                pc = wb["itens_PC"] if "itens_PC" in wb.sheetnames else None
                ini_ef = date(efeito.year, efeito.month, 1)
                pre = pos = 0
                if pc is not None and foto is not None:
                    for r in range(2, 5002):
                        d, v = _data(pc.cell(r, 2).value), _num(pc.cell(r, 4).value)
                        if d and v and v > 0 and d >= foto:
                            pos += 1
                            pre += d < ini_ef
                consumo = 0.0
                if pos_ok and foto is not None:
                    col = _COL_ABERTURA_IDX[k]
                    for r, _ in itens:
                        a, q = _num(ir.cell(r, col).value), _num(cee.cell(r + 11, 3).value)
                        if a is not None and q is not None:
                            consumo += max(a - q, 0)
                travas["E3"] = foto is None or pre > 0 or (pos_ok and consumo > 0 and pos == 0)
                if res_ok and (res.get("e3") or {}).get("resolvido"):
                    travas["E3"] = False  # 12.36: consumo antes do efeito informado e conferido
                if res_ok and (res.get("pe") or {}).get("ativo"):
                    travas["E3"] = False  # 12.36: efeito posterior ao corte — tudo ao VU anterior
        if metodo == "Itens" and "itens_Consumidos" in wb.sheetnames:
            it = wb["itens_Consumidos"]
            for kk, col in _COL_ITENS_IDX.items():
                r = kk + 2
                ef, ini = _data(p.cell(r, 8).value), _data(p.cell(r, 3).value)
                if str(p.cell(r, 1).value or "").strip().casefold() != "sim" or not ef or not ini:
                    continue
                consumo = sum(_num(it.cell(i, col).value) or 0 for i in range(2, 201))
                if _mes(ef) > _mes(ini) and consumo > 0 and not (
                        res_ok and (res.get("e4") or {}).get(kk)):
                    travas["E4"] = True
        if metodo in ("Financeiro", "PCs", "Itens") and "aditivos" in wb.sheetnames:
            _travas_aditivos(wb, metodo, corte, travas,
                             e6_resolvido=bool(res_ok and ((metodo == "Itens" and res.get("e6_itens")) or (
                                 metodo in ("Financeiro", "PCs") and res.get("e6_finpc")))),
                             reconstruidos=((res.get("e7") or {}).get("reconstruidos") or {}) if res_ok else {})
    if res.get("instalado") and res.get("divergencias") and not incremental and not manual:
        travas["T1236"] = True
    if res_ok and (res.get("pe") or {}).get("risco") and not incremental and not manual:
        travas["PE"] = True  # 12.36: efeito posterior ao corte sem valorização demonstrável
    # A3N também protege a Coleta 12.14 já distribuída, cujo cache não tem BF11.
    # Uma prova contraditória ou divergente do Excel jamais libera a formalização.
    prova = prova_itens or {}
    if metodo == "Itens" and not incremental and (
            prova.get("conflito_dados") or prova.get("divergente")):
        travas["A3N"] = True
    cache = None
    celulas = {"E1": "BF2", "E3": "BF3", "E4": "BF4", "E6": "BF9", "E7": "BF10", "A3N": "BF11", "PRECO": "CH4"}
    if instalado:
        cache = {cel: m[cel].value for cel in ("BF2", "BF3", "BF4", "BF5", "BF9", "BF10", "BF11")}
        if m["CH4"].value is True:
            cache["CH4"] = "BLOQUEADO"
    cache_bloqueia = bool(cache) and ("BLOQUEADO" in cache.values())
    motivos = [mot for chave, mot in (("PRECO", MOTIVO_PRECO), ("E1", MOTIVO_E1), ("E3", MOTIVO_E3), ("E4", MOTIVO_E4),
                                      ("E6", MOTIVO_E6), ("E7", MOTIVO_E7), ("A3N", MOTIVO_A3N),
                                      ("PE", MOTIVO_PE), ("T1236", _motivo_divergencia_1236()))
               if travas.get(chave) or (cache and cache.get(celulas.get(chave, "")) == "BLOQUEADO")]
    if cache_bloqueia and not motivos:
        motivos.append("VTA bloqueado pelas travas econômicas da Coleta.")
    bloqueado = any(travas.values()) or cache_bloqueia
    return {"bloqueado": bloqueado, "travas": travas, "motivos": motivos, "cache": cache,
            "instalado": instalado, "itens_sem_preco": sem_preco}


def _delta_aditivo(tipo: Any, qtd: Any, casas: int = 10) -> float | None:
    t, q = str(tipo or "").strip().upper(), _num(qtd)
    if q is None:
        return None
    if t.startswith("ACR"):
        return round(abs(q), casas)
    if t.startswith("SUPR") or t.startswith("DECR"):
        return round(-abs(q), casas)
    return None


def _motivo_divergencia_1236() -> str:
    from _travas_temporais_1236 import MOTIVO_DIVERGENCIA
    return MOTIVO_DIVERGENCIA


def _travas_aditivos(wb, metodo: str, corte: date | None, travas: dict[str, bool],
                     e6_resolvido: bool = False, reconstruidos: dict[str, float] | None = None) -> None:
    """E6/E7 a partir das ENTRADAS de aditivos (independente das colunas calculadas).

    12.36: E6 em Itens e a quantidade original reconstruída (E7) deixam de
    bloquear somente quando comprovadas pelo Python e pelo Excel."""
    reconstruidos = reconstruidos or {}
    ad = wb["aditivos"]
    from _precisao_quantidades import casas_quantidade, tolerancia_quantidade
    casas, tol = casas_quantidade(wb), tolerancia_quantidade(wb)
    deltas: dict[str, float] = {}
    for r in range(2, 201):
        item = str(ad.cell(r, 1).value or "").strip()
        d = _data(ad.cell(r, 2).value)
        if not item or not d or (corte and d > corte):
            continue
        tipo = ad.cell(r, 4).value
        base = str(ad.cell(r, 7).value or "").strip().upper()
        if "NOVO" in str(tipo or "").upper() and base in ("C1", "C2", "C3", "C4") and not e6_resolvido:
            travas["E6"] = True
        delta = _delta_aditivo(tipo, ad.cell(r, 5).value, casas)
        if delta:
            deltas[item] = deltas.get(item, 0.0) + delta
    if metodo != "Itens" or not deltas or "itens_Consumidos" not in wb.sheetnames:
        return
    ir, it = wb["itens_Remanesc"], wb["itens_Consumidos"]
    original: dict[str, float] = {}
    for r in range(2, 201):
        item = str(ir.cell(r, 1).value or "").strip()
        if item:
            original[item] = original.get(item, 0.0) + (_num(ir.cell(r, 2).value) or 0.0)
    for r in range(2, 201):
        item = str(it.cell(r, 1).value or "").strip()
        if item in deltas:
            contratado = _num(it.cell(r, 2).value) or 0.0
            if abs(contratado - original.get(item, 0.0) - deltas[item]) > tol and not (
                    item in reconstruidos and abs(contratado - original.get(item, 0.0)) <= tol):
                travas["E7"] = True


def mesclar_em_auditoria(auditoria: dict[str, Any], travas: dict[str, Any]) -> dict[str, Any]:
    """Propaga o bloqueio pelo mesmo caminho fail-closed já usado pela
    auditoria de referência (VTA ausente, VTA_FINAL não confiável nos
    documentos e mensagens da política de entrega)."""
    if travas.get("bloqueado"):
        auditoria["bloqueado"] = True
        motivos = list(auditoria.get("motivos") or [])
        for mot in travas.get("motivos") or []:
            if mot not in motivos:
                motivos.append(mot)
        auditoria["motivos"] = motivos
    return auditoria
