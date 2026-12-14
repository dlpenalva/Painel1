"""Financeiro com acréscimos e supressões — prova específica de movimentos (12.36).

Até a 12.35 a referência financeira segura (``MEMORIA_RESULTADOS!BD2``) só
admitia a posição atual quando a prévia ``GRAFICOS!J65`` existia, e essa
prévia é vazia sempre que há qualquer linha em ``aditivos``. Resultado: todo
Financeiro com pagamento após a fotografia e com aditivo ficava sem VTA.

Esta camada não cria um segundo motor. A composição continua a homologada
(``B26 = D20 + B21 + D35``, com ``D35`` = posição física no corte quando
``BD2 = "ATUAL"``). O que muda é a prova aceita quando há aditivos:

* todos os registros de ``aditivos`` válidos (``AO``, já usado pelo Financeiro
  pendente) e a quantidade líquida de cada item entre a fotografia e a
  posição conferida contra ``CICLO_EM_EXECUCAO!I`` (``AP``/``AL18``);
* confirmação expressa ``financeiro!R77`` de que os movimentos quantitativos
  já integram a posição;
* nenhum ajuste monetário manual, VTA manual, complemento ou alerta de
  aditivos (as mesmas exclusões de ``GRAFICOS!J65``);
* nenhum item novo com VU em base econômica posterior a C0 (E6);
* as demais provas de ``BD7`` (cobertura, identidade A1 entre consumo físico
  valorizado na base paga e pagamentos da janela, execução atualizada igual a
  ``D20 + B21``), sem a exigência da prévia gráfica.

Sem qualquer uma dessas evidências, ``BD7`` mantém a fórmula 12.35 e o VTA
permanece bloqueado. Arquivos sem aditivos não mudam: a nova condição só é
verdadeira com ao menos um aditivo ativo.
"""
from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any

MARCADOR = "FIN_ADITIVOS_POSICAO_1236"
CENT = Decimal("0.01")

_PREFIXO_BD7 = (
    "=IFERROR(AND(ISNUMBER(GRAFICOS!$J$65),ISNUMBER(INDEX(GRAFICOS!$J$60:$J$64,$T$20+1)),"
)
_SUFIXO_BD7 = "),FALSE)"

MOTIVO = ("VTA Financeiro com aditivos não emitido: falta a prova específica dos movimentos "
          "(registros válidos em aditivos, quantidade líquida por item conferida na posição "
          "de CICLO_EM_EXECUCAO e confirmação em financeiro!R77), ou há ajuste monetário "
          "manual, alerta de aditivo ou item novo com VU já reajustado.")


# ------------------------------------------------------------------ XLS
def _formulas(bd7_original: str) -> dict[str, str]:
    if not (bd7_original.startswith(_PREFIXO_BD7) and bd7_original.endswith(_SUFIXO_BD7)):
        raise ValueError("MEMORIA_RESULTADOS!BD7 fora da forma homologada 12.35.")
    nucleo = bd7_original[len(_PREFIXO_BD7):-len(_SUFIXO_BD7)]
    prova = ('IFERROR(AND($B$4="Financeiro",$BH$2>0,COUNTIF($AO$2:$AO$200,"INVALIDO")=0,'
             '$AL$18=1,financeiro!$R$77="Sim",$T$48=0,$B$24="",$B$25="",N($N$263)=0,'
             'COUNTA(RESULTADOS_DETALHE!$C$43:$G$50)=0,'
             'OR(COUNTIFS(aditivos!$D$2:$D$200,"*novo*",aditivos!$P$2:$P$200,">0")=0,$BI$16=TRUE)),FALSE)')
    return {
        "BH1": MARCADOR,
        # Registros ativos de aditivos: AO marca 1 (válido) ou INVALIDO.
        "BH2": '=COUNT($AO$2:$AO$200)+COUNTIF($AO$2:$AO$200,"INVALIDO")',
        "BH3": "=" + prova,
        # Núcleo de BD7 sem a prévia gráfica J60:J65 (que exclui aditivos).
        "BH4": f"=IFERROR(AND({nucleo}),FALSE)",
        # Prévia equivalente a J65 para a conferência Python (mesma posição).
        "BH5": ('=IF(AND($BH$3,ISNUMBER(GRAFICOS!$F$65),ISNUMBER(GRAFICOS!$H$65)),'
                'ROUND(GRAFICOS!$F$65+GRAFICOS!$H$65,2),"")'),
        "BH6": ('=IF($BH$2=0,"",IF($BH$3,IF($BD$2="ATUAL","ADITIVOS COMPROVADOS NA POSICAO",'
                '"ADITIVOS COMPROVADOS; REFERENCIA TEMPORAL NAO COMPROVADA"),"ADITIVOS SEM PROVA ESPECIFICA"))'),
    }


def instalar_financeiro_aditivos(wb) -> None:
    """Instala a prova (idempotente); exige a referência segura já instalada."""
    m = wb["MEMORIA_RESULTADOS"]
    if m["BD1"].value != "VTA_REFERENCIA_SEGURA_1214":
        raise ValueError("Referência financeira segura ausente; instale-a antes.")
    if m["BH1"].value == MARCADOR:
        return
    for r in range(1, 31):
        if m[f"BH{r}"].value is not None:
            raise ValueError("Área MEMORIA_RESULTADOS!BH ocupada")
    original = m["BD7"].value
    for addr, formula in _formulas(original).items():
        m[addr] = formula
    m["BD7"] = f"=IF($BH$3,$BH$4,{original[1:]})"
    m.column_dimensions["BH"].hidden = True


# --------------------------------------------------------------- Python
def _data(v: Any) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    return v if isinstance(v, date) else None


def _dec(v: Any) -> Decimal | None:
    if isinstance(v, bool) or not isinstance(v, (int, float, Decimal)):
        return None
    try:
        d = Decimal(str(v))
    except InvalidOperation:
        return None
    return d if d.is_finite() else None


def _q(d: Decimal) -> Decimal:
    return d.quantize(CENT, rounding=ROUND_HALF_UP)


def _id(v: Any) -> str:
    return str(v if v is not None else "").strip().casefold()


def _vazio(v: Any) -> bool:
    return v in (None, "")


def _ativo(ad, r: int) -> bool:
    return any(not _vazio(ad[f"{c}{r}"].value) for c in "ABDEGHM")


def prova_financeiro_aditivos(wb) -> dict[str, Any]:
    """Recompõe a prova a partir das entradas (sem confiar nas colunas AO/AP).

    ``provado`` só é verdadeiro quando a avaliação independente e o cache
    Excel (``BH3``) concordam. ``ativo`` indica Financeiro com aditivos.
    """
    saida: dict[str, Any] = {"ativo": False, "provado": False, "motivos": [], "eventos": []}
    nomes = ("MEMORIA_RESULTADOS", "CONTROLE", "aditivos", "itens_Remanesc", "parametros", "financeiro")
    if not all(n in wb.sheetnames for n in nomes):
        return saida
    m, ad, ir, p, f = (wb[n] for n in ("MEMORIA_RESULTADOS", "aditivos", "itens_Remanesc", "parametros", "financeiro"))
    if m["B4"].value != "Financeiro":
        return saida
    linhas = [r for r in range(2, 201) if _ativo(ad, r)]
    if not linhas:
        return saida
    saida["ativo"] = True
    motivos: list[str] = saida["motivos"]
    if m["BH1"].value != MARCADOR:
        motivos.append("Coleta sem a prova de movimentos do Financeiro (regere a Coleta).")
        return saida
    cadastro: dict[str, int] = {}
    for r in range(2, 201):
        ident = _id(ir.cell(r, 1).value)
        if ident:
            cadastro[ident] = cadastro.get(ident, 0) + 1
    inicio = _data(p["C2"].value)
    # 12.36: item novo com base > C0 só passa com a E6 demonstrada (BI16 = Python).
    from _travas_temporais_1236 import _aditivos, _avaliar_e6_finpc
    corte_e6 = _data(wb["CONTROLE"]["B3"].value)
    e6_ok = (m["BI16"].value is True and
             _avaliar_e6_finpc(wb, "Financeiro", corte_e6, _aditivos(wb, corte_e6)[0])["resolvido"])
    eventos = []
    for r in linhas:
        item, data, tipo, qtd = (ad[f"{c}{r}"].value for c in "ABDE")
        data = _data(data)
        t = str(tipo or "").strip().upper()
        q = _dec(qtd)
        if not _id(item) or cadastro.get(_id(item)) != 1:
            motivos.append(f"aditivos linha {r}: item ausente ou duplicado em itens_Remanesc.")
            continue
        if not data or not inicio or data < inicio:
            motivos.append(f"aditivos linha {r}: data inválida ou anterior ao contrato.")
            continue
        if not t.startswith(("ACR", "SUPR", "DECR")) or q is None or q == 0:
            motivos.append(f"aditivos linha {r}: tipo ou quantidade inválidos.")
            continue
        if "NOVO" in t and str(ad[f"G{r}"].value or "").strip().upper() != "C0" and not e6_ok:
            motivos.append(f"aditivos linha {r}: item novo com VU em base posterior a C0 (E6).")
            continue
        delta = abs(q) if t.startswith("ACR") else -abs(q)
        n = _dec(ad[f"N{r}"].value)
        if n is None or _q(n) != _q(delta) or ad[f"O{r}"].value != "OK":
            motivos.append(f"aditivos linha {r}: memória do aditivo divergente da entrada.")
            continue
        eventos.append({"linha": r, "item": _id(item), "data": data, "delta": delta})
    saida["eventos"] = [{**e, "data": e["data"].isoformat(), "delta": float(e["delta"])} for e in eventos]
    if "CICLO_EM_EXECUCAO" not in wb.sheetnames:
        motivos.append("Posição física (CICLO_EM_EXECUCAO) ausente.")
    else:
        cee = wb["CICLO_EM_EXECUCAO"]
        pos = _data(cee["D5"].value)
        for r in range(2, 201):
            ident = _id(ir.cell(r, 1).value)
            if not ident:
                continue
            k = r + 11
            ref = _data(cee.cell(k, 17).value)
            periodo = _dec(cee.cell(k, 9).value)
            if _id(cee.cell(k, 1).value) != ident or not ref or not pos or ref > pos or periodo is None:
                motivos.append(f"Item {ir.cell(r, 1).value}: posição física sem referência comparável.")
                continue
            esperado = sum((e["delta"] for e in eventos if e["item"] == ident and ref < e["data"] <= pos),
                           Decimal(0))
            if _q(periodo) != _q(esperado):
                motivos.append(f"Item {ir.cell(r, 1).value}: alterações do período divergem dos aditivos.")
    if str(f["R77"].value or "").strip() != "Sim":
        motivos.append("Confirmação financeiro!R77 ausente: aditivos não comprovados na posição.")
    for addr in ("B24", "B25"):
        if not _vazio(m[addr].value):
            motivos.append(f"MEMORIA_RESULTADOS!{addr}: ajuste ou VTA manual não entra nesta composição.")
    if _dec(m["N263"].value) not in (None, Decimal(0)) or _dec(m["T48"].value) != Decimal(0):
        motivos.append("Complemento monetário ou alerta de aditivos presente.")
    if "RESULTADOS_DETALHE" in wb.sheetnames:
        det = wb["RESULTADOS_DETALHE"]
        if any(not _vazio(det[f"{c}{r}"].value) for r in range(43, 51) for c in "CDEFG"):
            motivos.append("Ajustes monetários em RESULTADOS_DETALHE exigem avaliação própria.")
    cache = m["BH3"].value
    python_ok = not motivos
    if python_ok and cache is not True:
        motivos.append("Prova Excel dos movimentos (BH3) não confirmada.")
    elif not python_ok and cache is True:
        motivos.append("Prova Excel × Python divergente: o Excel aceitou movimentos que o Python recusa.")
    saida["provado"] = python_ok and cache is True
    return saida
