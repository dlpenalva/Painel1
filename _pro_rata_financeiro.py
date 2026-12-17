"""Remuneração fixa por dias corridos, com prova do pagamento informado."""
from __future__ import annotations

from calendar import monthrange
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from functools import partial
from math import isfinite

from _metodologia_coleta import INTEGRAL, NATUREZA_FIXA, PRO_RATA, ler_metodologia_coleta
from _metodo_apuracao import normalizar_metodo


LINHAS_FIN = range(2, 74)
LINHAS_MOV = range(56, 66)
PREFIXO_VTA_MENSAL = '=IF(AND($BT$8,OR(NOT($BT$9),AND($BT$2,NOT($BT$6)),$B$44>0)),"",'


def _data(valor):
    return valor.date() if isinstance(valor, datetime) else valor if isinstance(valor, date) else None


def _numero(valor):
    return (Decimal(str(valor)) if isinstance(valor, (int, float))
            and not isinstance(valor, bool) and isfinite(valor) else None)


def _moeda(valor):
    return valor.quantize(Decimal(".01"), rounding=ROUND_HALF_UP)


def _vazio(valor):
    return valor in (None, "")


def criterio_financeiro_mensal(wb):
    if not all(a in wb.sheetnames for a in ("CONTROLE", "MEMORIA_RESULTADOS", "financeiro", "parametros")):
        return None
    c = wb["CONTROLE"]
    met = ler_metodologia_coleta(c, str(c["B16"].value or "").strip()) or {}
    if normalizar_metodo(c["B1"].value) == "principal" and met.get("natureza") == NATUREZA_FIXA:
        return met.get("criterio") if met.get("criterio") in (INTEGRAL, PRO_RATA) else None
    return None


def pro_rata_ativo(wb):
    return criterio_financeiro_mensal(wb) == PRO_RATA


def _contrato(wb):
    c, p = wb["CONTROLE"], wb["parametros"]
    inicio, fim, corte = (_data(c[ref].value) for ref in ("B52", "B53", "B3"))
    marco = _data(p["C2"].value)
    mensal = _numero(c["B51"].value)
    if (not inicio or not fim or not corte or not marco or not inicio <= min(fim, corte)
            or inicio.replace(day=1) < marco.replace(day=1)
            or mensal is None or mensal <= 0 or mensal != _moeda(mensal)):
        raise ValueError("Informe a mensalidade-base e as datas comprovadas de início e fim da vigência.")
    if "aditivos" in wb.sheetnames:
        ad = wb["aditivos"]
        relevantes = any(ad[f"A{r}"].value not in (None, "")
                         and (_data(ad[f"B{r}"].value) or inicio) <= min(corte, fim)
                         for r in range(2, 201))
        if relevantes and str(c["B54"].value or "").casefold() != "sim":
            raise ValueError("Confira os aditivos até o corte e declare as alterações da mensalidade em CONTROLE.")

    precos = {inicio: mensal}
    for r in LINHAS_MOV:
        d, v, fonte = (c[f"{col}{r}"].value for col in "ABD")
        if all(_vazio(x) for x in (d, v, fonte)):
            continue
        data, valor = _data(d), _numero(v)
        if (not data or not inicio <= data <= fim or valor is None or valor <= 0
                or valor != _moeda(valor) or not str(fonte or "").strip()):
            raise ValueError(f"Informe data de efeito, nova mensalidade-base e instrumento na linha {r} de CONTROLE.")
        if data in precos:
            raise ValueError("Use a mensalidade inicial no início da vigência e uma única alteração por data.")
        precos[data] = valor

    return inicio, min(fim, corte), marco, precos


def _efeitos(wb):
    c, p = wb["CONTROLE"], wb["parametros"]
    fatores = [Decimal(1)]
    efeitos = {}
    ultimo = None
    for k in range(1, 5):
        r = k + 2
        fator = fatores[-1]
        if str(p[f"A{r}"].value or "").casefold() == "sim":
            pct, referencia = _numero(p[f"E{r}"].value), _data(p[f"H{r}"].value)
            efeito = _data(c[f"G{55 + k}"].value)
            minimo = (ultimo.replace(year=ultimo.year + 1,
                                     day=min(ultimo.day, monthrange(ultimo.year + 1, ultimo.month)[1]))
                      if ultimo else None)
            if (pct is None or pct <= -1 or (pct and (
                    not efeito or not referencia or efeito < referencia
                    or efeito.replace(day=1) != referencia.replace(day=1)
                    or (minimo and efeito < minimo)
                    or "PRECLUSO" in str(p[f"G{r}"].value or "").upper()))):
                raise ValueError(f"Confira o percentual e informe a data exata de efeito de C{k} em CONTROLE, na competência apurada.")
            fator *= 1 + pct
            if pct:
                efeitos[efeito] = k
                ultimo = efeito
        fatores.append(fator)
    return efeitos, fatores


def efeito_para_saldo(wb, ciclo, legado):
    if criterio_financeiro_mensal(wb):
        par = wb["parametros"]
        if str(par[f"A{ciclo + 2}"].value or "").strip().casefold() == "sim" and _numero(par[f"E{ciclo + 2}"].value):
            return _data(wb["CONTROLE"][f"G{55 + ciclo}"].value) or legado
    return legado


def expressao_efeito_para_saldo(ciclo, legado):
    """Mesma regra de corte na memória e na posição física, sem referência circular."""
    atual = f"INDEX(CONTROLE!$G$56:$G$59,MAX(1,{ciclo}))"
    computa = f'INDEX(parametros!$A$2:$A$6,{ciclo}+1)="Sim"'
    percentual = f'N(INDEX(parametros!$E$2:$E$6,{ciclo}+1))<>0'
    habilitado = ('OR(ISNUMBER(SEARCH("Financeiro",CONTROLE!$B$1)),'
                  'ISNUMBER(SEARCH("Principal",CONTROLE!$B$1)))')
    criterio = "TRIM(CONTROLE!$B$19)"
    return (f'IFERROR(IF(AND({habilitado},TRIM(CONTROLE!$B$18)="{NATUREZA_FIXA}",'
            f'OR({criterio}="{PRO_RATA}",{criterio}="{INTEGRAL}"),{ciclo}>=1,{computa},{percentual},ISNUMBER({atual}),{atual}>0),'
            f'{atual},{legado}),{legado})')


def calcular_competencia(competencia, inicio, fim, precos, efeitos, fatores, limite_ciclo=4):
    """Extrai faixas homogêneas por vigência, efeito e alteração de mensalidade."""
    divisor = monthrange(competencia.year, competencia.month)[1]
    primeiro = max(inicio, competencia)
    ultimo = min(fim, competencia.replace(day=divisor))
    if primeiro > ultimo:
        return None
    eventos = ({primeiro, ultimo + timedelta(days=1)}
               | {d for d in precos if primeiro < d <= ultimo}
               | {d for d in efeitos if primeiro < d <= ultimo and efeitos[d] <= limite_ciclo})
    marcos = sorted(eventos)
    faixas = []
    base_total = atualizado_total = Decimal(0)
    for de, ate in zip(marcos, marcos[1:]):
        mensal = precos[max(d for d in precos if d <= de)]
        ciclo = max((k for d, k in efeitos.items() if d <= de), default=0)
        fator = fatores[min(ciclo, limite_ciclo)]
        dias = (ate - de).days
        base = mensal * dias / divisor
        atualizado = base * fator
        base_total += base
        atualizado_total += atualizado
        faixas.append(dict(inicio=de, fim=ate - timedelta(days=1), dias=dias, divisor=divisor,
                           preco_base=mensal, preco_atualizado=_moeda(mensal * fator),
                           base=_moeda(base), valor=_moeda(atualizado)))
    base_total, atualizado_total = _moeda(base_total), _moeda(atualizado_total)
    # O centavo de fechamento da competência pertence à última faixa demonstrada.
    for campo, total in (("base", base_total), ("valor", atualizado_total)):
        faixas[-1][campo] += total - sum(f[campo] for f in faixas)
    return dict(competencia=competencia, faixas=faixas, base=base_total, valor=atualizado_total,
                diferenca=atualizado_total - base_total)


def ler_remuneracao_financeira(wb):
    """Recalcula a partir das entradas. E/F são conferidas antes do uso econômico."""
    criterio = criterio_financeiro_mensal(wb)
    if not criterio:
        return {}
    fin = wb["financeiro"]
    competencias = Counter(_data(fin[f"A{r}"].value) for r in LINHAS_FIN)
    linhas = {}
    avisos = []
    marco = _data(wb["parametros"]["C2"].value)
    calcular = None
    try:
        efeitos, fatores = _efeitos(wb)
        if criterio == PRO_RATA:
            inicio, fim, marco, precos = _contrato(wb)
            calcular = partial(calcular_competencia, inicio=inicio, fim=fim, precos=precos,
                               efeitos=efeitos, fatores=fatores)
        elif not marco or not _data(wb["CONTROLE"]["B3"].value):
            raise ValueError("Informe o início da cronologia contratual e a data de corte.")
    except ValueError as exc:
        avisos.append(str(exc))

    for r in LINHAS_FIN:
        comp = _data(fin[f"A{r}"].value)
        pago_bruto = fin[f"C{r}"].value
        pago = _numero(pago_bruto)
        g = str(fin[f"G{r}"].value or "").casefold()
        linha = None
        if not avisos and comp and comp.day == 1:
            ciclo = ((comp.year - marco.year) * 12 + comp.month - marco.month) // 12
            if 0 <= ciclo <= 4:
                limite = max(0, ciclo - 1) if g in ("não", "nao") else 4
                if calcular:
                    linha = calcular(comp, limite_ciclo=limite)
                elif pago is not None and 0 < pago and comp <= _data(wb["CONTROLE"]["B3"].value):
                    # Mês cheio: o preço da abertura vigora na competência inteira.
                    adquirido = max((k for dia, k in efeitos.items() if dia <= comp), default=0)
                    atualizado = _moeda(pago * fatores[min(adquirido, limite)])
                    linha = dict(competencia=comp, base=pago, valor=atualizado,
                                 diferenca=atualizado - pago)
        motivo = ""
        if not _vazio(pago_bruto) and pago != 0:
            if not linha or competencias[comp] != 1 or g not in ("sim", "nao", "não"):
                motivo = "Vigência, competência ou efeito sem comprovação."
            elif pago != linha["base"]:
                motivo = "O pagamento informado difere da base proporcional comprovada."
            elif (_numero(fin[f"E{r}"].value) != linha["valor"]
                  or _numero(fin[f"F{r}"].value) != linha["diferenca"]):
                motivo = "O resultado no Excel diverge da prova da competência. Recalcule e salve a Coleta."
        elif pago == 0 and any(fin[f"{col}{r}"].value not in (0, "", None) for col in "EF"):
            motivo = "Pagamento zero com valor atualizado ou diferença diferente de zero."
        if linha or motivo:
            linhas[r] = {**(linha or {}), "pago": pago, "motivo": motivo}
    return dict(criterio=criterio, linhas=linhas, avisos=avisos)


def ler_pro_rata_financeiro(wb):
    return ler_remuneracao_financeira(wb) if pro_rata_ativo(wb) else {}


def valor_pago_pro_rata(prova, linha, pago):
    """Valor atualizado utilizável na mesma competência já verificada."""
    item = (prova.get("linhas") or {}).get(linha) or {}
    if item.get("motivo"):
        return None
    return Decimal(0) if pago == 0 else item.get("valor")


def _caixa_contratual(c):
    from copy import copy
    from openpyxl.worksheet.datavalidation import DataValidation

    rotulos = {
        "A50": "REMUNERAÇÃO MENSAL FIXA — PRO RATA",
        "A51": "Mensalidade-base inicial (R$)",
        "A52": "Início efetivo da vigência",
        "A53": "Encerramento efetivo da vigência",
        "A54": "Movimentos até o corte conferidos?",
        "A55": "Data de efeito da alteração",
        "B55": "Nova mensalidade-base (R$)",
        "D55": "Instrumento de referência",
        "F55": "Ciclo com reajuste",
        "G55": "Data exata do efeito",
        "D51": "Informe a base sem os reajustes em apuração, na mesma base dos pagamentos.",
        "D52": "Use as datas efetivas do contrato. O corte da apuração limita os dias considerados.",
        "D53": "No Financeiro, informe os pagamentos na coluna C. Confira a memória diária na WEB.",
        "D54": "Registre a mensalidade integral após cada alteração formalizada. Confirme a conferência dos aditivos.",
        "A67": (f'=IF(AND(TRIM(B18)="{NATUREZA_FIXA}",TRIM(B19)="{PRO_RATA}",MEMORIA_RESULTADOS!$B$4<>"Financeiro"),'
                '"Pro rata disponível pelo Financeiro. A apuração segue o método selecionado.",'
                'IF(MEMORIA_RESULTADOS!$BT$7,'
                'IF(MEMORIA_RESULTADOS!$BT$9,"Integral: use o preço vigente no primeiro dia da competência.",'
                '"Integral: confira as datas exatas de efeito."),'
                'IF(NOT(MEMORIA_RESULTADOS!$BT$2),"",IF(NOT(MEMORIA_RESULTADOS!$BT$6),'
                '"Pro rata: confira mensalidade, vigência, efeitos ou movimentos.",'
                'IF(MEMORIA_RESULTADOS!$B$44>0,"Pro rata: revise as competências pagas. Consulte a memória na WEB.",'
                '"Pro rata por dias corridos: os valores apurados e a memória por faixa estão na WEB.")))))'),
    }
    rotulos.update({f"F{55+k}": f"C{k}" for k in range(1, 5)})
    entradas = {"B51", "B52", "B53", "B54", *(f"G{r}" for r in range(56, 60)),
                *(f"{col}{r}" for r in LINHAS_MOV for col in "ABD")}
    for ref in (*rotulos, *entradas):
        if c[ref].value is not None or ref in c.merged_cells:
            raise ValueError(f"Área do pro rata ocupada em CONTROLE!{ref}.")
    for ref, texto in rotulos.items():
        c[ref] = texto
        c[ref]._style = copy(c["A5" if ref in ("A50", "A55", "B55", "D55", "F55", "G55") else "A14"]._style)
        if ref in ("A50", "D51", "D52", "D53", "D54", "A67"):
            c.merge_cells(f"{ref}:H{c[ref].row}")
        if ref in ("D51", "D52", "D53", "D54", "G55"):
            alinhamento = copy(c[ref].alignment)
            alinhamento.wrap_text = True
            c[ref].alignment = alinhamento
            c.row_dimensions[c[ref].row].height = 28
    for ref in entradas:
        c[ref]._style = copy(c["B1"]._style)
        if ref in ("B52", "B53") or ref.startswith(("A", "G")):
            c[ref].number_format = "dd/mm/yyyy"
        elif ref != "B54" and ref.startswith("B"):
            c[ref].number_format = '#,##0.00'
    dv = DataValidation(type="list", formula1='"Sim,Não"', showErrorMessage=True, allow_blank=True)
    c.add_data_validation(dv)
    dv.add("B54")


def _instalar_faixas(mem):
    c = "CONTROLE!"
    p = "parametros!"
    fim = "$BT$4"
    inicios, valores = f"{c}$A$56:$A$65", f"{c}$B$56:$B$65"
    efeitos = tuple(
        (r, f'AND({p}$A${r}="Sim",ISNUMBER({p}$E${r}),{p}$E${r}<>0)')
        for r in range(3, 7)
    )
    mem["BT1"] = "PRO_RATA_FINANCEIRO_1221"
    mem["BT2"] = f'=AND($B$4="Financeiro",TRIM({c}$B$18)="{NATUREZA_FIXA}",TRIM({c}$B$19)="{PRO_RATA}")'
    mem["BT7"] = f'=AND($B$4="Financeiro",TRIM({c}$B$18)="{NATUREZA_FIXA}",TRIM({c}$B$19)="{INTEGRAL}")'
    mem["BT8"] = "=OR($BT$2,$BT$7)"
    mem["BT3"] = f"={c}$B$52"
    mem["BT4"] = f"=MIN({c}$B$53,{c}$B$3)"
    mem["BT5"] = f"={c}$B$51"
    mov = 'SUMPRODUCT(--(aditivos!$A$2:$A$200<>""),--((NOT(ISNUMBER(aditivos!$B$2:$B$200))+(aditivos!$B$2:$B$200<=$BT$4))>0))'
    ordem = "0"
    regras_efeito = []
    for r, ativo in efeitos:
        d = f"{c}$G${r + 53}"
        referencia = f"{p}$H${r}"
        pct = f"{p}$E${r}"
        regras_efeito.append(
            f'OR({p}$A${r}<>"Sim",AND(ISNUMBER({pct}),{pct}>-1,'
            f'OR({pct}=0,AND(ISNUMBER({d}),ISNUMBER({referencia}),{d}>={referencia},'
            f'YEAR({d})=YEAR({referencia}),MONTH({d})=MONTH({referencia}),'
            f'IF({ordem}=0,TRUE,{d}>=EDATE({ordem},12)),'
            f'ISERROR(SEARCH("PRECLUSO",{p}$G${r}))))))'
        )
        ordem = f"MAX({ordem},IF({ativo},{d},0))"
    mem["BT6"] = (
        f'=IFERROR(AND($BT$2,ISNUMBER({c}$B$52),ISNUMBER({c}$B$53),ISNUMBER({c}$B$3),'
        f'ISNUMBER({p}$C$2),$BT$3>=DATE(YEAR({p}$C$2),MONTH({p}$C$2),1),'
        f'$BT$3>0,{fim}>=$BT$3,ISNUMBER({c}$B$51),$BT$5>0,$BT$5=ROUND($BT$5,2),'
        f'OR({mov}=0,{c}$B$54="Sim"),COUNTIF($BZ$2:$BZ$11,0)=0,$BT$9),FALSE)'
    )
    mem["BT9"] = (f'=IFERROR(AND($BT$8,ISNUMBER({p}$C$2),ISNUMBER({c}$B$3),'
                  + ",".join(regras_efeito) + "),FALSE)")
    mem["BU2"] = "=$BT$3"
    for i, (r, ativo) in enumerate(efeitos, 3):
        d = f"{c}$G${r + 53}"
        mem[f"BU{i}"] = f"=IF(AND({ativo},ISNUMBER({d}),{d}>$BT$3,{d}<={fim}),{d},{fim}+1)"
    for i, r in enumerate(LINHAS_MOV, 7):
        d, v, f = (f"{c}${col}${r}" for col in "ABD")
        mem[f"BU{i}"] = f"=IF(AND(ISNUMBER({d}),{d}>$BT$3,{d}<={fim}),{d},{fim}+1)"
        mem[f"BZ{i - 5}"] = (
            f'=IF(COUNTA({d},{v},{f})=0,1,IFERROR(--AND(ISNUMBER({d}),{d}>$BT$3,'
            f'{d}<={c}$B$53,ISNUMBER({v}),{v}>0,{v}=ROUND({v},2),'
            f'LEN(TRIM({f}))>0,COUNTIF({inicios},{d})=1),0))'
        )
    mem["BU17"] = f"={fim}+1"
    for r in range(2, 18):
        mem[f"BV{r}"] = f"=SMALL($BU$2:$BU$17,{r - 1})"
        if r == 17:
            continue
        d = f"BV{r}"
        ult_preco = "MAX(0," + ",".join(
            f'IF(AND(ISNUMBER({c}$A${i}),{c}$A${i}<={d}),{c}$A${i},0)' for i in LINHAS_MOV
        ) + ")"
        mem[f"BW{r}"] = f'=IF(BY{r}=0,$BT$5,INDEX({valores},MATCH(BY{r},{inicios},0)))'
        mem[f"BY{r}"] = f"={ult_preco}"
        mem[f"BX{r}"] = "=MAX(1," + ",".join(
            f'IF(AND({ativo},ISNUMBER({c}$G${i + 53}),{c}$G${i + 53}<={d}),{i - 1},1)'
            for i, ativo in efeitos
        ) + ")"
        mem[f"CA{r}"] = f"=INDEX({p}$E$11:$E$15,BX{r})"


def formula_com_pro_rata(r, col, legado):
    if col == "E":
        calculado = f'IF(AND(C{r}<>"",MEMORIA_RESULTADOS!CH{r}="OK"),IF(C{r}=0,0,MEMORIA_RESULTADOS!CF{r}),"")'
    else:
        calculado = f'IF(ISNUMBER(E{r}),ROUND(E{r}-C{r},2),"")'
    return f'=IF(MEMORIA_RESULTADOS!$BT$8,{calculado},{legado[1:]})'


def _instalar_competencias(wb):
    mem, fin = wb["MEMORIA_RESULTADOS"], wb["financeiro"]
    ativo = "MEMORIA_RESULTADOS!$BT$2"
    for r in LINHAS_FIN:
        a, b, c, g = (f"financeiro!${col}${r}" for col in "ABCG")
        esq = f"($BV$2:$BV$16+(CB{r}-$BV$2:$BV$16)*($BV$2:$BV$16<CB{r}))"
        dir = f"($BV$3:$BV$17+(CC{r}-$BV$3:$BV$17)*($BV$3:$BV$17>CC{r}))"
        dias = f"({dir}-{esq})*({dir}>{esq})"
        fator = f'($CA$2:$CA$16+($BX$2:$BX$16>CG{r})*(INDEX(parametros!$E$11:$E$15,CG{r})-$CA$2:$CA$16))'
        mem[f"CB{r}"] = f'=IF(ISNUMBER({a}),MAX({a},$BT$3),0)'
        mem[f"CC{r}"] = f'=IF(ISNUMBER({a}),MIN(EOMONTH({a},0)+1,$BT$4+1),0)'
        mem[f"CD{r}"] = f'=IF(ISNUMBER({a}),DAY(EOMONTH({a},0)),1)'
        mem[f"CG{r}"] = f'=IF(OR({g}="Nao",{g}="Não"),MAX(1,IFERROR(VALUE(RIGHT({b},1)),1)),5)'
        primeiro_dia = "MAX(1," + ",".join(
            f'IF(AND(parametros!$A${i}="Sim",ISNUMBER(CONTROLE!$G${i + 53}),'
            f'parametros!$E${i}<>0,CONTROLE!$G${i + 53}<={a}),{i-1},1)'
            for i in range(3, 7)
        ) + ")"
        d = fin[f"D{r}"]
        d.value = (f'=IF(MEMORIA_RESULTADOS!$BT$7,IF(AND(MEMORIA_RESULTADOS!$BT$9,ISNUMBER(A{r})),'
                   f'INDEX(parametros!$E$11:$E$15,MIN(MEMORIA_RESULTADOS!CG{r},{primeiro_dia})),""),{d.value[1:]})')
        for col, ajuste in (("CE", ""), ("CF", "*" + fator)):
            integral = c if not ajuste else f'ROUND({c}*financeiro!D{r},2)'
            mem[f"{col}{r}"] = (
                f'=IFERROR(IF($BT$7,IF(AND($BT$9,ISNUMBER({a}),DAY({a})=1,{a}<=CONTROLE!$B$3,'
                f'ISNUMBER({c}),{c}>0),{integral},""),IF(AND($BT$6,ISNUMBER({a}),DAY({a})=1,CC{r}>CB{r}),'
                f'ROUND(SUMPRODUCT(({dias})*$BW$2:$BW$16{ajuste})/CD{r},2),"")),"")'
            )
        mem[f"CH{r}"] = (
            f'=IF(NOT($BT$8),"",IFERROR(IF({c}="","VAZIO",'
            f'IF(AND(ISNUMBER({c}),{c}=0),"OK",'
            f'IF(AND(ISNUMBER({c}),{c}>0,ISNUMBER(CE{r}),{c}=CE{r},ISNUMBER(CF{r}),'
            f'$AJ{r}=1,OR({g}="Sim",{g}="Nao",{g}="Não"),'
            f'OR({b}="c0",{b}="c1",{b}="c2",{b}="c3",{b}="c4")),"OK","REVISAR"))),"REVISAR"))'
        )
        for col in "EF":
            cel = fin[f"{col}{r}"]
            cel.value = formula_com_pro_rata(r, col, cel.value)
        # Competências usam o primeiro dia, inclusive no mês de início parcial.
        b_cel = fin[f"B{r}"]
        ancora = "parametros!$C$2"
        cond = f"$A{r}<{ancora}"
        if cond not in b_cel.value:
            raise ValueError(f"Enquadramento inesperado em financeiro!B{r}.")
        b_cel.value = b_cel.value.replace(
            cond, f'$A{r}<IF({ativo},DATE(YEAR({ancora}),MONTH({ancora}),1),{ancora})', 1,
        )
        ak = mem[f"AK{r}"]
        ak.value = f'=IF($BT$8,IF(CH{r}="OK","VALIDO",IF(CH{r}="VAZIO","VAZIO","INVALIDO")),{ak.value[1:]})'
        r_cel = fin[f"R{r}"]
        r_cel.value = f'=IF(AND(MEMORIA_RESULTADOS!$BT$8,N(M{r})>0),"REVISAR",{r_cel.value[1:]})'

    b44 = mem["B44"]
    b44.value = f'=IF($BT$8,COUNTIF($CH$2:$CH$73,"REVISAR"),{b44.value[1:]})'
    b26 = mem["B26"]
    trava = '=IF($BF$5="BLOQUEADO","",'
    if not b26.value.startswith(trava):
        raise ValueError("Forma inesperada da trava econômica em MEMORIA_RESULTADOS!B26.")
    b26.value = trava + PREFIXO_VTA_MENSAL[1:] + b26.value[len(trava):] + ')'


def instalar_pro_rata_financeiro(wb):
    _caixa_contratual(wb["CONTROLE"])
    mem = wb["MEMORIA_RESULTADOS"]
    for col in ("BT", "BU", "BV", "BW", "BX", "BY", "BZ", "CA", "CB", "CC", "CD", "CE", "CF", "CG", "CH"):
        if any(mem[f"{col}{r}"].value is not None for r in LINHAS_FIN) or mem[f"{col}1"].value is not None:
            raise ValueError(f"Área técnica do pro rata ocupada em {col}.")
        mem.column_dimensions[col].hidden = True
    _instalar_faixas(mem)
    _instalar_competencias(wb)
