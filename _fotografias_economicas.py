"""Fotografias econômicas por referência — R2 (Cl8us 12.37).

Generaliza o bloco 8 da aba GRAFICOS (linhas 58-67) para os três métodos,
sem novas linhas (limite estrutural de 80 linhas) e sem segundo motor:

* aberturas C0-C4: execução anterior à data da fotografia (movimentos da
  própria data excluídos) + saldo naquela data, na base de preço do ciclo;
* posição atual: execução até a data da posição (movimentos da data
  incluídos) + saldo na mesma data;
* referência oficial: composição canônica do VTA (mesmas parcelas de B26),
  exigida a convergência ao centavo com MEMORIA_RESULTADOS!B26.

O VTA de cada fotografia é DEMONSTRATIVO: não substitui o VTA oficial,
não usa valores posteriores para reconstituir posições anteriores e não
leva o potencial atual para fotografias anteriores (PCs: só o potencial
positivo de PCs anteriores à data, R8). O Financeiro preserva integralmente
as fórmulas da conferência 12.36.
"""
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP

M = "MEMORIA_RESULTADOS!"
LINHAS_ABERTURA = tuple(range(60, 65))
LINHA_POSICAO = 65
COL_QTD_ABERTURA = ("G", "K", "O", "S", "W")      # QTD_REM_AJUSTADA_Ck (até o corte)
# R2: na data da abertura valem as quantidades da própria fotografia; aditivos
# posteriores à abertura (DELTA_POSTERIOR_ABERTURA_Ck) não retroagem a ela.
COL_QTD_BASE = ("F", "J", "N", "R", "V")          # QTD_REM_BASE_Ck
COL_DELTA_POSTERIOR = ("AB", "AC", "AD", "AE", "AF")
COL_VU = ("C", "D", "E", "F", "G")                # historico_VU C0..C4
COL_VALOR_ITENS = ("F", "H", "J", "L", "N")
SEM_AJUSTE = (f'AND(N({M}$B$24)=0,{M}$B$25="",N({M}$N$263)=0,{M}$T$48=0)')
ROTULO_QTD = "Qtd. remanescente (Σ unidades)"
TITULO = ("8. Fotografias econômicas por referência — VTA DEMONSTRATIVO "
          "(não substitui o VTA oficial de RESULTADOS)")


def _data(x):
    return x.date() if isinstance(x, datetime) else x if isinstance(x, date) else None


def _num(x):
    return isinstance(x, (int, float, Decimal)) and not isinstance(x, bool)


def _dec(x):
    return Decimal(str(x)).quantize(Decimal(".01"), rounding=ROUND_HALF_UP)


# ---------------------------------------------------------------- fórmulas

def _oficial_pcs(r):
    """Linha que espelha a referência oficial dos PCs (posição ou abertura)."""
    if r == LINHA_POSICAO:
        return f"N({M}$T$49)=1"
    return f"AND(N({M}$T$49)<>1,{M}$W$46={r - 60})"


def _exec_pcs_abertura(r):
    k = r - 60
    d = f"$D${r}"
    pc = "itens_PC!"
    atual = (f'SUMIFS({pc}$D$2:$D$5001,{pc}$C$2:$C$5001,"C{k}",{pc}$B$2:$B$5001,"<"&{d})'
             f'+SUMIFS({pc}$H$2:$H$5001,{pc}$C$2:$C$5001,"C{k}",{pc}$B$2:$B$5001,"<"&{d})'
             f'+SUMIFS({pc}$J$2:$J$5001,{pc}$C$2:$C$5001,"C{k}",{pc}$J$2:$J$5001,">0",'
             f'{pc}$B$2:$B$5001,"<"&{d},{pc}$B$2:$B$5001,"<="&{M}$T$31)')
    anteriores = ""
    if k >= 1:
        anteriores = f"{M}$T$21+SUM({M}$T$42:$T${41 + k})+"
        if k >= 2:
            anteriores += f"SUM({pc}$O$4:$O${2 + k})+SUM({pc}$Q$4:$Q${2 + k})+"
    gates = (f'{M}$B$4="PCs",ISNUMBER({M}$T$20),{M}$T$20>={k},{M}$W${41 + k}=1,'
             f'ISNUMBER({d}),{SEM_AJUSTE}')
    oficial = f'ROUND({M}$T$21+{M}$T$22+{M}$BP$8+{M}$T$50+{M}$T$39,2)'
    return (f'IF(AND({gates}),IF({_oficial_pcs(r)},{oficial},ROUND({anteriores}{atual},2)),"")')


def _exec_pcs_posicao():
    gates = (f'{M}$B$4="PCs",{M}$W$49=1,CICLO_EM_EXECUCAO!$C$3=CONTROLE!$B$2,'
             f'N({M}$T$49)=1,{SEM_AJUSTE}')
    return f'IF(AND({gates}),ROUND({M}$T$21+{M}$T$22+{M}$BP$8+{M}$T$50+{M}$T$39,2),"")'


def _exec_itens_abertura(r):
    k = r - 60
    soma = "0" if k == 0 else "+".join(
        f"SUM(itens_Consumidos!${c}$2:${c}$200)" for c in COL_VALOR_ITENS[:k])
    gates = (f'{M}$B$4="Itens",ISNUMBER({M}$T$20),{M}$T$20>={k},{M}$W${41 + k}=1,'
             f'ISNUMBER($D${r}),ISNUMBER(parametros!$C${2 + k}),$D${r}=parametros!$C${2 + k},'
             f'{SEM_AJUSTE}')
    return f'IF(AND({gates}),ROUND({soma},2),"")'


def _exec_itens_posicao():
    gates = f'{M}$B$4="Itens",ISNUMBER({M}$F$20),ISNUMBER({M}$D$35),{SEM_AJUSTE}'
    return f'IF(AND({gates}),ROUND({M}$F$20,2),"")'


def _corpo(formula):
    return formula[1:] if isinstance(formula, str) and formula.startswith("=") else formula


def _formula_execucao(r, financeiro):
    pcs = _exec_pcs_posicao() if r == LINHA_POSICAO else _exec_pcs_abertura(r)
    itens = _exec_itens_posicao() if r == LINHA_POSICAO else _exec_itens_abertura(r)
    return (f'=IF({M}$B$4="PCs",IFERROR({pcs},""),'
            f'IF({M}$B$4="Itens",IFERROR({itens},""),{_corpo(financeiro)}))')


# Sem dependência circular: no Financeiro, BD2/BD7/BH4/BH5 leem o espelho
# MEMORIA_RESULTADOS!BV:BZ (12.42), que reproduz o ramo Financeiro de GRAFICOS
# D/F/H/J 60–65, e T49/T23/D35 dependem de BD2. O Excel avalia todos os
# argumentos de AND(); por isso o método é sempre testado num IF próprio, e o
# ramo do Financeiro avalia só a fórmula 12.36 original.

def _sem_movimento_posterior(k):
    c = f"posicao_contratual!${COL_DELTA_POSTERIOR[k]}$2:${COL_DELTA_POSTERIOR[k]}$201"
    return f'COUNTIF({c},">0")+COUNTIF({c},"<0")=0'


def _saldo_na_abertura(k):
    q = f"posicao_contratual!${COL_QTD_BASE[k]}$2:${COL_QTD_BASE[k]}$201"
    vu = f"historico_VU!${COL_VU[k]}$2:${COL_VU[k]}$201"
    return (f'IF(AND({M}$W${41 + k}=1,ISNUMBER({M}$T$20),{M}$T$20>={k}),'
            f'ROUND(SUMPRODUCT({q},{vu}),2),"")')


def _formula_saldo(r, existente):
    pcs = f'IF(ISNUMBER({M}$T$23),{M}$T$23,"")'
    fin = _corpo(existente)
    if r != LINHA_POSICAO:
        # Sem movimento posterior à abertura, BASE = AJUSTADA: fórmula 12.36 intacta.
        k = r - 60
        fin = f'IF({_sem_movimento_posterior(k)},{fin},{_saldo_na_abertura(k)})'
    pcs_ou_fin = f'IF({M}$B$4="PCs",IF({_oficial_pcs(r)},{pcs},{fin})'
    if r == LINHA_POSICAO:
        itens = f'IF(AND(ISNUMBER({M}$F$20),ISNUMBER({M}$D$35)),{M}$D$35,"")'
        return f'={pcs_ou_fin},IF({M}$B$4="Itens",{itens},{fin}))'
    return f'={pcs_ou_fin},{fin})'


def _formula_data_posicao(existente):
    fin = _corpo(existente)
    return (f'=IF({M}$B$4="Itens",IF(AND(N({M}$BB$2)<>1,ISNUMBER(CONTROLE!$B$3)),'
            f'CONTROLE!$B$3,{fin}),{fin})')


def _formula_quantidade(r):
    if r == LINHA_POSICAO:
        fisica = (f'IF(AND({M}$W$49=1,ISNUMBER(D{r})),'
                  f'ROUND(SUM(CICLO_EM_EXECUCAO!$C$13:$C$211),2),"")')
        return (f'=IFERROR(IF({M}$B$4="Itens",IF(N({M}$BB$2)<>1,ROUND(SUM({M}$BO$2:$BO$200),2),'
                f'{fisica}),{fisica}),"")')
    k = r - 60
    aj, base = COL_QTD_ABERTURA[k], COL_QTD_BASE[k]
    soma_aj = f"ROUND(SUM(posicao_contratual!${aj}$2:${aj}$201),2)"
    soma_base = f"ROUND(SUM(posicao_contratual!${base}$2:${base}$201),2)"
    # Referência oficial dos PCs pela abertura: quantidade do saldo oficial (T23).
    na_data = f"IF({_sem_movimento_posterior(k)},{soma_aj},{soma_base})"
    return (f'=IFERROR(IF(AND({M}$W${41 + k}=1,ISNUMBER({M}$T$20),{M}$T$20>={k}),'
            f'IF({M}$B$4="PCs",IF({_oficial_pcs(r)},{soma_aj},{na_data}),{na_data}),""),"")')


def _formula_vta(r, existente):
    return (f'=IF({M}$B$4="Financeiro",{_corpo(existente)},'
            f'IF(AND(OR({M}$B$4="PCs",{M}$B$4="Itens"),ISNUMBER(F{r}),ISNUMBER(H{r})),'
            f'ROUND(F{r}+H{r},2),""))')


def _vta_oficial_demonstrado():
    """VTA da fotografia que corresponde à referência oficial, por método."""
    # Financeiro: G66 da conferência 12.36; com aditivos provados (BH3), a
    # mesma posição F65+H65 que alimenta BH5.
    fin = (f'IF(ISNUMBER(G66),G66,IF(AND({M}$W$49=1,ISNUMBER(F65),ISNUMBER(H65)),'
           f'ROUND(F65+H65,2),""))')
    return (f'IF({M}$B$4="Financeiro",{fin},IF({M}$B$4="Itens",J65,'
            f'IF(N({M}$T$49)=1,J65,IFERROR(INDEX($J$60:$J$64,{M}$W$46+1),""))))')


def _texto_convergencia():
    j = _vta_oficial_demonstrado()
    return (f'&IFERROR(IF({M}$CH$5="OFICIAL"," VTA oficial"," VTA não validado")&" (B26): "&IF(ISNUMBER({M}$B$26),"R$ "&TEXT({M}$B$26,"#,##0.00")'
            f'&IF(ISNUMBER({j}),IF(ABS({j}-{M}$B$26)<=0.005,'
            f'" — a fotografia da referência oficial converge ao centavo.",'
            f'" — DIVERGÊNCIA: a fotografia da referência oficial não reproduz o VTA; fotografias apenas informativas."),'
            f'" — fotografia da referência oficial indisponível."),"não emitido; fotografias apenas informativas."),"")')


def _texto_metodo():
    return (f'IF(OR({M}$B$4="PCs",{M}$B$4="Itens"),'
            f'"Fotografias demonstrativas ("&{M}$B$4&"): cada abertura soma a execução anterior à data '
            f'(movimentos da própria data excluídos), na base de preço vigente em cada pagamento ou consumo, "'
            f'&"e o saldo naquela data; a posição atual inclui os movimentos até a data. Potencial de PCs: '
            f'somente o positivo de PCs anteriores à data. Não substituem o VTA oficial.",')


def aplicar_fotografias_economicas(wb):
    """Instala a generalização do bloco 8 após a conferência Financeiro 12.36."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from _guia_visual_vta import MARINHO

    def _celula(ref, texto, *, fundo=None, cor=MARINHO, negrito=False):
        # Mesmo estilo de _guia_visual_vta._bloco, sem mesclar: nenhuma
        # mesclagem de célula única é criada (ZERO CORRUPCAO XLSX).
        c = g[ref]
        c.value = texto
        c.font = Font(name="Calibri", size=11, color=cor, bold=negrito)
        c.alignment = Alignment(vertical="center", wrap_text=True, horizontal="left", indent=1)
        if fundo:
            c.fill = PatternFill("solid", fgColor=fundo)
        return c
    if "GRAFICOS" not in wb.sheetnames:
        return
    g = wb["GRAFICOS"]
    if not isinstance(g["F65"].value, str) or "cobertura_temporal" not in g["F65"].value:
        raise ValueError("Bloco 8 de GRAFICOS ausente: instale a conferência Financeiro antes.")
    g["A58"].value = TITULO
    mescladas = {str(x) for x in g.merged_cells.ranges}
    for r in range(59, 66):
        if f"D{r}:E{r}" in mescladas:
            g.unmerge_cells(f"D{r}:E{r}")
    _celula("D59", "Data", fundo=MARINHO, cor="FFFFFF", negrito=True)
    _celula("E59", ROTULO_QTD, fundo=MARINHO, cor="FFFFFF", negrito=True)
    _celula("F59", "Execução acumulada atualizada", fundo=MARINHO, cor="FFFFFF", negrito=True)
    _celula("J59", "VTA demonstrativo", fundo=MARINHO, cor="FFFFFF", negrito=True)
    for r in (*LINHAS_ABERTURA, LINHA_POSICAO):
        if r == LINHA_POSICAO:
            g[f"D{r}"].value = _formula_data_posicao(g[f"D{r}"].value)
        g[f"D{r}"].number_format = "dd/mm/yyyy"
        _celula(f"E{r}", _formula_quantidade(r)).number_format = "#,##0.##"
        g[f"F{r}"].value = _formula_execucao(r, g[f"F{r}"].value)
        g[f"H{r}"].value = _formula_saldo(r, g[f"H{r}"].value)
        g[f"J{r}"].value = _formula_vta(r, g[f"J{r}"].value)
    g["A67"].value = "=" + _texto_metodo() + _corpo(g["A67"].value) + ")" + _texto_convergencia()


# ---------------------------------------------------------------- leitura

def _ajustes_sem_data(m):
    b24, b25, n263, t48 = (m[c].value for c in ("B24", "B25", "N263", "T48"))
    return bool((_num(b24) and b24 != 0) or b25 not in (None, "")
                or (_num(n263) and n263 != 0) or (_num(t48) and t48 > 0))


def _pcs_python(wb, m, k, d):
    """Execução da abertura k dos PCs recomposta das linhas de itens_PC."""
    pc = wb["itens_PC"]
    corte = _data(wb["CONTROLE"]["B3"].value) or date(9999, 12, 31)
    total = Decimal(0)
    if k >= 1:
        t21 = m["T21"].value
        if not _num(t21):
            return None
        total += Decimal(str(t21))
    for linha in pc.iter_rows(min_row=2, max_row=5001, min_col=1, max_col=10, values_only=True):
        numero, dt, ciclo, valor, _, _, _, retro, _, pot = linha
        if numero in (None, "") and valor in (None, ""):
            continue
        dt = _data(dt)
        ciclo = str(ciclo or "").strip().upper()
        if len(ciclo) != 2 or ciclo[0] != "C" or not ciclo[1].isdigit():
            continue
        j = int(ciclo[1])
        base = (Decimal(str(valor)) if _num(valor) else 0) + (Decimal(str(retro)) if _num(retro) else 0)
        positivo = Decimal(str(pot)) if _num(pot) and pot > 0 and dt and dt <= corte else 0
        if 1 <= j < k:
            total += base
        if j < k:
            total += positivo
        if j == k and dt and d and dt < d:
            total += base + positivo
    return _dec(total)


def _pcs_oficial(m):
    vals = [m[c].value for c in ("T21", "T22", "BP8", "T50", "T39")]
    if not all(_num(v) for v in vals):
        return None
    return _dec(sum(Decimal(str(v)) for v in vals))


def _itens_python(wb, k):
    ws = wb["itens_Consumidos"]
    total = Decimal(0)
    for c in COL_VALOR_ITENS[:k]:
        for r in range(2, 201):
            v = ws[f"{c}{r}"].value
            if _num(v):
                total += Decimal(str(v))
    return _dec(total)


def _movimento_posterior_python(wb, k):
    if "posicao_contratual" not in wb.sheetnames:
        return False
    p = wb["posicao_contratual"]
    return any(_num(v) and v != 0 for (v,) in p.iter_rows(
        min_row=2, max_row=201, min_col=28 + k, max_col=28 + k, values_only=True))


def _saldo_na_abertura_python(wb, m, k):
    """Σ QTD_REM_BASE_Ck × VU_k (mesma regra de _saldo_na_abertura)."""
    t20 = m["T20"].value
    if not (m.cell(41 + k, 23).value == 1 and _num(t20) and t20 >= k):
        return None
    p, h = wb["posicao_contratual"], wb["historico_VU"]
    total = Decimal(0)
    for r in range(2, 202):
        q, vu = p.cell(r, 6 + 4 * k).value, h.cell(r, 3 + k).value
        if _num(q) and _num(vu):
            total += Decimal(str(q)) * Decimal(str(vu))
    return _dec(total)


def _valor_python(wb, m, metodo, r, d, saldo):
    """Mesma regra das fórmulas, a partir das fontes; None = indisponível."""
    if _ajustes_sem_data(m) or not _num(saldo):
        return None
    if r == LINHA_POSICAO:
        if metodo == "PCs":
            ciclo_ok = ("CICLO_EM_EXECUCAO" in wb.sheetnames
                        and wb["CICLO_EM_EXECUCAO"]["C3"].value == wb["CONTROLE"]["B2"].value)
            if not (m["W49"].value == 1 and ciclo_ok and m["T49"].value == 1):
                return None
            e = _pcs_oficial(m)
        else:
            f20 = m["F20"].value
            if not (_num(f20) and _num(m["D35"].value)):
                return None
            e = _dec(f20)
        return None if e is None else _dec(e + _dec(saldo))
    k = r - 60
    t20 = m["T20"].value
    if not (_num(t20) and t20 >= k and m.cell(41 + k, 23).value == 1 and d):
        return None
    if metodo == "PCs":
        oficial = m["T49"].value != 1 and m["W46"].value == k
        e = _pcs_oficial(m) if oficial else _pcs_python(wb, m, k, d)
    else:
        inicio = _data(wb["parametros"].cell(2 + k, 3).value)
        if inicio is None or inicio != d:
            return None
        e = _itens_python(wb, k)
    return None if e is None else _dec(e + _dec(saldo))


def _rotulo(r, wb=None):
    """12.38: fotografia física deslocada do início do ciclo não é abertura
    contratual (mesmo critério de GRAFICOS!A61:A64: parametros I <> C)."""
    if r == LINHA_POSICAO:
        return "Posição atual"
    k = r - 60
    if wb is not None and "parametros" in wb.sheetnames:
        foto = _data(wb["parametros"].cell(2 + k, 9).value)
        inicio = _data(wb["parametros"].cell(2 + k, 3).value)
        if foto is not None and inicio is not None and foto != inicio:
            return f"Fotografia física C{k}"
    return f"Abertura C{k}"


def ler_fotografias_economicas(wb, conferencia_financeira=None):
    """Lê o bloco 8 e confere Excel × Python; o VTA oficial continua em B26."""
    if "GRAFICOS" not in wb.sheetnames or "MEMORIA_RESULTADOS" not in wb.sheetnames:
        return {}
    g, m = wb["GRAFICOS"], wb["MEMORIA_RESULTADOS"]
    metodo = m["B4"].value
    if metodo not in ("Financeiro", "PCs", "Itens") or g["E59"].value != ROTULO_QTD:
        return {}
    fin, fin_exec = {}, {}
    if metodo == "Financeiro":
        for det in (conferencia_financeira or {}).get("referencias") or []:
            fin[det.get("referencia")] = det.get("valor")
            fin_exec[det.get("referencia")] = det.get("execucao")
    referencias, divergencias = [], []
    for r in (*LINHAS_ABERTURA, LINHA_POSICAO):
        d = _data(g[f"D{r}"].value)
        qtd, exe, saldo, vta = (g[f"{c}{r}"].value for c in "EFHJ")
        chave = "atual" if r == LINHA_POSICAO else f"C{r - 60}"
        k = r - 60
        na_data = (r != LINHA_POSICAO and _movimento_posterior_python(wb, k)
                   and not (metodo == "PCs" and m["T49"].value != 1 and m["W46"].value == k))
        if na_data:
            # R2: movimento posterior à abertura não retroage a ela; o saldo é
            # recomposto das fontes e confrontado com o Excel (prova dupla).
            saldo_py = _saldo_na_abertura_python(wb, m, k)
            if metodo == "Financeiro":
                e = fin_exec.get(chave)
                py = None if e is None or saldo_py is None else _dec(Decimal(str(e)) + saldo_py)
            else:
                py = None if saldo_py is None else _valor_python(wb, m, metodo, r, d, saldo_py)
            if not _num(vta) and _num(exe) and _num(saldo):
                vta = _dec(Decimal(str(exe)) + Decimal(str(saldo)))
        elif metodo == "Financeiro":
            v = fin.get(chave)
            py = None if v is None else _dec(v)
            # 12.36: com movimentos a coluna J fica vazia; a conferência
            # independente usa a execução (F) e o saldo (H) da mesma linha.
            if not _num(vta) and _num(exe) and _num(saldo):
                vta = _dec(Decimal(str(exe)) + Decimal(str(saldo)))
        else:
            py = _valor_python(wb, m, metodo, r, d, saldo)
        cache = _dec(vta) if _num(vta) else None
        confere = cache is not None and py is not None and abs(py - cache) <= Decimal(".005")
        # Financeiro: a conferência 12.36 pode recusar o que a fórmula exibe;
        # a ausência no Python não é divergência, apenas indisponibilidade.
        if not confere and (cache is not None or py is not None) and not (metodo == "Financeiro" and py is None):
            divergencias.append(_rotulo(r, wb))
        referencias.append({
            "referencia": chave, "rotulo": _rotulo(r, wb),
            "data": d.isoformat() if d else None,
            "inclui_movimentos_da_data": r == LINHA_POSICAO,
            "quantidade_remanescente": float(qtd) if _num(qtd) and confere else None,
            "execucao_acumulada": float(exe) if _num(exe) and confere else None,
            "saldo": float(saldo) if _num(saldo) and confere else None,
            "vta_demonstrativo": float(cache) if confere else None,
            "disponivel": confere,
        })
    b26 = m["B26"].value
    if metodo == "Financeiro":
        conf = conferencia_financeira or {}
        oficial_ref, vta_of = None, None
        if conf.get("disponivel") and _num(conf.get("valor")):
            vta_of = _dec(conf["valor"])
            oficial_ref = ("atual" if conf.get("fonte") == "CICLO_EM_EXECUCAO"
                           else str(conf.get("ciclo") or wb["CONTROLE"]["B2"].value or "") or None)
            reg = next((x for x in referencias if x["referencia"] == oficial_ref), {})
            if reg.get("vta_demonstrativo") is None or abs(_dec(reg["vta_demonstrativo"]) - vta_of) > Decimal(".005"):
                oficial_ref, vta_of = None, None
    else:
        if metodo == "Itens" or m["T49"].value == 1:
            oficial_ref = "atual"
        else:
            w46 = m["W46"].value
            oficial_ref = f"C{int(w46)}" if _num(w46) else None
        reg = next((x for x in referencias if x["referencia"] == oficial_ref), {})
        vta_of = _dec(reg["vta_demonstrativo"]) if reg.get("vta_demonstrativo") is not None else None
    converge = bool(_num(b26) and vta_of is not None and abs(vta_of - _dec(b26)) <= Decimal(".005"))
    for x in referencias:
        x["oficial"] = bool(converge and oficial_ref and x["referencia"] == oficial_ref)
    if not _num(b26):
        motivo = "VTA oficial não emitido: as fotografias não são apresentadas como demonstrativo."
    elif divergencias:
        motivo = "Conferência Excel × Python divergente em: " + ", ".join(divergencias) + "."
    elif not converge:
        motivo = "A fotografia da referência oficial não converge com o VTA oficial ao centavo."
    else:
        motivo = ""
    return {
        "metodo": metodo, "natureza": "demonstrativo", "referencias": referencias,
        "referencia_oficial": oficial_ref, "vta_oficial": float(b26) if _num(b26) else None,
        "converge_com_vta_oficial": converge, "divergencias_excel_python": divergencias,
        "disponivel": bool(converge and not divergencias), "motivo": motivo,
    }
