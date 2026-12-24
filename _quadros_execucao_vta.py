"""Quadros comparativos de RESULTADOS, VTA preliminar por M:R e trava de preço ausente (12.43).

Os quadros só apresentam valores já apurados: nenhuma célula deles alimenta VTA_FINAL."""
import re

from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill

from _financeiro_pendente_1214 import FMT

ANTES = "QUADRO 1 — VALORES SEM ATUALIZAÇÃO"
DEPOIS = "QUADRO 2 — VALORES COM ATUALIZAÇÃO"
COLUNAS = ("Composição", "Base financeira", "Base física monetizada", "Diferença", "Situação e origem")
MEMORIA = {"C": "CI", "D": "CJ", "E": "CK"}  # colunas dos quadros em MEMORIA_RESULTADOS
MARCADOR = "VTA_PRELIMINAR_MR"
CONFERE, DIVERGE, NAO_COMPARAVEL = "CONFERE", "DIVERGÊNCIA", "NÃO COMPARÁVEL"
M, D = "MEMORIA_RESULTADOS!", "RESULTADOS_DETALHE!"
INCREMENTAL = 'CONTROLE!G17="Último VTA formalizado"'


def formula_preco_ausente():
    """Item com quantidade no ciclo vigente e sem preço unitário válido (vazio, texto ou negativo).

    Zero digitado é preço válido. Sem o preço, a parcela sumia da soma e o saldo saía menor ou zero.
    """
    def invalido(ref):
        return f'(1-ISNUMBER({ref})+ISNUMBER({ref})*({ref}<0))'

    def com_quantidade(*refs):
        return "((" + "+".join(f'ISNUMBER({q})*({q}>0)' for q in refs) + ")>0)"

    # BN e posicao_contratual trazem a quantidade do ciclo já com os aditivos.
    vigente = 'CHOOSE($T$20+1,' + ",".join(f'posicao_contratual!${c}$2:${c}$200' for c in "GKOSW") + ')'
    remanesc = (f'SUMPRODUCT((itens_Remanesc!$A$2:$A$200<>"")*{invalido("itens_Remanesc!$C$2:$C$200")}'
                f'*{com_quantidade(vigente, "CICLO_EM_EXECUCAO!$C$13:$C$211")})>0')
    consumidos = (f'SUMPRODUCT((itens_Consumidos!$A$2:$A$200<>"")*{invalido("itens_Consumidos!$C$2:$C$200")}'
                  f'*{com_quantidade("$BN$2:$BN$200", "itens_Consumidos!$O$2:$O$200")})>0')
    return (f'=IF(OR(CONTROLE!$G$17="Último VTA formalizado",$B$25<>"",NOT(ISNUMBER($T$20))),FALSE,'
            f'IFERROR(IF($B$4="Itens",{consumidos},IF(OR($B$4="Financeiro",$B$4="PCs"),{remanesc},FALSE)),FALSE))')


def _instalar_preco_ausente(wb):
    from _travas_economicas_1233 import MOTIVO_PRECO
    m = wb["MEMORIA_RESULTADOS"]
    m["CH4"] = formula_preco_ausente()
    m["BF5"] = f'=IF($CH$4=TRUE,"BLOQUEADO",{m["BF5"].value[1:]})'
    m["BF6"] = f'=IF($CH$4=TRUE,"{MOTIVO_PRECO} ","")&{m["BF6"].value[1:]}'
    # Texto no lugar do preço propagava #VALUE! para o contrato e para as mensagens.
    ir = wb["itens_Remanesc"]
    for r in range(2, 201):
        cel = ir[f"D{r}"]
        if isinstance(cel.value, str) and f'C{r}=""' in cel.value:
            cel.value = cel.value.replace(f'C{r}=""', f'NOT(ISNUMBER(C{r}))', 1)


def _instalar_preliminar_mr(m):
    """Valor de M:R para análise quando a diferença entre as fontes impede a validação."""
    gate, composicao = m["AL9"].value, m["AL8"].value
    if gate.count('$CF$8="OK"') != 1 or composicao.count('$AL$9="OK"') != 1:
        raise ValueError("Composição do principal pendente fora da forma esperada.")
    m["CH1"] = MARCADOR
    m["CH2"] = gate.replace('$CF$8="OK"', '$CF$8="DIVERGENTE"')
    m["CH3"] = composicao.replace('$AL$9="OK"', 'AND($CH$2="OK",$BF$5<>"BLOQUEADO",$BD$3<>"BLOQUEADO",'
                                                'CONTROLE!G17<>"Último VTA formalizado")')


def _data(ref):
    return f'RIGHT("0"&DAY({ref}),2)&"/"&RIGHT("0"&MONTH({ref}),2)&"/"&YEAR({ref})'


def _valor(ref, cond="TRUE"):
    return f'=IFERROR(IF(AND({cond},ISNUMBER({ref})),{ref},"—"),"—")'


def _soma(partes, cond="TRUE"):
    """``partes``: referências com sinal opcional; só soma quando todas são numéricas."""
    limpas = [p.lstrip("-") for p in partes]
    conta = "".join(("-" if p.startswith("-") else "+") + r for p, r in zip(partes, limpas)).lstrip("+")
    provas = ",".join(f"ISNUMBER({r})" for r in limpas)
    return f'=IFERROR(IF(AND({cond},{provas}),ROUND({conta},2),"—"),"—")'


def instalar(wb):
    s, m = wb["RESULTADOS"], wb["MEMORIA_RESULTADOS"]
    if any(m[f"CH{r}"].value is not None for r in range(1, 5)) or any(
            m[f"{col}{r}"].value is not None for col in MEMORIA.values() for r in range(1, 114)):
        raise ValueError("Área da memória comparativa ocupada.")
    _instalar_preliminar_mr(m)
    _instalar_preco_ausente(wb)
    for col in ("CH", *MEMORIA.values()):
        m.column_dimensions[col].hidden = True
    s["B9"] = f'=IF(AND(NOT(ISNUMBER(VTA_FINAL)),ISNUMBER({M}CH3)),{M}CH3,{s["B9"].value[1:]})'
    from _travas_economicas_1233 import MOTIVO_PRECO
    for addr in ("C13", "B92"):
        s[addr] = f'=IF({M}$CH$4=TRUE,"{MOTIVO_PRECO}",{s[addr].value[1:]})'
    _quadros(s, m)


def _espelhar(s, m, col, r, formula):
    """RESULTADOS só exibe: a conta fica em MEMORIA_RESULTADOS, na mesma linha do quadro."""
    if not formula.startswith("="):
        s[f"{col}{r}"] = formula
        return
    local = re.sub(r"(?<![A-Z$!:])([CDE])(\d+)\b", lambda x: MEMORIA[x[1]] + x[2], formula)
    m[f"{MEMORIA[col]}{r}"] = local.replace(M, "")
    s[f"{col}{r}"] = f"={M}{MEMORIA[col]}{r}"


def _quadros(s, m):
    from _abertura_intermediaria_1243 import movimentos_a_precos_originais
    preco_ok = f'{M}$CH$4<>TRUE'
    fonte = M + "BQ29"
    historico = 'CONTROLE!G17<>"Último VTA formalizado"'
    simples = f'AND({fonte}="BQ",{M}BQ24)'
    # Só há comparação quando a conferência já demonstrou datas, cobertura e preços na mesma base.
    prova = (f'OR(AND({simples},OR({M}BQ26="OK",{M}BQ26="DIFERENCA")),'
             f'AND(OR({fonte}="BT",{fonte}="CG"),ISNUMBER({M}BT3),{M}BD8,{M}BD9),'
             f'AND({fonte}="CF",{M}CF7,{M}CF12=""))')
    periodo = f'AND({M}CF2="PERIODO",{M}CF7,{M}CF12="")'
    pc = (f'AND({M}B4="PCs",OR({M}BQ16="VALIDADO",{M}BQ16="PENDENTE",{M}BQ16="VALIDADO_COM_RESSALVA"),'
          f'{M}BQ7=0,{M}BQ8=0)')
    comparavel = f'AND({preco_ok},OR({prova},{periodo},{pc}))'
    escuro = PatternFill("solid", fgColor="235568")

    def titulo(r, nome):
        s.merge_cells(f"B{r}:G{r}")
        s[f"B{r}"] = nome
        s.row_dimensions[r].height = 27
        for col, rotulo in zip("BCDEG", COLUNAS):
            s[f"{col}{r + 1}"] = rotulo
        s.merge_cells(f"E{r + 1}:F{r + 1}")
        for linha in (r, r + 1):
            for c in s[linha][1:7]:
                c.fill, c.font = escuro, Font(name="Calibri", bold=True, color="FFFFFF", size=10)
                c.alignment = Alignment(vertical="center", wrap_text=True)

    def linha(r, nome, fin, fis, nota, dif="—", principal=False):
        s[f"B{r}"], s[f"G{r}"] = nome, nota
        for col, formula in zip("CDE", (fin or "—", fis or "—", dif)):
            _espelhar(s, m, col, r, formula)
        s.merge_cells(f"E{r}:F{r}")
        for c in s[r][1:7]:
            c.fill = PatternFill("solid", fgColor="E0ECEE" if principal else "FFFFFF")
            c.font = Font(name="Calibri", size=11 if principal else 10, bold=principal and c.column < 7,
                          color="163A48")
            c.alignment = Alignment(wrap_text=True, vertical="center",
                                    horizontal="right" if c.column in (3, 4, 5) else None)
        for col in "CDE":
            s[f"{col}{r}"].number_format = FMT
        s.row_dimensions[r].height = 58 if principal else 44

    def situacao(r, origem, extra=""):
        return (f'=IF(ISNUMBER(E{r}),IF(E{r}=0,"{CONFERE}. ","{DIVERGE} de R$ "&TEXT(ABS(E{r}),"#.##0,00")&". "),'
                f'"{NAO_COMPARAVEL}. ")&"{origem}"{extra}')

    # ---------------------------------------------------------------- Quadro 1
    titulo(94, ANTES)

    def execucao(padrao, cf, pedidos):
        return (f'=IFERROR(IF({preco_ok},IF({periodo},{M}{cf},IF({pc},{M}{pedidos},'
                f'IF(ISNUMBER({M}{padrao}),{M}{padrao},"—"))),"—"),"—")')
    datas = (f'&IF(ISNUMBER({M}BQ34)," Itens em "&{_data(M + "BQ34")}&".","")'
             f'&IF(ISNUMBER(CONTROLE!B3)," Financeiro até "&{_data("CONTROLE!B3")}&".","")')
    linha(96, "Executado / consumido", execucao("BQ31", "CF3", "BQ9"), execucao("BQ30", "CF5", "BQ6"),
          situacao(96, "Financeiro informado × consumo dos itens a preços originais.", datas),
          _soma(("C96", "-D96"), comparavel), True)
    linha(97, "Saldo / remanescente", _soma(("C102", "-C96"), preco_ok), _valor(M + "BQ36", preco_ok),
          "Financeiro CALCULADO: base ajustada menos executado. Não é saldo informado e repete a diferença da "
          "linha acima. Físico: quantidade remanescente a preços originais.",
          _soma(("C97", "-D97"), comparavel), True)
    linha(98, "Total", _soma(("C96", "C97")), _soma(("D96", "D97")),
          "Soma das linhas acima. A coluna financeira fecha com a base por construção; isso não comprova o saldo.",
          _soma(("C98", "-D98"), comparavel), True)
    base = (f'=IF({preco_ok},IF({INCREMENTAL},IF(ISNUMBER(CONTROLE!G8),CONTROLE!G8,"—"),'
            f'IF(ISNUMBER({M}B20),{M}B20,"—")),"—")')
    linha(99, "Contrato original ou último VTA formalizado", base, None,
          f'=IF({INCREMENTAL},"Último VTA formalizado informado em CONTROLE. O histórico anterior já está consolidado.",'
          '"Quantidades e preços originais de itens_Remanesc.")')
    for r, rotulo, sinal in ((100, "Acréscimos até o corte", ">"), (101, "Supressões até o corte", "<")):
        linha(r, rotulo, f'=IFERROR(IF(AND({preco_ok},{fonte}<>"",{M}T48=0),'
                         f'ROUND({movimentos_a_precos_originais(sinal)},2),"—"),"—")', None,
              "Aditivos com data efetiva até o corte, a preços originais.")
    linha(102, "Base ajustada", _valor(M + "BQ39", preco_ok), _valor(M + "BQ39", preco_ok),
          "Mesma referência nas duas colunas.")

    # ---------------------------------------------------------------- Quadro 2
    titulo(104, DEPOIS)
    com_mr = f'{M}AL2>0'
    itens = f'{M}B4="Itens"'
    total = f'IF(ISNUMBER(VTA_FINAL),VTA_FINAL,{M}CH3)'

    def do_metodo(mr, normal, cond):
        return (f'=IFERROR(IF(AND({historico},{preco_ok},{cond}),IF({com_mr},{mr[1:]},{normal[1:]}),"—"),"—")')
    exec_mr = _soma((M + "AL3", M + "AL4", M + "AL5"))
    exec_normal = _soma((D + "B83", D + "B84"), f"ISNUMBER({D}B86)")
    saldo_mr, saldo_normal = _valor(M + "AL11"), _valor(D + "B85", f"ISNUMBER({D}B86)")
    # Consumo todo anterior ao efeito financeiro: a execução física não recebe reajuste.
    sem_efeito = (f'AND({simples},ISNUMBER(parametros!H3),{M}BQ4<=parametros!H3,{M}BQ28)')
    exec_fis = (f'=IFERROR(IF({itens},{do_metodo(exec_mr, exec_normal, "TRUE")[1:]},'
                f'IF(AND({sem_efeito},ISNUMBER(D96)),D96,"—")),"—")')
    linha(106, "Executado / consumido", do_metodo(exec_mr, exec_normal, f"NOT({itens})"), exec_fis,
          situacao(106, "Financeiro ou pedidos com o reajuste devido. O físico só aparece quando a parte "
                        "sujeita ao reajuste está demonstrada."), _soma(("C106", "-D106"), f"NOT({itens})"), True)
    linha(107, "Saldo / remanescente", None, do_metodo(saldo_mr, saldo_normal, "TRUE"),
          "Quantidade remanescente a preços atualizados. Não há saldo financeiro atualizado informado.",
          principal=True)
    linha(108, "Total", f'=IFERROR(IF(AND({preco_ok},NOT({itens}),ISNUMBER({total})),{total},"—"),"—")',
          f'=IFERROR(IF(AND({preco_ok},{itens},ISNUMBER({total})),{total},'
          f'IF(AND({sem_efeito},ISNUMBER(D106),ISNUMBER(D107)),ROUND(D106+D107,2),"—")),"—")',
          f'=IF(ISNUMBER(E108),IF(E108=0,"{CONFERE}. ","{DIVERGE} de R$ "&TEXT(ABS(E108),"#.##0,00")&". "),'
          f'"{NAO_COMPARAVEL}. ")&B8&". O total do método soma a execução atualizada e o saldo físico atualizado."',
          _soma(("C108", "-D108"), f"NOT({itens})"), True)
    linha(109, "Ajustes e movimentos incluídos no total",
          f'=IFERROR(IF(AND({historico},ISNUMBER(C106),ISNUMBER(D107),ISNUMBER(C108)),ROUND(C108-C106-D107,2),"—"),"—")',
          None, "Parcela do total que não pertence às linhas de execução e saldo.")
    linha(110, "Reajuste reconhecido na execução", _valor(D + "B84", f"AND({historico},NOT({itens}))"), None,
          "Já incluído em Executado / consumido. Direito, competência e efeito financeiro seguem os parâmetros.")
    linha(111, "Reajuste sobre o saldo", None, _soma(("D107", "-D97"), f'AND({simples},{M}W49<>1)'),
          "Diferença entre os dois saldos quando ambos usam a mesma fotografia.")
    linha(112, "Executado e ainda não pago, com reajuste potencial", _soma((M + "AL4", M + "AL5"), com_mr), None,
          "Já incluído em Executado / consumido. Dedução definitiva e comprometido ficam fora.")
    linha(113, "Impacto sobre o último VTA formalizado", _soma(("VTA_FINAL", "-CONTROLE!G8"), INCREMENTAL), None,
          "Somente na fonte incremental: não separa execução e saldo dos ciclos já consolidados.")
    for r in (96, 106, 108):
        for texto, cor in ((CONFERE, "C6EFCE"), (DIVERGE, "FFF2CC")):
            regra = FormulaRule(formula=[f'LEFT($G${r},{len(texto)})="{texto}"'],
                                fill=PatternFill("solid", fgColor=cor, bgColor=cor))
            regra.priority = 1 + max(x.priority or 0 for cf in s.conditional_formatting for x in cf.rules)
            s.conditional_formatting.add(f"G{r}", regra)
    s.print_area = "B1:G113"
