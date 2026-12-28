"""Conferência cruzada do VTA pelo último valor formalizado (Regra Econômica nº 1, 12.44).

A (principal): último VTA formalizado + impacto dos reajustes + movimentos.
B (conferência): execução registrada, ao preço de cada ciclo, + remanescente atualizado + movimentos.

B nunca lê A nem deduz execução ou saldo do próprio VTA. Sem histórico independente, a
conferência é INDISPONÍVEL: não impede o VTA nem o declara conferido. As fórmulas ficam em
MEMORIA_RESULTADOS!CN45:CN66 e, por item, em CR (quantidade) e CS (valor); ``conferir`` refaz a
conta a partir das entradas.
"""
from __future__ import annotations

from decimal import Decimal, ROUND_HALF_UP

import _continuidade_1244 as ct
from _continuidade_1244 import _C, _IDS, _IR, _N, _P, _faixa, _moeda, _t

CONFERIDO, DIVERGENCIA = "CONFERIDO", "DIVERGÊNCIA IDENTIFICADA"
INDISPONIVEL, NAO_COMPARAVEL = "CONFERÊNCIA INDISPONÍVEL", "BASES NÃO COMPARÁVEIS"
TITULO = "DIVERGÊNCIA NA CONFERÊNCIA DO VTA"
COM_DIFERENCA = "Conferência concluída com diferença metodológica identificada"
TEXTOS = {
    CONFERIDO: "Conferência econômica concluída. Os dois métodos apresentaram resultados equivalentes.",
    INDISPONIVEL: "O VTA foi apurado pelo último valor formalizado. A conferência pela reconstrução histórica não "
                  "foi realizada por ausência de dados históricos independentes.",
    NAO_COMPARAVEL: "Conferência não concluída: as bases não são comparáveis. Há aditivo considerado em datas "
                    "diferentes nos dois métodos. Confira aditivos, colunas B e Q.",
}
_CONSUMO, _ANTES = "EGIKM", {1: "AQ", 2: "AR", 3: "AS", 4: "AT"}
_EFEITO = f"INDEX({_P}$H$2:$H$6,$T$20+1)"


# ------------------------------------------------------------------ fórmulas por item
def _consumido(col, r):
    return f"SUMIFS({_faixa('itens_Consumidos', col)},{_faixa('itens_Consumidos', 'A')},{_IR}$A{r})"


def _antes_do_efeito_vigente(r):
    return f"CHOOSE($T$20,{','.join(_consumido(c, r) for c in _ANTES.values())})"


def formula_quantidade(r) -> str:
    """CR: contratado + aditivos - consumo registrado até o efeito - quantidade elegível."""
    gasto = "-".join(f"IF($T$20>{k},{_consumido(_CONSUMO[k], r)},0)" for k in range(4))
    aditivos = (f"SUMIFS({_faixa('aditivos', 'N')},{_faixa('aditivos', 'A')},{_IR}$A{r},"
                f"{_faixa('aditivos', 'B')},\"<=\"&{_EFEITO})")
    return (f'=IF(OR($B$4<>"Itens",{_IR}$A{r}="",NOT(ISNUMBER({_IR}$BK{r}))),"",IFERROR(ROUND('
            f'N({_IR}$B{r})+{aditivos}-{gasto}-{_antes_do_efeito_vigente(r)}-{_IR}$BK{r},10),""))')


def formula_valor(r) -> str:
    """CS: execução ao preço de cada ciclo + quantidade elegível ao novo preço."""
    preco = lambda k: f"historico_VU!${ct.PRECOS[k]}{r}"
    parcela = lambda q, vu: f"IF({q}=0,0,ROUND({q}*{vu},2))"
    termos = [f"IF($T$20>0,{parcela(_consumido('E', r), preco(0))},0)"]
    for k in (1, 2, 3):
        antes = _consumido(_ANTES[k], r)
        termos.append(f"IF($T$20>{k},{parcela(f'({_consumido(_CONSUMO[k], r)}-{antes})', preco(k))}"
                      f"+{parcela(antes, preco(k - 1))},0)")
    antigo = f"CHOOSE($T$20,{','.join(preco(k) for k in range(4))})"
    novo = f"CHOOSE($T$20,{','.join(preco(k) for k in range(1, 5))})"
    termos += [parcela(_antes_do_efeito_vigente(r), antigo), parcela(f"{_IR}$BK{r}", novo)]
    return f'=IF(ISNUMBER($CR{r}),IFERROR({"+".join(termos)},""),"")'


# ------------------------------------------------------------------ conclusão e diagnóstico
def _historico_completo() -> str:
    """Só há conferência com execução de todos os ciclos anteriores; vazio não vale zero."""
    consumo = lambda k: f"SUM({_faixa('itens_Consumidos', _CONSUMO[k])})"
    todos = ",".join(f"OR($T$20<={k},{consumo(k)}>0)" for k in range(4))
    algum = "+".join(f"IF($T$20>{k},{consumo(k)},0)" for k in range(4))
    itens = (f'AND(ISNUMBER($AT$3),COUNT($CS$2:$CS$200)={_N},'
             f'OR(AND({todos}),AND({algum}>0,SUMPRODUCT(ISNUMBER($CR$2:$CR$200)*($CR$2:$CR$200<>0))=0)))')
    pcs = ",".join(f'OR($T$20<={k},SUMIFS(itens_PC!$D$2:$D$5001,itens_PC!$C$2:$C$5001,"C{k}")>0)' for k in range(4))
    abertura = f"ISNUMBER($W$48),$W$46=$T$20,{_EFEITO}=INDEX({_P}$I$2:$I$6,$T$20+1)"
    return (f'IF($T$26<>0,FALSE,IF($B$4="Itens",{itens},'
            f'AND({abertura},IF($B$4="PCs",AND({pcs}),AND($B$4="Financeiro",ISNUMBER($BT$3))))))')


def _data_texto(ref):
    return f'DAY({ref})&"/"&MONTH({ref})&"/"&YEAR({ref})'


def _primeiro(faixa):
    return f"MATCH(1,INDEX(ISNUMBER({faixa})*({faixa}<>0),0),0)"


def _causa(condicao, texto):
    """Causa com evidência na própria Coleta; vazia quando a evidência não existe."""
    return f'=IF($CN$51="{DIVERGENCIA}",IFERROR(IF({condicao},{texto}&CHAR(10),""),""),"")'


def _causa_quantidade():
    cr = "$CR$2:$CR$200"
    linha = f"({_primeiro(cr)}+1)"
    ciclo = "".join(
        f'&IF(AND($T$20>{k},ABS($CN$49-SUMPRODUCT({cr},{_faixa("historico_VU", ct.PRECOS[k])}))<=0.005),'
        f'" O valor coincide com consumo de C{k} (itens_Consumidos, coluna {_CONSUMO[k]}): é indício, não confirmação.","")'
        for k in range(4))
    return _causa(f"SUMPRODUCT(ISNUMBER({cr})*({cr}<>0))>0",
                  f'"Quantidades: "&SUMPRODUCT(ISNUMBER({cr})*({cr}<>0))&" item(ns). "&INDEX({_IR}$A$1:$A$200,{linha})&'
                  f'" (linha "&{linha}&"): contratado, consumo e remanescente de C"&$T$20&" diferem em "&'
                  f'ABS(INDEX($CR$1:$CR$200,{linha}))&" na quantidade. Confira itens_Remanesc e itens_Consumidos."{ciclo}')


def _esperado_na_abertura(j, por_item):
    """Contratado + aditivos até o efeito de Cj - consumo registrado antes dele (por item ou somado)."""
    itens = _faixa("itens_Remanesc", "A")
    if por_item:
        soma = lambda col: f"SUMIFS({_faixa('itens_Consumidos', col)},{_faixa('itens_Consumidos', 'A')},{itens})"
        # SUMIFS por item ignora textos vazios, que dariam erro na subtração direta.
        base, filtro = f"SUMIFS({_faixa('itens_Remanesc', 'B')},{itens},{itens})", f"{_faixa('aditivos', 'A')},{itens},"
    else:
        soma = lambda col: f"SUM({_faixa('itens_Consumidos', col)})"
        base, filtro = f"SUM({_faixa('itens_Remanesc', 'B')})", ""
    gasto = "-".join(soma(_CONSUMO[k]) for k in range(j))
    return (f"({base}+SUMIFS({_faixa('aditivos', 'N')},{filtro}{_faixa('aditivos', 'B')},\"<=\"&{_P}$H${j + 2})"
            f"-{gasto}-{soma(_ANTES[j])})")


def _itens_incoerentes(j):
    """CN64:CN66: itens cuja abertura de Cj difere do consumo registrado.

    Item a item e em todo ciclo anterior ao vigente: o impacto usa essas aberturas, e um erro
    pequeno ou compensado entre itens não pode passar por arredondamento."""
    itens, col = _faixa("itens_Remanesc", "A"), _faixa("itens_Remanesc", ct.ABERTURA[j - 1])
    return (f'=IFERROR(IF(AND($B$4="Itens",$T$20>{j},OR(AND({ct._anterior(j)}),AND({ct._apurado(j)})),COUNT({col})>0),'
            f'SUMPRODUCT(({itens}<>"")*(ABS(SUMIFS({col},{itens},{itens})-{_esperado_na_abertura(j, True)})>0.0000001)),0),"")')


def _causa_abertura():
    texto = "&".join(
        f'IF(N($CN${63 + j})>0,"Remanescente de C{j} (itens_Remanesc, coluna {ct.ABERTURA[j - 1]}): "&$CN${63 + j}&" item(ns) '
        f'diferente(s) do consumo registrado. Soma informada "&SUM({_faixa("itens_Remanesc", ct.ABERTURA[j - 1])})'
        f'&"; pelo consumo, "&{_esperado_na_abertura(j, False)}&". ","")' for j in (1, 2, 3))
    return _causa("SUM($CN$64:$CN$66)>0", texto)


def _causa_datas():
    termos = "&".join(
        f'IF(AND({ct._anterior(j)},ISNUMBER($CN${6 + j}),$CN${9 + j}<>TRUE),"C{j}: efeito "&{_data_texto(f"{_P}$H${j + 2}")}'
        f'&" e quantidade de "&{_data_texto(f"{_P}$I${j + 2}")}&". ","")' for j in (1, 2, 3))
    return _causa(f'{termos}<>""', f'"Datas: "&{termos}&"Confira parametros, colunas H e I."')


def _causa_aditivo():
    valor = _faixa("aditivos", "L")
    linha = f"(IFERROR(MATCH(ABS($CN$49),{valor},0),MATCH(-ABS($CN$49),{valor},0))+1)"
    igual = (f'IFERROR("Aditivo de "&INDEX(aditivos!$A$1:$A$200,{linha})&" (aditivos, linha "&{linha}&"): o valor é igual '
             'à diferença. É indício de aditivo ausente ou contado duas vezes; confira a coluna Q e CONTROLE G19.","")')
    pendente = ('IF($CN$24<>"","Aditivos: incorporação ao último VTA não esclarecida. Confira aditivos, coluna Q, '
                'e CONTROLE G19.","")')
    return _causa(f'{igual}&{pendente}<>""', f'IF({igual}<>"",{igual},{pendente})')


def _causa_preco():
    dif = _faixa("itens_Remanesc", ct.COL_DIF)
    linha = f"({_primeiro(dif)}+1)"
    return _causa("N($CN$30)>0",
                  f'"Preços: "&INDEX({_IR}$A$1:$A$200,{linha})&" (itens_Remanesc, coluna {ct.COL_VU}, linha "&{linha}&'
                  f'"): VU informado "&INDEX({_IR}${ct.COL_VU}$1:${ct.COL_VU}$200,{linha})&", calculado "&'
                  f'INDEX($CO$1:$CO$200,{linha})&". Efeito total: "&{_moeda("ABS($CN$32)")}&"."')


def _arredondamento_dos_pagos():
    """O valor informado x fator difere do consumo físico x VU novo só pelos centavos do VU."""
    antes = f"CHOOSE($CN$2,{','.join(_faixa('historico_VU', c) for c in ct.PRECOS[:4])})"
    provas, efeitos = [], []
    for k in (1, 2, 3):
        depois = f"CHOOSE(IF($T$20={k + 1},1,2),{_faixa('itens_Remanesc', 'BK')},{_faixa('itens_Remanesc', ct.ABERTURA[k])})"
        abre, novo = _faixa("itens_Remanesc", ct.ABERTURA[k - 1]), _faixa("historico_VU", ct.PRECOS[k])
        fisico = lambda vu: f"(SUMPRODUCT({abre},{vu})-SUMPRODUCT({depois},{vu}))"
        pago = (f'IF($B$4="PCs",SUMIFS(itens_PC!$D$2:$D$5001,itens_PC!$C$2:$C$5001,"C{k}"),'
                f'SUMIFS(financeiro!$C$2:$C$73,financeiro!$B$2:$B$73,"c{k}"))')
        corrigido = f'IF($B$4="PCs",itens_PC!$O${k + 3}+itens_PC!$Q${k + 3},$W${61 + k})'
        ativo = f"AND($T$20>{k},{ct._apurado(k)})"
        provas.append(f"IF({ativo},ROUND({pago}-{fisico(antes)},2)=0,TRUE)")
        efeitos.append(f"IF({ativo},{corrigido}-{fisico(novo)},0)")
    return f"AND(ISNUMBER($CN$49),{','.join(provas)},ROUND($CN$49+{'+'.join(efeitos)},2)=0)"


def formulas_memoria() -> dict[int, tuple[str, str]]:
    corte_ef = f"({_faixa('aditivos', 'B')}>{_EFEITO})"
    antes_ef = f"({_faixa('aditivos', 'B')}<={_EFEITO})"
    quantificados = ",".join(f'$CN$20="{e}"' for e in ct.DEMONSTRADOS)
    metodologia = ",".join(f'$CN$20="{e}"' for e in ("INSUFICIENTE", "INDICIO", "NAO_SEI", "SEM_RESPOSTA", "SINAL_OPOSTO", "CONTRADICAO",
                                                     "DUPLICIDADE"))
    fora_itens = 'IF($B$4="Financeiro","financeiro, colunas C e M","itens_PC, coluna D")'
    causas = "&".join(f"$CN${i}" for i in range(52, 61))
    # Diferença preservada: os dois métodos NÃO resultam no mesmo VTA, e a mensagem diz isso.
    preservada = f'AND($CN$51="{CONFERIDO}",OR($CN$20="MANTIDO",$CN$20="PROPOSTO"))'
    com_diferenca = (f'"{COM_DIFERENCA} de "&{_moeda("$CN$16")}&IF($CN$20="MANTIDO",", mantida por escolha do analista. '
                     f'VTA adotado: ",", ainda sem escolha da metodologia. VTA projetado: ")&{_moeda("$AT$2")}&'
                     f'". Pela reconstrução: "&{_moeda("$CN$46")}&". Fora essa diferença, não há divergência entre os métodos."')
    f = {
        45: ("Resultado A: VTA sem a adequação metodológica",
             '=IF(AND($CN$27=TRUE,ISNUMBER(VTA_FINAL)),ROUND(VTA_FINAL+$CN$21,2),"")'),
        46: ("VTA pela reconstrução independente",
             f'=IFERROR(IF(AND($AT$4="OK",{_historico_completo()}),ROUND(IF($B$4="Itens",SUM($CS$2:$CS$200),'
             f'IF($B$4="Financeiro",$W$66+$W$53+$W$54,$W$48))+ROUND(N({_C}$G$19),2),2),""),"")'),
        47: ("Aditivos na mesma base nos dois métodos",
             f"=IFERROR(SUMPRODUCT({ct._aditivos_base(True)}*{corte_ef})"
             f"+SUMPRODUCT({ct._aditivos_base(False)}*{antes_ef})=0,FALSE)"),
        # A diferença metodológica já demonstrada é histórica: sai dos dois lados da comparação.
        48: ("VTA pelo último valor formalizado, na mesma base",
             f'=IF(ISNUMBER($AT$2),ROUND($AT$2-IF(OR({quantificados}),N($CN$16)-N($CN$21),0),2),"")'),
        49: ("Diferença entre os métodos", '=IF(AND(ISNUMBER($CN$46),ISNUMBER($CN$48)),ROUND($CN$48-$CN$46,2),"")'),
        # Prova, não tolerância. Itens: quantidades idênticas em todos os itens e mesmos preços. Financeiro e PCs:
        # em cada ciclo, valor informado igual, ao centavo, ao consumo físico ao preço formalizado.
        50: ("Diferença demonstrada como arredondamento das parcelas",
             f'=IFERROR(IF($B$4<>"Itens",{_arredondamento_dos_pagos()},AND(ISNUMBER($CN$49),ISNUMBER($CN$15),OR(ABS($CN$16)<=0.005,{quantificados}),'
             'SUMPRODUCT(ISNUMBER($CR$2:$CR$200)*($CR$2:$CR$200<>0))=0,'
             'COUNT($CN$64:$CN$66)=3,SUM($CN$64:$CN$66)=0,'
             f'ABS($CN$49)<=0.01*($T$20+1)*{_N})),FALSE)'),
        51: ("Situação da conferência cruzada",
             f'=IF(OR($AT$4<>"OK",NOT(ISNUMBER($CN$48))),"",IF(NOT(ISNUMBER($CN$46)),"{INDISPONIVEL}",'
             f'IF($CN$47<>TRUE,"{NAO_COMPARAVEL}",IF(OR(ABS($CN$49)<=0.005,$CN$50=TRUE),"{CONFERIDO}","{DIVERGENCIA}"))))'),
        52: ("Causa: ciclo já incorporado", _causa(
            f"AND(ABS($CN$46-N({_C}$G$8)-N({_C}$G$19))<=0.005)",
            '"Ciclo já incorporado (indício): a reconstrução é igual ao último VTA informado, sem novo impacto. '
            'Confira se CONTROLE G8 já contém o reajuste de C"&$T$20&" e o ciclo declarado em G15."')),
        53: ("Causa: metodologia anterior", _causa(
            f"OR({metodologia})",
            '"Metodologia anterior: a composição do último VTA não está demonstrada. Confira CONTROLE G11 e os '
            'remanescentes dos ciclos já reajustados em itens_Remanesc."')),
        54: ("Causa: quantidades", _causa_quantidade()),
        55: ("Causa: remanescente das aberturas", _causa_abertura()),
        56: ("Causa: aditivos", _causa_aditivo()),
        57: ("Causa: preços", _causa_preco()),
        58: ("Causa: datas", _causa_datas()),
        59: ("Causa: execução financeira", _causa(
            '$B$4<>"Itens"',
            f'"Execução: confira valores ausentes, repetidos ou em ciclo errado ("&{fora_itens}&")."'
            f'&IF(AND(ISNUMBER($BQ$32),N($BQ$32)<>0)," Financeiro menos consumo: "&{_moeda("$BQ$32")}'
            '&" (quadro a partir da linha 85).","")')),
        60: ("Causa: arredondamento dos preços", _causa(
            "AND(ISNUMBER($CN$40),ABS(N($CN$40))>0.005,ABS(ABS($CN$49)-ABS(N($CN$40)))<=0.005)",
            f'"Arredondamento: a recomposição é "&{_moeda("$CN$15")}&" com preços a centavos e "&{_moeda("$CN$39")}'
            '&" sem arredondar; os critérios explicam a diferença. Confirme a precisão no instrumento."')),
        61: ("Explicação da divergência",
             f'=IF($CN$51="{DIVERGENCIA}",{_t("Os dados informados levam a dois valores para o mesmo VTA. O que conferir:")}'
             f'&CHAR(10)&IF({causas}="","Origem não identificada: as verificações da Coleta não explicam a diferença. '
             f'Confira o último VTA (CONTROLE G8) no instrumento (G9)."&CHAR(10),{causas})'
             f'&IF(ABS($AT$2-$CN$48)>0.005,"Os valores são comparados sem a diferença metodológica já demonstrada, de "&'
             f'{_moeda("$CN$16")}&"."&CHAR(10),"")'
             f'&"Enquanto não for esclarecida, o VTA não é oficial."&CHAR(10),"")'),
        62: ("Quadro da conferência em RESULTADOS",
             f'=IF($CN$51="{DIVERGENCIA}","{TITULO}"&CHAR(10)&CHAR(10)&"Pelo último VTA: "&{_moeda("$CN$48")}&CHAR(10)'
             f'&"Pela reconstrução: "&{_moeda("$CN$46")}&CHAR(10)&"Diferença: "&IF($CN$49<0,"-","")&{_moeda("ABS($CN$49)")}'
             f'&CHAR(10)&CHAR(10)&"Situação: impede o VTA oficial"'
             + f',IF({preservada},{com_diferenca}'
             + "".join(f',IF($CN$51="{e}",{_t(t)}' for e, t in TEXTOS.items())
             + ',""' + ")" * (len(TEXTOS) + 2) + "&$CN$63"),
        63: ("Ressalvas da conferência concluída",
             f'=IF(AND($CN$51="{CONFERIDO}",ABS(N($CN$49))>0.005)," Diferença de "&{_moeda("ABS($CN$49)")}'
             '&" só do arredondamento das parcelas a centavos.","")'
             f'&IF(AND($CN$51="{CONFERIDO}",N($CN$21)<>0)," O VTA já considera a redução metodológica de "&'
             f'{_moeda("$CN$16")}&".","")'
             f'&IF(AND($CN$51="{CONFERIDO}",$CN$20="ARREDONDAMENTO")," O último VTA contém "&{_moeda("ABS($CN$16)")}&'
             '" de diferença de precisão dos preços anteriores, já demonstrada e excluída desta comparação.","")'),
        **{63 + j: (f"Itens com remanescente de C{j} diferente do consumo registrado", _itens_incoerentes(j)) for j in (1, 2, 3)},
    }
    return f


def _aplicar_no_painel(wb) -> None:
    """RESULTADOS B13:G13: amarelo só com divergência; nenhuma linha nova na aba."""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    s = wb["RESULTADOS"]
    if s["B13"].value is not None:
        raise ValueError("RESULTADOS!B13 já ocupada.")
    s["B13"] = "=MEMORIA_RESULTADOS!$CN$62"
    s["B13"].alignment = Alignment(wrap_text=True, vertical="top", indent=1)
    s["B13"].font = Font(name="Calibri", size=10, color="163A48")
    fundo = lambda cor: PatternFill("solid", fgColor=cor, bgColor=cor)
    lado, diverge = Side(style="thin", color="C9971C"), f'LEFT($B$13,11)="{TITULO[:11]}"'
    for cf in s.conditional_formatting:
        for regra in cf.rules:
            regra.priority = (regra.priority or 0) + 4
    for i, (faixa, regra) in enumerate((
            ("B13", FormulaRule(formula=[diverge], fill=fundo("FFF2CC"), font=Font(bold=True, color="5C4400"),
                                border=Border(top=lado, bottom=lado, left=lado, right=lado))),
            ("C13:G13", FormulaRule(formula=[diverge], fill=fundo("FFF2CC"), font=Font(color="5C4400"),
                                    border=Border(top=lado, bottom=lado))),
            ("B12:G12", FormulaRule(formula=[diverge], fill=fundo("FCE8E6"),
                                    font=Font(bold=True, color="7A1F1F"))),
            # Laranja da diferença metodológica: conferida, mas não deduzida do VTA adotado.
            ("B13", FormulaRule(formula=[f'LEFT($B$13,{len(COM_DIFERENCA)})="{COM_DIFERENCA}"'],
                                fill=fundo(ct.CORES["diferenca"]), font=Font(color="5C4400")))), 1):
        regra.priority = i
        s.conditional_formatting.add(faixa, regra)


def instalar(wb) -> None:
    from openpyxl.styles import Protection
    m = wb["MEMORIA_RESULTADOS"]
    if any(m[f"{c}{r}"].value is not None for c in ("CR", "CS") for r in range(1, 201)):
        raise ValueError("Memória da conferência cruzada já ocupada.")
    for linha, (rotulo, formula) in formulas_memoria().items():
        m[f"CM{linha}"], m[f"CN{linha}"] = rotulo, formula
        m[f"CN{linha}"].protection = Protection(locked=True)
    m["CR1"], m["CS1"] = "QUANTIDADE_NAO_EXPLICADA", "VALOR_RECONSTRUIDO"
    for r in range(2, 201):
        m[f"CR{r}"], m[f"CS{r}"] = formula_quantidade(r), formula_valor(r)
    m.column_dimensions["CR"].hidden = m.column_dimensions["CS"].hidden = True
    _aplicar_no_painel(wb)


# ------------------------------------------------------------------ conferência independente
def _consumo_por_item(wb) -> dict:
    from _conferencia_incremental_1243 import _num
    ic, zero, consumo = wb["itens_Consumidos"], Decimal(0), {}
    for r in range(2, 201):
        nome = ic.cell(r, 1).value
        if nome not in (None, ""):
            linha = consumo.setdefault(nome, {})
            for col in (*_CONSUMO, *_ANTES.values()):
                linha[col] = linha.get(col, zero) + (_num(ic[f"{col}{r}"].value) or zero)
    return consumo


def _itens(wb, n, parcelas, corte):
    """(valor reconstruído, quantidades não explicadas); None sem histórico suficiente."""
    from _conferencia_incremental_1243 import _num
    ir, h, p = (wb[x] for x in ("itens_Remanesc", "historico_VU", "parametros"))
    efeito, zero = ct._data(p.cell(n + 2, 8).value), Decimal(0)
    consumo = _consumo_por_item(wb)
    elegivel, total, falta = {x["item"]: _num(x["quantidade"]) for x in parcelas}, zero, {}
    for r, item in ct._itens(wb):
        q, precos = consumo.get(item, {}), [_num(h.cell(r, 3 + k).value) for k in range(5)]
        partes = [(q.get("E", zero), 0)]
        for k in range(1, n):
            antes = q.get(_ANTES[k], zero)
            partes += [(q.get(_CONSUMO[k], zero) - antes, k), (antes, k - 1)]
        partes += [(q.get(_ANTES[n], zero), n - 1), (elegivel.get(item, zero), n)]
        for qtd, k in partes:
            if qtd:
                if precos[k] is None:
                    return None
                total += ct._c(qtd * precos[k])
        aditivos = ct._soma(_num(x[13]) for x in wb["aditivos"].iter_rows(min_row=2, max_row=200, max_col=14, values_only=True)
                            if x[0] == item and ct._data(x[1]) and ct._data(x[1]) <= efeito)
        falta[item] = round((_num(ir.cell(r, 2).value) or zero) + aditivos - ct._soma(x for x, _ in partes), 10)
    por_ciclo = [ct._soma(x.get(_CONSUMO[k]) for x in consumo.values()) for k in range(n)]
    if not (all(v > 0 for v in por_ciclo) or (sum(por_ciclo) > 0 and not any(falta.values()))):
        return None
    return total, falta


def _aberturas_coerentes(wb, n) -> bool:
    """Item a item: cada abertura anterior ao ciclo vigente é o que o consumo registrado deixa."""
    from _conferencia_incremental_1243 import _num
    ir, p, zero = wb["itens_Remanesc"], wb["parametros"], Decimal(0)
    k0, apurados, consumo = ct.primeiro_ciclo(wb, n), ct.ciclos_em_apuracao(wb, n), _consumo_por_item(wb)
    aditivos = [x for x in wb["aditivos"].iter_rows(min_row=2, max_row=200, max_col=14, values_only=True) if ct._data(x[1])]
    for j in range(1, n):
        coluna = 2 * j + 3
        if not ct._pct(p, j) or not (j < k0 or j in apurados):
            continue
        if all(_num(ir.cell(r, coluna).value) is None for r in range(2, 201)):
            continue
        efeito = ct._data(p.cell(j + 2, 8).value)
        for r, item in ct._itens(wb):
            q = consumo.get(item, {})
            esperado = ((_num(ir.cell(r, 2).value) or zero)
                        + ct._soma(_num(x[13]) for x in aditivos if x[0] == item and efeito and ct._data(x[1]) <= efeito)
                        - ct._soma(q.get(_CONSUMO[k]) for k in range(j)) - q.get(_ANTES[j], zero))
            if abs((_num(ir.cell(r, coluna).value) or zero) - esperado) > Decimal("0.0000001"):
                return False
    return True


def _pagos_demonstrados(wb, n, parcelas, diferenca) -> bool:
    """Espelho da prova de Financeiro e PCs em CN50."""
    from _conferencia_incremental_1243 import _num
    ir, h, m = wb["itens_Remanesc"], wb["historico_VU"], wb["MEMORIA_RESULTADOS"]
    pcs, k0, efeito, zero = m["B4"].value == "PCs", ct.primeiro_ciclo(wb, n), Decimal(0), Decimal(0)
    elegivel = {x["item"]: _num(x["quantidade"]) for x in parcelas}
    aba, col_ciclo, col_valor, fim = ("itens_PC", 3, 4, 5001) if pcs else ("financeiro", 2, 3, 73)
    linhas = list(wb[aba].iter_rows(min_row=2, max_row=fim, max_col=5, values_only=True))
    for k in (j for j in ct.ciclos_em_apuracao(wb, n) if j < n):
        do_ciclo = [x for x in linhas if str(x[col_ciclo - 1] or "").upper() == f"C{k}"]
        antes = novo = zero
        for r, item in ct._itens(wb):
            abre = _num(ir.cell(r, 2 * k + 3).value) or zero
            fecha = elegivel.get(item, zero) if k + 1 == n else _num(ir.cell(r, 2 * k + 5).value) or zero
            antes += (abre - fecha) * (_num(h.cell(r, k0 + 2).value) or zero)
            novo += (abre - fecha) * (_num(h.cell(r, k + 3).value) or zero)
        if ct._c(ct._soma(_num(x[col_valor - 1]) for x in do_ciclo) - antes) != 0:
            return False
        corrigido = (ct._soma(_num(wb["itens_PC"][f"{c}{k + 3}"].value) for c in "OQ") if pcs
                     else _num(m[f"W{61 + k}"].value) or zero)
        efeito += corrigido - novo
    return ct._c(diferenca + efeito) == 0


def conferir(wb, *, n, corte, valor, movimentos, parcelas, ajuste) -> dict:
    """Conferência refeita em Python. ``coincide`` exige a mesma conclusão gravada pelo Excel."""
    from _conferencia_incremental_1243 import _historico, _num
    m, valor = wb["MEMORIA_RESULTADOS"], Decimal(valor)
    adotado, preservada = valor, Decimal(0)
    if ajuste["estado"] in ct.DEMONSTRADOS:
        preservada = ajuste["diferenca"] - ajuste["deduzido"]
        valor -= preservada
    reconstruido, falta = None, {}
    if m["B4"].value == "Itens":
        if m["T26"].value == 0 and _num(m["AT3"].value) is not None and (achado := _itens(wb, n, parcelas, corte)):
            reconstruido, falta = achado[0] + Decimal(movimentos), achado[1]
    else:
        reconstruido = _historico(wb, n, movimentos)
    efeito = ct._data(wb["parametros"].cell(n + 2, 8).value)
    comparavel = all((a["data"] <= efeito) is a["incluido"] for a in ct._aditivos(wb, corte))
    diferenca = None if reconstruido is None else ct._c(valor - reconstruido)
    if diferenca is None:
        estado = INDISPONIVEL
    elif not comparavel:
        estado = NAO_COMPARAVEL
    else:
        demonstrado = (m["B4"].value == "Itens" and not any(falta.values()) and ajuste["recomposto"] is not None
                       and (abs(ajuste["diferenca"]) <= ct.MEIO or ajuste["estado"] in ct.DEMONSTRADOS)
                       and abs(diferenca) <= ct.CENTAVO * (n + 1) * len(falta) and _aberturas_coerentes(wb, n)
                       ) or (m["B4"].value != "Itens" and _pagos_demonstrados(wb, n, parcelas, diferenca))
        estado = CONFERIDO if abs(diferenca) <= ct.MEIO or demonstrado else DIVERGENCIA
    gravado = _num(m["CN46"].value)
    coincide = m["CN51"].value == estado and (
        gravado is None if reconstruido is None else gravado is not None and abs(gravado - reconstruido) <= ct.MEIO)
    f = lambda v: None if v is None else float(v)
    return dict(estado=estado, coincide=coincide, ultimo_vta=f(valor), reconstrucao=f(reconstruido), diferenca=f(diferenca),
                mensagem=str(m["CN62"].value or "") if estado == CONFERIDO else TEXTOS.get(estado, TITULO),
                vta_adotado=f(adotado), diferenca_metodologica=f(
                    preservada if estado == CONFERIDO and ajuste["estado"] in ("MANTIDO", "PROPOSTO") else Decimal(0)),
                explicacao=[x.strip() for x in str(m["CN61"].value or "").split("\n") if x.strip()]
                if estado == DIVERGENCIA else [])
