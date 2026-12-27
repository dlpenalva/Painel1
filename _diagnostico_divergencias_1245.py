"""Diagnóstico das divergências físico-financeiras (Cl8us 12.45, Bloco 2).

Só lê o que a Coleta informa e o que as conferências já concluíram. Não calcula nem altera VTA, retroativo,
saldo ou situação, e nenhuma hipótese vira causa: coincidência de valor é indício a esclarecer com o fiscal.

Critério de busca: diferença refeita ao centavo; quantidade inteira e dentro do que foi consumido ou do que resta;
nunca se combinam itens, meses ou hipóteses; acima de três coincidências do mesmo tipo, nenhuma é listada.
"""
from __future__ import annotations

from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from typing import Any

from _conferencias_execucao import _data_br, _data_celula, _moeda_br

DOCUMENTAL, EXATA, INDICIO, GERAL = (
    "Registro na própria Coleta", "Valor idêntico", "Indício complementar", "Orientação geral")
ORDEM = (DOCUMENTAL, EXATA, INDICIO, GERAL)
MAXIMO, MAXIMO_COINCIDENCIAS = 4, 3
QTD_CICLO, PRECO_CICLO = {0: "AB", 1: "M", 2: "O", 3: "Q"}, "CDEFG"
SALDO_CICLO = {0: "E", 1: "G", 2: "I", 3: "K"}
RESSALVA = "São indícios para orientar a conferência, não conclusões. Nenhum valor foi alterado."


def _dec(v) -> Decimal | None:
    if isinstance(v, bool) or not isinstance(v, (int, float, Decimal)):
        return None
    d = Decimal(str(v))
    return d if d.is_finite() else None


def _moeda(v: Decimal) -> Decimal:
    return v.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _qtd(v: Decimal) -> str:
    texto = f"{v.normalize():f}"
    return texto.replace(".", ",")


def _hipotese(evidencia, texto, onde, pergunta, **extra) -> dict[str, Any]:
    return dict(evidencia=evidencia, texto=texto, onde=onde, pergunta=pergunta, **extra)


def _competencias(wb) -> list[dict[str, Any]]:
    f, saida = wb["financeiro"], []
    for r in range(2, 74):
        data = _data_celula(f[f"A{r}"].value)
        if data:
            saida.append(dict(linha=r, data=data, ciclo=str(f[f"B{r}"].value or "").upper(), vazio=f[f"C{r}"].value in (None, ""),
                              **{n: _dec(f[f"{c}{r}"].value) for n, c in dict(pago="C", delta="F", pendente="M", deducao="O").items()}))
    return saida


def _limitar(hipoteses: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Várias coincidências do mesmo tipo enfraquecem todas; acima de três, nenhuma orienta."""
    if len(hipoteses) > MAXIMO_COINCIDENCIAS:
        return []
    if len(hipoteses) > 1:
        return [{**h, "evidencia": INDICIO if h["evidencia"] == EXATA else h["evidencia"]} for h in hipoteses]
    return hipoteses


def _por_competencia(registros, valor, financeiro_maior, complementos=False) -> list[dict[str, Any]]:
    """``complementos``: a conferência já somou o executado e não pago (M) e as deduções (O) ao pagamento."""
    mes = lambda x: f"{x['data']:%m/%Y}"
    if financeiro_maior:
        iguais = [x for x in registros if x["pago"] is not None and _moeda(x["pago"]) == valor]
        duplos = [_hipotese(
            EXATA, f"O valor informado como {rotulo} em {mes(x)} é igual à diferença. Ele pode também estar dentro do valor pago.",
            f"financeiro!{coluna}{x['linha']}", f"O valor de {_moeda_br(float(valor))} em {mes(x)}, informado como {rotulo}, já está no valor pago?",
            competencia=mes(x), cuidado=True)
            for x in registros if complementos for chave, rotulo, coluna in (
                ("pendente", "serviço executado e ainda não pago", "M"), ("deducao", "dedução definitiva", "O"))
            if x[chave] is not None and _moeda(x[chave]) == valor]
        return _limitar(duplos) + _limitar([_hipotese(
            EXATA, f"O pagamento de {mes(x)} é igual à diferença. Pode estar repetido, ser de outro período ou o consumo não ter sido lançado.",
            f"financeiro!C{x['linha']}", f"O pagamento de {mes(x)}, de {_moeda_br(float(valor))}, foi feito uma só vez e se refere a serviço desse período?",
            competencia=mes(x)) for x in iguais])
    saida = _limitar([_hipotese(
        DOCUMENTAL, f"Em {mes(x)} há {rotulo} de valor igual à diferença.", f"financeiro!{coluna}{x['linha']}",
        f"O valor de {_moeda_br(float(valor))} em {mes(x)} corresponde a {rotulo}? Qual é o documento?", competencia=mes(x))
        for x in registros for chave, rotulo, coluna in (
            ("pendente", "serviço executado e ainda não pago", "M"), ("deducao", "dedução definitiva", "O"))
        if not complementos and x[chave] is not None and _moeda(x[chave]) == valor])
    vazias = [x for x in registros if x["vazio"] and not x["pendente"] and not x["deducao"]]
    if vazias:
        meses = ", ".join(mes(x) for x in vazias[:6]) + (f" e mais {len(vazias) - 6}" if len(vazias) > 6 else "")
        saida.append(_hipotese(
            DOCUMENTAL, f"Competências sem valor informado: {meses}. Vazio não prova que não houve pagamento.",
            f"financeiro!C{vazias[0]['linha']}" + (f":C{vazias[-1]['linha']}" if len(vazias) > 1 else ""),
            f"Houve pagamento em {meses}? Se não houve, informe zero.", competencia=meses))
    return saida


def _limites(wb, ciclo):
    linha = int(ciclo[1:]) + 2
    return tuple(_data_celula(wb["parametros"][f"{c}{linha}"].value) for c in "CD")


def _por_reajuste(registros, valor) -> list[dict[str, Any]]:
    """Pagamento que já contém o reajuste: a diferença é a parcela de reajuste embutida em um mês ou ciclo.

    Pago P pelo preço reajustado tem base P/fator, e a sobra é P − P/fator. DELTA é P × (fator − 1), sobre outra base.
    """
    def embutido(x):
        return _moeda(x["pago"] - x["pago"] * x["pago"] / (x["pago"] + x["delta"]))
    grupos: dict[str, list] = defaultdict(list)
    for x in registros:
        if x["pago"] and x["pago"] > 0 and x["delta"] and x["delta"] > 0:
            grupos[f"da competência {x['data']:%m/%Y}"].append(x)
            grupos[f"do ciclo {x['ciclo']}"].append(x)
    achados = {}
    for nome, linhas in grupos.items():
        if sum(embutido(x) for x in linhas) == valor:
            achados.setdefault(tuple(x["linha"] for x in linhas), nome)
    return _limitar([_hipotese(
        EXATA, f"A diferença é igual ao reajuste {nome}. O valor pago pode já conter o reajuste, que seria contado de novo.",
        f"financeiro!C{linhas[0]}" + (f":C{linhas[-1]}" if len(linhas) > 1 else ""),
        f"Os pagamentos {nome} foram feitos pelo preço anterior ou já pelo preço reajustado?", cuidado=True)
        for linhas, nome in achados.items()])


def _itens(wb, ciclo: int | None, da_foto: str | None) -> list[dict[str, Any]]:
    """Consumo e saldo do item no período comparado. ``ciclo`` None: do início do contrato à fotografia ``da_foto``."""
    rem, hist, saida = wb["itens_Remanesc"], wb["historico_VU"] if "historico_VU" in wb.sheetnames else None, []
    mesma_base, fator = ciclo is not None and wb["MEMORIA_RESULTADOS"]["CH13"].value == "MESMA_BASE_DE_PRECO", Decimal(1)
    if mesma_base and ciclo:
        from _mesma_base_1243 import fator_concedido
        fator = _dec(fator_concedido(wb, ciclo))
    for r in range(2, 201):
        item = rem[f"A{r}"].value
        if item in (None, ""):
            continue
        original = _dec(rem[f"C{r}"].value)
        if ciclo is None:
            base, resta = _dec(rem[f"B{r}"].value) or Decimal(0), _dec(rem[f"{da_foto}{r}"].value)
            consumo, preco = (None if resta is None else base - resta), original
        else:
            consumo = _dec(rem[f"{QTD_CICLO[ciclo]}{r}"].value) if ciclo in QTD_CICLO else None
            resta = _dec(rem[f"{SALDO_CICLO[ciclo]}{r}"].value) if ciclo in SALDO_CICLO else None
            preco = _dec(hist[f"{PRECO_CICLO[ciclo]}{r}"].value) if hist else original
            if mesma_base:  # a conferência do ciclo usa o preço pago, antes dos reajustes em apuração
                preco = _moeda(original * fator) if original and fator else None
        if preco and preco > 0:
            precos = [_dec(hist[f"{c}{r}"].value) for c in PRECO_CICLO] if hist else []
            saida.append(dict(item=str(item), linha=r, consumo=consumo, resta=resta, preco=preco, precos=precos))
    return saida


def _itens_no_corte(wb, desde_abertura: bool, corte) -> list[dict[str, Any]]:
    """Consumo até a posição física de CICLO_EM_EXECUCAO, na base de preço da conferência no corte."""
    rem, ce, ad, m = (wb[a] for a in ("itens_Remanesc", "CICLO_EM_EXECUCAO", "aditivos", "MEMORIA_RESULTADOS"))
    hist, saida, movimentos = wb["historico_VU"] if "historico_VU" in wb.sheetnames else None, [], defaultdict(Decimal)
    for r in range(2, 201):
        data = _data_celula(ad[f"B{r}"].value)
        if ad[f"A{r}"].value not in (None, "") and data and corte and data <= corte:
            movimentos[ad[f"A{r}"].value] += _dec(ad[f"N{r}"].value) or Decimal(0)
    fator = (_dec(m["BE201"].value) or Decimal(1)) if desde_abertura else Decimal(1)
    for r in range(2, 201):
        item, preco, resta = rem[f"A{r}"].value, _dec(rem[f"C{r}"].value), _dec(ce[f"C{r + 11}"].value)
        if item in (None, "") or not preco or preco <= 0 or resta is None or ce[f"A{r + 11}"].value != item:
            continue
        consumo = _dec(ce[f"D{r + 11}"].value) if desde_abertura else (_dec(rem[f"B{r}"].value) or 0) + movimentos[item] - resta
        saida.append(dict(item=str(item), linha=r, consumo=consumo, resta=resta, preco=_moeda(preco * fator),
                          precos=[_dec(hist[f"{c}{r}"].value) for c in PRECO_CICLO] if hist else []))
    return saida


def _diferenca_no_corte(wb, conf) -> tuple[Decimal, bool] | None:
    """(financeiro menos consumo, conta desde a abertura do ciclo?), só quando a Coleta já aponta a divergência."""
    m = wb["MEMORIA_RESULTADOS"]
    if m["CF8"].value == "DIVERGENTE" and _dec(m["CF6"].value):
        return _dec(m["CF6"].value), m["CF2"].value != "CONTRATO"
    posicao = _data_celula(wb["CICLO_EM_EXECUCAO"]["D5"].value) if "CICLO_EM_EXECUCAO" in wb.sheetnames else None
    if conf.get("quadro_fiscal") and _dec(conf.get("diferenca")) and posicao and str(conf.get("data_referencia")) in (
            str(posicao), str(_data_celula(wb["CONTROLE"]["B3"].value))):
        return _dec(conf["diferenca"]), False
    if str(m["CG9"].value or "").startswith("CORREÇÃO"):
        if m["CG2"].value is True:
            return (_dec(m["CG5"].value), False) if _dec(m["CG5"].value) else None
        pago, fisico = _dec(m["CG6"].value), _dec(m["CG8"].value)
        return (pago - fisico, True) if pago is not None and fisico is not None and pago != fisico else None
    return None


def _por_item(itens, valor, financeiro_maior) -> list[dict[str, Any]]:
    inteiros, trocas, multiplos = [], [], []
    for x in itens:
        nome, consumo, linha = x["item"], x["consumo"], x["linha"]
        if consumo and consumo > 0:
            if not financeiro_maior and _moeda(consumo * x["preco"]) == valor:
                inteiros.append(_hipotese(
                    EXATA, f"A diferença é igual a todo o consumo do item {nome} no período. O pagamento dele pode não estar no financeiro.",
                    f"itens_Remanesc, linha {linha}", f"O consumo de {_qtd(consumo)} do item {nome} já foi pago? Em que competência?", item=nome))
                continue
            outros = {j: p for j, p in enumerate(x["precos"]) if p and p != x["preco"]}
            for j, p in outros.items():
                # Pago a mais: preço maior que o da conferência; pago a menos: preço menor.
                if (p > x["preco"]) == financeiro_maior and _moeda(abs(_moeda(consumo * p) - _moeda(consumo * x["preco"]))) == valor:
                    trocas.append(_hipotese(
                        EXATA, f"A diferença é igual ao consumo do item {nome} calculado pelo preço de C{j}.",
                        f"historico_VU, linha {linha}", f"O item {nome} foi pago por qual preço unitário no período?", item=nome))
                    break
        limite = x["resta"] if financeiro_maior else consumo
        if limite is None or limite <= 0 or any(q is not None and q != q.to_integral_value() for q in (consumo, x["resta"])):
            continue
        n = (valor / x["preco"]).to_integral_value(rounding=ROUND_HALF_UP)
        if 0 < n <= limite and _moeda(n * x["preco"]) == valor:
            multiplos.append(_hipotese(
                INDICIO, f"A diferença equivale a {_qtd(n)} un. do item {nome}." + (
                    " A baixa dessa quantidade pode não ter sido feita." if financeiro_maior else
                    " Essa quantidade pode ter sido baixada a mais ou ainda não paga."),
                f"itens_Remanesc, linha {linha}", f"Qual era a quantidade remanescente do item {nome} na data da posição física?", item=nome))
    return [*_limitar(inteiros), *_limitar(trocas), *_limitar(multiplos)]


def _por_aditivo(wb, valor, inicio=None, fim=None) -> list[dict[str, Any]]:
    if "aditivos" not in wb.sheetnames:
        return []
    ad, saida = wb["aditivos"], []
    for r in range(2, 201):
        data = _data_celula(ad[f"B{r}"].value)
        if ad[f"A{r}"].value in (None, "") or not data or (inicio and data < inicio) or (fim and data > fim):
            continue
        if any(v is not None and _moeda(abs(v)) == valor for v in (_dec(ad[f"{c}{r}"].value) for c in "KL")):
            quando = _data_br(_data_celula(ad[f"B{r}"].value))
            saida.append(_hipotese(
                EXATA, f"A diferença é igual ao valor da alteração contratual de {quando}, item {ad[f'A{r}'].value}.", f"aditivos, linha {r}",
                f"A alteração de {quando} já está refletida nas quantidades e nos pagamentos informados?", item=str(ad[f"A{r}"].value)))
    return _limitar(saida)


def _dos_pcs(conferencia, pcs_maior) -> list[dict[str, Any]]:
    """Reaproveita os candidatos que a conferência de Pedidos de Compra já produz.

    PCs a mais: pedido já somado, talvez sem baixa. PCs a menos: pedido datado da posição física em diante, ainda não somado.
    """
    d, saida = conferencia.get("diagnostico") or {}, []
    for x in d.get("candidatos" if pcs_maior else "fora_da_foto") or []:
        exata = not x.get("residual")
        if not pcs_maior:
            saida.append(_hipotese(
                EXATA if exata else INDICIO, f"O PC {x['numero']}, de {x['data']}, não entrou na soma por não ser anterior à posição física "
                f"e tem valor {'igual' if exata else 'próximo'} à diferença.", f"itens_PC, linha {x['linha']}",
                f"O fornecimento do PC {x['numero']} ocorreu antes da data da posição física?"))
            continue
        saida.append(_hipotese(
            EXATA if exata else INDICIO, f"O PC {x['numero']}, de {x['data']}, tem valor {'igual' if exata else 'próximo'} à diferença.",
            f"itens_PC, linha {x['linha']}", f"O PC {x['numero']} foi fornecido antes da data da posição física? As quantidades foram baixadas?"))
    saida = _limitar(saida)
    grupos = defaultdict(list)
    for x in d.get("repetidos") or []:
        grupos[x["numero"]].append(x["linha"])
    for numero, linhas in list(grupos.items())[:MAXIMO_COINCIDENCIAS]:
        saida.append(_hipotese(
            DOCUMENTAL, f"O PC {numero} aparece em mais de uma linha.", "itens_PC, linhas " + ", ".join(map(str, linhas)),
            f"O PC {numero} foi lançado mais de uma vez ou são parcelas diferentes?", cuidado=True))
    return saida


def _ordenar(hipoteses) -> list[dict[str, Any]]:
    return sorted(hipoteses, key=lambda h: ORDEM.index(h["evidencia"]))[:MAXIMO]


def _divergencia(wb, metodo, valor, escopo, registros, itens, conferencia, complementos=False,
                 periodo=(None, None)) -> dict[str, Any]:
    """``valor``: financeiro (ou PCs) menos consumo físico."""
    maior, modulo = valor > 0, _moeda(abs(valor))
    if metodo == "PCs":
        hipoteses = _dos_pcs(conferencia, maior)
        nome = "Os Pedidos de Compra superam"
    else:
        hipoteses = _por_competencia(registros, modulo, maior, complementos)
        if maior:
            hipoteses += _por_reajuste(registros, modulo)
        hipoteses += _por_item(itens, modulo, maior) + _por_aditivo(wb, modulo, *periodo)
        nome = "O financeiro supera"
    if not maior:
        hipoteses.append(_hipotese(
            GERAL, "Pode haver serviço executado ainda não pago ou valor descontado do pagamento.",
            "financeiro, colunas M e O" if metodo != "PCs" else "itens_PC, colunas D e G",
            "Há serviço executado e ainda não pago, ou valor descontado do pagamento? Se houver, informe valor, competência e documento."))
    elif not hipoteses:
        hipoteses.append(_hipotese(
            GERAL, "Nenhum lançamento, item ou alteração contratual tem valor igual à diferença." if itens and metodo != "PCs" else
            "Nenhum registro examinado tem valor igual à diferença.",
            "itens_Remanesc e " + ("itens_PC" if metodo == "PCs" else "financeiro"),
            "As quantidades remanescentes e os valores informados são da mesma data?"))
    sentido = f"{nome} o consumo físico" if maior else (
        "O consumo físico supera " + ("os Pedidos de Compra" if metodo == "PCs" else "o financeiro"))
    return dict(escopo=escopo, diferenca=float(modulo), sentido=sentido, hipoteses=_ordenar(hipoteses))


def _divergencias_de_itens(wb) -> list[dict[str, Any]]:
    """Método Itens: consumo declarado contra a posição física, item a item (CICLO_EM_EXECUCAO!M)."""
    ce = wb["CICLO_EM_EXECUCAO"] if "CICLO_EM_EXECUCAO" in wb.sheetnames else None
    data = _data_celula(ce["D5"].value) if ce else None
    if not data:
        return []
    achados = []
    for r in range(13, 212):
        dif, preco = _dec(ce[f"M{r}"].value), _dec(ce[f"E{r}"].value)
        if ce[f"A{r}"].value in (None, "") or not dif or not ce[f"N{r}"].value:
            continue
        achados.append((_moeda(abs(dif) * preco) if preco else Decimal(0), dif, str(ce[f"A{r}"].value), r))
    if not achados:
        return []
    achados.sort(key=lambda x: (-x[0], x[3]))
    hipoteses = [_hipotese(
        DOCUMENTAL, f"Item {nome}: a posição física indica {_qtd(abs(dif))} un. {'a mais' if dif > 0 else 'a menos'} do que o consumo declarado"
        + (f" ({_moeda_br(float(valor))} ao preço do ciclo)." if valor else "."),
        f"CICLO_EM_EXECUCAO!C{r} e itens_Consumidos, item {nome}",
        f"Qual era a quantidade remanescente do item {nome} em {_data_br(data)}, e quanto foi consumido no ciclo até essa data?", item=nome)
        for valor, dif, nome, r in achados[:MAXIMO]]
    return [dict(escopo=f"Posição física de {_data_br(data)}", diferenca=float(sum(x[0] for x in achados)) or None,
                 sentido=f"Consumo declarado e posição física divergem em {len(achados)} item(ns). Soma das diferenças",
                 hipoteses=hipoteses)]


def linhas_de_aditivo_repetidas(wb) -> list[tuple[str, list[int]]]:
    """Mesmo item, data, tipo e quantidade em mais de uma linha (MEMORIA_RESULTADOS!B336)."""
    if "aditivos" not in wb.sheetnames:
        return []
    ad, grupos = wb["aditivos"], defaultdict(list)
    for r in range(2, 201):
        item, data, tipo, qtd = (ad[f"{c}{r}"].value for c in "ABDE")
        if item in (None, "") or _dec(qtd) is None or data in (None, ""):
            continue
        grupos[(str(item).strip().casefold(), _data_celula(data) or data, str(tipo or "").strip().casefold(), _dec(qtd))].append(r)
    return [(str(ad[f"A{linhas[0]}"].value), linhas) for linhas in grupos.values() if len(linhas) > 1]


def _cuidados(wb, metodo) -> list[dict[str, Any]]:
    """Situações atípicas que não impedem o cálculo, mas merecem revisão."""
    saida = [_hipotese(
        DOCUMENTAL, f"A alteração contratual do item {item} aparece {len(linhas)} vezes com a mesma data, tipo e quantidade.",
        "aditivos, linhas " + ", ".join(map(str, linhas)), f"São alterações diferentes do item {item} ou a mesma foi lançada mais de uma vez?", item=item)
        for item, linhas in linhas_de_aditivo_repetidas(wb)[:MAXIMO_COINCIDENCIAS]]
    if "itens_PC" in wb.sheetnames:
        pc, grupos, pagos, tem_pc = wb["itens_PC"], defaultdict(list), Decimal(0), False
        for numero, data, _, valor, _, _, pago in pc.iter_rows(min_row=2, max_row=5001, max_col=7, values_only=True):
            valor = _dec(valor)
            if numero in (None, "") or valor is None:
                continue
            tem_pc = True
            pagos += valor if str(pago or "").strip().casefold() == "sim" else 0
            if _data_celula(data) and valor > 0:
                grupos[(_data_celula(data), _moeda(valor))].append(str(numero).strip())
        iguais = [(k, list(dict.fromkeys(n))) for k, n in grupos.items() if len(set(n)) > 1]
        for (data, valor), numeros in iguais[:MAXIMO_COINCIDENCIAS]:
            saida.append(_hipotese(
                INDICIO, f"Os PCs {', '.join(numeros[:4])} têm a mesma data ({_data_br(data)}) e o mesmo valor ({_moeda_br(float(valor))}).",
                "itens_PC, colunas A, B e D", f"Os PCs {', '.join(numeros[:4])} são pedidos diferentes?"))
        if tem_pc and "financeiro" in wb.sheetnames:
            total = [x["pago"] for x in _competencias(wb) if x["pago"]]
            if total and pagos and _moeda(sum(total)) != _moeda(pagos):
                saida.append(_hipotese(
                    INDICIO, f"As duas abas de pagamento estão preenchidas e somam valores diferentes: financeiro {_moeda_br(float(sum(total)))}; "
                    f"PCs pagos {_moeda_br(float(pagos))}. O cálculo usa só a do método selecionado.",
                    "financeiro!C e itens_PC!D", "Os dois registros cobrem o mesmo período? Qual deles está completo?"))
    m = wb["MEMORIA_RESULTADOS"]
    ajuste, retroativo = _dec(m["B24"].value), _dec(m["B16"].value) or _dec(m["D15"].value)
    if ajuste and retroativo and _moeda(ajuste) == _moeda(retroativo):
        saida.append(_hipotese(
            EXATA, f"O ajuste manual é igual ao retroativo apurado ({_moeda_br(float(ajuste))}), que já está no VTA. Pode haver contagem em dobro.",
            "RESULTADOS_DETALHE!C44", "O ajuste manual informado é diferente do retroativo já calculado?"))
    return saida


def diagnosticar(wb, leitura: dict[str, Any]) -> dict[str, Any]:
    """Diferenças já apontadas pelas conferências, com até quatro hipóteses cada, e avisos de cuidado."""
    metodo, divergencias = wb["MEMORIA_RESULTADOS"]["B4"].value, []
    conf = leitura.get("conferencia_economica") or {}
    valor = _dec(conf.get("diferenca"))
    if metodo == "Itens":
        divergencias = _divergencias_de_itens(wb)
    elif metodo == "Financeiro" and (no_corte := _diferenca_no_corte(wb, conf)):
        valor, desde_abertura = no_corte
        k, corte = int(_dec(wb["MEMORIA_RESULTADOS"]["T20"].value) or 0), _data_celula(wb["CONTROLE"]["B3"].value)
        foto = _data_celula(wb["parametros"][f"I{k + 2}"].value) if desde_abertura else None
        # Pagamento é mensal: abertura no meio do mês só conta a partir do mês seguinte.
        registros = [x for x in _competencias(wb) if (not corte or x["data"] <= corte) and (
            not foto or x["data"] >= foto or (foto.day == 1 and (x["data"].year, x["data"].month) == (foto.year, foto.month)))]
        escopo = (f"Da abertura do ciclo vigente ({_data_br(foto)})" if foto else "Do início do contrato") + f" até {_data_br(corte)}"
        divergencias = [_divergencia(wb, metodo, valor, escopo, registros, _itens_no_corte(wb, desde_abertura, corte),
                                     conf, True, (foto, corte))]
    elif conf.get("status") == "PENDENTE" and valor:
        from _conferencias_execucao import COL_FOTO_VIGENTE
        from datetime import date
        foto = date.fromisoformat(conf["data_referencia"]) if conf.get("data_referencia") else None
        registros = [x for x in _competencias(wb) if not foto or x["data"] < foto] if metodo == "Financeiro" else []
        coluna = COL_FOTO_VIGENTE.get(int(str(conf.get("ciclo") or "C0")[1:]))
        if coluna:
            divergencias = [_divergencia(wb, metodo, valor, f"Do início do contrato até {_data_br(foto)}", registros, _itens(wb, None, coluna),
                                         conf, True, (None, foto))]
    elif metodo == "Financeiro" and not conf.get("quadro_fiscal"):
        for x in leitura.get("conferencias_execucao") or []:
            valor = _dec(x.get("diferenca"))  # físico menos financeiro
            if x.get("status") == "CONFERIR" and valor:
                registros = [y for y in _competencias(wb) if y["ciclo"] == x["ciclo"]]
                divergencias.append(_divergencia(wb, metodo, -valor, f"Ciclo {x['ciclo']}", registros,
                                                 _itens(wb, int(x["ciclo"][1:]), None), conf,
                                                 periodo=_limites(wb, x["ciclo"])))
    cuidados = _cuidados(wb, metodo)
    return dict(metodo=metodo, divergencias=divergencias, cuidados=cuidados, ressalva=RESSALVA) if divergencias or cuidados else {}


def mensagem_ao_fiscal(diagnostico: dict[str, Any]) -> str:
    """Texto editável. Contrato e contratada não são guardados pelo Cl8us e ficam para preenchimento."""
    divergencias, cuidados = diagnostico.get("divergencias") or [], diagnostico.get("cuidados") or []
    if not divergencias and not cuidados:
        return ""
    linhas = ["Assunto: Esclarecimento sobre a execução do contrato [CONTRATO: a preencher]", "", "Prezados,", "",
              "Na conferência dos dados do contrato [CONTRATO: a preencher], firmado com [CONTRATADA: a preencher], "
              "identificamos os pontos abaixo. Pedimos o esclarecimento ou, se for o caso, a correção da Coleta."]
    for d in divergencias:
        valor = f": {_moeda_br(d['diferenca'])}" if d.get("diferenca") else ""
        linhas += ["", f"{d['escopo']}. {d['sentido']}{valor}."]
        linhas += [f"{n}. {h['pergunta']} (Conferir: {h['onde']})" for n, h in enumerate(d["hipoteses"], 1)]
    if cuidados:
        linhas += ["", "Outros pontos a confirmar:"]
        linhas += [f"{n}. {h['pergunta']} (Conferir: {h['onde']})" for n, h in enumerate(cuidados, 1)]
    linhas += ["", "As perguntas partem de coincidências entre os valores informados e não indicam, por si, erro ou irregularidade.",
               "", "Atenciosamente,"]
    return "\n".join(linhas)
