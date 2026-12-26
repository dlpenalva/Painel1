"""Fonte incremental explícita da candidata; memória gráfica é somente leitura.
A identidade histórica é uma conferência, não ajuste do cálculo incremental.
Só as conferências de _conferencia_incremental_1243 permitem o VTA oficial.
"""
from _classificacao_economica import moeda
from _previa_vta_formalizado import MODO,formula_previa

def instalar_vta_incremental(wb):
    from openpyxl.styles import Protection
    m=wb["MEMORIA_RESULTADOS"]; g=wb["GRAFICOS"]
    if any(m[f"AT{r}"].value is not None for r in range(1,7)):
        raise ValueError("Memória incremental ocupada.")
    m.column_dimensions["AT"].hidden=True
    m["AT1"]="VTA_INCREMENTAL_1214"
    m["AT2"]=formula_previa()
    antigo=m["B26"].value
    if not isinstance(antigo,str) or not antigo.startswith("="):
        raise ValueError("VTA histórico não reconhecido.")
    m["AT3"]=antigo
    pend='OR(AND($B$4="Financeiro",$AL$2>0),AND($B$4="Itens",OR(COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + pendência")>0,COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + outros + pendência")>0,COUNTIF(itens_Consumidos!$Z$2:$Z$6,"Pago + glosa + pendência")>0)))'
    # OR avalia a subtração mesmo quando a composição histórica é dispensável.
    # IF limita essa comparação ao ramo que precisa comprovar as pendências.
    m["AT4"]=(f'=IF(CONTROLE!$G$17<>"{MODO}","INATIVO",IFERROR(IF(AND(ISNUMBER(AT2),'
              f'IF({pend},IF(ISNUMBER(AT3),ABS(AT3-AT2)<=0.005,FALSE),TRUE)),"OK","REVISAR"),"REVISAR"))')
    m["AT5"]='=IF(AND(ISNUMBER(AT2),ISNUMBER(AT3)),ROUND(AT2-AT3,2),"")'
    m["B26"]=f'=IF(CONTROLE!$G$17="{MODO}",IF(AT4="OK",AT2,""),{antigo[1:]})'
    for r in range(1,6):
        m[f"AT{r}"].protection=Protection(locked=True)
    det=wb["RESULTADOS_DETALHE"]; ant=det["B3"].value
    det["B3"]='=IF(MEMORIA_RESULTADOS!$AT$4="REVISAR","REVISE",'+ant[1:]+')'
    g["G55"]='=IF(ISNUMBER(MEMORIA_RESULTADOS!$AT$2),MEMORIA_RESULTADOS!$AT$2,"")'
    g["A54"]="7. Composição pelo último VTA formalizado"
    g["A55"]="VTA pelo último valor formalizado"
    g["A56"]='=IF(MEMORIA_RESULTADOS!$AT$4="OK",IF(MEMORIA_RESULTADOS!$CH$6="OK","Cálculo pelo último valor formalizado conferido.","Cálculo pelo último valor formalizado com conferência pendente; o valor é preliminar."),IF(MEMORIA_RESULTADOS!$AT$4="REVISAR","Base insuficiente ou decomposição pendente incompatível.","Fonte histórica selecionada."))'

def aplicar_incremental_ao_vta(historico,previa,metodo,*,pendente=False):
    """Dispensa histórico do total, mas não inventa decomposição nem retroativo."""
    if not previa.get("modo_integrado"):
        return historico
    if not previa.get("oficial") or not previa.get("disponivel") or metodo not in ("financeiro","pc","consumidos"):
        return None
    igual=False
    try:
        igual=bool(historico and historico.get("disponivel") and moeda(historico.get("valor_total_atualizado"))==moeda(previa["valor"]))
    except (ValueError,ArithmeticError,TypeError):
        pass
    if pendente and not igual:
        return None
    base=dict(historico) if igual else {"executado_atualizado":None,"potencial_restante_atualizado":None}
    ajuste={"ajuste_historico":previa["ajuste_historico"]} if previa.get("ajuste_historico") else {}
    base.update(ajuste)
    base.update(metodo=metodo,disponivel=True,valor_total_atualizado=previa["valor"],
                fonte_vta="ultimo_formalizado",decomposicao_historica_comprovada=igual,
                base_formalizada=previa["base"],impacto_reajuste=previa["impacto"],
                movimentos_liquidos=previa["movimentos"])
    return base

def montar_composicao_incremental(historica,previa,vta):
    if not previa.get("modo_integrado"):
        return historica
    if not vta.get("disponivel") or vta.get("fonte_vta")!="ultimo_formalizado":
        return {"disponivel":False,"bloqueia_formalizacao":True,"linhas":[],
                "motivo":previa.get("motivo") or "Composição incremental ou parcelas pendentes não comprovadas.",
                "vta_composicao":None}
    base=dict(historica) if vta.get("decomposicao_historica_comprovada") else {}
    parcelas=[("Último valor formalizado",previa["base"])]
    if previa.get("ajuste"):
        # 12.44: só a redução autorizada integra a composição, uma única vez.
        parcelas.append(("Redução decorrente da adequação metodológica",-previa["ajuste"]))
    parcelas+=[("Impacto elegível do reajuste",previa["impacto"]),("Movimentos líquidos não incorporados",previa["movimentos"])]
    linhas=[{"ref":chr(65+i),"descricao":label,"valor_atualizado":valor,"tipo":"incremental"}
            for i,(label,valor) in enumerate(parcelas)]
    return {**base,"metodo":vta["metodo"],"disponivel":True,"vta_composicao":previa["valor"],
            "linhas":linhas,"fonte_vta":"ultimo_formalizado","decomposicao_historica_comprovada":vta["decomposicao_historica_comprovada"],
            "bloqueia_formalizacao":previa.get("homologada") is not True,
            "motivo":"" if previa.get("homologada") is True else previa.get("divergencia") or "Composição incremental sem as conferências da versão atual."}
