"""Conferência de posição no corte, independente das bases de pagamento.
A memória do Financeiro é reutilizada por PC e Itens, sem adicionar uma
segunda execução ao cálculo oficial. O VTA incremental continua sua própria
fonte quando explicitamente selecionado.
"""
from decimal import Decimal
from _saldo_financeiro_temporal import _data, _id, _numero_exato, recompor_saldo_ao_corte
from _movimentos_financeiro_pendente import ler_eventos_quantitativos
from _versao import COLETA_VERSOES_MOTOR_1214
from _layout_controle_1243 import coordenada_controle
from _precisao_quantidades import RESIDUO_QTD, tolerancia_quantidade

def comparar_itens_corte(reconstruidos, declarados, tolerancia=RESIDUO_QTD):
    """Comparação por item, nunca compensação entre itens nem ajuste do VTA."""
    mapa={}
    for x in declarados:
        k=_id(x.get("item"))
        if not k or k in mapa:
            raise ValueError("Itens declarados ausentes ou duplicados.")
        mapa[k]=x
    saida=[]
    for p in reconstruidos:
        k=_id(p["item"]); x=mapa.pop(k,None)
        ref=None
        if x is not None:
            try:
                q=_numero_exato(x.get("qtd_contratada"))
                usado=_numero_exato(x.get("qtd_total"))
                if q>=usado>=0 and str(x.get("check") or "").strip().upper()=="OK":
                    ref=q-usado
            except (ValueError,TypeError,ArithmeticError):
                pass
        foto=_numero_exato(p["quantidade_corte"])
        dif=float(foto-ref) if ref is not None else None
        saida.append(dict(item=p["item"],quantidade_corte=float(foto),
                          saldo_declarado=float(ref) if ref is not None else None,
                          diferenca=dif,status="BASE INSUFICIENTE" if dif is None else "CONFERIR" if abs(dif)>tolerancia else "OK"))
    for x in mapa.values():
        saida.append(dict(item=x["item"],quantidade_corte=None,saldo_declarado=None,
                          diferenca=None,status="BASE INSUFICIENTE"))
    return saida

def ler_saldo_temporal_comum(wb,leitura):
    if "CONTROLE" not in wb.sheetnames or "MEMORIA_RESULTADOS" not in wb.sheetnames:
        return {}
    c=wb["CONTROLE"];m=wb["MEMORIA_RESULTADOS"]
    if c["B16"].value not in COLETA_VERSOES_MOTOR_1214 or m["B4"].value not in ("PCs","Itens") or c[coordenada_controle(c,"G29")].value not in ("Sim","Nao","Não"):
        return {}
    if c[coordenada_controle(c,"G29")].value!="Sim":
        return {}
    metodo="pc" if m["B4"].value=="PCs" else "consumidos"
    def falha(motivo):
        return dict(ativo=True,disponivel=False,metodo=metodo,motivo=motivo,oficial=False)
    pos=leitura.get("ciclo_em_execucao") or {}
    corte=_data(c["B3"].value);foto=_data(pos.get("data_posicao"));fim=_data(pos.get("data_fim"))
    if not(corte and foto and fim and foto<corte<=fim and pos.get("ciclo")==c["B2"].value
           and pos.get("completo") and pos.get("valido") and m["T48"].value==0
           and m["AL18"].value==1 and m["AQ1"].value=="FIN_QTD_NO_CORTE"):
        return falha("Exige fotografia válida do ciclo vigente anterior ao corte e movimentos comprovados.")
    try:
        eventos=ler_eventos_quantitativos(wb,pos,corte)
        res=recompor_saldo_ao_corte(wb,pos,corte,confirmacao_comum=True,detalhar=True)
        res.update(ativo=True,disponivel=True,metodo=metodo,oficial=False)
        if metodo=="consumidos":
            regs=(leitura.get("itens_consumidos_v10") or {}).get("itens") or []
            res["conferencia_itens"]=comparar_itens_corte(res["itens"],regs,tolerancia_quantidade(wb))
        else:
            from _pc_temporal_1214 import comprovar_pc_temporal
            try:
                res.update(comprovar_pc_temporal(wb,pos,res,corte,eventos))
                res["oficial"]=True
            except (ValueError,TypeError,ArithmeticError,KeyError) as e:
                res.update(pc_aplicavel=False,motivo_pc=str(e))
        return res
    except (ValueError,TypeError,ArithmeticError,KeyError) as e:
        return falha(str(e))
