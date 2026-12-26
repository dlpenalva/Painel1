"""Apresentação das parcelas canônicas da candidata, sem novo cálculo.
Quadros informativos não são parcelas adicionais do VTA.
"""
from decimal import Decimal,InvalidOperation
from math import isfinite

def _num(x):
    return x if isinstance(x,(int,float)) and not isinstance(x,bool) and isfinite(x) else None

def projetar_parcelas_documentais(objeto,leitura=None,campos_nc=()):
    leitura=leitura or {}
    dados=objeto.get("dados_operacionais") or {}
    memoria=objeto.get("memoria_por_ciclo") or {}
    classe=memoria.get("classificacao_economica") or {}
    fin=leitura.get("financeiro_pendente") or dados.get("financeiro_pendente") or {}
    inc=leitura.get("previa_vta_formalizado") or dados.get("previa_vta_formalizado") or {}
    temp=leitura.get("saldo_temporal_comum") or dados.get("saldo_temporal_comum") or {}
    comprometido=leitura.get("comprometido_comum") or dados.get("comprometido_comum") or {}
    # Incremental conferido: a composição própria (base, impacto e movimentos) basta.
    ativa=bool(fin.get("ativo") or (inc.get("modo_integrado") and inc.get("homologada") is not True) or temp.get("ativo") or comprometido.get("ativo"))
    if not ativa:
        return {}
    # Se faltar prova material, não publicar nem mesmo as parcelas numéricas.
    comprovada=bool(classe.get("disponivel") and not campos_nc
                     and (not fin.get("ativo") or fin.get("disponivel"))
                     and (not temp.get("ativo") or temp.get("disponivel") and (temp.get("metodo")!="pc" or temp.get("pc_aplicavel")))
                     and (not inc.get("modo_integrado") or inc.get("disponivel") and
                          (memoria.get("vta") or {}).get("decomposicao_historica_comprovada"))
                     and (not comprometido.get("ativo") or classe.get("comprometido_disponivel")))
    specs=(
        ("vta","VTA da apuração"),
        ("pago","Principal pago"),
        ("pago_comprovado","Pagamento comprovado — subtotal quando aplicável"),
        ("principal_pendente","Principal executado não pago"),
        ("retroativo_reconhecido","Retroativo reconhecido — subtotal quando aplicável"),
        ("retroativo_potencial_apurado","Retroativo potencial apurado — não reconhecido"),
        ("retroativo_potencial_vta","Retroativo potencial incorporado ao VTA"),
        ("saldo_remanescente","Saldo remanescente atualizado"),
        ("saldo_comprometido","Saldo comprometido — incluído no remanescente"),
        ("saldo_disponivel","Saldo disponível — incluído no remanescente"),
        ("glosa","Dedução definitiva — informativa"),
        ("parcela_nao_elegivel","Parcela não elegível — informativa"),
        ("movimentos_liquidos","Movimentos líquidos adicionais"),
    )
    linhas=[dict(campo=k,descricao=label,valor=_num(classe.get(k)) if comprovada else None) for k,label in specs
            if not (k=="pago_comprovado" and classe.get("pago") is not None)]
    return dict(ativo=True,bloqueia_formalizacao=True,disponivel=comprovada,
                linhas=linhas,escopo_pago=classe.get("escopo_pago"),
                nota="Quadro informativo, não somável. O saldo comprometido integra o remanescente; retroativo potencial não é autorização de pagamento.",
                motivo="Modalidade candidata: emissão de documento formalizador bloqueada até homologação.")
