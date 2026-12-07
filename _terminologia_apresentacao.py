"""Vocabulário de apresentação, sem renomear contratos internos de dados.

Aplicação somente na geração da Coleta candidata. Identificadores, nomes
definidos, referências de fórmulas e códigos técnicos continuam estáveis.
Não altera arquivos enviados pelo usuário.
"""
import re

_NOME = re.compile(r"(?<!\w)reconcilia(?:ção|cao|ções|coes)(?!\w)", re.IGNORECASE)
_MENSAGEM_W52_ANTIGA = "REVISE — DECOMPOSICOES DO VTA NAO RECONCILIADAS"
_MENSAGEM_W52_NOVA = "REVISE — DECOMPOSICOES DO VTA DIVERGENTES"
_LITERAL = re.compile(r'"(?:[^"]|"")*"')


def texto_conferencia(texto):
    if not isinstance(texto, str):
        return texto
    def substituir(m):
        original = m.group(0)
        novo = "conferências" if original.lower().endswith(("ções", "coes")) else "conferência"
        if original.isupper():
            return novo.upper()
        if original[0].isupper():
            return novo.capitalize()
        return novo
    return _NOME.sub(substituir, texto)


def padronizar_textos_coleta(wb):
    """Altera somente textos de apresentação; não edita a estrutura do XLS."""
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            continue
        for cel in ws._cells.values():
            if cel.data_type == "s" and isinstance(cel.value,str):
                # Códigos de status e chaves sem espaços ficam intactos.
                v = cel.value
                if not (v.isupper() and "_" in v):
                    cel.value = texto_conferencia(v)
            elif cel.data_type == "f" and isinstance(cel.value,str):
                # Não modificar referências nem critérios técnicos. A troca
                # restringe-se a literais de texto corrido de apresentação.
                def literal(m):
                    v=m.group(0)
                    return texto_conferencia(v) if " " in v else v
                cel.value = _LITERAL.sub(literal, cel.value)
        for dv in ws.data_validations.dataValidation:
            for campo in ("promptTitle","prompt","errorTitle","error"):
                v=getattr(dv,campo)
                if isinstance(v,str):
                    setattr(dv,campo,texto_conferencia(v))
    mem=wb["MEMORIA_RESULTADOS"]
    # W52 é uma mensagem de diagnóstico mostrada em RESULTADOS!H13;
    # preservar condições, referências e todos os demais estados.
    f=mem["W52"].value
    if not isinstance(f,str) or not f.startswith("="):
        raise ValueError("Mensagem W52 não reconhecida.")
    mem["W52"]=f.replace(_MENSAGEM_W52_ANTIGA,_MENSAGEM_W52_NOVA)
