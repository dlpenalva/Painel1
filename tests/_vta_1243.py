"""Leitura do VTA nos testes que comparam Excel e Python (12.43, RP-13)."""
from _seguranca_documental import situacao_vta, vta_para_exibicao

SITUACOES = {"OFICIAL": "oficial", "PRELIMINAR": "preliminar", "INDISPONIVEL": "indisponível"}


def vta_conferido(resultado, situacao_excel):
    """Valor apurado, exigindo a mesma situação de MEMORIA_RESULTADOS!CH5.

    Só o VTA oficial pode ocupar ``valor_atualizado_contrato``; o preliminar tem campo próprio.
    """
    situacao = situacao_vta(resultado)["situacao"]
    assert SITUACOES[situacao_excel] == situacao, (situacao_excel, situacao)
    valor = vta_para_exibicao(resultado)
    assert resultado.get("valor_atualizado_contrato") == (valor if situacao == "oficial" else None)
    return valor
