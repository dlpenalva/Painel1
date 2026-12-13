"""Apresentação do VTA bloqueado — Cl8us 12.36 / Coleta 12.17.

Achado da homologação operacional (cenários 04, 05 e 06): com o VTA fechado
(``RESULTADOS!C20`` = "—"), o quadro "COMPOSIÇÃO DO VTA" continuava exibindo
parcelas intermediárias que não são resultado comprovado:

* 04 (Financeiro sem a confirmação ``financeiro!R77``): ``C19`` = 19.800,00 —
  a abertura de C1 ao VU atualizado, não o saldo aceito (``F9`` = 17.050,00);
* 05 (PCs, E3 bloqueada): ``C17`` = 11.900,00 — execução do ciclo vigente pela
  posição física SEM o efeito parcial (a correta, com E3, seria 11.702,00);
* 06 (Itens, E6/E7): ``C17`` = 12.871,20 — execução sobre quantidade contratada
  contraditória;
* 05: ``C21`` ("VTA sem a parcela potencial — referência") = 27.080,00, um
  número com aparência de VTA ao lado do VTA fechado.

Correção pontual (sem mudar leiaute, rótulos ou cálculo): essas quatro células
passam a exibir o marcador de indisponível (``MEMORIA_RESULTADOS!AG2``) enquanto
``RESULTADOS_DETALHE!B86`` (VTA_FINAL) não for numérico. Os valores continuam
auditáveis na memória técnica (``RESULTADOS_DETALHE`` linhas 83 a 85 e
``MEMORIA_RESULTADOS``); os cartões do retroativo reconhecido e do retroativo
potencial (sempre destacado) não mudam.
"""
from __future__ import annotations

MARCADOR_CONDICAO = 'NOT(ISNUMBER(RESULTADOS_DETALHE!$B$86))'
_INDISPONIVEL = "MEMORIA_RESULTADOS!$AG$2"
CELULAS = ("C17", "C18", "C19", "C21")
CELULAS_DECLARADAS = frozenset(("RESULTADOS", c) for c in CELULAS)


def envolver(formula: str) -> str:
    corpo = formula[1:] if isinstance(formula, str) and formula.startswith("=") else (
        '"' + str(formula).replace('"', '""') + '"')
    return f"=IF({MARCADOR_CONDICAO},{_INDISPONIVEL},{corpo})"


def instalar_apresentacao_bloqueio(wb) -> None:
    """Idempotente; fail-closed se alguma célula fugir do formato esperado."""
    res = wb["RESULTADOS"]
    atuais = {c: res[c].value for c in CELULAS}
    if all(isinstance(v, str) and v.startswith(f"=IF({MARCADOR_CONDICAO},") for v in atuais.values()):
        return
    for c, v in atuais.items():
        if not isinstance(v, str) or not v.startswith("=") or MARCADOR_CONDICAO in v:
            raise ValueError(f"RESULTADOS!{c} fora do formato homologado (apresentação do bloqueio).")
    for c, v in atuais.items():
        res[c] = envolver(v)
