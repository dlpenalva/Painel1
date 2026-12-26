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
    # Já instalada, sozinha ou dentro do ramo da composição com ajuste histórico (12.44).
    if all(isinstance(v, str) and v.startswith("=") and f"IF({MARCADOR_CONDICAO}," in v for v in atuais.values()):
        return
    for c, v in atuais.items():
        if not isinstance(v, str) or not v.startswith("=") or MARCADOR_CONDICAO in v:
            raise ValueError(f"RESULTADOS!{c} fora do formato homologado (apresentação do bloqueio).")
    for c, v in atuais.items():
        res[c] = envolver(v)


def instalar_referencias_saldo(wb):
    """Distingue a referência do VTA da posição exibida no cartão executivo."""
    res = wb["RESULTADOS"]
    m = "MEMORIA_RESULTADOS!"
    sem_fonte = f'{m}$BF$2="BLOQUEADO"'
    sem_preco = f'{m}$BI$14=TRUE'
    conflito = f'{m}$BF$11="BLOQUEADO"'
    futuro = f'{m}$BI$13=TRUE'
    fisica = f'{m}$T$49=1'
    pc_abertura = f'AND({m}$B$4="PCs",{m}$T$49<>1)'
    abertura = f'{m}$BP$7'
    saldo = f'{m}$D$35'
    # Sem posição e com efeito futuro, D35 dos PCs é a abertura ao VU
    # vigente no corte. Não subtrair dela PCs ao fator de um ciclo futuro.
    res["F9"] = (
        f'=IF(OR({sem_fonte},{sem_preco},{conflito}),{_INDISPONIVEL},'
        f'IF({futuro},IF(ISNUMBER({saldo}),{saldo},{_INDISPONIVEL}),'
        f'IF(ISNUMBER(SALDO_REMANESCENTE_ATUAL),SALDO_REMANESCENTE_ATUAL,{_INDISPONIVEL})))'
    )

    def datar(rotulo, ref):
        return (f'"{rotulo}"&IF(AND(ISNUMBER({ref}),{ref}>0),'
                f'" "&RIGHT("0"&DAY({ref}),2)&"/"&RIGHT("0"&MONTH({ref}),2)&"/"&YEAR({ref}),"")')

    pos = datar("Saldo físico", f"{m}$W$70")
    fisico_informativo = datar("Físico fora do VTA", f"{m}$W$70")
    posicao_isolada = (f'AND({m}$W$49=1,{m}$B$4="Financeiro",NOT(ISNUMBER({m}$B$26)),'
                       f'ISNUMBER({m}$W$69),F9={m}$W$69)')
    # A data do saldo estimado é o horizonte da execução deduzida (RESULTADOS_DETALHE!B36),
    # não a data da posição de referência (B35/posicao_referencia!I5, canônicas e intactas):
    # com posição no ciclo vigente (W49 = 1) a execução é medida na posição (W70); em Itens
    # sem ela, B36 é o consumo declarado do ciclo em itens_Consumidos até o corte.
    ref_det = "RESULTADOS_DETALHE!$B$35"
    corte = "CONTROLE!$B$3"
    horizonte = (f'IF(AND({m}$W$49=1,ISNUMBER({m}$W$70)),{m}$W$70,'
                 f'IF(AND({m}$B$4="Itens",ISNUMBER({corte})),{corte},{ref_det}))')
    estimado = datar("Saldo estimado", horizonte)
    inicial = datar("Saldo na abertura", abertura)
    atual = datar("Saldo no corte", "CONTROLE!$B$3")
    res["F8"] = (
        f'=IF({conflito},"Saldos divergentes",IF({sem_fonte},"Sem abertura ou posição",'
        f'IF({sem_preco},"Preço indeterminado",IF(NOT(ISNUMBER(F9)),"Saldo indisponível",'
        f'IF(AND({futuro},{pc_abertura}),{inicial},IF({futuro},{atual},'
        f'IF({posicao_isolada},{fisico_informativo},IF({fisica},{pos},{estimado}))))))))'
    )
    # A rota incremental (BF8) conserva os rótulos próprios dos movimentos.
    from _travas_economicas_1233 import _envolver
    historico = f'{m}$BF$8<>"INCREMENTAL"'
    _envolver(res, "B19", f'AND({historico},OR({pc_abertura},{fisica}))',
              f'IF({pc_abertura},{inicial},{pos})')
    _envolver(res, "D19", f'AND({historico},{pc_abertura})',
              '"Abertura ajustada usada no VTA. O consumo posterior reduz o saldo elegível para a projeção."')
    from copy import copy
    for addr in ("F8", "B19"):
        estilo = copy(res[addr].alignment)
        estilo.shrink_to_fit = True
        estilo.wrap_text = False
        res[addr].alignment = estilo
