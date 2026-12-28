"""Template oficial do XLS Coleta (modelo novo, com aba posicao_contratual).

Fonte de verdade estrutural: templates/COLETA_REAJUSTE_OFICIAL.xlsx
(SHA-256 8569357302273d874aefc3cf7e5e25af6d60d216bc94457f953d0dc4a9666c6f,
apos rodada de UX de 17/07/2026 via Excel real: destaque CONTROLE!B1 +
protecao, itens_PC coluna A em Texto com estilo de entrada, DATA_PC
dd/mm/aaaa, CICLO_PC com alerta de data invalida, V:AC ocultas,
posicao_contratual com cores por ciclo, MEMORIA_RESULTADOS oculta com a
matematica homologada e RESULTADOS executiva com quatro tabelas e um unico
status global. Os nomes definidos permanecem como contrato de leitura.

Correcao aprovada sobre o arquivo fornecido (Coleta_Reajuste_Nova.xlsx,
SHA-256 6353357b...8069ff3): o original possuia uma OMISSAO CRITICA — a
aba itens_PC vinha sem NUMERO_PC, eliminando o identificador documental e
o controle de duplicidade homologados. O template oficial corrigido
reintroduz NUMERO_PC na coluna A (ITEM permanece removido), desloca
formulas/validacoes/estilos/referencias e amplia o CHECK_PC_FINANCEIRO
com a regra de duplicidade de NUMERO_PC (TRIM+UPPER; vazio nao avalia).
A grade do financeiro foi estendida ate a linha 73 (72 competencias).

Este modulo NAO reconstroi o XLS celula a celula: carrega o template oficial
e apenas limpa os dados demonstrativos das celulas de entrada, preservando
todas as formulas, validacoes, estilos, merges e intervalos nomeados.
"""
from __future__ import annotations

import hashlib
import posixpath
import re
import zipfile
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from typing import Any
from xml.etree import ElementTree

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from dateutil.relativedelta import relativedelta

from _capacidade_pcs import CAPACIDADE_PCS, ULTIMA_LINHA_PCS
from _reajuste_utils import (
    FUSO_BRASILIA,
    percentual_contexto_oficial,
    percentual_oficial_do_payload,
)
from _layout_aditivos import (
    CABECALHOS_ADITIVOS_12_1,
    COLUNAS_ADITIVOS_12_1,
    colunas_aditivos,
    indice_coluna,
)
from _versao import CL8US_VERSION, COLETA_VERSION

ROOT = Path(__file__).resolve().parent
TEMPLATE_COLETA_OFICIAL = ROOT / "templates" / "COLETA_REAJUSTE_OFICIAL.xlsx"
# Nome de referencia interno do template (nao renomear o arquivo fisico).
NOME_ARQUIVO_COLETA_OFICIAL = "COLETA_REAJUSTE_OFICIAL.xlsx"
# Nome user-facing entregue nos botoes de download da interface (§15).
NOME_DOWNLOAD_COLETA = "Coleta_Reajuste.xlsx"

# Marcadores publicos do XLS gerado. As coordenadas foram escolhidas apos
# confirmar que CONTROLE!A24:B25 nao possui conteudo, formulas, validacoes,
# nomes definidos, merges, tabelas ou desenhos no template oficial.
# Coleta 12.2: marcadores em A16:B17 (antes A24:B25), sob o RESUMO DO REAJUSTE.
# A leitura (_compatibilidade_coleta._marcador_publico) procura o rotulo na
# coluna A, entao arquivos anteriores com o marcador em A24 seguem validos.
_MARCADORES_VERSAO_COLETA = {
    "A16": "Modelo de Coleta",
    "B16": COLETA_VERSION,
    "A17": "Gerado pelo Cl8us",
    "B17": CL8US_VERSION,
}


def registrar_versoes_coleta(wb) -> None:
    """Registra versoes visiveis no XLS sem sobrescrever conteudo existente."""
    if "CONTROLE" not in wb.sheetnames:
        raise ValueError("Template oficial invalido; aba CONTROLE ausente.")

    ws = wb["CONTROLE"]
    conflitos = [
        coordenada
        for coordenada, esperado in _MARCADORES_VERSAO_COLETA.items()
        if ws[coordenada].value not in (None, esperado)
    ]
    if conflitos:
        raise ValueError(
            "Area reservada aos marcadores de versao nao esta livre: "
            + ", ".join(conflitos)
        )

    from openpyxl.styles import Font

    fonte_rotulo = Font(name="Calibri", size=9, italic=True, color="FF666666")
    fonte_valor = Font(name="Calibri", size=9, color="FF666666")
    for coordenada, valor in _MARCADORES_VERSAO_COLETA.items():
        celula = ws[coordenada]
        celula.value = valor
        celula.font = fonte_rotulo if coordenada.startswith("A") else fonte_valor


def nome_download_coleta(dados_admissibilidade=None):
    """Nome user-facing com ciclos, indice e data corrente em Brasilia.

    Preserva os ciclos e o indice canonico da analise e acrescenta a data ao
    final: Coleta_Reajuste_C1_C2_IPCA_DD-MM-AAAA.xlsx. Sem ciclos recuperaveis,
    retorna Coleta_Reajuste_DD-MM-AAAA.xlsx. Esta funcao altera apenas o
    `file_name`: os bytes e o processamento do XLSX nao dependem dela.
    """
    from _reajuste_utils import ciclos_da_analise

    data_brasilia = datetime.now(FUSO_BRASILIA).strftime("%d-%m-%Y")
    base, _, extensao = NOME_DOWNLOAD_COLETA.rpartition(".")
    try:
        ciclos = ciclos_da_analise(dados_admissibilidade)
    except Exception:
        ciclos = ()
    if not ciclos:
        return f"{base}_{data_brasilia}.{extensao}"

    partes = [base, "_".join(f"C{numero}" for numero in ciclos)]
    indice = str((dados_admissibilidade or {}).get("indice") or "").strip().upper()
    indice_sem_hifen = indice.replace("-", "")
    if indice.startswith("IST"):
        partes.append("IST")
    elif indice.startswith("ICTI"):
        partes.append("ICTI")
    elif indice.startswith("IPCA"):
        partes.append("IPCA")
    elif indice_sem_hifen.startswith("IGPM"):
        partes.append("IGPM")
    elif indice.startswith("INPC"):
        partes.append("INPC")
    partes.append(data_brasilia)
    return f"{'_'.join(partes)}.{extensao}"

# Ordem oficial das abas do novo modelo. CICLO_EM_EXECUCAO e acrescentada em
# runtime (sem versionar outro binario XLSX) e as demais continuam tendo o
# template oficial como fonte de verdade.
# comparativo_VTA (aba de referencia adicionada via Excel COM) fica na 1a
# posicao fisica que o Excel produz ao inseri-la; nao aparece na web e a aba
# ativa original e preservada.
ABAS_COLETA_OFICIAL = [
    "comparativo_VTA",
    "CONTROLE",
    "parametros",
    "financeiro",
    "itens_Remanesc",
    "itens_Consumidos",
    "itens_PC",
    "aditivos",
    "posicao_referencia",
    "CICLO_EM_EXECUCAO",
    "posicao_contratual",
    "itens_RC",
    "historico_VU",
    "cobertura_temporal",
    "MEMORIA_RESULTADOS",
    # Coleta 11.2: camada tecnica (a antiga RESULTADOS, renomeada) + pagina
    # executiva RESULTADOS, sempre a ultima aba.
    "RESULTADOS_DETALHE",
    "RESULTADOS",
]

# A guia é criada apenas na geração; os modelos antigos continuam válidos.
ABAS_COLETA_GERADA = [*ABAS_COLETA_OFICIAL, "GRAFICOS"]

ABA_POSICAO_CONTRATUAL = "posicao_contratual"

# Colunas oficiais de itens_PC (linha 1, A:L) — NUMERO_PC obrigatorio na
# coluna A como identificador documental e chave de duplicidade. ITEM nao
# existe no modelo oficial (decisao aprovada; nao restaurar).
COLUNAS_ITENS_PC_OFICIAL = [
    "NUMERO_PC",
    "DATA_PC",
    "CICLO_PC",
    "VALOR_PC",
    "FATOR_ACUMULADO",
    "VALOR_ATUALIZADO",
    "PC_PAGO_A_CONTRATADA",
    "RETROATIVO_RECONHECIDO_A_PAGAR",
    "VALOR_ATUALIZADO_EM_ANALISE",
    "DELTA_POTENCIAL",
    "CHECK_PC_FINANCEIRO",
    "EFEITO_FINANCEIRO_PC",
]

# Cabecalhos essenciais da aba posicao_contratual (linha 1, A:X)
COLUNAS_POSICAO_CONTRATUAL = (
    ["ITEM", "VU_ORIGINAL", "QTD_BASE_ORIGINAL"]
    + [
        rotulo
        for n in range(5)
        for rotulo in (
            f"DELTA_C{n}",
            f"QTD_CONTRATADA_C{n}",
            f"QTD_REM_BASE_C{n}",
            f"QTD_REM_AJUSTADA_C{n}",
        )
    ]
    + ["CHECK_POSICAO_CONTRATUAL"]
)

# Celulas de entrada com dados demonstrativos no template — limpar na geracao.
# Somente celulas de VALOR sao limpas; formulas nunca sao tocadas.
_RESIDUOS_POR_ABA: dict[str, list[str]] = {
    # B2=ciclo vigente demo, B3=data de corte demo, B7=indice, B8=data-base
    "CONTROLE": ["B2", "B3", "B7", "B8"],
}
# parametros: linhas 2-6, colunas de entrada (B=CICLO e F=formula preservados)
_RESIDUOS_POR_ABA["parametros"] = [
    f"{col}{lin}" for lin in range(2, 7) for col in ("A", "C", "D", "E", "G", "H")
]
# Etapa 4: bloco MEMORIA DE CALCULO (J2:R80) — somente valores; os cabecalhos
# J1:R1 pertencem ao template e nao sao residuos.
_RESIDUOS_POR_ABA["parametros"] += [
    f"{col}{lin}" for lin in range(2, 81)
    for col in ("J", "K", "L", "M", "N", "O", "P", "Q", "R")
]
# financeiro: competencia (A), valor pago (C) e efeito (G) — linhas 2-73
# (grade estendida para 72 competencias mensais)
_RESIDUOS_POR_ABA["financeiro"] = [
    f"{col}{lin}" for lin in range(2, 74) for col in ("A", "C", "G")
]
# itens_Remanesc: entradas do fiscal (item, base, VU, remanescentes por ciclo)
_RESIDUOS_POR_ABA["itens_Remanesc"] = [
    f"{col}{lin}" for lin in range(2, 201)
    for col in ("A", "B", "C", "E", "G", "I", "K")
]
# aditivos: eventos demonstrativos (F soh quando valor manual sobrepoe formula)
# Coleta 12.1: entradas em A, B, D, E, G (base do VU), H e M (considerado).
_RESIDUOS_POR_ABA["aditivos"] = [
    f"{col}{lin}" for lin in range(2, 201)
    for col in ("A", "B", "D", "E", "F", "G", "H", "M")
]
# Etapa 26F: a unica interface manual fica na camada tecnica de RESULTADOS
# (RESULTADOS_DETALHE na Coleta 11.2+; RESULTADOS antes — `_limpar_residuos`
# resolve a aba real por `aba_resultados_tecnica`).
_RESIDUOS_POR_ABA["RESULTADOS"] = [
    f"{col}{lin}" for lin in range(43, 51) for col in ("C", "D", "E", "F", "G")
]


def assinatura_template_coleta(caminho: str | Path | None = None) -> str:
    """SHA-256 dos bytes do template oficial — assinatura robusta de cache.

    Muda sempre que o conteudo binario do XLS muda, mesmo com nome, versao
    da aplicacao, tamanho e timestamp identicos. Template ausente/ilegivel
    retorna "" (o consumidor decide como tratar; obter_coleta_oficial_bytes
    ja falha explicitamente nesse caso).
    """
    alvo = Path(caminho) if caminho is not None else TEMPLATE_COLETA_OFICIAL
    try:
        return hashlib.sha256(alvo.read_bytes()).hexdigest()
    except OSError:
        return ""


def assinatura_codigo_coleta() -> str:
    """SHA-256 do codigo-fonte deste modulo — segunda chave de cache do
    download, ao lado de ``assinatura_template_coleta``.

    ``assinatura_template_coleta`` so muda quando o XLS binario muda; uma
    correcao de logica de geracao (este arquivo) nao altera o template e,
    sem esta segunda chave, o cache do processo em producao (st.cache_data)
    pode continuar servindo bytes gerados por uma versao antiga do codigo
    mesmo apos o deploy da correcao, ate um reboot manual do app. Incluir
    esta assinatura na chave garante que qualquer alteracao deste arquivo
    invalide o cache no proximo deploy, sem depender de reboot.
    """
    try:
        return hashlib.sha256(Path(__file__).read_bytes()).hexdigest()
    except OSError:
        return ""


def eh_layout_coleta_oficial(wb) -> bool:
    """True quando o workbook segue o novo modelo (aba posicao_contratual)."""
    return ABA_POSICAO_CONTRATUAL in wb.sheetnames


def _limpar_residuos(wb) -> None:
    from _resultados_abas import aba_resultados_tecnica

    for aba, celulas in _RESIDUOS_POR_ABA.items():
        if aba == "RESULTADOS":
            # None em 11.2+ sem detalhe: nunca limpar a pagina executiva.
            aba = aba_resultados_tecnica(wb)
        if aba is None or aba not in wb.sheetnames:
            continue
        ws = wb[aba]
        for coord in celulas:
            cell = ws[coord]
            if isinstance(cell.value, str) and cell.value.startswith("="):
                continue  # formula do template: nunca limpar
            if cell.value is not None:
                cell.value = None


def _garantir_dropdown_metodo(wb) -> None:
    """CONTROLE!B1 sempre oferece os rotulos canonicos do metodo.

    Fonte unica: _metodo_apuracao.OPCOES_DROPDOWN. O template binario
    homologado permanece intacto; a lista da validacao de dados e
    reescrita em runtime, de modo que NOVAS Coletas ofereçam
    "Financeiro (Mensalidade)" sem exibir o rotulo legado
    "Principal (Financeiro)" — que segue aceito na LEITURA como alias.
    """
    from _metodo_apuracao import OPCOES_DROPDOWN

    if "CONTROLE" not in wb.sheetnames:
        return
    ws = wb["CONTROLE"]
    lista = '"' + ",".join(OPCOES_DROPDOWN) + '"'
    for dv in ws.data_validations.dataValidation:
        if dv.type == "list" and str(dv.sqref) == "B1":
            dv.formula1 = lista


def _garantir_dropdown_ajuste_tipo(wb) -> None:
    """itens_Consumidos!Z2:Z6 sempre oferece "Valor pago" e "Glosa".

    CONSUMO-GLOSA-DV-1. O template guarda essa lista dentro de um
    `mc:AlternateContent`/`x12ac:list` (o Excel serializa assim ao criar a
    validacao). O openpyxl nao entende essa extensao e descarta a lista JA NA
    LEITURA — `load_workbook` devolve a validacao com `formula1 = None` —,
    entao a Coleta gerada saia com o dropdown vazio. As demais 10 listas do
    workbook usam `formula1` simples e atravessam a cadeia intactas; por isso
    a correcao e so aqui, e nao uma migracao geral de validacoes.

    Reescrever `formula1` em runtime mantem o template binario homologado
    intacto e nao toca em formula, layout, estilo nem protecao — e apenas a
    ajuda de entrada. Mesmo padrao ja usado por `_garantir_dropdown_metodo`.

    A lista vem de `_leitor_masterfile_v10.OPCOES_AJUSTE_TIPO`, a mesma fonte
    que o leitor usa para aceitar o valor digitado: o que o dropdown oferece
    nao pode divergir do que o motor reconhece.
    """
    from _leitor_masterfile_v10 import OPCOES_AJUSTE_TIPO

    if "itens_Consumidos" not in wb.sheetnames:
        return
    ws = wb["itens_Consumidos"]
    lista = '"' + ",".join(OPCOES_AJUSTE_TIPO) + '"'
    for dv in ws.data_validations.dataValidation:
        if dv.type == "list" and str(dv.sqref) == "Z2:Z6":
            dv.formula1 = lista
            return

    # Sem a validacao no template (layout inesperado), cria uma equivalente em
    # vez de entregar a Coleta sem dropdown.
    from openpyxl.worksheet.datavalidation import DataValidation

    dv = DataValidation(
        type="list", formula1=lista, allow_blank=True, showDropDown=False
    )
    ws.add_data_validation(dv)
    dv.add("Z2:Z6")


def _garantir_formulas_cronologia_execucao(wb) -> None:
    """CICLO por cronologia fixa da execucao — ETAPA 31.

    Reescreve em runtime as formulas de enquadramento de CICLO do template
    (financeiro!B, itens_PC!C, aditivos!C): o ciclo de um fato/competencia da
    EXECUCAO e o bloco fixo de 12 meses contado do inicio cronologico de C0
    (parametros!C2), com 60 competencias no total (C0..C4). A janela de
    reajuste parametros!C:D deixa de enquadrar a execucao — ela pode conter
    intervalo intencional quando o reajuste seguinte foi retardado, e nenhum
    fato valido pode cair "Fora dos ciclos" por causa desse intervalo.
    O template binario homologado permanece intacto (mesma estrategia do
    dropdown do metodo).
    """
    ref = "parametros!$C$2"

    def _meses(celula: str) -> str:
        return (
            f"(YEAR({celula})-YEAR({ref}))*12+MONTH({celula})-MONTH({ref})"
        )

    def _bloco(celula: str, minusculo: bool) -> str:
        # Competência é o mês: a primeira é a do início do contrato, em qualquer
        # dia. Fato com data exata (PC, aditivo) segue comparado à data real.
        inicio = f"DATE(YEAR({ref}),MONTH({ref}),1)" if minusculo else ref
        prefixo = '"c"' if minusculo else '"C"'
        return (
            f'IF(NOT(ISNUMBER({ref})),"Fora dos ciclos",'
            f'IF(OR({celula}<{inicio},{_meses(celula)}>59),"Fora dos ciclos",'
            f'{prefixo}&INT(({_meses(celula)})/12)))'
        )

    def _reescrever(nome_aba: str, coluna: int, montar) -> None:
        if nome_aba not in wb.sheetnames:
            return
        ws = wb[nome_aba]
        for r in range(2, ws.max_row + 1):
            atual = ws.cell(r, coluna).value
            if (
                isinstance(atual, str)
                and atual.startswith("=")
                and "parametros!$C$" in atual
            ):
                ws.cell(r, coluna).value = montar(r)

    _reescrever(
        "financeiro", 2,
        lambda r: f'=IF($A{r}="","",{_bloco(f"$A{r}", True)})',
    )
    _reescrever(
        "itens_PC", 3,
        lambda r: (
            f'=IF(B{r}="","",IF(NOT(ISNUMBER(B{r})),"DATA_PC invalida",'
            f'{_bloco(f"B{r}", False)}))'
        ),
    )
    _reescrever(
        "aditivos", 3,
        lambda r: (
            f'=IF(B{r}="","",IFERROR({_bloco(f"B{r}", False)},'
            f'"Fora dos ciclos"))'
        ),
    )


def _garantir_fator_historico_desacoplado(wb) -> None:
    """Desacopla o fator DESTA analise do fator HISTORICO integral (31.1).

    CONTROLE!B11 passou a ser o fator apurado NESTA analise (1 + B10); o
    template, porem, tem tres consumidores criados quando B11 significava o
    fator HISTORICO integral. A fonte canonica visivel do historico passa a
    ser RESULTADOS!H5 (o titulo de G5 ja e "Fator histórico integral"):

      * RESULTADOS!H5 recebe a logica historica fail-closed que vivia em
        CONTROLE!B11 antes da Etapa 31 (C0=1; Cn somente com parametros!E
        completo de C1..Cn -> parametros!F do ciclo vigente; senao vazio —
        historico faltante JAMAIS e inventado);
      * RESULTADOS!H8 valida a existencia de $H$5 (nao mais de B11);
      * comparativo_VTA!B208 multiplica pelo RESULTADOS!$H$5;
      * RESULTADOS!C12 (texto auditavel) passa a citar RESULTADOS!H5.

    O template binario homologado permanece intacto (mesma estrategia do
    dropdown e da cronologia da execucao).
    """
    formula_historica = (
        '=IFERROR(IF(UPPER(CONTROLE!$B$2)="C0",1,'
        'IF(UPPER(CONTROLE!$B$2)="C1",'
        'IF(COUNT(parametros!$E$3:$E$3)=1,parametros!$F$3,""),'
        'IF(UPPER(CONTROLE!$B$2)="C2",'
        'IF(COUNT(parametros!$E$3:$E$4)=2,parametros!$F$4,""),'
        'IF(UPPER(CONTROLE!$B$2)="C3",'
        'IF(COUNT(parametros!$E$3:$E$5)=3,parametros!$F$5,""),'
        'IF(UPPER(CONTROLE!$B$2)="C4",'
        'IF(COUNT(parametros!$E$3:$E$6)=4,parametros!$F$6,""),""))))),"")'
    )
    from _resultados_abas import aba_resultados_tecnica

    aba_tecnica = aba_resultados_tecnica(wb)
    if aba_tecnica is not None:
        res = wb[aba_tecnica]
        atual_h5 = str(res["H5"].value or "")
        if "CONTROLE!$B$11" in atual_h5:
            res["H5"].value = formula_historica
        atual_h8 = str(res["H8"].value or "")
        if "CONTROLE!$B$11" in atual_h8:
            res["H8"].value = atual_h8.replace("CONTROLE!$B$11", "$H$5")
        atual_c12 = str(res["C12"].value or "")
        if "CONTROLE!B11" in atual_c12:
            res["C12"].value = atual_c12.replace(
                "CONTROLE!B11", f"{aba_tecnica}!H5"
            )
    if "comparativo_VTA" in wb.sheetnames and aba_tecnica is not None:
        cv = wb["comparativo_VTA"]
        atual_b208 = str(cv["B208"].value or "")
        if "CONTROLE!$B$11" in atual_b208:
            cv["B208"].value = atual_b208.replace(
                "CONTROLE!$B$11", f"{aba_tecnica}!$H$5"
            )


def _garantir_completude_abertura_temporal(wb) -> None:
    """Completude da abertura pela DATA de nascimento do item — ETAPA 44.

    `MEMORIA_RESULTADOS!W41:W45` responde "a abertura de Cn esta completa?" e
    so pode exigir remanescente dos itens que JA INTEGRAVAM o contrato naquela
    data. O criterio de aplicabilidade era `posicao_contratual!Y`
    (CICLO_NASCIMENTO), derivado da QUANTIDADE: um item incluido no MEIO de Cn
    recebe Y=n e passa a ser exigido na abertura de Cn — fotografia em que ele
    ainda nao existia. O vazio de um item inexistente virava "abertura
    incompleta" e podia empurrar o VTA para um ciclo anterior.

    A troca e apenas do criterio de APLICABILIDADE, para a coluna canonica
    temporal `posicao_contratual!AL` (CICLO_NASCIMENTO_DATA, derivada da DATA
    DE EFEITO do aditivo) — a mesma ja usada por `W57`, por `itens_RC!AB`
    ("NAO APLICAVEL") e pela formatacao condicional de itens_Remanesc. Item
    comprovadamente criado depois da abertura deixa de ser exigido nela: o
    motor o trata como zero estrutural, sem escrever 0,00 em celula alguma.

    Nenhuma QUANTIDADE muda: `G/K/O/S/W`, `T21/T22/T23/T25` e `B26` (VTA_FINAL)
    permanecem com a formula e o valor originais. O template binario
    homologado permanece intacto (mesma estrategia do dropdown do metodo, da
    cronologia da execucao e do fator historico).
    """
    if "MEMORIA_RESULTADOS" not in wb.sheetnames:
        return
    if ABA_POSICAO_CONTRATUAL not in wb.sheetnames:
        return
    pc = wb[ABA_POSICAO_CONTRATUAL]
    # Fail-closed: linhagem sem a coluna temporal permanece exatamente como
    # esta (trocar Y por uma coluna inexistente zeraria a exigencia).
    if str(pc["AL1"].value or "").strip() != "CICLO_NASCIMENTO_DATA":
        return

    mem = wb["MEMORIA_RESULTADOS"]
    criterio_antigo = "posicao_contratual!$Y$2:$Y$201"
    criterio_novo = "posicao_contratual!$AL$2:$AL$201"
    for celula in ("W41", "W42", "W43", "W44", "W45"):
        atual = mem[celula].value
        if isinstance(atual, str) and criterio_antigo in atual:
            mem[celula].value = atual.replace(criterio_antigo, criterio_novo)


# Orientacao de novo item por aditivo — ETAPA 44. Reaproveita os DOIS espacos
# de orientacao que ja tratam de novo item na aba aditivos (cabecalho A1 e
# mensagem de validacao da coluna M): nenhuma secao, linha, caixa ou aba nova.
_ORIENTACAO_ADITIVOS_A1_ANTIGA = (
    "ITEM\n(NOVO ITEM: cadastrar em itens_Remanesc como N001, N002...; "
    "QTD_BASE_ORIGINAL fica 0 automaticamente; informar o VU_ORIGINAL)"
)
_ORIENTACAO_ADITIVOS_A1_NOVA = (
    "ITEM\n(NOVO ITEM: cadastrar em itens_Remanesc PRIMEIRO - N001, N002...; "
    "QTD_BASE_ORIGINAL fica 0 automaticamente; informar o VU_ORIGINAL. "
    "Depois, a data e a quantidade aqui.)"
)
_MSG_NOVO_ITEM_ANTIGA = (
    "NOVO ITEM NAO CADASTRADO - CADASTRAR EM itens_Remanesc; "
    "QTD_BASE_ORIGINAL sera 0 automaticamente; informar VU_ORIGINAL."
)
_MSG_NOVO_ITEM_NOVA = (
    "NOVO ITEM NAO CADASTRADO - CADASTRAR EM itens_Remanesc: ITEM + "
    "VU_ORIGINAL (QTD_BASE_ORIGINAL sera 0 automaticamente); "
    "depois a data e a quantidade aqui."
)


# T27 conta os itens que DEVERIAM ter base fisica de C0 e nao a tem. A forma
# abaixo e a homologada ate a Etapa 44 e serve de guarda: so ela e reescrita.
_T27_ANTIGA = (
    '=SUMPRODUCT((posicao_contratual!$A$2:$A$201<>"")'
    "*(1-ISNUMBER(posicao_contratual!$G$2:$G$201)"
    "*ISNUMBER(posicao_contratual!$K$2:$K$201)"
    "*(ISNUMBER(historico_VU!$C$2:$C$201)"
    '+(posicao_contratual!$Y$2:$Y$201<>"")'
    "*(posicao_contratual!$Y$2:$Y$201>0))))"
)
# Aplicabilidade temporal como FATOR (nunca como parcela somada): cada fator
# vale 0 ou 1, de modo que nenhuma linha pode contribuir com valor negativo.
_T27_NOVA = (
    '=SUMPRODUCT((posicao_contratual!$A$2:$A$201<>"")'
    "*(1-ISNUMBER(posicao_contratual!$AL$2:$AL$201)"
    "*(posicao_contratual!$AL$2:$AL$201>0))"
    "*(1-ISNUMBER(posicao_contratual!$G$2:$G$201)"
    "*ISNUMBER(posicao_contratual!$K$2:$K$201)"
    "*ISNUMBER(historico_VU!$C$2:$C$201)))"
)


def _garantir_base_fisica_c0_temporal(wb) -> None:
    """T27 so cobra base fisica de C0 de quem existia em C0 — ETAPA 44.1.

    `MEMORIA_RESULTADOS!T27` conta os itens que DEVERIAM ter base fisica de C0
    (G, K e VU_C0) e nao a tem; `T25` vira "CALCULO MANUAL REQUERIDO" quando
    `T27>0` sem PC de C0. A forma anterior trazia uma dispensa para novo item
    SOMADA dentro do produto:

        1 - ISNUMBER(G)*ISNUMBER(K)*(ISNUMBER(VU_C0) + (Y<>"")*(Y>0))

    Essa dispensa era inalcancavel: `G` e `IF($Y2>0,"",ROUND(E2,2))`, ou seja,
    fica vazia exatamente quando `Y>0`. O item nascido depois de C0 era
    reprovado por `ISNUMBER(G)=FALSO` antes de a dispensa ser avaliada e
    acusava falta de base fisica de uma fotografia em que nem existia.

    Trocar apenas `Y` por `AL` nao resolveria e ainda corromperia a contagem:
    com `AL>0` podendo coexistir com `ISNUMBER(G)` verdadeiro (item nascido no
    MEIO de C0), a soma `(ISNUMBER(VU_C0) + dispensa)` chega a 2 dentro do
    produto e a linha contribui com -1, mascarando pendencia legitima de outro
    item.

    A aplicabilidade temporal passa a ser um FATOR proprio, derivado da data
    real de inclusao (`posicao_contratual!AL`, CICLO_NASCIMENTO_DATA):

        (A<>"")
        * (1 - ISNUMBER(AL)*(AL>0))
        * (1 - ISNUMBER(G)*ISNUMBER(K)*ISNUMBER(VU_C0))

    Cada fator vale 0 ou 1 — nenhuma linha pode contribuir com valor negativo.
    `ISNUMBER(AL)` (e nao `AL<>""`) porque `"">0` e VERDADEIRO no Excel: o teste
    de tipo e a forma segura, e ja e a usada por `W57` e pela formatacao
    condicional de itens_Remanesc. Item sem nascimento derivavel (`AL` vazio)
    continua integralmente validado — fail-closed preservado.

    Nada mais muda: `X2`, `G/K/O/S/W`, `W41:W45`, `T21/T22/T23` e a formula de
    `B26` permanecem intactos; `T25` e `B26` mudam apenas pelo efeito natural
    de `T27`. O template binario homologado permanece intacto.
    """
    if "MEMORIA_RESULTADOS" not in wb.sheetnames:
        return
    if ABA_POSICAO_CONTRATUAL not in wb.sheetnames:
        return
    if "historico_VU" not in wb.sheetnames:
        return
    pc = wb[ABA_POSICAO_CONTRATUAL]
    if str(pc["AL1"].value or "").strip() != "CICLO_NASCIMENTO_DATA":
        return
    mem = wb["MEMORIA_RESULTADOS"]
    # Estrutura nao reconhecida (outra linhagem de template, ou ja reescrita):
    # nao inventar formula.
    if str(mem["T27"].value or "") != _T27_ANTIGA:
        return
    mem["T27"].value = _T27_NOVA


_CINZA_NAO_APLICAVEL = "FFD9D9D9"
# QTD_REM_BASE_Cn (entrada manual) -> indice do ciclo cuja abertura ela retrata.
_COLS_QTD_ABERTURA_MANUAL = (("E", 1), ("G", 2), ("I", 3), ("K", 4))


def _garantir_cinza_nao_aplicavel_visivel(wb) -> None:
    """Faz o cinza "NAO APLICAVEL" realmente pintar no Excel — ETAPA 44.

    A regra ja existia e ja era a primeira (com stopIfTrue) de cada coluna
    QTD_REM_BASE_Cn, comparando o espelho local `BI` (CICLO_NASCIMENTO_DATA)
    com o indice do ciclo. O que faltava era a RENDERIZACAO: o preenchimento
    do formato diferencial (dxf) fora gravado como
    `<patternFill patternType="solid"><fgColor rgb="FFD9D9D9"/></patternFill>`.

    Num dxf o Excel le a cor de fundo em `bgColor` — `fgColor` sozinho, com
    patternType solid, resolve para "sem preenchimento". Por isso a celula de
    um item ainda inexistente continuava com o fundo comum de entrada, sem
    nenhum sinal de NAO APLICAVEL. Os dxf que o proprio Excel escreveu neste
    mesmo arquivo usam a forma canonica `<patternFill><bgColor .../>`.

    A correcao acrescenta `bgColor` ao dxf da regra de NAO APLICAVEL,
    preservando `fgColor` (a leitura por openpyxl continua identica). Nada
    mais muda: formula, ordem, prioridade e stopIfTrue das quatro regras
    permanecem, e as outras tres regras nao sao tocadas. Nenhum texto entra na
    celula numerica e nenhum 0,00 e escrito — a celula segue VAZIA, so
    visualmente marcada como nao aplicavel.
    """
    from openpyxl.styles import PatternFill

    if "itens_Remanesc" not in wb.sheetnames:
        return
    ws = wb["itens_Remanesc"]
    for coluna, idx in _COLS_QTD_ABERTURA_MANUAL:
        faixa = f"{coluna}2:{coluna}201"
        marca = f"$BI2>{idx}"
        for formatacao in ws.conditional_formatting:
            if str(formatacao.sqref) != faixa:
                continue
            for regra in formatacao.rules:
                formula = str(regra.formula[0]) if regra.formula else ""
                if marca not in formula or "ISNUMBER($BI2)" not in formula:
                    continue  # so a regra de NAO APLICAVEL e reescrita
                if regra.dxf is None or regra.dxf.fill is None:
                    continue
                regra.dxf.fill = PatternFill(
                    patternType="solid",
                    fgColor=_CINZA_NAO_APLICAVEL,
                    bgColor=_CINZA_NAO_APLICAVEL,
                )


def _garantir_orientacao_novo_item_por_aditivo(wb) -> None:
    """Diz ao fiscal ONDE COMECAR o cadastro de item novo — ETAPA 44.

    O aditivo e o gatilho: quem inclui um item novo abre a aba `aditivos`. A
    orientacao passa a explicitar a ORDEM (itens_Remanesc primeiro: ITEM +
    VU_ORIGINAL; aditivos depois: data e quantidade), reescrevendo em runtime
    os textos que JA EXISTEM — o cabecalho `A1` e a mensagem da coluna CHECK
    (`M` ate a 12.0, `O` na 12.1). Sem nova secao, sem linha nova, sem caixa e
    sem aba nova; o template binario homologado permanece intacto.
    """
    if "aditivos" not in wb.sheetnames:
        return
    ws = wb["aditivos"]
    if str(ws["A1"].value or "") == _ORIENTACAO_ADITIVOS_A1_ANTIGA:
        ws["A1"].value = _ORIENTACAO_ADITIVOS_A1_NOVA
    coluna_check = indice_coluna(colunas_aditivos(ws)["check"])
    for row in range(2, ULTIMA_LINHA_ORIENTACAO_ADITIVOS + 1):
        celula = ws.cell(row=row, column=coluna_check)
        atual = celula.value
        if isinstance(atual, str) and _MSG_NOVO_ITEM_ANTIGA in atual:
            celula.value = atual.replace(
                _MSG_NOVO_ITEM_ANTIGA, _MSG_NOVO_ITEM_NOVA
            )


_VERDE_RETROATIVO_RECONHECIDO = "FFC6EFCE"
_AMBAR_RETROATIVO_POTENCIAL = "FFFFEB9C"
_NEUTRO_VALOR_EM_ANALISE = "FFF2F2F2"


def _garantir_apresentacao_retroativos_e_aditivos(wb) -> None:
    """Aplica apenas a apresentacao user-facing das abas entregues.

    Os nomes tecnicos do template permanecem aceitos pela validacao estrutural.
    Na copia entregue, reconhecido e potencial recebem rotulos amigaveis e
    cores opostas. Em ``aditivos``, apenas o rotulo de H e a normalizacao de
    "Nao" sao tocados: K permanece EXATAMENTE como o template oficial a
    define (coluna visivel, celulas de entrada e lista suspensa Sim/Nao).
    """
    from copy import copy as _copy
    from openpyxl.styles import PatternFill

    if "itens_PC" in wb.sheetnames:
        ws = wb["itens_PC"]
        for coord in ("H1", "Q2"):
            ws[coord].value = "RETROATIVO RECONHECIDO"
        for coord in ("J1", "S2"):
            ws[coord].value = "RETROATIVO POTENCIAL"
        ws["Q11"].value = "Retroativo reconhecido"
        ws["R11"].value = "Valor em análise — não pagos (regra vigente)"
        ws["S11"].value = "Retroativo potencial"

        estilos = (
            (("H", 1, 1), _VERDE_RETROATIVO_RECONHECIDO),
            (("I", 1, 1), _NEUTRO_VALOR_EM_ANALISE),
            (("J", 1, 1), _AMBAR_RETROATIVO_POTENCIAL),
            (("Q", 2, 8), _VERDE_RETROATIVO_RECONHECIDO),
            (("R", 2, 8), _NEUTRO_VALOR_EM_ANALISE),
            (("S", 2, 8), _AMBAR_RETROATIVO_POTENCIAL),
            (("Q", 11, 17), _VERDE_RETROATIVO_RECONHECIDO),
            (("R", 11, 17), _NEUTRO_VALOR_EM_ANALISE),
            (("S", 11, 17), _AMBAR_RETROATIVO_POTENCIAL),
        )
        for (coluna, inicio, fim), cor in estilos:
            fill = PatternFill("solid", fgColor=cor)
            for linha in range(inicio, fim + 1):
                ws[f"{coluna}{linha}"].fill = fill
        for coord in (
            "H1", "I1", "J1", "Q2", "R2", "S2", "Q11", "R11", "S11"
        ):
            fonte = _copy(ws[coord].font)
            fonte.color = "FF1F1F1F"
            fonte.bold = True
            ws[coord].font = fonte

    if "aditivos" in wb.sheetnames:
        ws = wb["aditivos"]
        ws["H1"].value = "Aplicar reajuste? (Sim/Nao)"
        for linha in range(2, 201):
            if ws[f"H{linha}"].value == "Não":
                ws[f"H{linha}"].value = "Nao"


# Coleta 11.6 — fonte unica do template (tools/aplicar_coleta_116_...).
# Coleta 12.1 — a aba foi reorganizada em blocos (_layout_aditivos): a base
# economica do VU vai para G, o VU atualizado e exposto em J e as colunas de
# totais/controles deslocam; as formulas abaixo seguem a geometria nova.
_ADT = COLUNAS_ADITIVOS_12_1
_CABECALHO_BASE_ECONOMICA_VU = CABECALHOS_ADITIVOS_12_1[_ADT["base_vu"]]
_CABECALHO_INDICE_BASE_VU = CABECALHOS_ADITIVOS_12_1[_ADT["indice_base"]]
_CICLOS_BASE_ECONOMICA = ("C0", "C1", "C2", "C3", "C4")
_FAIXA_BASE_ECONOMICA_VU = f"{_ADT['base_vu']}2:{_ADT['base_vu']}200"
_LISTA_BASE_ECONOMICA_VU = ",".join(_CICLOS_BASE_ECONOMICA)
_DV_BASE_VU_TITULO = "Base econômica do VU"
_DV_BASE_VU_MENSAGEM = (
    "Informe o último reajuste já incorporado ao VU. "
    "C0 significa nenhum reajuste incorporado."
)
_DV_BASE_VU_ERRO_TITULO = "Base econômica inválida"
_DV_BASE_VU_ERRO = "Escolha C0, C1, C2, C3 ou C4."
_FORMULA_CF_BASE_VU_NAO_APLICAVEL = 'AND($A2<>"",ISERROR(SEARCH("NOVO",$D2)))'
_COR_BASE_VU_NAO_APLICAVEL = "D9D9D9"
_FAIXA_DESTAQUE_NOVOS_ITENS = "A2:AC200"
def formula_destaque_novo_item(linha: int) -> str:
    """Regra de CF (sem "=") que reconhece o item Nxxx na coluna A da linha."""
    a = f"$A{linha}"
    return (
        f'AND(LEN(TRIM({a}))=4,LEFT(TRIM({a}),1)="N",'
        f'ISNUMBER(--MID(TRIM({a}),2,3)),ISERROR(FIND(".",{a})),'
        f'ISERROR(FIND(",",{a})),ISERROR(FIND("-",{a})),'
        f'ISERROR(FIND("+",{a})),ISERROR(SEARCH("E",{a},2)),'
        f'ISERROR(FIND(" ",TRIM({a}))))'
    )


_FORMULA_DESTAQUE_NOVOS_ITENS = formula_destaque_novo_item(2)
_COR_FONTE_NOVOS_ITENS = "006100"
_ALERTA_NOVO_ITEM_MAIS_DE_UMA_INCLUSAO = "ALERTA: NOVO_ITEM_COM_MAIS_DE_UMA_INCLUSAO"


def _expressao_base_economica_item(linha: int) -> str:
    """Índice do fator já incorporado ao VU, herdado pelo item."""
    g = _ADT["base_vu"]
    contagens = [
        (
            f'COUNTIFS($A$2:$A$200,$A{linha},$D$2:$D$200,"*novo*",'
            f'${g}$2:${g}$200,"C{indice}")'
        )
        for indice in range(5)
    ]
    total = "+".join(contagens)
    escolha = '""'
    for indice, contagem in enumerate(contagens):
        escolha = f'IF({contagem}>0,{indice},{escolha})'
    nascimento = (
        f'INDEX(posicao_contratual!$Y$2:$Y$200,'
        f'MATCH($A{linha},posicao_contratual!$A$2:$A$200,0))'
    )
    return f'IF(({total})=1,{escolha},IF(AND(({total})=0,{nascimento}=0),0,""))'


def _formula_indice_base_economica(linha: int) -> str:
    return f'=IFERROR({_expressao_base_economica_item(linha)},"")'


def _formula_fator_base_economica(linha: int) -> str:
    ciclos = '{"C0","C1","C2","C3","C4"}'
    base = f'${_ADT["indice_base"]}{linha}'
    alvo = (
        f'MIN(MATCH($C{linha},{ciclos},0)-1,'
        'COUNT(parametros!$F$2:$F$6)-1)'
    )
    fator_alvo = f'INDEX(parametros!$F$2:$F$6,({alvo})+1)'
    fator_base = f'INDEX(parametros!$F$2:$F$6,({base})+1)'
    return (
        f'=IFERROR(IF(OR($A{linha}="",$C{linha}=""),"",'
        f'IF(OR(({base})="",({base})>({alvo}),'
        f'NOT(ISNUMBER({fator_alvo})),NOT(ISNUMBER({fator_base}))),"",'
        f'{fator_alvo}/{fator_base})),"")'
    )


def _formula_vu_atualizado_aditivo(linha: int) -> str:
    """VALOR UNITARIO ATUALIZADO (Coleta 12.1): exposicao, sem regra nova.

    E literalmente o VU que a formula do valor atualizado da alteracao ja
    usava ate a Coleta 12.0 — ROUND(VU original x fator, 2) quando o reajuste
    se aplica (vazio sem fator valido) e o VU original quando nao se aplica.
    O valor atualizado da alteracao passa a ler esta celula.
    """
    f, h, i = _ADT["vu_original"], _ADT["aplicar"], _ADT["fator"]
    return (
        f'=IF({f}{linha}="","",IF(UPPER({h}{linha})="SIM",'
        f'IF(ISNUMBER({i}{linha}),ROUND({f}{linha}*{i}{linha},2),""),'
        f'{f}{linha}))'
    )


def _formula_valor_aditivo(linha: int) -> str:
    """Valor atualizado da alteracao = ROUND(DELTA x VU atualizado, 2).

    Identico a forma ate a 12.0 (ROUND(DELTA*ROUND(F*I,2),2) com reajuste;
    ROUND(DELTA*F,2) sem reajuste; vazio sem fator valido ou sem VU).
    """
    n, j = _ADT["delta"], _ADT["vu_atualizado"]
    return (
        f'=IF(OR({n}{linha}="",{j}{linha}=""),"",'
        f'ROUND({n}{linha}*{j}{linha},2))'
    )


def _formula_status_aditivo(linha: int) -> str:
    novo = f'ISNUMBER(SEARCH("NOVO",D{linha}))'
    g, n = _ADT["base_vu"], _ADT["delta"]
    return (
        f'=IF(A{linha}="","",IF(COUNTIF(itens_Remanesc!$A$2:$A$200,A{linha})=0,'
        '"NOVO ITEM NAO CADASTRADO - CADASTRAR EM itens_Remanesc: ITEM + '
        'VU_ORIGINAL (QTD_BASE_ORIGINAL sera 0 automaticamente); depois a data '
        'e a quantidade aqui.",'
        f'IF(COUNTIF(itens_Remanesc!$A$2:$A$200,A{linha})>1,"ALERTA: ITEM_DUPLICADO",'
        # Coleta 11.7: um item so nasce uma vez; duas inclusoes tornam a base
        # economica ambigua (indice da base vazio) e o app bloqueia.
        f'IF(AND({novo},COUNTIFS($A$2:$A$200,A{linha},$D$2:$D$200,"*novo*")>1),'
        f'"{_ALERTA_NOVO_ITEM_MAIS_DE_UMA_INCLUSAO}",'
        f'IF(OR(C{linha}="",C{linha}="Fora dos ciclos"),"ALERTA: CICLO_INVALIDO",'
        f'IF(NOT(ISNUMBER(E{linha})),"ALERTA: QTD_INVALIDA",'
        f'IF(AND(LEFT(UPPER(D{linha}),3)<>"ACR",LEFT(UPPER(D{linha}),4)<>"SUPR",'
        f'LEFT(UPPER(D{linha}),4)<>"DECR"),"ALERTA: TIPO_INVALIDO",'
        f'IF(AND({novo},OR(INDEX(posicao_contratual!$C$2:$C$200,'
        f'MATCH(A{linha},posicao_contratual!$A$2:$A$200,0))<>0,F{linha}="",'
        f'COUNTIFS($A$2:$A$200,A{linha},$B$2:$B$200,"<"&B{linha},'
        f'${n}$2:${n}$200,">0")>0)),"ALERTA: NOVO ITEM INVALIDO - use Acrescimo '
        'se o item ja existia; novo item exige QTD_BASE_ORIGINAL 0, VU_ORIGINAL '
        'e ser o 1o acrescimo do item.",'
        f'IF(AND({novo},OR({g}{linha}="",ISERROR(MATCH({g}{linha},'
        '{"C0","C1","C2","C3","C4"},0)))),"ALERTA: BASE_VU_OBRIGATORIA",'
        f'IF(AND(NOT({novo}),{g}{linha}<>""),"ALERTA: BASE_VU_NAO_APLICAVEL",'
        f'IF(AND(UPPER(H{linha})="SIM",NOT(ISNUMBER(I{linha}))),'
        '"ALERTA: BASE_VU_INVALIDA_OU_POSTERIOR_AO_FATOR_ALVO","OK")'
        '))))))))))'
    )


_FORMULAS_BASE_ECONOMICA_VU = (
    (_ADT["fator"], _formula_fator_base_economica),
    (_ADT["vu_atualizado"], _formula_vu_atualizado_aditivo),
    (_ADT["valor_atualizado"], _formula_valor_aditivo),
    (_ADT["check"], _formula_status_aditivo),
    (_ADT["indice_base"], _formula_indice_base_economica),
)


def _aditivos_base_economica_canonica(ws) -> bool:
    """O template ja carrega a base economica do VU na geometria da 12.1?"""
    base = f"{_ADT['base_vu']}1"
    from _orientacoes_fiscal_1236 import TITULO_ADITIVOS_G  # título 12.17 da mesma coluna
    return ws[base].value in (_CABECALHO_BASE_ECONOMICA_VU, TITULO_ADITIVOS_G) and all(
        ws[f"{coluna}{linha}"].value == funcao(linha)
        for coluna, funcao in _FORMULAS_BASE_ECONOMICA_VU
        for linha in range(2, 201)
    )


def _garantir_base_economica_vu_aditivos(wb) -> None:
    """Exige a base econômica do VU na forma canônica da Coleta 12.1.

    O template oficial ja traz a estrutura (PR3B-1: o template atravessa a
    geracao sem conserto). A antiga migracao em runtime (acrescentar N/O a um
    template anterior a 11.6) nao cabe na geometria reorganizada da 12.1:
    template fora da forma canonica falha explicitamente, nunca e remendado.
    """
    if "aditivos" not in wb.sheetnames:
        return
    if not _aditivos_base_economica_canonica(wb["aditivos"]):
        raise ValueError(
            "aditivos fora da forma canonica da Coleta 12.1 (base economica do "
            "VU em G, VU atualizado em J): template invalido"
        )


# Coleta 11.7 — historico_VU!D:G (VU_C1..VU_C4) parte da base economica do VU
# (aditivos!O), e nao mais do nascimento fisico (posicao_contratual!Y). Fonte
# unica do template (tools/aplicar_coleta_117_...) e da migracao runtime.
_COLUNAS_HISTORICO_VU = (("D", 1), ("E", 2), ("F", 3), ("G", 4))
_LINHAS_HISTORICO_VU = range(2, 201)


def _formula_historico_vu_nascimento(linha: int, indice: int) -> str:
    """Forma ate a Coleta 11.6: o nascimento fisico era a base economica."""
    y = f"posicao_contratual!$Y{linha}"
    vu = f"itens_Remanesc!C{linha}"
    fator_base = f"INDEX($L$2:$L$6,{y}+1)"
    return (
        f'=IF(OR($A{linha}="",{y}=""),"",IF({y}>{indice},"",'
        f'IF({y}={indice},IF(ISNUMBER({vu}),{vu},""),'
        f'IF(OR(NOT(ISNUMBER({vu})),NOT(ISNUMBER($L${indice + 2})),'
        f'NOT(ISNUMBER({fator_base}))),"",'
        f'ROUND({vu}*$L${indice + 2}/{fator_base},2)))))'
    )


def _expressao_base_economica_historico(linha: int) -> str:
    """Indice do ultimo reajuste ja incorporado ao VU do item da linha.

    Indice da base (aditivos!P na 12.1; O ate a 12.0) do item quando
    numerico, nunca posterior ao nascimento; sem base economica (item
    original, ou Nxxx sem base informada) vale o nascimento — o comportamento
    anterior.
    """
    y = f"posicao_contratual!$Y{linha}"
    p = _ADT["indice_base"]
    base = f"INDEX(aditivos!${p}$2:${p}$200,MATCH($A{linha},aditivos!$A$2:$A$200,0))"
    return f"IFERROR(IF(ISNUMBER({base}),MIN({base},{y}),{y}),{y})"


def _expressao_inclusao_ambigua_historico(linha: int) -> str:
    """Nxxx criado por mais de uma linha "novo item": base economica ambigua.

    So para item nascido depois de C0 (Y>0); o item original tem base C0 de
    qualquer forma e nao depende de aditivos!N. Base vazia por outro motivo
    segue caindo no nascimento.
    """
    y = f"posicao_contratual!$Y{linha}"
    return (
        f'AND({y}>0,COUNTIFS(aditivos!$A$2:$A$200,$A{linha},'
        f'aditivos!$D$2:$D$200,"*novo*")>1)'
    )


def _formula_historico_vu_base_economica(linha: int, indice: int) -> str:
    """VU do ciclo ``indice``: vazio antes do nascimento; dali em diante, o VU
    original reajustado pelos fatores ainda nao incorporados (base economica).

    No ciclo de nascimento o fator e o ultimo conhecido (mesmo carregamento de
    aditivos!I e da CICLO_EM_EXECUCAO); nos ciclos seguintes o fator do ciclo
    e exigido, como sempre (historico faltante nunca e inventado). Nxxx com
    mais de uma inclusao fica vazio (fail-closed), sem cair no nascimento.
    """
    y = f"posicao_contratual!$Y{linha}"
    vu = f"itens_Remanesc!C{linha}"
    base = _expressao_base_economica_historico(linha)
    ambigua = _expressao_inclusao_ambigua_historico(linha)

    def carregado(k: str) -> str:
        return f"INDEX($L$2:$L$6,MIN({k}+1,COUNT($L$2:$L$6)))"

    fator_ciclo = f"$L${indice + 2}"
    fator_base = f"INDEX($L$2:$L$6,{base}+1)"
    return (
        f'=IF(OR($A{linha}="",{y}=""),"",IF({y}>{indice},"",'
        f'IF(OR(NOT(ISNUMBER({vu})),{ambigua}),"",'
        f'IF({y}={indice},IF({base}={indice},{vu},'
        f'IFERROR(ROUND({vu}*{carregado(str(indice))}/{carregado(base)},2),"")),'
        f'IF(OR(NOT(ISNUMBER({fator_ciclo})),NOT(ISNUMBER({fator_base}))),"",'
        f'ROUND({vu}*{fator_ciclo}/{fator_base},2))))))'
    )


def _historico_vu_base_economica_canonico(ws) -> bool:
    """O template ja carrega a Coleta 11.7 (tools/aplicar_coleta_117_...)?"""
    return all(
        ws[f"{coluna}{linha}"].value == _formula_historico_vu_base_economica(linha, indice)
        for coluna, indice in _COLUNAS_HISTORICO_VU
        for linha in _LINHAS_HISTORICO_VU
    )


def _garantir_historico_vu_base_economica(wb) -> None:
    """historico_VU segue a base economica de aditivos!N — Coleta 11.7.

    So reescreve a forma anterior (nascimento como base) e so com aditivos!O
    canonico; estrutura nao reconhecida fica intacta (nada e inventado). O
    template oficial ja traz a forma nova: a migracao e idempotente.
    """
    if "historico_VU" not in wb.sheetnames or "aditivos" not in wb.sheetnames:
        return
    if not _aditivos_base_economica_canonica(wb["aditivos"]):
        return
    ws = wb["historico_VU"]
    if _historico_vu_base_economica_canonico(ws):
        return
    for coluna, indice in _COLUNAS_HISTORICO_VU:
        for linha in _LINHAS_HISTORICO_VU:
            celula = ws[f"{coluna}{linha}"]
            if celula.value == _formula_historico_vu_nascimento(linha, indice):
                celula.value = _formula_historico_vu_base_economica(linha, indice)


# Coleta 11.7 — gate fail-closed do VTA na origem canonica. Qualquer ALERTA:
# em aditivos!M (o mesmo criterio que bloqueia o app em _coleta_reajuste)
# esvazia VTA_FINAL (MEMORIA_RESULTADOS!B26) e VTA_SEM_POTENCIAL (T40); os
# consumidores (RESULTADOS, RESULTADOS_DETALHE, comparativo_VTA) so herdam o
# vazio. Fonte unica do template (tools/aplicar_coleta_117_...) e da migracao.
_CELULA_GATE_VTA = "T48"
_ROTULO_GATE_VTA = "Aditivos com ALERTA (VTA indisponivel se > 0)"
_FORMULA_GATE_VTA = (
    f'=COUNTIF(aditivos!${_ADT["check"]}$2:${_ADT["check"]}$200,"ALERTA:*")'
)
_GATE_VTA = 'IF($T$48>0,"",'
# Ponto de insercao: em B26 logo apos a governanca homologada (B24 e B25
# juntos), antes do override B25 e dos ramos Financeiro/PCs/Itens; em T40 no
# inicio. O calculo economico de cada ramo fica literalmente intacto.
_ANCORAS_GATE_VTA = {"B26": '=IF(AND(B24<>"",B25<>""),"",', "T40": "="}
_CELULAS_VTA_COM_GATE = tuple(_ANCORAS_GATE_VTA)


def _formula_com_gate_vta(celula: str, formula: str) -> str:
    """Insere o gate na formula homologada do VTA (idempotente)."""
    ancora = _ANCORAS_GATE_VTA[celula]
    if formula.startswith(ancora + _GATE_VTA):
        return formula
    if not formula.startswith(ancora):
        raise ValueError(f"MEMORIA_RESULTADOS!{celula} fora do formato esperado")
    return f"{ancora}{_GATE_VTA}{formula[len(ancora):]})"


def _envoltorios_vta_1214() -> dict[str, tuple[tuple[str, str], ...]]:
    """Ramos condicionais da Coleta 12.14 em volta da formula homologada.

    Do mais externo ao mais interno. Cada ramo novo tem gate proprio
    ($T$48=0 em AT2/AL9; AY202 no PC temporal) e o ramo padrao mantem a
    formula homologada integral, inclusive o gate de aditivos.
    """
    from _previa_vta_formalizado import MODO

    return {
        "B26": (
            # 12.33 — travas econômicas E1/E3/E4 (_travas_economicas_1233).
            ('=IF($BF$5="BLOQUEADO","",', ")"),
            ('=IF(OR($BD$2="BLOQUEADO",$BD$3="BLOQUEADO"),"",', ")"),
            (f'=IF(CONTROLE!$G$17="{MODO}",IF(AT4="OK",AT2,""),', ")"),
            ('=IF($AL$2>0,IF($AL$9="OK",$AL$8,""),', ")"),
        ),
        "T40": (
            ('=IF(AND(AND($B$4="PCs",CONTROLE!$G$29="Sim"),$AY$202<>"OK"),"",', ")"),
        ),
    }


def _nucleo_homologado_vta(celula: str, formula: str) -> str:
    """Remove somente os envoltorios exatos da 12.14; nada mais e aceito."""
    for prefixo, sufixo in _envoltorios_vta_1214().get(celula, ()):
        if formula.startswith(prefixo) and formula.endswith(sufixo):
            formula = "=" + formula[len(prefixo):-len(sufixo)]
    return formula


def _gate_vta_canonico(ws) -> bool:
    return (
        ws["S48"].value == _ROTULO_GATE_VTA
        and ws[_CELULA_GATE_VTA].value == _FORMULA_GATE_VTA
        and all(
            _nucleo_homologado_vta(celula, str(ws[celula].value or "")).startswith(
                ancora + _GATE_VTA
            )
            for celula, ancora in _ANCORAS_GATE_VTA.items()
        )
    )


def _garantir_gate_vta_alertas_aditivos(wb) -> None:
    """VTA indisponivel enquanto houver ALERTA: em aditivos!M — Coleta 11.7.

    O template oficial ja traz o gate; so age em template anterior e so com
    S48:T48 livres (estrutura nao reconhecida fica intacta).
    """
    if "MEMORIA_RESULTADOS" not in wb.sheetnames or "aditivos" not in wb.sheetnames:
        return
    ws = wb["MEMORIA_RESULTADOS"]
    if _gate_vta_canonico(ws):
        return
    if ws["S48"].value not in (None, _ROTULO_GATE_VTA) or ws[_CELULA_GATE_VTA].value not in (
        None, _FORMULA_GATE_VTA,
    ):
        return
    if not all(
        str(ws[celula].value or "").startswith(ancora)
        for celula, ancora in _ANCORAS_GATE_VTA.items()
    ):
        return
    ws["S48"].value = _ROTULO_GATE_VTA
    ws[_CELULA_GATE_VTA].value = _FORMULA_GATE_VTA
    for celula in _CELULAS_VTA_COM_GATE:
        ws[celula].value = _formula_com_gate_vta(celula, ws[celula].value)


# Coleta 12.6 — zero financeiro comprovado e referencias temporais completas.
# A existencia da EXECUCAO e provada por VALOR_PAGO (C); EFEITO_FINANCEIRO (G)
# governa somente a parcela de retroativo (F). Assim, ciclo executado sem
# parcela elegivel produz zero numerico, enquanto ciclo sem execucao permanece
# vazio. A mesma entrega fecha as referencias auxiliares W48/W50 pela data real
# das fotografias: no metodo Financeiro, a execucao do ciclo da fotografia e
# lida de financeiro!E ate a data correspondente, sem inferir consumo fisico.
# Linha paga so comprova o retroativo com EFEITO_FINANCEIRO valido: "Sim" com
# DELTA numerico (diferenca aplicavel) ou "Nao" (zero legitimo). Vazio,
# invalido ou "Sim" sem DELTA nao comprovam zero: o ciclo fica sem valor e
# MEMORIA_RESULTADOS!B44 sinaliza a linha, fechando B15 -> B16/B21/B26.
_EFEITO_COMPROVADO_126 = (
    '((financeiro!$G$2:$G$73="Sim")*ISNUMBER(financeiro!$F$2:$F$73)'
    '+(financeiro!$G$2:$G$73="Nao")+(financeiro!$G$2:$G$73="Não"))'
)
_PAGA_126 = 'ISNUMBER(financeiro!$C$2:$C$73)*(financeiro!$C$2:$C$73>0)'
_FORMULAS_RETRO_FINANCEIRO_126 = {
    f"B{10 + ciclo}": (
        '=IF(COUNTIFS(financeiro!$B$2:$B$73,"c'
        f'{ciclo}",financeiro!$C$2:$C$73,">0")=0,"",'
        f'IF(SUMPRODUCT((financeiro!$B$2:$B$73="c{ciclo}")*{_PAGA_126}'
        f'*(1-{_EFEITO_COMPROVADO_126}))>0,"",'
        'ROUND(SUMIFS(financeiro!$F$2:$F$73,financeiro!$B$2:$B$73,"c'
        f'{ciclo}",financeiro!$G$2:$G$73,"Sim"),2)))'
    )
    for ciclo in range(5)
}
# Primeira redacao da 12.6 (sem a prova do efeito), aceita so para migrar.
_FORMULAS_RETRO_FINANCEIRO_126_V1 = {
    f"B{10 + ciclo}": (
        '=IF(COUNTIFS(financeiro!$B$2:$B$73,"c'
        f'{ciclo}",financeiro!$C$2:$C$73,">0")=0,"",'
        'ROUND(SUMIFS(financeiro!$F$2:$F$73,financeiro!$B$2:$B$73,"c'
        f'{ciclo}",financeiro!$G$2:$G$73,"Sim"),2))'
    )
    for ciclo in range(5)
}
_FORMULA_B15_126_ANTERIOR = '=IF(COUNT(B10:B14)=0,"",ROUND(SUM(B10:B14),2))'
_FORMULA_B15_126 = '=IF(COUNT(B10:B14)=0,"",IF($B$44>0,"",ROUND(SUM(B10:B14),2)))'
_FORMULA_B44_126_ANTERIOR = (
    '=SUMPRODUCT(--(financeiro!$C$2:$C$73<>""),--(((financeiro!$B$2:$B$73="")'
    '+(financeiro!$G$2:$G$73=""))>0))'
)
_FORMULA_B44_126 = (
    '=SUMPRODUCT(--(financeiro!$C$2:$C$73<>""),--(((financeiro!$B$2:$B$73="")'
    f'+(financeiro!$G$2:$G$73="")+{_PAGA_126}*(1-{_EFEITO_COMPROVADO_126}))>0))'
)
_FORMULA_W50_126 = (
    '=IF(OR($W$49=0,$W$66=""),"",ROUND($W$66+'
    'IF($B$4="Financeiro",IFERROR(SUMIFS(financeiro!$E$2:$E$73,'
    'financeiro!$B$2:$B$73,"c"&$T$20,financeiro!$A$2:$A$73,"<="&'
    'INDIRECT("CICLO_EM_EXECUCAO!$D$5")),0),IF($T$49=1,$T$50,'
    'IFERROR(SUM(INDIRECT("CICLO_EM_EXECUCAO!F13:F211")),0)))+'
    'IFERROR(SUM(INDIRECT("CICLO_EM_EXECUCAO!G13:G211")),0),2))'
)
_FORMULA_W67_126 = (
    '=IF($W$46="","",IF($B$4="Financeiro",'
    'IF(NOT(ISNUMBER(INDEX(parametros!$I$2:$I$6,$W$46+1))),"",'
    'ROUND(SUMPRODUCT((ROW($W$61:$W$65)-ROW($W$61)<$W$46)*$W$61:$W$65)+'
    'SUMIFS(financeiro!$E$2:$E$73,financeiro!$B$2:$B$73,"c"&$W$46,'
    'financeiro!$A$2:$A$73,"<="&INDEX(parametros!$I$2:$I$6,$W$46+1)),2)),'
    'IF(NOT(ISNUMBER($T$21)),"",ROUND($T$21+SUMPRODUCT('
    '(ROW(itens_PC!$O$3:$O$7)-3>=1)*(ROW(itens_PC!$O$3:$O$7)-3<$W$46)*'
    '(itens_PC!$O$3:$O$7+itens_PC!$Q$3:$Q$7)),2))))'
)
_ROTULO_COBERTURA_B6_126 = "DATA DA FOTOGRAFIA FÍSICA DO CICLO ATUAL — AUTO"


def _garantir_retro_zero_e_referencias_temporais(wb) -> None:
    """Aplica a Coleta 12.6 de forma idempotente e fail-closed."""
    if "MEMORIA_RESULTADOS" not in wb.sheetnames:
        return
    mem = wb["MEMORIA_RESULTADOS"]
    from _fator_anterior_preservado import forma_retro_ciclo_1214
    for celula, nova in _FORMULAS_RETRO_FINANCEIRO_126.items():
        atual = str(mem[celula].value or "")
        # Coleta 12.14 já aplicada (fator anterior preservado): nada a migrar.
        if atual in (nova, forma_retro_ciclo_1214(celula, nova)):
            continue
        v1 = _FORMULAS_RETRO_FINANCEIRO_126_V1[celula]
        antiga = v1.replace(
            'financeiro!$C$2:$C$73,">0")=0',
            'financeiro!$C$2:$C$73,">0",financeiro!$G$2:$G$73,"Sim")=0',
            1,
        )
        if atual not in (v1, antiga):
            raise ValueError(f"MEMORIA_RESULTADOS!{celula} fora do formato esperado")
        mem[celula].value = nova
    for celula, anterior, nova in (
        ("B15", _FORMULA_B15_126_ANTERIOR, _FORMULA_B15_126),
        ("B44", _FORMULA_B44_126_ANTERIOR, _FORMULA_B44_126),
    ):
        atual = str(mem[celula].value or "")
        if atual == nova:
            continue
        if atual != anterior:
            raise ValueError(f"MEMORIA_RESULTADOS!{celula} fora do formato esperado")
        mem[celula].value = nova

    w50_atual = str(mem["W50"].value or "")
    if w50_atual != _FORMULA_W50_126:
        prefixo = '=IF(OR($W$49=0,$W$66=""),"",ROUND($W$66+'
        if not w50_atual.startswith(prefixo):
            raise ValueError("MEMORIA_RESULTADOS!W50 fora do formato esperado")
        mem["W50"].value = _FORMULA_W50_126

    w67_atual = str(mem["W67"].value or "")
    if w67_atual != _FORMULA_W67_126:
        prefixo = '=IF($W$46="","",IF($B$4="Financeiro",ROUND(SUMPRODUCT('
        if not w67_atual.startswith(prefixo):
            raise ValueError("MEMORIA_RESULTADOS!W67 fora do formato esperado")
        mem["W67"].value = _FORMULA_W67_126

    if "cobertura_temporal" in wb.sheetnames:
        cobertura = wb["cobertura_temporal"]
        if cobertura["A6"].value in (
            "Inicio do ciclo atual",
            _ROTULO_COBERTURA_B6_126,
        ):
            cobertura["A6"].value = _ROTULO_COBERTURA_B6_126


def _garantir_visibilidade_abas_resultados(wb) -> None:
    """Mantem a executiva visivel e as duas camadas tecnicas em hidden."""
    estados = {
        "MEMORIA_RESULTADOS": "hidden",
        "RESULTADOS_DETALHE": "hidden",
        "RESULTADOS": "visible",
    }
    if not all(nome in wb.sheetnames for nome in estados):
        return
    for nome, estado in estados.items():
        wb[nome].sheet_state = estado


# Coleta 11.8 — ajustes da Coleta em uso. Fonte unica das formulas gravadas no
# template por tools/aplicar_coleta_118_ajustes_em_uso.py (Excel COM) e
# conferidas pelos testes. Cada formula nova nasce da forma 11.7 por troca
# literal de um trecho; trecho ausente aborta (nada e reescrito as cegas).

# itens_PC!K/L. "Nao" e "Não" sao o mesmo valor em PC_PAGO_A_CONTRATADA; o
# acento nao gera pendencia. PC de ciclo PRECLUSO sem INICIO_EFEITO_FINANCEIRO
# nao tem efeito financeiro proprio (L="Nao"), como o financeiro!G ja faz com
# as competencias do ciclo precluso; ciclo ativo sem inicio segue em alerta.
_SITUACAO_CICLO_PC = 'IFERROR(INDEX(parametros!$G$2:$G$6,MATCH(C{r},parametros!$B$2:$B$6,0)),"")'
_INICIO_EFEITO_CICLO_PC = 'IFERROR(INDEX(parametros!$H$2:$H$6,MATCH(C{r},parametros!$B$2:$B$6,0)),"")'


def _formula_check_pc_11_7(r: int) -> str:
    inicio = _INICIO_EFEITO_CICLO_PC.format(r=r)
    return (
        f'=IF(AND(A{r}="",B{r}="",D{r}="",G{r}=""),"",'
        f'IF(AND(A{r}<>"",COUNTIF($A$2:$A$5001,A{r})>1),"NUMERO_PC duplicado",'
        f'IF(B{r}="","DATA_PC vazia",IF(NOT(ISNUMBER(B{r})),"DATA_PC invalida",'
        f'IF(OR(C{r}="",C{r}="Fora dos ciclos"),"CICLO_PC nao identificado",'
        f'IF(OR(D{r}="",D{r}=0),"VALOR_PC vazio ou zero",'
        f'IF(AND(G{r}<>"Sim",G{r}<>"Nao",G{r}<>""),"PC_PAGO_A_CONTRATADA invalido",'
        f'IF(AND(C{r}<>"C0",IFERROR(INDEX(parametros!$A$2:$A$6,'
        f'MATCH(C{r},parametros!$B$2:$B$6,0)),"")="Sim",{inicio}=""),'
        f'"INICIO_EFEITO ausente: PC "&A{r}&" - "&C{r},'
        f'IF(L{r}="","EFEITO_PC nao calculado: PC "&A{r}&" - "&C{r},"OK")))))))))'
    )


def _formula_check_pc_11_8(r: int) -> str:
    anterior = _formula_check_pc_11_7(r)
    inicio = _INICIO_EFEITO_CICLO_PC.format(r=r)
    situacao = _SITUACAO_CICLO_PC.format(r=r)
    pago = f'AND(G{r}<>"Sim",G{r}<>"Nao",G{r}<>"")'
    pago_novo = f'AND({pago},SUBSTITUTE(UPPER(G{r}),_xlfn.UNICHAR(195),"A")<>"NAO")'
    ausente = f'{inicio}=""),"INICIO_EFEITO ausente'
    ausente_novo = f'{inicio}="",ISERROR(SEARCH("PRECLUSO",{situacao}))),"INICIO_EFEITO ausente'
    for trecho in (pago, ausente):
        if anterior.count(trecho) != 1:
            raise ValueError("itens_PC!K 11.7 fora do formato esperado")
    return anterior.replace(pago, pago_novo).replace(ausente, ausente_novo)


def _formula_efeito_pc_11_7(r: int) -> str:
    inicio = _INICIO_EFEITO_CICLO_PC.format(r=r)
    return (
        f'=IF(AND(A{r}="",B{r}="",D{r}="",G{r}=""),"",'
        f'IF(OR(B{r}="",NOT(ISNUMBER(B{r})),C{r}="",C{r}="Fora dos ciclos"),"",'
        f'IF(C{r}="C0","Nao",IF(IFERROR(INDEX(parametros!$A$2:$A$6,'
        f'MATCH(C{r},parametros!$B$2:$B$6,0)),"")<>"Sim","Nao",'
        f'IF({inicio}="","",IF(B{r}>={inicio},"Sim","Nao"))))))'
    )


def _formula_efeito_pc(r: int) -> str:
    anterior = _formula_efeito_pc_11_7(r)
    inicio = _INICIO_EFEITO_CICLO_PC.format(r=r)
    situacao = _SITUACAO_CICLO_PC.format(r=r)
    trecho = f'IF({inicio}="","",'
    if anterior.count(trecho) != 1:
        raise ValueError("itens_PC!L 11.7 fora do formato esperado")
    return anterior.replace(
        trecho, f'IF({inicio}="",IF(ISNUMBER(SEARCH("PRECLUSO",{situacao})),"Nao",""),'
    )


# VTA com a posicao atual (Financeiro e PCs). Sem a fotografia do ciclo
# vigente (residual de itens_Remanesc), a posicao itemizada completa da
# CICLO_EM_EXECUCAO passa a ser o remanescente atual: execucao historica pelo
# metodo ate a data da posicao + remanescente medido nela. O consumo do ciclo
# vigente vem do metodo (T50), nunca de CICLO_EM_EXECUCAO!F, que ja esta na
# execucao historica quando a referencia fisica e anterior ao ciclo. Com o
# residual do ciclo vigente completo (T26=0) T49=0 e todas as formulas abaixo
# reproduzem a 11.7. Itens Consumidos nao muda: ja e execucao + saldo derivado.
_POSICAO_DATA = 'INDIRECT("CICLO_EM_EXECUCAO!$D$5")'
_POSICAO_ITENS = 'INDIRECT("CICLO_EM_EXECUCAO!$A$13:$A$211")'
_POSICAO_QTD = 'INDIRECT("CICLO_EM_EXECUCAO!$C$13:$C$211")'

_CELULAS_POSICAO_ATUAL_VTA: dict[str, tuple[str, str]] = {
    "T49": (
        "Posicao atual (CICLO_EM_EXECUCAO) no lugar do residual ausente do ciclo vigente? (1 = sim)",
        '=IFERROR(IF(OR($T$20="",$T$26=0,$W$49<>1),0,IF($B$4="PCs",1,'
        'IF(AND($B$4="Financeiro",OR(cobertura_temporal!$B$12="",'
        f'cobertura_temporal!$B$12<={_POSICAO_DATA})),1,0))),0)',
    ),
    "T50": (
        "Execucao do ciclo vigente pelo metodo oficial ate a data da posicao atual (so com T49 = 1)",
        '=IF($T$49<>1,0,IFERROR(IF($B$4="PCs",'
        'ROUND(SUMIFS(itens_PC!$D$2:$D$5001,itens_PC!$C$2:$C$5001,"C"&$T$20,'
        f'itens_PC!$B$2:$B$5001,"<="&{_POSICAO_DATA})'
        '+SUMIFS(itens_PC!$H$2:$H$5001,itens_PC!$C$2:$C$5001,"C"&$T$20,'
        f'itens_PC!$B$2:$B$5001,"<="&{_POSICAO_DATA}),2),'
        'ROUND(SUMIFS(financeiro!$E$2:$E$73,financeiro!$B$2:$B$73,"c"&$T$20,'
        f'financeiro!$A$2:$A$73,"<="&{_POSICAO_DATA}),2)),0))',
    ),
    "T51": (
        "Remanescente atualizado na posicao atual (CICLO_EM_EXECUCAO!A9; so com T49 = 1)",
        '=IF($T$49<>1,"",INDIRECT("CICLO_EM_EXECUCAO!$A$9"))',
    ),
    "T52": (
        "Quantidade remanescente na posicao atual (so com T49 = 1)",
        f'=IF($T$49<>1,"",ROUND(SUMPRODUCT(--({_POSICAO_ITENS}<>""),{_POSICAO_QTD}),2))',
    ),
    "T53": (
        "Remanescente sem reajuste na posicao atual (qtd atual x VU_ORIGINAL; so com T49 = 1)",
        f'=IF($T$49<>1,"",ROUND(SUMPRODUCT(--({_POSICAO_ITENS}<>""),{_POSICAO_QTD},'
        'itens_Remanesc!$C$2:$C$200),2))',
    ),
}

_TRECHOS_POSICAO_ATUAL_VTA: dict[tuple[str, str], tuple[tuple[str, str], ...]] = {
    ("MEMORIA_RESULTADOS", "T23"): (
        ("=SUM($Y$2:$Y$201)", "=IF($T$49=1,$T$51,SUM($Y$2:$Y$201))"),
    ),
    ("MEMORIA_RESULTADOS", "T25"): (
        ("$T$26>0,", "AND($T$26>0,$T$49<>1),"),
        ("ROUND($T$21+$T$22+$T$23+$T$39,2)", "ROUND($T$21+$T$22+$T$50+$T$23+$T$39,2)"),
    ),
    ("MEMORIA_RESULTADOS", "T40"): (
        ("$T$26>0,", "AND($T$26>0,$T$49<>1),"),
        ("ROUND($T$21+$T$22+$T$23,2)", "ROUND($T$21+$T$22+$T$50+$T$23,2)"),
    ),
    ("MEMORIA_RESULTADOS", "B35"): (
        ('$B$4="PCs"),B32,', '$B$4="PCs"),IF($T$49=1,$T$52,B32),'),
    ),
    ("MEMORIA_RESULTADOS", "C35"): (
        ('$B$4="PCs"),C32,', '$B$4="PCs"),IF($T$49=1,$T$53,C32),'),
    ),
    ("MEMORIA_RESULTADOS", "D35"): (
        ('$B$4="Financeiro",D32,', '$B$4="Financeiro",IF($T$49=1,$T$51,D32),'),
    ),
    ("MEMORIA_RESULTADOS", "W50"): (
        (
            '$W$66+IFERROR(SUM(INDIRECT("CICLO_EM_EXECUCAO!F13:F211")),0)+',
            '$W$66+IF($T$49=1,$T$50,IFERROR(SUM(INDIRECT("CICLO_EM_EXECUCAO!F13:F211")),0))+',
        ),
    ),
    ("MEMORIA_RESULTADOS", "W52"): (
        (
            '"POSICAO ATUAL NAO INFORMADA",IF($W$48=""',
            '"POSICAO ATUAL NAO INFORMADA",IF($T$49=1,'
            '"POSICAO ATUAL SEM FOTOGRAFIA DO CICLO VIGENTE - CONFERIR",IF($W$48=""',
        ),
        ('"REVISE — DECOMPOSICOES DO VTA NAO RECONCILIADAS")))', '"REVISE — DECOMPOSICOES DO VTA NAO RECONCILIADAS"))))'),
    ),
    # Aditivos considerados: sem fotografia do ciclo vigente nao ha segunda
    # decomposicao comparavel (W48 seria de um ciclo anterior); vale a trava
    # anti-dupla-contagem (W55), como ja vale com a fotografia.
    ("MEMORIA_RESULTADOS", "E26"): (
        (
            "NOT(AND(ISNUMBER($W$51),ROUND($W$51,2)=0,",
            "NOT(AND(OR($T$49=1,AND(ISNUMBER($W$51),ROUND($W$51,2)=0)),",
        ),
    ),
    ("RESULTADOS_DETALHE", "B36"): (
        (
            "=IF(MEMORIA_RESULTADOS!$W$49=1,",
            "=IF(MEMORIA_RESULTADOS!$T$49=1,MEMORIA_RESULTADOS!$T$50,IF(MEMORIA_RESULTADOS!$W$49=1,",
        ),
        ('""))))))', '"")))))))'),
    ),
    ("RESULTADOS_DETALHE", "B37"): (
        (
            "=IFERROR(",
            '=IF(MEMORIA_RESULTADOS!$T$49=1,IF(MEMORIA_RESULTADOS!$T$51="","",'
            "ROUND($B$36+MEMORIA_RESULTADOS!$T$51,2)),IFERROR(",
        ),
        ('$A$26:$A$30,0)),"")', '$A$26:$A$30,0)),""))'),
    ),
    ("RESULTADOS_DETALHE", "B38"): (
        (
            '=IF(OR(B36="",B37=""),"",ROUND(B37-B36,2))',
            '=IF(MEMORIA_RESULTADOS!$T$49=1,MEMORIA_RESULTADOS!$T$51,'
            'IF(OR(B36="",B37=""),"",ROUND(B37-B36,2)))',
        ),
    ),
    ("RESULTADOS_DETALHE", "A39"): (
        (
            "=IF(MEMORIA_RESULTADOS!$W$49=1,",
            '=IF(MEMORIA_RESULTADOS!$T$49=1,"Posicao fisica atual informada pelo fiscal '
            "(CICLO_EM_EXECUCAO), sem fotografia de abertura do ciclo: execucao do ciclo "
            'pelo metodo oficial ("&$B$5&") e remanescente medido na data da posicao.",'
            "IF(MEMORIA_RESULTADOS!$W$49=1,",
        ),
        ('do ciclo.",""))', 'do ciclo.","")))'),
    ),
}


def _formula_posicao_atual_vta(aba: str, celula: str, anterior: str) -> str:
    """Forma 11.8 de uma celula do VTA a partir da forma 11.7 (troca literal)."""
    nova = anterior
    for trecho, troca in _TRECHOS_POSICAO_ATUAL_VTA[(aba, celula)]:
        if nova.count(trecho) != 1:
            raise ValueError(f"{aba}!{celula} fora do formato 11.7 esperado")
        nova = nova.replace(trecho, troca)
    return nova


# Coleta 12.0 — itens_PC com filtro, PC_PAGO normalizado e coerencia entre o
# metodo (CONTROLE!B1) e a fonte de dados. Fonte unica das formulas gravadas
# no template por tools/aplicar_coleta_120_itens_pc_simnao_coerencia.py (Excel
# COM) e conferidas pelos testes. Formulas em ASCII puro: os textos acentuados
# ficam como constantes em MEMORIA_RESULTADOS!AG e sao concatenados.

# itens_PC!G segue como campo bruto (dropdown so com Sim/Nao); a coluna tecnica
# oculta AD guarda o valor normalizado — sem diferenca de maiusculas, do acento
# de "Não" e de espacos externos (inclusive o espaco nao separavel de colagens).
# O que nao for Sim nem Nao vira INVALIDO: nenhum significado e inventado.
COLUNA_PC_PAGO_NORMALIZADO = "AD"
CABECALHO_PC_PAGO_NORMALIZADO = "PC_PAGO_NORMALIZADO"
PC_PAGO_INVALIDO = "INVALIDO"
FAIXA_FILTRO_ITENS_PC = f"A1:L{ULTIMA_LINHA_PCS}"


def _formula_pc_pago_normalizado(r: int) -> str:
    bruto = f'UPPER(TRIM(SUBSTITUTE(G{r},CHAR(160)," ")))'
    sem_acento = f'SUBSTITUTE(SUBSTITUTE({bruto},_xlfn.UNICHAR(195),"A"),_xlfn.UNICHAR(227),"A")'
    return (
        f'=IFERROR(IF({bruto}="","",IF({bruto}="SIM","Sim",'
        f'IF({sem_acento}="NAO","Nao","{PC_PAGO_INVALIDO}"))),"{PC_PAGO_INVALIDO}")'
    )


def _formula_retro_pc_11_8(r: int) -> str:
    return (
        f'=IF(G{r}="Sim",IF(OR(F{r}="",D{r}="",L{r}=""),"",'
        f'IF(L{r}="Sim",ROUND(F{r}-D{r},2),0)),0)'
    )


def _formula_em_analise_pc_11_8(r: int) -> str:
    return f'=IF(G{r}="Sim",0,IF(OR(F{r}="",L{r}=""),"",F{r}))'


def _formula_potencial_pc_11_8(r: int) -> str:
    return (
        f'=IF(G{r}="Sim",0,IF(OR(F{r}="",D{r}="",L{r}=""),"",'
        f'IF(L{r}="Sim",ROUND(F{r}-D{r},2),0)))'
    )


def _pago_normalizado(anterior: str, r: int) -> str:
    trecho = f'IF(G{r}="Sim",'
    if anterior.count(trecho) != 1:
        raise ValueError(f"itens_PC linha {r}: formula 11.8 fora do formato esperado")
    return anterior.replace(trecho, f'IF({COLUNA_PC_PAGO_NORMALIZADO}{r}="Sim",')


def _formula_retro_pc(r: int) -> str:
    return _pago_normalizado(_formula_retro_pc_11_8(r), r)


def _formula_em_analise_pc(r: int) -> str:
    return _pago_normalizado(_formula_em_analise_pc_11_8(r), r)


def _formula_potencial_pc(r: int) -> str:
    return _pago_normalizado(_formula_potencial_pc_11_8(r), r)


def _formula_check_pc(r: int) -> str:
    """itens_PC!K: PC_PAGO invalido so quando AD nao reconhece Sim nem Nao."""
    anterior = _formula_check_pc_11_8(r)
    pago = (
        f'AND(AND(G{r}<>"Sim",G{r}<>"Nao",G{r}<>""),'
        f'SUBSTITUTE(UPPER(G{r}),_xlfn.UNICHAR(195),"A")<>"NAO")'
    )
    if anterior.count(pago) != 1:
        raise ValueError("itens_PC!K 11.8 fora do formato esperado")
    return anterior.replace(pago, f'{COLUNA_PC_PAGO_NORMALIZADO}{r}="{PC_PAGO_INVALIDO}"')


# Criterio "Sim" dos quadros e somatorios passa a ler o valor normalizado.
# MEMORIA_RESULTADOS!D44 continua em G: so testa presenca, nao a grafia.
_TRECHO_PC_PAGO_SIM = '$G$2:$G$5001,"Sim"'
_TROCA_PC_PAGO_SIM = f'${COLUNA_PC_PAGO_NORMALIZADO}$2:${COLUNA_PC_PAGO_NORMALIZADO}$5001,"Sim"'
_FAIXAS_PC_PAGO_SIM = {
    "itens_PC": "N12:Q17",
    "MEMORIA_RESULTADOS": "C10:C14",
    "RESULTADOS_DETALHE": "B16:B20",
}


def _formula_pc_pago_sim_normalizado(anterior: str) -> str:
    if _TRECHO_PC_PAGO_SIM not in anterior:
        raise ValueError("formula sem o criterio PC_PAGO = Sim esperado")
    return anterior.replace(_TRECHO_PC_PAGO_SIM, _TROCA_PC_PAGO_SIM)


# Textos acentuados (constantes) — MEMORIA_RESULTADOS!AG43:AG64.
_TEXTOS_COLETA_120: dict[str, str] = {
    "AG43": "REVISE O MÉTODO DE APURAÇÃO. Método selecionado: ",
    "AG44": ". Fonte esperada: aba ",
    "AG45": ", sem valores informados. Foram encontrados dados em: ",
    "AG46": ". Confirme o método da apuração antes de prosseguir — nenhuma outra fonte é usada automaticamente.",
    "AG47": ", sem valores informados. Não há dados informados para o método selecionado: preencha essa aba ou revise o método antes de prosseguir.",
    "AG48": "CONFERIR: método selecionado ",
    "AG49": " (fonte: aba ",
    "AG50": "). Também há dados em: ",
    "AG51": ", que não entram neste método. O método selecionado prevalece.",
    "AG52": " valores foram reconhecidos como 'Nao', embora tenham sido colados com grafia diferente.",
    "AG53": " valor foi reconhecido como 'Nao', embora tenha sido colado com grafia diferente.",
    "AG54": " valores foram reconhecidos como 'Sim', embora tenham sido colados com grafia diferente.",
    "AG55": " valor foi reconhecido como 'Sim', embora tenha sido colado com grafia diferente.",
    "AG56": " valores de PC_PAGO_A_CONTRATADA não puderam ser reconhecidos como Sim ou Nao: corrija na coluna G (ver CHECK_PC_FINANCEIRO).",
    "AG57": " valor de PC_PAGO_A_CONTRATADA não pôde ser reconhecido como Sim ou Nao: corrija na coluna G (ver CHECK_PC_FINANCEIRO).",
    "AG58": "REVISE O MÉTODO: aba ",
    "AG59": " sem valores informados; há dados em ",
    "AG60": ". Confirme o método antes de prosseguir (ver RESULTADOS).",
    "AG61": " sem valores informados: não há dados para o método selecionado (ver RESULTADOS).",
    "AG62": "CONFERIR: também há dados em ",
    "AG63": "; prevalece o método selecionado (aba ",
    "AG64": ").",
}

# Coerencia metodo x fonte: 1 = BLOQUEIO (a fonte do metodo esta vazia; o VTA
# e o retroativo ficam indisponiveis, sem usar outra fonte); 2 = AVISO (outra
# fonte tambem tem dados; o metodo selecionado prevalece); 0 = OK.
COERENCIA_BLOQUEIO, COERENCIA_AVISO = 1, 2
_PRESENCA_PCS = (
    '(((itens_PC!$A$2:$A$5001<>"")+(itens_PC!$B$2:$B$5001<>"")'
    '+(itens_PC!$D$2:$D$5001<>"")+(itens_PC!$G$2:$G$5001<>""))>0)'
)
_AD = f"itens_PC!${COLUNA_PC_PAGO_NORMALIZADO}$2:${COLUNA_PC_PAGO_NORMALIZADO}$5001"

_CELULAS_COLETA_120: dict[str, tuple[str, str]] = {
    "T54": (
        "Financeiro: linhas com VALOR_PAGO informado (financeiro!C)",
        '=SUMPRODUCT(--(financeiro!$C$2:$C$73<>""))',
    ),
    "T55": (
        "itens_PC: linhas com dados (A, B, D ou G)",
        f"=SUMPRODUCT(--{_PRESENCA_PCS})",
    ),
    "T56": (
        "itens_Consumidos: quantidades consumidas informadas (E, G, I, K, M)",
        "=" + "+".join(
            f'SUMPRODUCT(--(itens_Consumidos!${c}$2:${c}$200<>""))' for c in "EGIKM"
        ),
    ),
    "T57": (
        "Registros na fonte do metodo selecionado (vazio = metodo nao selecionado)",
        '=IF($B$4="Financeiro",$T$54,IF($B$4="PCs",$T$55,IF($B$4="Itens",$T$56,"")))',
    ),
    "T58": (
        "Coerencia metodo x fonte (0 = OK; 1 = BLOQUEIO: fonte do metodo vazia; "
        "2 = AVISO: outra fonte tambem preenchida)",
        f'=IF(NOT(ISNUMBER($T$57)),0,IF($T$57=0,{COERENCIA_BLOQUEIO},'
        f'IF($T$54+$T$55+$T$56>$T$57,{COERENCIA_AVISO},0)))',
    ),
    "T59": (
        "Aba de dados esperada pelo metodo selecionado",
        '=IF($B$4="Financeiro","financeiro",IF($B$4="PCs","itens_PC",'
        'IF($B$4="Itens","itens_Consumidos","")))',
    ),
    "T60": (
        "Outras abas de dados preenchidas (nao usadas pelo metodo)",
        '=MID(IF(AND($B$4<>"Financeiro",$T$54>0),", financeiro","")'
        '&IF(AND($B$4<>"PCs",$T$55>0),", itens_PC","")'
        '&IF(AND($B$4<>"Itens",$T$56>0),", itens_Consumidos",""),3,200)',
    ),
    "T61": (
        "Mensagem de coerencia metodo x fonte (RESULTADOS)",
        f'=IF($T$58={COERENCIA_BLOQUEIO},$AG$43&CONTROLE!$B$1&$AG$44&$T$59'
        '&IF($T$60<>"",$AG$45&$T$60&$AG$46,$AG$47),'
        f'IF($T$58={COERENCIA_AVISO},$AG$48&CONTROLE!$B$1&$AG$49&$T$59&$AG$50'
        '&$T$60&$AG$51,""))',
    ),
    "T62": (
        "Mensagem curta de coerencia metodo x fonte (CONTROLE!C1)",
        f'=IF($T$58={COERENCIA_BLOQUEIO},$AG$58&$T$59'
        '&IF($T$60<>"",$AG$59&$T$60&$AG$60,$AG$61),'
        f'IF($T$58={COERENCIA_AVISO},$AG$62&$T$60&$AG$63&$T$59&$AG$64,""))',
    ),
    "T63": (
        "itens_PC: PC_PAGO reconhecido como Nao com grafia diferente",
        f'=SUMPRODUCT(--({_AD}="Nao"),--(EXACT(itens_PC!$G$2:$G$5001,"Nao")=FALSE))',
    ),
    "T64": (
        "itens_PC: PC_PAGO reconhecido como Sim com grafia diferente",
        f'=SUMPRODUCT(--({_AD}="Sim"),--(EXACT(itens_PC!$G$2:$G$5001,"Sim")=FALSE))',
    ),
    "T65": (
        "itens_PC: PC_PAGO invalido (nem Sim nem Nao)",
        f'=COUNTIF({_AD},"{PC_PAGO_INVALIDO}")',
    ),
}

_M = "MEMORIA_RESULTADOS!"
# Avisos visiveis: CONTROLE!C1 ao lado do metodo; itens_PC!M31/M32 abaixo da
# legenda dos PCs (informativo e invalido).
_FORMULA_AVISO_METODO_CONTROLE = f"={_M}$T$62"
_FORMULA_AVISO_GRAFIA_PC = (
    f'=IF({_M}$T$63+{_M}$T$64=0,"",TRIM('
    f'IF({_M}$T$63>0,{_M}$T$63&IF({_M}$T$63=1,{_M}$AG$53,{_M}$AG$52),"")&" "&'
    f'IF({_M}$T$64>0,{_M}$T$64&IF({_M}$T$64=1,{_M}$AG$55,{_M}$AG$54),"")))'
)
_FORMULA_AVISO_INVALIDO_PC = (
    f'=IF({_M}$T$65=0,"",{_M}$T$65&IF({_M}$T$65=1,{_M}$AG$57,{_M}$AG$56))'
)

# Destaque em itens_PC!G: amarelo = grafia diferente reconhecida; vermelho =
# invalido. Regras so na coluna G, acima das regras de linha existentes.
_FORMULA_DESTAQUE_GRAFIA_PC = (
    f'AND(${COLUNA_PC_PAGO_NORMALIZADO}2<>"",${COLUNA_PC_PAGO_NORMALIZADO}2<>"{PC_PAGO_INVALIDO}",'
    f'EXACT($G2,${COLUNA_PC_PAGO_NORMALIZADO}2)=FALSE)'
)
_FORMULA_DESTAQUE_INVALIDO_PC = f'${COLUNA_PC_PAGO_NORMALIZADO}2="{PC_PAGO_INVALIDO}"'
_COR_DESTAQUE_GRAFIA_PC = "FFEB9C"
_COR_DESTAQUE_INVALIDO_PC = "FFC7CE"

# Bloqueio do metodo incoerente: VTA (B26 e T40) e retroativo exibido ficam
# indisponiveis; status, contagem e lista de pendencias passam a citar a causa.
_BLOQUEIO_COERENCIA = f'IF({_M}$T$58={COERENCIA_BLOQUEIO},'
_TRECHOS_COERENCIA_120: dict[tuple[str, str], tuple[tuple[str, str], ...]] = {
    ("MEMORIA_RESULTADOS", "B26"): (
        ('IF($T$48>0,"",', f'IF($T$48>0,"",IF($T$58={COERENCIA_BLOQUEIO},"",'),
    ),
    ("MEMORIA_RESULTADOS", "T40"): (
        ('=IF($T$48>0,"",', f'=IF($T$48>0,"",IF($T$58={COERENCIA_BLOQUEIO},"",'),
    ),
    ("RESULTADOS_DETALHE", "D22"): (
        ('=IFERROR(RETRO_OFICIAL,"")', f'={_BLOQUEIO_COERENCIA}"",IFERROR(RETRO_OFICIAL,""))'),
    ),
    ("RESULTADOS_DETALHE", "H14"): (
        ('=IF(ISNUMBER(SEARCH("MANUAL VALIDADO",', f'={_BLOQUEIO_COERENCIA}"REVISE",IF(ISNUMBER(SEARCH("MANUAL VALIDADO",'),
    ),
    ("RESULTADOS_DETALHE", "B3"): (
        ('=IF(OR($H$8="REVISE",', f'=IF(OR({_M}$T$58={COERENCIA_BLOQUEIO},$H$8="REVISE",'),
    ),
    ("RESULTADOS_DETALHE", "J5"): (
        ('COUNTIF($H$43:$H$50,"REVISE")', f'COUNTIF($H$43:$H$50,"REVISE")+({_M}$T$58={COERENCIA_BLOQUEIO})'),
    ),
    ("RESULTADOS_DETALHE", "B7"): (
        ('"Informar / concluir: "&',
         f'{_BLOQUEIO_COERENCIA}{_M}$T$61&" | ","")&"Informar / concluir: "&'),
    ),
}
# Celulas em que o bloqueio envolve a formula ate o fim: fecha mais um IF.
_FECHA_BLOQUEIO_COERENCIA_120 = frozenset({
    ("MEMORIA_RESULTADOS", "B26"),
    ("MEMORIA_RESULTADOS", "T40"),
    ("RESULTADOS_DETALHE", "H14"),
})


def _formula_coerencia_120(aba: str, celula: str, anterior: str) -> str:
    """Forma 12.0 a partir da forma vigente (troca literal; idempotente)."""
    trocas = _TRECHOS_COERENCIA_120[(aba, celula)]
    if all(troca in anterior for _, troca in trocas):
        return anterior
    nova = anterior
    for trecho, troca in trocas:
        if nova.count(trecho) != 1:
            raise ValueError(f"{aba}!{celula} fora do formato esperado")
        nova = nova.replace(trecho, troca)
    if (aba, celula) in _FECHA_BLOQUEIO_COERENCIA_120:
        nova += ")"
    if nova.count("(") != nova.count(")"):
        raise ValueError(f"{aba}!{celula}: parenteses desbalanceados")
    return nova


# cobertura_temporal!B8: data real da posicao fisica (CICLO_EM_EXECUCAO!D5),
# sem depender da posicao completa e sem presumir a data de corte (B3).
_FORMULA_DATA_POSICAO_COBERTURA = (
    '=IFERROR(IF(ISNUMBER(INDIRECT("CICLO_EM_EXECUCAO!$D$5")),'
    'INDIRECT("CICLO_EM_EXECUCAO!$D$5"),""),"")'
)
_AJUDA_DATA_POSICAO_COBERTURA = (
    "Automatico: data real da posicao fisica informada em CICLO_EM_EXECUCAO!D5. "
    "Vazio enquanto a data nao for informada. Nao usa a data de corte da apuracao."
)

# Fonte verde dos itens Nxxx (mesma regra de itens_Remanesc) nas demais abas
# itemizadas. Colunas de CHECK/ALERTA ficam de fora: alertas mantem prioridade.
_FAIXAS_DESTAQUE_NOVOS_ITENS_118 = {
    "posicao_contratual": "A2:W200 Y2:AL200",
    "posicao_referencia": "A2:E200",
    "aditivos": "A2:N200 P2:P200",
    "historico_VU": "A2:H200",
}


def _garantir_destaque_novos_itens(wb) -> None:
    """Fonte verde-escura para Nxxx, sem tocar nos preenchimentos funcionais."""
    if "itens_Remanesc" not in wb.sheetnames:
        return
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font

    ws = wb["itens_Remanesc"]
    faixa = _FAIXA_DESTAQUE_NOVOS_ITENS
    formula = _FORMULA_DESTAQUE_NOVOS_ITENS
    if any(
        str(cf.sqref) == faixa
        and any(formula in (rule.formula or []) for rule in cf.rules)
        for cf in ws.conditional_formatting
    ):
        return
    ws.conditional_formatting.add(
        faixa,
        FormulaRule(formula=[formula], font=Font(color="FF" + _COR_FONTE_NOVOS_ITENS)),
    )


_VALIDACOES_CRITICAS_ADITIVOS: dict[str, tuple[str, str]] = {
    "H2:H200": ("list", '"Sim,Nao"'),
    f"{_ADT['considerado']}2:{_ADT['considerado']}200": ("list", '"Sim,Nao"'),
    # Coleta 11.4: "Acréscimo - novo item" marca o nascimento contratual do
    # item; Acrescimo/Supressao seguem como antes (DELTA/CHECK por prefixo).
    "D2:D200": ("list", '"Acrescimo,Acréscimo - novo item,Supressao"'),
    _FAIXA_BASE_ECONOMICA_VU: ("list", '"C0,C1,C2,C3,C4"'),
}


def _validar_validacoes_aditivos_criticas(wb) -> None:
    """Barreira contra regressao critica: aditivos!H, M (considerado; K ate a
    12.0) e D jamais podem sair sem a lista suspensa (Sim/Nao, Sim/Nao e
    Acrescimo/Supressao), nem G (base do VU) sem C0..C4.

    Mesma familia de guarda de ``_validar_estrutura_itens_pc``: nao e so o
    teste que protege a entrega, e a propria geracao. Se por qualquer motivo
    (bug de codigo, cache de processo desatualizado, template trocado) o
    workbook sair sem essas validacoes, a geracao falha explicitamente em
    vez de entregar um XLS silenciosamente quebrado.
    """
    if "aditivos" not in wb.sheetnames:
        return
    ws = wb["aditivos"]
    if colunas_aditivos(ws) == COLUNAS_ADITIVOS_12_1:
        esperadas = dict(_VALIDACOES_CRITICAS_ADITIVOS)
    else:
        # Layout ate a 12.0: considerado em K, base do VU em N (11.6+).
        esperadas = {
            "H2:H200": ("list", '"Sim,Nao"'),
            "K2:K200": ("list", '"Sim,Nao"'),
            "D2:D200": _VALIDACOES_CRITICAS_ADITIVOS["D2:D200"],
            "N2:N200": ("list", '"C0,C1,C2,C3,C4"'),
        }
        if str(ws["N1"].value or "").strip() != "ÚLTIMO REAJUSTE JÁ INCORPORADO AO VU":
            esperadas.pop("N2:N200", None)  # Coletas 11.5 e anteriores
    encontradas = {
        str(faixa): (dv.type, dv.formula1)
        for dv in ws.data_validations.dataValidation
        for faixa in dv.sqref.ranges
    }
    faltantes = [
        faixa
        for faixa, esperado in esperadas.items()
        if encontradas.get(faixa) != esperado
    ]
    if faltantes:
        raise ValueError(
            "aditivos invalida: validacao de lista ausente ou divergente em "
            f"{', '.join(faltantes)} (regressao critica de dropdown)"
        )


# itens_PC: faixa das colunas tecnicas/derivadas V:AC (22..29). O template
# oficial as define ocultas e a copia entregue jamais pode reexibi-las.
_COLS_TECNICAS_ITENS_PC = frozenset(range(22, 30))


# Assinatura do bloco tecnico de itens_PC no layout OFICIAL (V1:AC1).
# Layouts legados ainda suportados (v9/v10.1/v10.2) trazem outro bloco,
# deslocado e sem COMPUTA_VTA (V:AB): neles V:AC nao sao as colunas tecnicas
# oficiais, e este guard nao tem autoridade sobre a aba.
_CABECALHOS_TECNICOS_ITENS_PC = (
    "COMPUTA_VTA", "TIPO_PARCELA", "ORIGEM_DADO", "TIPO_FINANCEIRO",
    "FONTE_PARCELA", "JA_REFLETIDO_EM", "STATUS_CONSOLIDACAO",
    "JUSTIFICATIVA_VTA",
)


def _itens_pc_tem_bloco_tecnico_oficial(ws) -> bool:
    """True quando itens_PC!V1:AC1 e o bloco tecnico do layout oficial."""
    return tuple(
        str(ws.cell(1, coluna).value or "").strip().upper()
        for coluna in sorted(_COLS_TECNICAS_ITENS_PC)
    ) == _CABECALHOS_TECNICOS_ITENS_PC


_COL_PC_PAGO_NORMALIZADO_IDX = 30  # AD


def _itens_pc_tem_pc_pago_normalizado(ws) -> bool:
    return (
        str(ws.cell(1, _COL_PC_PAGO_NORMALIZADO_IDX).value or "").strip().upper()
        == CABECALHO_PC_PAGO_NORMALIZADO
    )


def _garantir_colunas_tecnicas_itens_pc_ocultas(wb) -> None:
    """Assegura que itens_PC!V:AC saiam OCULTAS no XLSX entregue.

    Aplica-se apenas ao layout oficial, identificado pela assinatura do bloco
    tecnico em V1:AC1. Aba ausente ou de linhagem legada suportada sai deste
    guard sem alteracao e sem erro — nessas linhagens V:AC nao sao as colunas
    tecnicas oficiais e suas dimensoes podem nem existir.

    No layout oficial, altera SOMENTE a propriedade ``hidden`` de faixas de
    coluna ja existentes e inteiramente contidas em V:AC. Nunca cria, divide
    ou redimensiona faixas (o que produziria elementos <col> sobrepostos e
    reparo do Excel) e nunca oculta coluna fora dessa janela. Se alguma coluna
    de V:AC ficar sem faixa que a cubra, a geracao falha explicitamente em vez
    de entregar a aba com as colunas tecnicas visiveis.
    """
    if "itens_PC" not in wb.sheetnames:
        return
    ws = wb["itens_PC"]
    if not _itens_pc_tem_bloco_tecnico_oficial(ws):
        return
    tecnicas = set(_COLS_TECNICAS_ITENS_PC)
    # Coleta 12.0: AD (PC_PAGO_NORMALIZADO) e tecnica e tambem fica oculta.
    if _itens_pc_tem_pc_pago_normalizado(ws):
        tecnicas.add(_COL_PC_PAGO_NORMALIZADO_IDX)
    pendentes = set(tecnicas)
    for dimensao in list(ws.column_dimensions.values()):
        if dimensao.min is None or dimensao.max is None:
            continue
        alcance = set(range(dimensao.min, dimensao.max + 1))
        if alcance and alcance <= tecnicas:
            dimensao.hidden = True
            pendentes -= alcance
    if pendentes:
        faltantes = ", ".join(
            get_column_letter(coluna) for coluna in sorted(pendentes)
        )
        raise ValueError(
            "itens_PC invalida: colunas tecnicas sem ocultacao garantida "
            f"({faltantes}) — o template oficial define V:AC ocultas"
        )


# itens_PC: unicas colunas de ENTRADA MANUAL da grade oficial (A, B, D, G).
# Todas as demais colunas da grade sao formulas automaticas; a sobrescrita
# acidental de uma delas (ex.: colar valores em C2/E2/F2) remove a formula e
# bloqueia o upload. A copia entregue protege a aba mantendo so estas
# colunas editaveis.
COLS_MANUAIS_ITENS_PC = {
    "A": "NUMERO_PC",
    "B": "DATA_PC",
    "D": "VALOR_PC",
    "G": "PC_PAGO_A_CONTRATADA",
}
# Colunas automaticas por linha da grade oficial (A:L e U).
COLS_AUTOMATICAS_ITENS_PC = ("C", "E", "F", "H", "I", "J", "K", "L", "U")


def eh_layout_itens_pc_protegivel(ws) -> bool:
    """True quando a aba itens_PC segue a grade oficial atual.

    Exige NUMERO_PC/DATA_PC/CICLO_PC/VALOR_PC/FATOR_ACUMULADO/
    VALOR_ATUALIZADO/PC_PAGO_A_CONTRATADA em A1:G1, EFEITO_FINANCEIRO_PC em
    L1 e VALOR_CONSIDERADO em U1. H1/J1 nao entram na assinatura porque a
    copia entregue os renomeia para apresentacao. Layouts legados
    (v9/v10.x, sem NUMERO_PC ou sem EFEITO_FINANCEIRO_PC) ficam de fora.
    """
    esperados = dict(zip("ABCDEFG", COLUNAS_ITENS_PC_OFICIAL[:7]))
    esperados["L"] = "EFEITO_FINANCEIRO_PC"
    esperados["U"] = "VALOR_CONSIDERADO"
    return all(
        str(ws[f"{coluna}1"].value or "").strip().upper() == rotulo
        for coluna, rotulo in esperados.items()
    )


def _garantir_protecao_formulas_itens_pc(wb) -> None:
    """Protege as formulas automaticas de itens_PC contra edicao acidental.

    Somente no layout oficial: libera (locked=False) A, B, D e G nas linhas
    da grade e ativa a protecao da aba, sem senha — igual ao padrao ja usado
    em CONTROLE e CICLO_EM_EXECUCAO. Nao altera valores, formulas, estilos
    visuais, validacoes nem dimensoes. Redimensionar colunas/linhas segue
    permitido. Layout legado ou aba ausente atravessa sem alteracao.
    """
    from openpyxl.styles import Protection

    if "itens_PC" not in wb.sheetnames:
        return
    ws = wb["itens_PC"]
    if not eh_layout_itens_pc_protegivel(ws):
        return
    for coluna in COLS_MANUAIS_ITENS_PC:
        for linha in range(2, ULTIMA_LINHA_PCS + 1):
            celula = ws[f"{coluna}{linha}"]
            celula.protection = Protection(
                locked=False, hidden=celula.protection.hidden
            )
    # Em OOXML selectLockedCells/selectUnlockedCells sao flags de BLOQUEIO de
    # selecao: False mantem ambas selecionaveis (ver _ciclo_em_execucao).
    ws.protection.sheet = True
    ws.protection.selectLockedCells = False
    ws.protection.selectUnlockedCells = False
    ws.protection.formatColumns = False
    ws.protection.formatRows = False
    # Coleta 12.0: filtro nativo no cabecalho, utilizavel com a aba protegida
    # (autoFilter=False libera o uso). Ordenar segue bloqueado: moveria linhas
    # de formulas protegidas.
    if not ws.auto_filter.ref:
        ws.auto_filter.ref = FAIXA_FILTRO_ITENS_PC
    ws.protection.autoFilter = False


def _validar_estrutura_itens_pc(wb) -> None:
    """Barreira contra regressao critica: itens_PC jamais pode sair esvaziada.

    Valida cabecalhos A1:L1 e a densidade de formulas da grade (C:L, ate a
    capacidade canonica de PCs — Etapa 26G). Se o template em disco for
    trocado por uma versao sem a estrutura homologada, a geracao falha
    explicitamente em vez de entregar o XLS.
    """
    ws = wb["itens_PC"]
    cabecalhos = [ws.cell(1, c).value for c in range(1, 13)]
    if cabecalhos != COLUNAS_ITENS_PC_OFICIAL:
        raise ValueError(
            "itens_PC invalida: cabecalhos A1:L1 divergem do modelo oficial "
            f"(encontrado: {cabecalhos})"
        )
    formulas = sum(
        1
        for row in ws.iter_rows(
            min_row=2, max_row=ULTIMA_LINHA_PCS, min_col=3, max_col=12
        )
        for cell in row
        if isinstance(cell.value, str) and cell.value.startswith("=")
    )
    if formulas < CAPACIDADE_PCS * 7:
        raise ValueError(
            f"itens_PC invalida: apenas {formulas} formulas na grade "
            f"C2:L{ULTIMA_LINHA_PCS} (estrutura esvaziada ou truncada)"
        )
    # Visao salva rolada (ex.: topLeftCell=AD1 com V:AC ocultas e sem grade)
    # faz a aba parecer completamente vazia no Excel — causa raiz do bug de
    # 17/07/2026. A visao deve sempre abrir em A1.
    tlc = ws.sheet_view.topLeftCell
    if tlc not in (None, "A1"):
        raise ValueError(
            f"itens_PC invalida: visao salva rolada para {tlc} — a aba "
            "abriria visualmente vazia; corrija o template (topLeftCell=A1)"
        )


# Coleta 12.11: somente geometria do Orientador; auxiliares J:L e resumo A:B fixos.
_CONTROLE_ORIENTADOR_COLUNAS = {"D": "A", "E": "D", "F": "E", "G": "F", "H": "G"}
_CONTROLE_ORIENTADOR_DESLOCAMENTO = 15


def _controle_orientador_ref(ref: str) -> str:
    """Remapeia uma referencia A1 local, preservando ancoras absolutas."""
    import re
    m = re.fullmatch(r"(\$?)([D-H])(\$?)(\d+)", ref)
    if not m or not 5 <= int(m[4]) <= 34:
        return ref
    return f"{m[1]}{_CONTROLE_ORIENTADOR_COLUNAS[m[2]]}{m[3]}{int(m[4]) + _CONTROLE_ORIENTADOR_DESLOCAMENTO}"


def _controle_orientador_formula(formula: str) -> str:
    """Atualiza somente operandos A1 locais; nao altera textos ou referencias externas."""
    from openpyxl.formula import Tokenizer

    tokens = Tokenizer(formula).items
    return "=" + "".join(
        ":".join(_controle_orientador_ref(p) for p in t.value.split(":"))
        if t.type == "OPERAND" and t.subtype == "RANGE" and "!" not in t.value
        else t.value
        for t in tokens
    )


def _reorganizar_orientador_controle(wb) -> None:
    from copy import copy
    ws = wb["CONTROLE"]
    if ws["D5"].value != "ORIENTADOR DA COLETA — O QUE PEDIR AO FISCAL":
        raise ValueError("Geometria original do Orientador nao reconhecida.")

    # Antes de mover, protege contra qualquer futura ocupacao da area de destino.
    def origem(c):
        return 5 <= c.row <= 34 and 4 <= c.column <= 8

    for row in ws.iter_rows(min_row=20, max_row=49, min_col=1, max_col=8):
        for c in row:
            if not origem(c) and (c.value is not None or
                    any(c.coordinate in m for m in ws.merged_cells.ranges) or
                    any(c.coordinate in dv for dv in ws.data_validations.dataValidation)):
                raise ValueError(f"Destino do Orientador ocupado: {c.coordinate}")

    alturas = {n: ws.row_dimensions[n].height for n in range(5, 35)}
    mesclas = [str(m) for m in ws.merged_cells.ranges
               if 5 <= m.min_row <= m.max_row <= 34
               and 4 <= m.min_col <= m.max_col <= 8]
    # Snapshot dos estilos e dos valores, antes de desfazer mesclas.
    from openpyxl.cell.cell import MergedCell
    dados = [(c.coordinate, c.value, copy(c._style), copy(c.comment), copy(c.hyperlink))
             for row in ws.iter_rows(min_row=5, max_row=34, min_col=4, max_col=8)
             for c in row if not isinstance(c, MergedCell)]
    for m in mesclas:
        ws.unmerge_cells(m)
    for row in range(5, 35):
        for col in range(4, 9):
            ws._cells.pop((row, col), None)

    # As formulas nas auxiliares ocultas referem-se aos novos campos,
    # mas suas coordenadas J:L permanecem intactas.
    for c in list(ws._cells.values()):
        if c.column in (10, 11, 12) and c.data_type == "f" and isinstance(c.value, str):
            nova = _controle_orientador_formula(c.value)
            if nova != c.value:
                c.value = nova
    for coord, valor, estilo, comentario, link in dados:
        c = ws[_controle_orientador_ref(coord)]
        c.value = _controle_orientador_formula(valor) if isinstance(valor, str) and valor.startswith("=") else valor
        c._style = estilo
        if comentario is not None:
            c.comment = comentario
        if link is not None:
            c.hyperlink = link

    for m in mesclas:
        ini, fim = m.split(":")
        ini, fim = _controle_orientador_ref(ini), _controle_orientador_ref(fim)
        # A ultima coluna H original ocupa G:H no novo quadro.
        if m.split(":")[1].startswith("H"):
            fim = "H" + fim[1:]
        ws.merge_cells(f"{ini}:{fim}")

    # A:C forma a coluna larga de rotulos; D:G mantem os quatro ciclos contiguos.
    for linha in (22, 23, 24, 25, 26, 31, *range(32, 39)):
        ws.merge_cells(start_row=linha, start_column=1, end_row=linha, end_column=3)
    for linha, altura in alturas.items():
        novo = ws.row_dimensions[linha + 15]
        novo.height = altura if altura is not None else 24
        novo.hidden = False
    ws.row_dimensions[19].height = 12
    for linha in range(41, 50):
        ws.row_dimensions[linha].height = 24

    # Preserva integralmente as regras de validacao, mudando somente a faixa.
    for dv in ws.data_validations.dataValidation:
        antigo = str(dv.sqref)
        if antigo in ("E8", "E9", "E11:H11"):
            dv.sqref = ":".join(_controle_orientador_ref(p) for p in antigo.split(":"))

    # O codigo de status continua em J17:J23; a ancora relativa parte de J17.
    for faixa in list(ws.conditional_formatting):
        if str(faixa.sqref) == "E17:E23":
            regras = list(faixa.rules)
            del ws.conditional_formatting[str(faixa.sqref)]
            for regra in regras:
                ws.conditional_formatting.add("D32:D38", regra)


def _garantir_historico_valor_contratual(wb) -> None:
    """Bloco documental opcional ao lado do resumo; sem formulas financeiras."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import FormulaRule

    ws = wb["CONTROLE"]
    for row in ws.iter_rows(min_row=5, max_row=12, min_col=4, max_col=8):
        for cell in row:
            if cell.value is not None or any(cell.coordinate in m for m in ws.merged_cells.ranges):
                raise ValueError("Area opcional CONTROLE!D5:H12 ocupada.")
            if any(cell.coordinate in dv for dv in ws.data_validations.dataValidation):
                raise ValueError("Validacao existente na area opcional CONTROLE!D5:H12.")

    borda = Side(style="thin", color="D7E0E7")
    for cell in ws[5][3:8]:
        cell.fill = PatternFill("solid", fgColor="DCE8F0")
    ws.merge_cells("D5:H5")
    ws["D5"] = "HISTÓRICO DO VALOR CONTRATUAL (OPCIONAL)"
    ws["D5"].font = Font(name="Calibri", size=11, bold=True, color="25465C")
    ws["D5"].alignment = Alignment(vertical="center", indent=1)

    for linha, rotulo in (
        (7, "Houve alteração anterior do valor contratual?"),
        (8, "Último valor total formalizado (R$)"),
        (9, "Instrumento de referência (opcional)"),
    ):
        for cell in ws[linha][3:8]:
            cell.border = Border(bottom=borda)
        ws.merge_cells(start_row=linha, start_column=4, end_row=linha, end_column=6)
        rot = ws.cell(linha, 4, rotulo)
        rot.font = Font(name="Calibri", size=11, color="25465C")
        rot.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
        cel = ws.cell(linha, 7)
        cel.fill = PatternFill("solid", fgColor="FFF4D6")
        cel.protection = Protection(locked=False)
        cel.alignment = Alignment(vertical="center", wrap_text=True, indent=1)
        ws.cell(linha, 8).fill = PatternFill("solid", fgColor="FFF4D6")
        ws.merge_cells(start_row=linha, start_column=7, end_row=linha, end_column=8)
    ws["G8"].number_format = '"R$" #,##0.00;[Red]-"R$" #,##0.00'
    ws["G9"].number_format = "@"
    ws.merge_cells("D10:H12")
    ws["D10"] = "Não: utiliza a base original, se disponível. Sim: informe o último valor global formalizado. Em branco: segue sem comparação."
    ws["D10"].font = Font(name="Calibri", size=10, italic=True, color="536675")
    ws["D10"].alignment = Alignment(wrap_text=True, vertical="center", indent=1)
    escolha = DataValidation(type="list", formula1='"Sim,Não"', allow_blank=True, showErrorMessage=True)
    escolha.error = "Selecione Sim, Não ou deixe em branco."
    ws.add_data_validation(escolha)
    escolha.add(ws["G7"])
    valor = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True, showErrorMessage=True)
    valor.error = "Informe um valor positivo ou deixe em branco."
    ws.add_data_validation(valor)
    valor.add(ws["G8"])
    ws.conditional_formatting.add("G8:H9", FormulaRule(
        formula=['$G$7<>"Sim"'], fill=PatternFill("solid", fgColor="EEEEEE")
    ))


def obter_coleta_oficial_bytes() -> bytes:
    """Retorna o novo XLS Coleta oficial em branco (estrutura integral).

    Carrega o template oficial com data_only=False (formulas preservadas)
    e limpa apenas os dados demonstrativos das celulas de entrada.
    """
    if not TEMPLATE_COLETA_OFICIAL.exists():
        raise FileNotFoundError(
            f"Template oficial nao encontrado: {TEMPLATE_COLETA_OFICIAL}"
        )
    wb = load_workbook(TEMPLATE_COLETA_OFICIAL, data_only=False)

    # 29C.1: a nova visao operacional e criada em runtime. Isso preserva o
    # template binario homologado e impede que artefatos XLSX entrem no Git.
    from _ciclo_em_execucao import garantir_aba_ciclo_em_execucao
    garantir_aba_ciclo_em_execucao(wb, limpar_entradas=True)

    faltantes = [a for a in ABAS_COLETA_OFICIAL if a not in wb.sheetnames]
    if faltantes:
        raise ValueError(
            f"Template oficial invalido; abas ausentes: {', '.join(faltantes)}"
        )

    _limpar_residuos(wb)
    _garantir_dropdown_metodo(wb)
    _garantir_dropdown_ajuste_tipo(wb)
    _garantir_formulas_cronologia_execucao(wb)
    _garantir_fator_historico_desacoplado(wb)
    _garantir_completude_abertura_temporal(wb)
    _garantir_base_fisica_c0_temporal(wb)
    _garantir_cinza_nao_aplicavel_visivel(wb)
    _garantir_orientacao_novo_item_por_aditivo(wb)
    _validar_estrutura_itens_pc(wb)
    _garantir_apresentacao_retroativos_e_aditivos(wb)
    _garantir_base_economica_vu_aditivos(wb)
    _garantir_historico_vu_base_economica(wb)
    _garantir_gate_vta_alertas_aditivos(wb)
    _garantir_retro_zero_e_referencias_temporais(wb)
    # 12.14: precluso/antes do início do efeito preserva o fator anterior.
    from _fator_anterior_preservado import instalar_fator_anterior
    instalar_fator_anterior(wb)
    _garantir_destaque_novos_itens(wb)
    from _apresentacao_pc_xls import garantir_apresentacao_pc
    garantir_apresentacao_pc(wb)
    _garantir_colunas_tecnicas_itens_pc_ocultas(wb)
    _garantir_protecao_formulas_itens_pc(wb)
    _validar_validacoes_aditivos_criticas(wb)
    _garantir_visibilidade_abas_resultados(wb)
    from _conferencias_execucao import aplicar_conferencias
    aplicar_conferencias(wb)
    registrar_versoes_coleta(wb)
    _reorganizar_orientador_controle(wb)
    _garantir_historico_valor_contratual(wb)
    from _coleta_pagamento_pendente import aplicar_pagamento_pendente
    aplicar_pagamento_pendente(wb)
    from _guia_visual_vta import aplicar_guia_e_orientacao_vta
    aplicar_guia_e_orientacao_vta(wb)
    from _previa_vta_formalizado import aplicar_previa_base_formalizada
    aplicar_previa_base_formalizada(wb)
    from _conferencia_vta_financeiro import aplicar_conferencia_financeira
    aplicar_conferencia_financeira(wb)
    from _fotografias_economicas import aplicar_fotografias_economicas
    aplicar_fotografias_economicas(wb)
    from _pc_posicao_1214 import aplicar_prioridade_pc
    aplicar_prioridade_pc(wb)
    from _financeiro_pendente_1214 import aplicar_financeiro_pendente
    aplicar_financeiro_pendente(wb)
    from _pc_temporal_1214 import instalar_pc_temporal
    instalar_pc_temporal(wb)
    from _itens_posicao_1214 import aplicar_prioridade_itens
    aplicar_prioridade_itens(wb)
    from _classificacao_economica import aplicar_comprometido_comum
    aplicar_comprometido_comum(wb)
    from _integracao_vta_incremental import instalar_vta_incremental
    instalar_vta_incremental(wb)
    from _impacto_reajuste_ciclo import instalar_impactos
    instalar_impactos(wb)
    from _vta_referencia_financeiro_segura import instalar_referencia_segura
    instalar_referencia_segura(wb)
    # 12.33: travas econômicas (E1 saldo sem fonte, E3/E4 efeito parcial; A2/A4).
    from _travas_economicas_1233 import instalar_travas_economicas
    instalar_travas_economicas(wb)
    # 12.36: Financeiro com acréscimos/supressões — prova específica dos
    # movimentos na posição física (sem a prévia gráfica que exclui aditivos).
    from _financeiro_aditivos_1236 import instalar_financeiro_aditivos
    instalar_financeiro_aditivos(wb)
    # 12.36: resoluções E3 (PCs), E4/E6 (Itens) e E7 com evidência temporal e
    # quantitativa explícita; sem ela, as travas 12.33 continuam bloqueando.
    from _travas_temporais_1236 import instalar_travas_temporais
    instalar_travas_temporais(wb)
    # 12.36 (RP-1): o retroativo potencial de PCs integra o VTA uma única vez —
    # o já contemplado na valorização atualizada do ciclo vigente não é somado
    # de novo; o apurado continua demonstrado e destacado.
    from _potencial_pc_cobertura_1236 import instalar_cobertura_potencial_pc
    instalar_cobertura_potencial_pc(wb)
    # 12.36: com o VTA fechado, a composição não exibe parcelas não comprovadas.
    from _apresentacao_bloqueio_1236 import instalar_apresentacao_bloqueio
    instalar_apresentacao_bloqueio(wb)
    from _guia_visual_vta import finalizar_painel_visual
    finalizar_painel_visual(wb)
    # Coleta 12.16: cabeçalho D66 ocupa duas linhas; preservar altura maior.
    ws_resultados = wb["RESULTADOS"]
    ws_resultados.row_dimensions[66].height = max(ws_resultados.row_dimensions[66].height or 0, 30)
    from _terminologia_apresentacao import padronizar_textos_coleta
    padronizar_textos_coleta(wb)
    # 12.36: orientações ao fiscal (mensagens de entrada, caixa do Financeiro) e
    # título de aditivos!G — última etapa, depois das conferências do template.
    from _orientacoes_fiscal_1236 import instalar_orientacoes_fiscal
    instalar_orientacoes_fiscal(wb)
    # 12.37 (R7): rótulos de dedução nas superfícies visíveis; as fórmulas
    # continuam aceitando os rótulos anteriores. Última etapa textual.
    from _terminologia_deducao import aplicar_terminologia_deducao
    aplicar_terminologia_deducao(wb)
    from _apresentacao_bloqueio_1236 import instalar_referencias_saldo
    instalar_referencias_saldo(wb)
    # 12.38 / Coleta 12.19: conferência econômica, referências temporais,
    # valores hipotéticos fora da apresentação e terminologia. Última camada.
    from _apresentacao_1238 import aplicar_apresentacao_1238
    aplicar_apresentacao_1238(wb)
    from _vta_corte_mensal import instalar_corte_mensal
    instalar_corte_mensal(wb)
    # 12.42: a prova oficial (BD7/BH4/BH5) deixa de ler a prévia de GRAFICOS.
    from _vta_financeiro_sem_graficos import instalar_referencia_sem_graficos
    instalar_referencia_sem_graficos(wb)
    # 12.43 / Coleta 12.24: precisão integral das quantidades, motivo do saldo
    # indisponível e possível inversão, bloco opcional do Financeiro e, por
    # último, a separação visual do CONTROLE (desloca referências).
    from _precisao_quantidades import instalar_precisao_quantidades
    instalar_precisao_quantidades(wb)
    from _orientacao_saldos_1243 import instalar_orientacao_saldos
    instalar_orientacao_saldos(wb)
    from _confirmacao_cobertura_1243 import instalar_confirmacao_cobertura
    instalar_confirmacao_cobertura(wb)
    from _confirmacao_deducao_1243 import instalar_confirmacao_deducao
    instalar_confirmacao_deducao(wb)
    from _abertura_intermediaria_1243 import instalar_abertura_intermediaria
    instalar_abertura_intermediaria(wb)
    from _conferencia_mr_1243 import instalar_conferencia_mr
    instalar_conferencia_mr(wb)
    from _financeiro_complementar_1243 import instalar_financeiro_complementar
    instalar_financeiro_complementar(wb)
    from _conferencia_fiscal_1243 import instalar as instalar_conferencia_fiscal
    instalar_conferencia_fiscal(wb)
    from _quadros_execucao_vta import instalar as instalar_comparativo
    instalar_comparativo(wb)
    # 12.44 / Coleta 12.25: continuidade dos reajustes já formalizados.
    from _continuidade_1244 import instalar as instalar_continuidade
    instalar_continuidade(wb)
    from _layout_controle_1243 import separar_orientador
    separar_orientador(wb)
    # 12.45 / Coleta 12.26: retroativo de Itens igual ao de _retroativo_itens. Depois do deslocamento do
    # Orientador, porque os dois campos condicionais ocupam a linha que ele libera.
    from _consolidacao_1245 import instalar as instalar_consolidacao
    instalar_consolidacao(wb)
    if wb.sheetnames != ABAS_COLETA_GERADA:
        raise ValueError("Ordem das abas da Coleta gerada inesperada.")

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True

    saida = BytesIO()
    from _posicao_fisica_1243 import destacar_alertas
    destacar_alertas(wb)
    wb.save(saida)
    return _preservar_extensoes_x14(
        TEMPLATE_COLETA_OFICIAL.read_bytes(), saida.getvalue()
    )


def _mapa_xml_planilhas(pacote: zipfile.ZipFile) -> dict[str, str]:
    ns = {
        "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
        "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    }
    raiz = ElementTree.fromstring(pacote.read("xl/workbook.xml"))
    relacoes = ElementTree.fromstring(
        pacote.read("xl/_rels/workbook.xml.rels")
    )
    destinos = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in relacoes
    }
    resultado: dict[str, str] = {}
    planilhas = raiz.find("m:sheets", ns)
    if planilhas is None:
        return resultado
    for planilha in planilhas:
        rel_id = planilha.attrib[
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        ]
        destino = destinos[rel_id].lstrip("/")
        if not destino.startswith("xl/"):
            destino = posixpath.normpath(posixpath.join("xl", destino))
        resultado[planilha.attrib["name"]] = destino
    return resultado


def _preservar_extensoes_x14(origem: bytes, destino: bytes) -> bytes:
    """Restaura extensoes x14 homologadas removidas pelo openpyxl.

    Somente o ``extLst`` da mesma planilha e transplantado. O restante do XML
    continua sendo exatamente o arquivo gerado, inclusive formulas e valores.
    Se aparecer uma extensao concorrente no destino, o fluxo falha fechado em
    vez de tentar combinar estruturas OOXML de modo especulativo.
    """
    padrao_ext = re.compile(rb"<extLst(?:\s[^>]*)?>.*?</extLst>", re.DOTALL)
    with zipfile.ZipFile(BytesIO(origem)) as pacote_origem, zipfile.ZipFile(
        BytesIO(destino)
    ) as pacote_destino:
        mapa_origem = _mapa_xml_planilhas(pacote_origem)
        mapa_destino = _mapa_xml_planilhas(pacote_destino)
        substituicoes: dict[str, bytes] = {}
        for nome, caminho_origem in mapa_origem.items():
            xml_origem = pacote_origem.read(caminho_origem)
            extensoes = [
                bloco for bloco in padrao_ext.findall(xml_origem)
                if b"x14:" in bloco
            ]
            if not extensoes:
                continue
            if len(extensoes) != 1 or nome not in mapa_destino:
                raise ValueError(
                    f"Extensao x14 nao preservavel de forma univoca: {nome}"
                )
            caminho_destino = mapa_destino[nome]
            xml_destino = pacote_destino.read(caminho_destino)
            if padrao_ext.search(xml_destino):
                raise ValueError(
                    f"Extensao OOXML concorrente no destino: {nome}"
                )
            fechamento = b"</worksheet>"
            if fechamento not in xml_destino:
                raise ValueError(f"XML de planilha invalido no destino: {nome}")
            substituicoes[caminho_destino] = xml_destino.replace(
                fechamento, extensoes[0] + fechamento, 1
            )

        if not substituicoes:
            return destino
        saida = BytesIO()
        with zipfile.ZipFile(saida, "w") as pacote_saida:
            for info in pacote_destino.infolist():
                pacote_saida.writestr(
                    info,
                    substituicoes.get(info.filename, pacote_destino.read(info.filename)),
                )
        return saida.getvalue()


def _data(valor: Any) -> date | None:
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto = str(valor or "").strip()
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%m/%Y"):
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            continue
    return None


def _numero_ciclo(valor: Any) -> int | None:
    match = re.search(r"\bC\s*([0-4])\b", str(valor or "").upper())
    return int(match.group(1)) if match else None


def _percentual(ciclo: dict[str, Any]) -> float | None:
    """Percentual OFICIAL do ciclo gravado em parametros!E.

    Toda a cadeia do XLS (fatores, historico_VU, itens, financeiro,
    RESULTADOS) deriva de parametros!E; por isso o valor sai daqui SEMPRE
    fechado em 2 casas (regra petrea), inclusive quando o payload so traz a
    variacao bruta ou o fator. Idempotente para payloads ja oficiais.
    Negativo pendente (percentual_aplicado=None) permanece ``None``.
    """
    return percentual_oficial_do_payload(ciclo)


def normalizar_dados_calculadora(dados: dict[str, Any] | None) -> dict[str, Any]:
    """Adapta o estado atual das Calculadoras ao gerador do modelo oficial."""
    origem = dict(dados or {})
    fornecidos: dict[int, dict[str, Any]] = {}
    for bruto in origem.get("ciclos") or []:
        if not isinstance(bruto, dict):
            continue
        numero = _numero_ciclo(bruto.get("ciclo") or bruto.get("Ciclo"))
        if numero is not None and numero > 0:
            fornecidos[numero] = bruto
    if not fornecidos:
        raise ValueError("A Calculadora não informou nenhum ciclo entre C1 e C4.")

    data_base = _data(origem.get("data_base") or origem.get("data_base_original"))
    # JANELA DO REAJUSTE (parametros!C:D) — REGRA PETREA DA ETAPA 31.
    # A ancora inicial e tomada UMA unica vez (marco explicito do ciclo mais
    # antigo, senao a janela do indice desse ciclo, senao a data-base
    # original). O inicio do ciclo seguinte decorre da ancora financeira:
    #
    #   DATA_INICIO(Cn+1) = COMPETENCIA(INICIO_EFEITO_FINANCEIRO(Cn)) + 12m
    #
    # nunca ANTES do marco teorico (DATA_INICIO(Cn) + 12m) — o retardo dos
    # efeitos so POSTERGA o proximo reajuste, jamais o antecipa. Ciclo sem
    # inicio de efeito (ex.: precluso sem acordo) usa o fallback teorico
    # (+12m), sem inventar ancora financeira. TODA janela C:D tem EXATAMENTE
    # 12 competencias: DATA_FIM(Cn) = DATA_INICIO(Cn) + 12m - 1 dia, SEMPRE.
    # O retardo NUNCA alonga o proprio ciclo; ele desloca o INICIO do ciclo
    # seguinte, o que pode abrir um INTERVALO INTENCIONAL entre DATA_FIM(Cn)
    # e DATA_INICIO(Cn+1). Esse intervalo NAO e erro e NAO e preenchido: as
    # competencias nele apenas ainda nao pertencem a nenhuma janela de
    # reajuste — a execucao contratual segue a cronologia fixa de 12 meses
    # (conceito independente; ver calendario cronologico da execucao).
    # A janela do indice (data_base/periodo_inicio dos ciclos seguintes) segue
    # sem participar da materializacao. A DATA DE PAGAMENTO nunca participa.
    ancora_numero: int | None = None
    ancora_inicio: date | None = None
    for numero in sorted(fornecidos):
        inicio = _data(fornecidos[numero].get("data_inicio")
                       or fornecidos[numero].get("inicio_ciclo"))
        if inicio:
            ancora_numero, ancora_inicio = numero, inicio.replace(day=1)
            break
    if ancora_inicio is None:
        # Sem marco explicito, a ancora e a janela do indice do ciclo MAIS
        # ANTIGO informado: so nele a janela coincide com o aniversario
        # contratual. A janela dos ciclos SEGUINTES jamais e consultada.
        primeiro = min(fornecidos)
        janela = _data(fornecidos[primeiro].get("data_base")
                       or fornecidos[primeiro].get("periodo_inicio"))
        if janela is not None:
            ancora_numero = primeiro
            ancora_inicio = janela.replace(day=1) + relativedelta(months=12)
        elif data_base is not None:
            ancora_numero = primeiro
            ancora_inicio = (
                data_base.replace(day=1) + relativedelta(months=12 * primeiro)
            )
    if ancora_inicio is None:
        raise ValueError("Não foi possível identificar a data-base dos ciclos da Calculadora.")

    ultimo = max(fornecidos)

    def _efeito_competencia(numero: int) -> date | None:
        """Inicio dos efeitos financeiros do ciclo, normalizado a competencia.

        O dia exato do pedido pertence a admissibilidade; para o regime
        financeiro e para o interregno vale o PRIMEIRO DIA do mes.
        """
        bruto = fornecidos.get(numero) or {}
        efeito = _data(
            bruto.get("inicio_efeito_financeiro")
            or bruto.get("financeiro_inicio")
            or bruto.get("inicio_financeiro")
        )
        return efeito.replace(day=1) if efeito else None

    inicios: dict[int, date] = {ancora_numero: ancora_inicio}
    for numero in range(ancora_numero + 1, ultimo + 1):
        teorico = inicios[numero - 1] + relativedelta(months=12)
        efeito_anterior = _efeito_competencia(numero - 1)
        candidato = (
            efeito_anterior + relativedelta(months=12)
            if efeito_anterior is not None else teorico
        )
        inicios[numero] = max(candidato, teorico)
    for numero in range(ancora_numero - 1, -1, -1):
        # Ciclos anteriores a ancora nao carregam inicio de efeito proprio:
        # blocos teoricos de 12 meses para tras (comportamento preservado).
        inicios[numero] = inicios[numero + 1] - relativedelta(months=12)

    # Ciclo historico informado SOMENTE no contexto contratual anterior (ex.:
    # analise de C2 com C1 ja formalizado): o percentual entra na cadeia do
    # XLS (parametros!E -> F historico) e sempre OFICIAL, nunca bruto.
    contexto = origem.get("contexto_contratual_anterior") or {}
    ciclo_contexto = _numero_ciclo(contexto.get("ultimo_ciclo_concedido"))
    percentual_contexto = percentual_contexto_oficial(contexto)

    ciclos = []
    for numero in range(1, ultimo + 1):
        bruto = fornecidos.get(numero, {})
        inicio = inicios[numero]
        # Janela de EXATAMENTE 12 competencias; eventual retardo do reajuste
        # seguinte abre um intervalo intencional, jamais alonga esta janela.
        fim = inicio + relativedelta(months=12) - relativedelta(days=1)
        objeto_atual = bool(
            numero in fornecidos
            and bruto.get("objeto_analise_atual", not bruto.get("ciclo_ja_concedido", False))
        )
        ciclos.append({
            **bruto,
            "ciclo": f"C{numero}",
            "data_inicio": inicio,
            "data_fim": fim,
            "data_pedido": _data(bruto.get("data_pedido")),
            # ETAPA 48 — fotografia fisica exata ja decidida pela
            # Calculadora. Viaja em paralelo a cadeia mensal: preserva
            # dia/mes/ano e NUNCA sofre replace(day=1) nem realimenta
            # data_inicio/janelas. Payload sem o campo -> None (o gerador
            # aplica o fallback para data_inicio ao preencher parametros!I).
            "data_abertura_fisica_exata": _data(bruto.get("data_abertura_fisica_exata")),
            "proxima_data_reajuste": _data(bruto.get("proxima_data_reajuste")),
            # Data final ja decidida pela Calculadora, normalizada a
            # COMPETENCIA (dia 1). O gerador apenas a propaga; nao recria
            # tempestividade, negociacao ou excecoes.
            "inicio_efeito_financeiro": _efeito_competencia(numero),
            "percentual": (
                percentual_contexto
                if numero not in fornecidos and numero == ciclo_contexto
                else _percentual(bruto)
            ),
            "possui_efeito_financeiro": "Sim" if objeto_atual else "Não",
            "situacao": bruto.get("situacao_aplicada") or bruto.get("situacao") or "",
            # Apresentacao TEMPESTIVO*: flag interna (a exibicao usa o
            # asterisco; formulas e motores nunca dependem dele).
            "efeito_financeiro_retardado": bool(
                bruto.get("efeito_financeiro_retardado")
            ),
        })

    marco_inicial = data_base or inicios.get(0) or min(inicios.values())
    data_corte = _data(origem.get("data_corte")) or max(c["data_fim"] for c in ciclos)
    return {
        **origem,
        "ok": True,
        "modo_origem": origem.get("modo_origem") or origem.get("origem") or origem.get("tipo") or "Calculadora",
        "data_base": marco_inicial,
        "data_corte": data_corte,
        "ciclo_vigente": f"C{ultimo}",
        "ciclos": ciclos,
    }


# Legibilidade da mensagem fiscal de novo item (aditivos!M): dimensoes minimas
# funcionais; dimensoes maiores ja presentes no arquivo nunca sao reduzidas.
LARGURA_MINIMA_ADITIVOS_M = 45.0
ALTURA_MINIMA_LINHAS_ADITIVOS = 45.0
ULTIMA_LINHA_ORIENTACAO_ADITIVOS = 200


def garantir_formatacao_orientacao_aditivos(wb) -> None:
    """Garante a mensagem fiscal integralmente legivel na coluna CHECK.

    Reaplica WrapText e dimensoes minimas no workbook FINAL gerado/migrado,
    protegendo contra linhagens de arquivo anteriores a 26H.2 em que a
    formatacao do template nao existia. CHECK = aditivos!O na Coleta 12.1 e
    aditivos!M nas anteriores (o nome da constante de largura e historico).
    """
    if "aditivos" not in wb.sheetnames:
        return
    ws = wb["aditivos"]
    letra_check = colunas_aditivos(ws)["check"]
    dim = ws.column_dimensions[letra_check]
    if not dim.width or dim.width < LARGURA_MINIMA_ADITIVOS_M:
        dim.width = LARGURA_MINIMA_ADITIVOS_M
    from copy import copy as _copy
    coluna_check = indice_coluna(letra_check)
    for row in range(2, ULTIMA_LINHA_ORIENTACAO_ADITIVOS + 1):
        celula = ws.cell(row=row, column=coluna_check)
        if not celula.alignment.wrap_text:
            alinhamento = _copy(celula.alignment)
            alinhamento.wrapText = True
            celula.alignment = alinhamento
        altura = ws.row_dimensions[row]
        if not altura.height or altura.height < ALTURA_MINIMA_LINHAS_ADITIVOS:
            altura.height = ALTURA_MINIMA_LINHAS_ADITIVOS


def gerar_coleta_oficial_preenchida(dados_calculadora: dict[str, Any] | None) -> bytes:
    """Gera o XLS oficial; preenche marcos quando a Calculadora tem dados."""
    base = obter_coleta_oficial_bytes()
    if not (dados_calculadora or {}).get("ciclos"):
        return base
    from _gerador_masterfile import gerar_masterfile_preenchido

    preenchida = gerar_masterfile_preenchido(
        normalizar_dados_calculadora(dados_calculadora),
        base,
    )
    return _preservar_extensoes_x14(base, preenchida)
