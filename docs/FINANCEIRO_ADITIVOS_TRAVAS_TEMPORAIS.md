# Issue #218 — Financeiro com aditivos e travas E3, E4, E6 e E7 (Cl8us 12.36 / Coleta 12.17)

Base congelada: Cl8us 12.35 / Coleta 12.16, `b786e2dfe13ddd8f160c7eb775bee0b4d3ee50c4`.
Branch exclusiva: `feat/vta-financeiro-aditivos-travas-temporais`. Sem merge, sem publicação,
sem alterar a `main`. Entrega: um único PR em rascunho, sujeito à auditoria independente.

Restrições: preservar percentuais (2 casas de p.p.), admissibilidade, regras originais de
apuração, arredondamento do VU, leiaute e comportamentos homologados. Sem C5/C6/Cn.
Na falta de dados para cálculo seguro, manter a trava e registrar a pendência.

## Princípio de desenho

Nenhum motor paralelo. As travas 12.33 continuam sendo as guardiãs: cada uma ganhou uma
condição de escape que só é verdadeira quando a **prova 12.36** existe
(`MEMORIA_RESULTADOS!BI*`). Sem prova, as fórmulas reproduzem exatamente o ramo 12.35
(o ramo homologado é sempre o último argumento do `IF` de envolvimento). O Python só
reconhece uma resolução quando a avalia de forma independente a partir das entradas **e**
o cache do Excel indica a mesma resolução; divergência fecha o VTA (`T1236`).

| Camada | Arquivo | Marcador |
|---|---|---|
| F1 — Financeiro com acréscimos/supressões | `_financeiro_aditivos_1236.py` | `MEMORIA_RESULTADOS!BH1 = FIN_ADITIVOS_POSICAO_1236` |
| E3/E4/E6‑Itens/E7 | `_travas_temporais_1236.py` | `MEMORIA_RESULTADOS!BI1 = TRAVAS_TEMPORAIS_1236` |
| Escapes nas travas | `_travas_economicas_1233.py` (BF3, BF4, BF9; BG estendida) | — |
| Espelho Python | `auditar_travas(..., resolucoes=)`, `_motor_composicao_vta` (E3), leitor (E7) | — |

## Regras econômicas novas

**F1 — Financeiro com aditivos.** A referência segura (BD7) passa a aceitar a posição física
com aditivos quando: todos os registros de `aditivos` são válidos (AO), a quantidade líquida de
cada item entre a fotografia e a posição confere com `CICLO_EM_EXECUCAO!I` (AP/AL18), há
confirmação expressa `financeiro!R77 = "Sim"`, não há ajuste monetário manual, VTA manual,
complemento, alerta de aditivo, nem item novo com base econômica posterior a C0. Demais provas
de BD7 (cobertura, identidade A1, execução = D20 + B21) preservadas, sem a prévia gráfica
`GRAFICOS!J65`, que exclui qualquer aditivo. Composição inalterada: `B26 = D20 + B21 + D35`.

**E3 — PCs, consumo do ciclo vigente antes do início do efeito.** Entrada nova
`itens_Remanesc!BP` (quantidade por item, zero explícito). Valorização:
`ROUND((D − q)·VU_k, 2) + ROUND(q·VU_{k−1}, 2)` (posição, `T50`) ou
`ROUND(VU_k·(A − q), 2) + ROUND(q·VU_{k−1}, 2)` (abertura, `T23`; `RESULTADOS_DETALHE!B36`
quando a posição existe mas não é adotada). `VU_{k−1}` vem de `historico_VU` (fator adquirido,
preclusão conservando o fator anterior). Exige: efeito posterior à abertura e não posterior ao
corte nem à data da posição; nenhum efeito de ciclo anterior após a abertura; quantidade para
todos os itens, `0 ≤ q ≤ consumo medido` (ou `≤ abertura`); `CONTROLE!G29 ≠ "Sim"`; no ramo da
abertura, nenhum aditivo posterior ao corte (aditivos entre a abertura e o corte já integram a
abertura ajustada); zero informado com PC anterior ao efeito é contradição.

**E4 — Itens Consumidos, ciclo com efeito posterior ao início da janela.** Entradas novas
`itens_Consumidos!AQ:AT` (QTD de C1..C4 consumida antes do efeito). Valor do ciclo:
`ROUND((Q − pre)·C·U_k, 2) + ROUND(pre·C·U_{k−1}, 2)`. Exige, por ciclo: quantidades para todos
os itens, `0 ≤ pre ≤ Q`, efeito ≤ corte, nenhum efeito anterior depois do início da janela, sem
camada de ajustes/pendência monetária. Ciclo sem risco não muda.

**E6 — Itens com novo item de VU já reajustado (base Ck > C0).** Valor do ciclo do novo item:
`ROUND(Q·C·U_k/U_base, 2)` (antes do efeito: `U_{max(k−1, base)}/U_base`). Exige saldo medido
oficial (`BB2 = 1`, que já valoriza por `historico_VU` com base), um único registro de novo item
por item, nenhum consumo antes do ciclo‑base, aditivos válidos, sem modalidade de pagamento,
ajuste ou pendência.

**E7 — quantidade contratada.** Estado por linha (`BG`): `OK` (já é a vigente),
`RECONSTRUIDO` (é a original e todos os aditivos são válidos) ou `ERRO` (qualquer outro valor —
bloqueia como na 12.33). A vigente (`MEMORIA_RESULTADOS!BN`) = original + acréscimos −
supressões até o corte, usada por **todos** os consumidores (`itens_Consumidos!D/Q/V`,
`MEMORIA_RESULTADOS!AH/BA/B33/L54:L252`) e pelo leitor Python (`aplicar_qtd_vigente`).

## Invariantes (verificados no gate)

1. Sem a evidência nova, nenhuma célula muda de valor (ramo 12.35 intacto; casos históricos).
2. Nenhum reajuste antes do efeito: `VTA_ingênuo − VTA_emitido = Σ q_antes·(VU_k − VU_anterior)`.
3. Preclusão conserva o fator anterior (E4R_S2: C2 precluso).
4. Sem dupla contagem: `C23 = B86 − (B83 + B84 + B85) = 0` em todo VTA emitido; aditivo
   entra uma única vez (quantidade vigente).
5. Conservação: `Σ (contratado vigente − consumido)·VU0 = C33` e posição × declarado (`BA = 0`).
6. Saldo zero ≠ ausência ≠ contradição: zero informado emite (S8, `BF2 = OK`); ausência
   bloqueia (E3_S3_pc, E4_S3_itens); contradição bloqueia (E3N_*, E4N_*, E7N_*).
7. Excel × Python × RESULTADOS × documentos convergem ou fecham juntos (convergência).
8. Percentuais idênticos à produção congelada (gate diferencial).

## Critérios de aceitação

- Excel nativo: `B26` = oráculo (±R$ 0,01) nos casos positivos; vazio e `BF5 = BLOQUEADO`
  nos negativos. Python: `valor_atualizado_contrato` idem.
- `RESULTADOS!C20 = VTA` e `C23 = 0`; retroativo (Financeiro/PCs) = oráculo.
- Regressão integral sem falha nova em relação à produção congelada.

## Mudanças de expectativa (fundamentadas)

| Teste | Antes | Depois | Fundamento |
|---|---|---|---|
| `E7_AD_acr_itens_qtd_original`, `E7_AD_sup_itens_qtd_original` | fechado | oráculo | Issue #218 (E7) e item 4 do pedido: reconstrução da quantidade vigente quando a informada é a original e os aditivos são válidos. Contradição continua fechando (`E7N_*`). |
| `E6_AD_novo_itens` | fechado | oráculo | Issue #218 (E6): consumo itemizado separado por base econômica. Financeiro/PCs continuam fechados. |
| `test_e6_retroativo_reconhecido_nao_publicado[E6_AD_novo_itens]` | BF9 BLOQUEADO | BF9 OK + BI4 | Idem; retroativo reconhecido segue não publicado (C9/E9 “—”). |
| Workflow do gate: 116 → 217 casos; 40 → 63 planilhas | — | — | 23 cenários novos e propriedades (B33 multi-item, saldo E3 documental); nenhum caso removido. |
| `test_coleta_pagamento_pendente::test_coleta_gerada_usa_formulas_e_protecao_do_bloco_novo`, `test_validacao_documental_pagamento_pendente::test_preserva_leiaute_coleta_1212` | `itens_Consumidos` com 42 colunas | 46 colunas, com cabeçalhos `QTD_CONS_C1..C4_ANTES_DO_EFEITO` e o mesmo padrão de entrada (largura 24, `FFF2CC`, desbloqueadas) | E4 (`AQ:AT`). AM:AP da 12.12 e todas as demais asserções preservadas. |
| `test_coleta_121_orientacao_abas_metodo::test_cabecalhos_e_grade_preservados` | `D2 = ROUND(B2*C2,2)` e validações `{Z2:Z6}` em template **e** Coleta gerada | Template: inalterado. Coleta gerada (marcador `BI1` exigido): `D2` lê `MEMORIA_RESULTADOS!$BN2`; validações `{Z2:Z6, B2:B200, AQ2:AT200}`, sendo `B2:B200` só orientação (`type=None`, sem erro) | E7 e E4. Congelamento `D2`, filtros, mesclagens, proteção e demais validações: idênticos (comprovado também por diff produção × candidata). |
| `test_coleta_121_orientacao_abas_metodo::test_geometria_cabe_no_gate_de_upload` | `itens_Consumidos` com 42 colunas | 46 colunas; `itens_Remanesc` com 68 (BP) | Limites de `_seguranca_xlsx.py` **inalterados** (arquivo idêntico a `b786e2d`): 68/100 colunas, área 255.048/500.000, maior aba 175.035/300.000. |
| `test_baseline_inventario_resultados::test_inventario_dos_testes_acoplados_esta_registrado` | inventário 12.35 | regravado pelo mecanismo oficial (`RESULTADOS_BASELINE_REGRAVAR=1`) | Resumo: arquivos 104 → 106 (`test_travas_temporais_1236.py`, `test_financeiro_aditivos_1236.py`), ocorrências 779 → 837, classes A 80 → 81, B 75 → 77, C 19 → 19, D 91 → 92, E 514 → 568. Nenhum arquivo removido do inventário. |
| Workflow do gate: 217 → 280 casos | — | — | Propriedade do selo do VTA e do upload oficial nos 63 cenários; nenhum caso removido. |

## QTD_REM_OFICIAL com vários itens (`MEMORIA_RESULTADOS!B33`) — corrigido

- **Causa.** A forma 12.35 aplica `N()` a intervalos dentro de `SUMPRODUCT`
  (`N(itens_Consumidos!$B$2:$B$200) − N(itens_Consumidos!$O$2:$O$200)`). `N(intervalo)` devolve
  só a primeira célula: o B33 somava apenas o item 1.
- **Extensão.** Todo Itens Consumidos com mais de um item, sem ajustes (`AL2 = 0`), com ou sem
  posição oficial (`B35 = B33` no ramo Itens). Defeito presente na produção 12.35 (caso histórico
  `A3_duplo` do gate) e já descrito em `tools/construir_fixtures_compat_coleta.py`.
- **Impacto econômico.** Nenhum: VTA e saldo (`C33 = SUM(V)`, `D33`, `D35`) somam por item.
- **Impacto documental.** A reconciliação XLS × Python acusa `DIVERGENCIA_RELEVANTE` em
  `QTD_REM_OFICIAL` (ex.: Excel 580 × Python 1.160 em `A3_duplo`; 580 × 675 com item novo) e bloqueia a
  formalização (Termo/Despacho) — bloqueio seguro, porém falso. Com E6/E7 resolvidas, todo Itens com
  item novo cairia nesse bloqueio.
- **Correção (localizada, mesma camada 12.36).** Coluna oculta `MEMORIA_RESULTADOS!BO` aplica a mesma
  regra célula a célula, `MAX(N(BN_r) − N(O_r), 0)`, e `B33 = ROUND(SUM(BO2:BO200), 2)`. Item único:
  idêntico por construção. A instalação só reescreve o B33 se ele estiver exatamente na forma 12.35.
  A proteção é mantida: divergência real continua bloqueando (reconciliação inalterada).
- **Testes.** Estrutura e recusa de forma não homologada (`test_travas_temporais_1236.py`);
  propriedade no gate: `B35 = Σ saldo físico do mundo` e reconciliação sem divergência em todo Itens
  emitido (`test_qtd_remanescente_oficial_soma_todos_os_itens`).

## Saldo documental da E3 pela abertura — corrigido (achado da convergência)

- **Achado.** Convergência documental, `E3R_S3_pc_abertura` (PCs, `T49 ≠ 1`): VTA igual nas três
  fontes (57.143,65), mas o saldo publicado pelo runtime (`remanescente_reajustado`: Termo, Despacho,
  WEB) era 44.596,52, contra `D35 = 44.573,12` no Excel. A execução exibida ficava 23,40 menor; o VTA,
  inalterado.
- **Causa.** O runtime documental (`_coleta_reajuste_documentos.py`) lia o resíduo da memória por
  ciclo, que reajusta a abertura inteira. A composição do VTA já usava a abertura corrigida pela E3
  (`e3["abertura"]`: consumo anterior ao efeito ao VU do ciclo anterior).
- **Extensão.** Só o ramo novo E3 pela abertura (PCs sem posição do ciclo vigente). Ramo pela posição,
  E4, E6, E7, F1 e todos os casos 12.35: sem achado.
- **Correção.** Com E3 resolvida pela abertura (Excel × Python sem divergência), o saldo publicado
  passa a ser `e3["abertura"]`, mas só quando coincide com `D35`. Se divergir, o saldo fica
  indisponível (fail-closed), sem voltar ao resíduo.
- **Teste.** `test_e3_saldo_documental_converge[E3R_*]` no gate:
  - `py.saldo = D35` e `VTA − saldo` iguais em Python e Excel;
  - na abertura, `D35` recomposto pelo oráculo a partir do mundo:
    `Σ VU_k·(A − q) + q·VU_anterior`.
  - Prova contrária: com o runtime anterior, só `E3R_S3_pc_abertura` falha.

## Selo do VTA `#VALUE!` em PCs pela abertura — defeito anterior, corrigido (autorizado na retomada)

- **Achado.** `MEMORIA_RESULTADOS!E26` = `#VALUE!` em `V2_pc_so_abertura` (produção 12.35,
  idêntico) e em `E3R_S3_pc_abertura` (candidata). Únicos 2 dos 63 cenários; em todos, `B45 = 0`.
- **Causa.** `AND(ISNUMBER($W$51),ROUND($W$51,2)=0)`: o `AND` do Excel e do LibreOffice avalia
  todos os argumentos, e `ROUND("")` gera erro quando `W51` é texto vazio (PCs com `T49 ≠ 1`).
  Só o E26 tem esse padrão (`W55` é sempre numérico: `ROUND(SUM(…))`).
- **Impacto anterior.** Econômico: nenhum (`B26`, `D35` e `C23` corretos). Documental:
  `RESULTADOS_DETALHE!H8 = REVISE`, Sumário rebaixa o VTA a prévia e a minuta de apostilamento
  fica desabilitada, sem nenhum requisito efetivamente faltante.
- **Correção (camada 12.36).** `ROUND(N($W$51),2)=0`, substituição exata e única; a instalação
  recusa um E26 fora da forma homologada (sem escrever nada). `N(número) = número`,
  `N(erro) = erro`, `N("") = 0` — e `ISNUMBER($W$51)` continua exigindo número: **ausência não
  vira zero**. Guarda por literal em `tests/_extensoes_coleta_1214.py` (`SUBSTITUICOES_1236`).
- **Prova no Excel nativo.**
  - Tabela‑verdade das fórmulas 12.35 × 12.36, lidas do gerador, em 4.123 combinações de
    `B4, B23, F16, F36, J44, B45, T49, T26, W51 ("", 0, ±0,004, 0,006, 5,72, −80,92, erro), W55`
    e ramos manuais/bloqueados. Resultado: 0 divergências de um esperado independente; 258 mudanças,
    **todas** onde a 12.35 dava erro com `W51` vazio; 0 promoções com `B45 > 0` e `W51` ausente;
    erro real em `W51` continua propagando.
  - Cenários reais, mesma Coleta nas duas formas do E26 (versão antiga × nova):
    - `V2_pc_so_abertura` e `E3R_S3_pc_abertura`: E26 vai para `CALCULADO — CONFERIR`; H8 e Python
      ficam `VALIDADO`; a minuta de apostilamento é habilitada; o VTA não muda.
    - Fronteiras `B45 > 0` (aditivo considerado, sem posição atual): vão para
      `CÁLCULO MANUAL REQUERIDO`; H8 fica `REVISE`; a minuta continua bloqueada.
    - Vizinhos `S1_pc`, `E3R_S3_pc_posicao`, `AD_acr_pc`, `V1_fin_so_posicao`, `S1_fin` e o
      negativo `E3_S3_pc`: idênticos nas duas formas.
- **Gate.** Nova propriedade `test_selo_do_vta_coerente_com_a_emissao` (63 casos): selo nunca é erro;
  VTA emitido ⇔ selo reconhecido ⇔ `H8 = VALIDADO`; Python = Excel; nenhum erro no upload oficial.
  Sobre as 63 planilhas já recalculadas, só os 2 casos acima violavam a propriedade. A convergência
  documental passa a acusar selo em erro e Sumário publicando VTA com selo não validado.

## Comparação com a produção congelada (12.35 / 12.16)

Os 63 cenários do gate foram gerados e recalculados no Excel nativo com o código de `b786e2d`
(`git archive`, harness com `CL8US_REPO`) e confrontados com a candidata:

- **Identidade metodológica: 63/63 iguais.**
  - `parametros!E2:E6`: percentuais;
  - `F2:F6`: fatores;
  - `G2:G6`: situação e admissibilidade;
  - `A2:A6`: computa;
  - `A11:F15`: quadro de apuração;
  - `historico_VU!C2:G3`: VU arredondado.
- **VTA (`B26`):** 47 idênticos; 16 liberados (produção fechada → candidata = oráculo,
  `|B26 − oráculo| = 0,00`). Nenhum VTA mudou de valor e nenhum caso foi fechado na candidata.
- **Demais diferenças, todas fundamentadas:**
  - `C23 = 0` e `BF5 = OK` nos 16 liberados;
  - `B35` em 4 casos de Itens multi-item (correção do B33):
    - `A3_duplo`: 580 → 1.160, reconciliação `DIVERGENCIA_RELEVANTE` → `CONCILIADO`;
    - `E6R`, `AD_novo_c0`: 580 → 675, `CONCILIADO`;
    - `E6N`: 580 → 675, continua `DIVERGENCIA_RELEVANTE` (item novo sem posição) e fechado.
- **Coleta em branco, célula a célula** (`_coleta_oficial.obter_coleta_oficial_bytes`, produção ×
  candidata).
  - **Abas idênticas:** mesmas abas, e `parametros`, `historico_VU`, `posicao_contratual`,
    `aditivos`, `financeiro`, `itens_PC`, `CICLO_EM_EXECUCAO`, `RESULTADOS`, `GRAFICOS` e
    `cobertura_temporal` sem nenhuma diferença.
  - **Diferenças, todas declaradas:**
    - `CONTROLE!B16:B17` (versão);
    - `MEMORIA_RESULTADOS`: `B33`, `BD7`, `BF3`/`BF4`/`BF9`, `T23`, `T50`, `AH`/`BA`/`BG2:200`,
      `L54:L252`, `BH:BO` (ocultas);
    - `RESULTADOS_DETALHE!B36`;
    - `itens_Consumidos`: `D/H/J/L/N/Q/V2:200`, cabeçalhos `AQ:AT` e validação sem restrição
      em `B2:B200` (só o prompt);
    - `itens_Remanesc!BP` (cabeçalho e validação decimal ≥ 0).
  - Nenhuma validação ou coluna oculta removida.

## Auditoria econômica dos módulos (retomada, 13/12/2026)

Módulos: `_financeiro_aditivos_1236`, `_travas_temporais_1236`, `_travas_economicas_1233`,
`_motor_composicao_vta`, `_conferencia_vta_financeiro`, `_leitor_masterfile_v10` e
`_coleta_reajuste_documentos`. Nenhum defeito econômico novo foi encontrado.

- **Parcelas, não só o total.** O gate confere:
  - retroativo `C9` = oráculo;
  - `C23 = 0`;
  - saldo da E3 = `D35` do oráculo;
  - E4 metamórfica;
  - conservação da E7;
  - `B35`.

  A WEB passou a conferir execução, ajustes e saldo separadamente (seção acima).
- **Dupla contagem de aditivos.**
  - F1 (`BH3`) exige `N263 = 0` e nenhum lançamento manual.
  - `N263` é o “Complemento histórico” manual (`RESULTADOS_DETALHE!C46:C50` com `G = "Sim"`), e
    não aditivo.
  - As escapatórias E3/E4/E6/E7 não o consultam, mas não abrem caminho novo de dupla contagem: o
    caminho de quantidade “OK” da 12.35 já admitia o mesmo.
  - Ajustes manuais `B24`/`B25` seguem tratados pelos status do selo.
- **Base de itens novos, temporalidade, quantidade original × vigente, consumo antes e depois do
  efeito, abertura × posição.** Cobertos pelas travas e cenários E3/E4/E6/E7 (positivos e
  negativos), todos iguais ao oráculo. No `_motor_composicao_vta`, a execução corrigida da E3
  substitui a não corrigida; ramo divergente fecha.
- **Ausência × zero.** Preservada: `ISNUMBER` no selo, cenários `*_zero`, e `BP`/`AQ:AT` vazios
  mantêm o ramo 12.35.
- **`A3_sem_posicao`, diferença de R$ 0,05: política homologada, não defeito.**
  - Execução idêntica (4.685,35).
  - Saldo: oráculo principal 580 × 11,56 = 6.704,80; saldo derivado 580 × 10,33 × 1,1190617717760
    = 6.704,7467 → 6.704,75. O VU não é arredondado no saldo derivado (política A6 da 12.34).
  - Produção = candidata = 11.390,10.
  - Não se altera a política de arredondamento.
- **Compatibilidade com Coletas anteriores.**
  - `COLETA_VERSOES_ACEITAS` só ganhou a 12.17; as 12.0–12.16 continuam aceitas.
  - Sem a evidência nova, as camadas 12.36 reproduzem a 12.35 célula a célula (invariante 1).

## Testes locais com Coletas reais fora do repositório — falha anterior, idêntica na produção

Os testes a seguir leem Coletas reais de 25 e 26/08/2026 numa pasta local (fora do repositório; no
CI são pulados):
- `test_fail_closed_vta_retroativo_ausente.py::test_d_*` (3);
- `test_formalizacao_compat_etapa3.py::test_caso_real_*` (2).

Os 5 testes falham **igualmente** em `b786e2d` e na candidata: VTA `None`, linhagem
`NAO_COMPATIBILIZADA`. A causa é a mesma nas duas árvores: trava C4 (“VTA Financeiro: pagamento em
competência alcançada pela fotografia de abertura…”) e linhagem de precisão anterior. As
expectativas desses testes antecedem a trava. Não há regressão da Issue #218, e o comportamento é
fail-closed. A revisão dessas expectativas fica fora do escopo.

## Pendências avaliadas (item 6) — bloqueio preservado

| Frente | Natureza | Fundamento | Para destravar |
|---|---|---|---|
| E6 em Financeiro | **Ausência de dado** | `financeiro` registra competência, ciclo e valor pago, sem item. A parcela paga do item novo (VU já em base Ck) não é identificável; ratear por quantidade física exigiria linha do tempo de consumo por item e competência, que o método não coleta. | Campo novo por competência (parcela do item novo ou valor por base econômica) — decisão de leiaute/negócio. |
| E6 em PCs | **Ausência de dado** | `itens_PC` registra número, data, ciclo e valor do PC, sem item. Mesma impossibilidade de separar a parcela já reajustada. | Discriminação do PC por item ou por base econômica — decisão de leiaute/negócio. |
| E3 com fonte temporal comum (`CONTROLE!G29 = "Sim"`) | **Insuficiência do motor e da prova** (reavaliada em 13/12/2026; solução **não localizada**) | Os dados bastam (BP + BO + posição). Mas a correção atravessa três camadas: (1) fórmula da execução do ciclo vigente em `MEMORIA_RESULTADOS!AY2:AY200` (`(D + BO)·VU_k` → `ROUND((D + BO − q)·VU_k, 2) + ROUND(q·VU_{k−1}, 2)`) e condição `q ≤ D + BO` em `BI2`; (2) espelho e validador do motor PC temporal 12.14 (`_pc_temporal_1214.apurar_execucao_pc_temporal`/`comprovar_pc_temporal`, que hoje exigem `AY = (consumido + intervalo)·VU_k`); (3) o oráculo independente (`tools/auditoria_economica/oraculo.py`/`cenarios.py`) **não modela** a fonte temporal comum — não há mundo, preenchimento (`G29`, posição anterior ao corte, BO, R78) nem esperado. Implementar seria uma nova metodologia no motor 12.14 sem prova independente pronta. | 1) modelo G29 no oráculo (posição na abertura + consumo do intervalo por item, com efeito no meio do ciclo); 2) cenários positivos e negativos (q > D + BO, q ausente, zero contraditório); 3) só então AY/BI2 e o espelho 12.14, com Excel nativo e LibreOffice. |
| Efeito posterior ao corte (E3/E4) | **Decisão de regra de negócio** | Todo consumo até o corte é anterior ao efeito (valoração por VU_{k−1} é determinável), mas o saldo no corte depende de quando será executado: valorizá-lo por U_k (reajuste concedido) ou U_{k−1} (ainda não vigente no corte) não decorre dos dados nem do motor. | Definição normativa do critério de valoração do saldo quando o efeito é posterior ao corte. |
| E3 no ramo da abertura com aditivo a partir da abertura | **Encerrada no fechamento pós-auditoria** | A abertura de BK/T23 é `QTD_REM_AJUSTADA_Ck`, que já contém os aditivos do ciclo; o VU é por item, não por lote. Só aditivo posterior ao corte segue fechando. | Oráculo: acréscimo antes do efeito e supressão depois do efeito = Excel = Python. |

## Ambiente (auditado em 12/12/2026)
- Interpretador: `C:\Users\danie\AppData\Local\Python\pythoncore-3.14-64\python.exe`
  (não há `.venv` no projeto); openpyxl 3.1.5, pytest 9.2.0, streamlit 1.59.2, pywin32.
- Excel nativo disponível (Office16). LibreOffice ausente: o gate do oráculo roda com
  `RUN_AUDITORIA_EXCEL=1` (um processo por arquivo).
- Infraestrutura reaproveitada: `tools/auditoria_economica/{oraculo,cenarios,harness,convergencia}.py`,
  `tests/test_economia_independente_libreoffice.py`, `tools/gate_diferencial_regressao.py`.
- Acrescentada: `tools/auditoria_economica/convergencia_web.py`. Executa `pages/03_Valor_Global.py`
  no runtime real do Streamlit (`AppTest`), com a sessão semeada como no botão “Processar”.
  Ver “Convergência WEB semântica e diferencial” abaixo.

## Convergência WEB semântica e diferencial (retomada, 13/12/2026)

Nesta rodada a página `pages/03_Valor_Global.py` **não foi alterada** (`git diff b786e2d -- pages/`
vazio): a metodologia WEB ficou preservada e só a ferramenta de verificação mudou. As duas
alterações pontuais posteriores da página (RP-1 e retroativo exposto com VTA bloqueado) estão na
seção “Correção econômica final da homologação operacional”.

- **Associação semântica.** Cada campo é lido pelo seu rótulo e comparado à célula que o define.
  Não basta o valor aparecer em algum lugar da página.
  - Cartão “Valor Total Atualizado — VTA” = `RESULTADOS!B9` = `B26` = Python; com VTA fechado,
    nenhum valor no cartão.
  - Cartão e métrica “Retroativo reconhecido” = `RESULTADOS!C9`.
  - “Percentual acumulado” = `F6`; “Índice” = `E6`; “Ciclos analisados” = ciclos com
    `parametros!A = "Sim"`.
  - Composição **parcela a parcela**:
    - fator de cada linha Ck = `parametros!F` (fator acumulado, já com admissibilidade e preclusão),
      na precisão exibida;
    - execução = `C17`; ajustes ainda devidos (Financeiro) = `C18`; saldo = `D35`;
    - fator do saldo = valor/base (VU arredondado homologado) ou = `parametros!F`;
    - execução + ajustes + saldo = `B26`.

    Parcelas compensadas com total igual viram achado (testado).
- **Divergências anteriores, registradas e não corrigidas.** São idênticas na produção 12.35,
  arquivo a arquivo, e ficam fora do escopo da #218. A ferramenta as registra de forma estrita em
  `divergencias_anteriores`, sem virar achado:
  - **Itens:** a página rotula como “Retroativo reconhecido” a decomposição
    (`MEMORIA_RESULTADOS!B16`) quando `RESULTADOS!C9 = "—"` (por exemplo `A3_sem_posicao`,
    R$ 103,32);
  - **E6 bloqueado (`BF9`):** a página exibe o retroativo da fonte canônica dos PCs/Financeiro e o
    Excel o suprime (`E6_AD_novo_pc`/`_fin`, R$ 612,09).

  Recomenda-se PR próprio de apresentação.
- **Resultado (63 candidata + 63 produção + 2 planilhas com o E26 corrigido):** **0 achados**.
  - Parcelas conferidas também nos 11 Financeiros em apresentação consolidada.
  - A primeira rodada acusou só falsos positivos da própria ferramenta: rótulos de saldo de PCs,
    fator do saldo e linha de ajustes. Todos foram corrigidos na ferramenta, com teste.
- **Diferencial produção × candidata, campo a campo** (cartões, métricas, tabelas e alertas):
  - **45 idênticos**;
  - **16 `liberado_vta`**: produção fechada → candidata emitida; só mudam campos ligados ao VTA,
    enquanto percentual, índice, ciclos e retroativo ficam iguais;
  - **2 `so_formalizacao`**, com o mesmo VTA:
    - `A3_duplo`: “EM CONFERÊNCIA” → “AGUARDA CONFIRMAÇÃO”. Correção do B33: a produção bloqueava
      pela divergência XLS 580 × Python 1.160 em `QTD_REM_OFICIAL`;
    - `V2_pc_so_abertura`: “AGUARDA CONFIRMAÇÃO” → “SEM BLOQUEIO”. Correção do E26;
  - **0 divergências não classificadas.**
- **Dimensões cobertas:**
  - percentuais e fatores acumulados (métrica e fator por linha);
  - admissibilidade e preclusão intercalada (`E4R_S2_itens_precluso` e os demais preclusos do gate);
  - índices negativos (`S6_neg_*`, `S7_neg_parcial_*`);
  - efeitos parciais (`S7`, `S8`, `E3R`/`E4R`);
  - ciclos C0–C4, retroativos, VTA e saldos.

  Datas e janelas: o quadro `A11:F15` e `parametros` são idênticos (63/63) e o rótulo
  “Ciclo ou marco” é idêntico na página.
- **Testes:** `tests/test_convergencia_web_semantica.py` (12, sem Streamlit). No CI, o passo
  “Convergência WEB” do `gate-economico-cl8us.yml` roda a ferramenta sobre as 63 planilhas
  recalculadas no LibreOffice e falha com qualquer achado.

## Correção econômica final da homologação operacional (13/12/2026) — RP-1

Regra primária registrada em `docs/REGRAS_PRIMARIAS_CL8US.md` (RP-1). Checkpoint anterior à
correção: tag local `checkpoint/223-pre-potencial-f9c591c`. As seis Coletas, a memória de cálculo
e os diagnósticos da homologação (`C:\Users\danie\Cl8us_Homologacao_1236_f9c591c_operacional\`)
ficaram intactos como evidência anterior.

**Causa raiz.** `MEMORIA_RESULTADOS!T39 = ROUND(SUM(T42:T46),2)` (PC-VTA-POT-TOTAL-1, commit
`f506fed`) somava ao VTA o potencial positivo de **todos** os ciclos, inclusive o vigente. O ciclo
vigente nunca é valorizado pelos PCs: entra pela abertura (`T23`), pela posição física (`T50`),
pela E3 ou pela fonte temporal, sempre ao VU atualizado. O consumo de um PC não pago do ciclo
vigente já está, portanto, na execução/saldo com o reajuste. O Python fazia o mesmo
(`pc_potencial_positivo` incluía `n == n_vig`). O defeito já existe igual na produção 12.35.

**Regra anterior × corrigida.**

| | Anterior | Corrigida (RP-1) |
|---|---|---|
| PC de ciclo anterior, não pago | base em `T22`; potencial em `T39` | igual (parcela adicional) |
| PC do ciclo vigente, não pago | consumo na valorização do ciclo **e** potencial em `T39` (dupla) | potencial “já contemplado” (`BP4`), não somado; continua apurado e destacado |
| PC do ciclo vigente anterior à abertura | — | parcela adicional (cobertura não demonstrável) + alerta (`BP6`) |
| Ramo “posição atual sem fotografia” | `T50` pelos PCs ao valor original + potencial | PCs até a posição: adicional; posteriores: contemplados |
| Potencial negativo | visível, não reduz, não compensa | **inalterado** (`T47 = T41 − BP2`) |

**Onde cada parcela está (investigação obrigatória).** Execução (`T21`/`T22`) = base + reconhecido
dos PCs de ciclos anteriores, pagos ou não; ciclo vigente = valorização física/abertura ao VU
atualizado; saldo = `T23`; parcela adicional = `T39`. Pago × não pago: `H` e `J` mutuamente
exclusivos, mesmo VTA (V1, V4). Pagamento parcial: não suportado pelo modelo (`G`/`AD` Sim/Não).
PCs posteriores ao corte ou fora do cálculo: fora de `BP2`, `BP4` e `T39`. Efeito parcial (E3) e
ciclos preclusos (C2, C3 no cenário 02): cobertos pelas variantes. Correspondência temporal: o
contemplado exige data do PC ≥ abertura física de referência (`parametros!I` do ciclo vigente) e,
no ramo sem fotografia, data > `CICLO_EM_EXECUCAO!D5`.

**Implementação (sem segundo motor).**
- `_potencial_pc_cobertura_1236.py`: área `MEMORIA_RESULTADOS!BP1:BP7` (oculta), `T39 = BP5`,
  `T47 = T41 − BP2`, rótulos `S39/S40/AG33`, `itens_PC!M19/S19`, `T66/T67`, `RESULTADOS_DETALHE!E8/B62`
  (trocas internas verificadas) e envoltórios externos exatos (`RESULTADOS!D9/B10/D10/D18`,
  `RESULTADOS_DETALHE!A6/A8/A61/A84/C84/C86`) que só atuam quando há parcela já contemplada.
  Card `D9` espelha o positivo apurado `BP2` (o potencial nunca some do card; a aba RESULTADOS só
  espelha, sem `ROUND`/`SUM`, como exige o contrato homologado). O descritor literal das camadas
  (`tests/_extensoes_coleta_1214.py`) registra os envoltórios e as trocas RP-1 e de bloqueio.
- `_motor_composicao_vta._composicao_vta_pc`: cobertura reproduzida a partir das entradas e **prova
  dupla** com `BP4` (divergência fecha a composição); novas chaves
  `retroativo_potencial_positivo_apurado`, `retroativo_potencial_contemplado`,
  `tem_potencial_contemplado`; `retroativo_potencial_vta` = parcela adicional.
- Consumidores: `_resultado_consolidado` (frase e chaves), `_objeto_processo_reajuste`,
  `_sumario_executivo` (síntese e parágrafo), `_templates_documentos` (Despacho: quadro de
  situação com apurado / já contemplado / adicional e frase da parcela potencial; Termo: item 2.4
  e quadro complementar com “retroativo potencial adicional”, “retroativo potencial já contemplado
  (ciclo vigente)” e o apurado “Sim, uma única vez (já contemplado + adicional)”) e WEB (nota
  do card, faixa sob o VTA, quadro com a linha “já contemplado”). A linha POTENCIAL da composição
  cita só os ciclos da parcela adicional (V3: “C3”, não “C3, C4”).

**Apresentação de bloqueados (achado 04/05/06).** Com o VTA fechado, `RESULTADOS!C17:C19` e `C21`
exibiam parcelas não comprovadas (04 `C19` = 19.800,00 — abertura, não o saldo aceito 17.050,00;
05 `C17` = 11.900,00 — execução sem o efeito parcial; 06 `C17` = 12.871,20; 05 `C21` = 27.080,00).
Correção pontual em `_apresentacao_bloqueio_1236.py`: “—” enquanto `VTA_FINAL` não for numérico;
valores seguem na memória técnica. WEB: com a E6 (ou Itens, ou competência sem efeito financeiro)
o consolidado declara o retroativo indisponível, mas a métrica do topo caía para o cache do XLS
(06: “R$ 1.200,00” como “Retroativo reconhecido” ao lado do cartão “INDISPONÍVEL”). A métrica passa a
seguir a decisão canônica do consolidado, e o consolidado suprime o retroativo sob E6 também em
PCs/Financeiro (`retroativo_suprimido_e6`). As duas “divergências anteriores” da seção WEB deixam de
ocorrer.

**Resultados (Excel nativo, recálculo sequencial, um processo por arquivo).**

| Coleta | Antes (f9c591c) | Depois | Apurado / contemplado / adicional |
|---|---|---|---|
| 01 Financeiro | 23.800,00 | 23.800,00 | — |
| 02 PCs | 27.106,00 | **26.882,00** | 224 / 224 / 0 |
| 03 Itens | 23.232,00 | 23.232,00 | — |
| 04, 05, 06 | bloqueado | bloqueado, sem parcela intermediária exposta | 05: 224 apurado, destacado |
| V1 PC-011 pago | 26.882,00 | 26.882,00 | 0 / 0 / 0 (reconhecido 1.202) |
| V2 abertura, sem posição | 27.106,00 | 26.882,00 | 224 / 224 / 0 |
| V3 PC-007 (C3) não pago | 27.106,00 | 26.882,00 | 334 / 224 / 110 |
| V4 PC-007 não pago, PC-011 pago | 26.882,00 | 26.882,00 | 110 / 0 / 110 |

Excel, Python e consolidado coincidem em todos (`CONCILIADO`). Convergência sobre as 10 planilhas
recalculadas no Excel nativo: WEB **0 achados** e 0 divergências anteriores; documental **0
achados e 0 erros** (Sumário, Despacho, Termo e Minuta habilitados nas 7 emitidas e desabilitados
nas 3 bloqueadas). A primeira rodada WEB acusou em V3/V4 “execução 11.702 ≠ `C17` 11.592”: falso
positivo da ferramenta, que somava a linha POTENCIAL à execução; a linha passou a ser conferida
como parcela própria contra `RESULTADOS!C18` (teste em `test_convergencia_web_semantica.py`). O
oráculo independente não foi alterado: todos os seus PCs estão pagos (potencial zero), e o gate de 280 casos / 63 planilhas
segue com as mesmas contagens.

**Compatibilidade.** Coletas geradas antes desta correção (inclusive 11.x e anteriores, com
`T39 = ΣT42:T46`) que tenham potencial de PC do ciclo vigente divergem do Python em `VTA_FINAL` e
ficam com a formalização bloqueada pela reconciliação (fail-closed; `pode_confirmar = False`): é
preciso gerar a Coleta novamente. O valor do XLS nunca é adotado. Sem potencial no ciclo vigente,
nada muda. Duas fixtures sintéticas de compatibilidade caem nesse caso, e a expectativa delas foi
revista **com a demonstração da dupla contagem** (`test_rp1_coleta_pc_anterior_com_potencial_do_vigente_fica_bloqueada`):
- `coleta_11_pc`: XLS − Python = 299.670,40 − 292.233,60 = **7.436,80** = `T39` antigo = `T43` (C1,
  ciclo vigente) = potencial já contemplado pelo Python;
- `pre11_l1_pc`: XLS − legado reproduzido = 299.686,74 − 292.244,40 = **7.442,34** = `T39` antigo
  (mesma parcela na precisão anterior); decisão `NAO_COMPATIBILIZADA`, sem causa atribuída.

Os demais casos de compatibilidade (Financeiro, Itens, L1/L2, regerada) seguem com as mesmas
expectativas (80 → 82 casos; nenhum removido — os ids das fixtures afetadas são mantidos e a
expectativa interna passa a ser a da demonstração).

**Riscos e bloqueios remanescentes.** Ramo “posição atual sem fotografia” com potencial do vigente
até a posição: a prova dupla diverge e o VTA não é emitido (o Python não reproduz a valorização por
PCs, divergência que já existia). PCs do bloco vigente anteriores à abertura de referência
(cadeia deslocada): o potencial segue incorporado, com alerta. G29, C5, C6 e Cn: não implementados.

**Teste preexistente fora do CI.** `test_fail_closed_vta_retroativo_ausente.py::test_d_goldens_reais_inalterados`
usa dois goldens reais que ficam fora do repositório (pulado no CI quando ausentes). Localmente
falha **igualmente na main `b786e2d` (produção), no checkpoint `f9c591c` e nesta candidata**: o VTA
Financeiro desses goldens fica fechado por bloqueios de composição que já existiam. Não foi causado
nem alterado pela RP-1 (PCs). Fica registrado para decisão própria; a expectativa não foi mexida e
nenhum valor do contrato real é reproduzido aqui.

**Testes.** Novos: `tests/test_potencial_pc_cobertura_1236.py` (24, incluindo o quadro do Termo nos
cenários 02 e V3) e
`tests/test_homologacao_operacional_1236.py` (7 sempre + 11 opt-in Excel/LO; no CI, passo próprio
no job LibreOffice com 18 casos e sem skips, mais as convergências documental e WEB das 10 Coletas).
Expectativas históricas revistas com a demonstração da dupla contagem (`test_vta_potencial_pc.py`:
cenário 4, regra pátria A e “exatamente uma vez” — as asserções foram mantidas e reforçadas com o
apurado, o contemplado e o adicional). Declarações de células (`test_travas_temporais_1236.py`) e
descritor da RESULTADOS (`test_resultados_retro_reconhecido_potencial.py`) acrescentam as camadas
novas como envoltórios exatos. Inventário regravado pelo mecanismo oficial: arquivos 106 → 109,
ocorrências 837 → 885 (A 81 → 85, B 77 → 78, D 92 → 102, E 568 → 601); nenhum arquivo removido.
A ocorrência 885 é o helper `_assert_rp1_dupla_contagem_bloqueia` (classe E: lê só `C1`, `T39` e
`T43` da MEMORIA_RESULTADOS, aba técnica), acrescentado em `b5d7c93`.
Fotografias `tests/baseline_resultados/` (12 cenários + golden `financeiro_multiciclo_validado`)
regravadas pelo mesmo mecanismo: a única linha nova em cada uma é a chave aditiva
`vta_retroativo_potencial_contemplado: null` da síntese do Sumário; nenhum valor mudou.

Ajustes finais da bateria dirigida (1.393 testes que geram a Coleta: 3 falhas, todas tratadas):
- `test_ajustes_integrados_ux_comunicacao_vta::test_k5_o_pdf_nao_conhece_formula_de_vta` — defeito
  real: o parágrafo RP-1 do Sumário fazia `round()` no renderer. Corrigido: o positivo apurado e o
  sinal `tem_potencial_contemplado` vêm prontos do motor; o renderer só formata.
- `test_acabamento_visual_coleta_ui::test_titulo_da_tabela1_ocupa_a8_d8_sem_mesclagem` — A8 recebeu
  o envoltório RP-1. O teste desembrulha o envoltório exato declarado pela camada, exige
  `B4="PCs"` na condição e continua exigindo o gate na fórmula homologada (fora de PCs devolve "").
- `test_efeito_financeiro_comprovado::test_metodos_integros_preservam_vta_e_formalizacao[coleta_11_pc]`
  — mesma fixture 11.x da compatibilidade: o parâmetro continua sendo o VTA do XLS (299.670,40) e a
  expectativa desconta a dupla contagem `DUPLA_CONTAGEM_RP1` = T39 = 7.436,80 → 292.233,60
  (demonstrada em `test_rp1_coleta_pc_anterior_com_potencial_do_vigente_fica_bloqueada`).

CI de `45449fa` (run 49132944843): gate econômico aprovado (LibreOffice 280 casos + homologação
18 casos + convergências das 10 Coletas). Regressão candidata: 3 falhas em
`test_formalizacao_compat_etapa3.py` (arquivo fora da bateria local) e gate diferencial reprovado
por elas, por 3 ids “removidos” e por 1 skip novo. Tratamento, sem tocar no gate:
- **Ids preservados.** O gate diferencial trata id ausente como teste removido (bloqueante, sem
  classificação possível) — e excluir testes não é permitido. Os casos `coleta_11_pc` /
  `pre11_l1_pc` (`C_L1_pc`) voltaram a todos os parametrizes originais
  (`test_a_coleta_11_continua_normal…`, `test_cenarios_compativeis_sao_formalizaveis`,
  `test_precisao_antiga_comprovada_libera…`, `test_metodos_integros…[coleta_11_pc-299670.4]`) e
  o cenário 4 de `test_vta_potencial_pc` recuperou o nome original. Dentro de cada um, a
  expectativa é a da demonstração RP-1 (`_assert_rp1_dupla_contagem_bloqueia`: única divergência
  não explicada = VTA_FINAL, no valor exato do T39 antigo; demais diferenças seguem explicadas
  pela precisão anterior; formalização fechada). Coleta dos 9 arquivos de teste alterados:
  todos os ids de `f9c591c` presentes na candidata.
- `test_card_do_topo_nao_exibe_o_retroativo_do_xls_antes_do_canonico`: a página passou a consultar
  primeiro o consolidado canônico (12.36). Âncora atualizada; a ordem protegida ficou mais
  estrita (canônico < `totais_canonicos_pc` < XLS, XLS citado uma única vez).
- Skip novo `test_comunicacao_fluxo_real::test_fluxo_real_ciclo_unico_ipca`: a API pública
  SGS/BCB estava indisponível no runner (skip ambiental do próprio teste), sem relação com a RP-1.

CI de `b5d7c93` (runs 49138417026 e 49138416996): gate econômico aprovado. Regressão candidata
3.997 aprovados / 1 falha / 769 pulados × base 3.912 / 0 / 595. Gate diferencial: nova_falha 1,
removido 0, novo_skip 0 (o skip ambiental da API BCB não se repetiu), divergência não
classificada 0. A única falha foi `test_inventario_dos_testes_acoplados_esta_registrado`: o helper
novo de `b5d7c93` acrescentou uma ocorrência (classe E) ao inventário. Inventário regravado pelo
mecanismo oficial (`RESULTADOS_BASELINE_REGRAVAR=1`; 3 testes do arquivo aprovados); o diff é a
ocorrência nova e deslocamentos de linha.

## Fechamento definitivo do pacote econômico e funcional (13/12/2026)

Checkpoint local antes da intervenção: `checkpoint/223-pre-fechamento-5a75659`. Regras
registradas como permanentes em `docs/REGRAS_PRIMARIAS_CL8US.md` (RP-2 a RP-9; RP-1 preservada).

### Efeito financeiro posterior ao corte (RP-4)

Causa raiz: com o efeito do ciclo vigente depois do corte, o saldo era valorado pelo VU do
ciclo vigente — reajuste antecipado. Agora `MEMORIA_RESULTADOS!BI13` (ativo), `BI14` (risco:
mais de um efeito pendente, efeito sem BI13 ou VU anterior ausente) e `BI15` (lacunas de VU)
controlam `CICLO_EM_EXECUCAO!E13:E211` (condição local, ver correção pós-auditoria), o índice
do VU em `Y2:Y201`, `D32` (vazio: sem saldo demonstrado nessa via, o VTA fecha) e `D33`, e a E4
de Itens trata todo o consumo do ciclo como anterior ao efeito. `BF5`/`BF6` fecham com motivo específico (`PE`)
quando `BI14`. Python: `_avaliar_pe` (prova dupla com BI13/BI14), `ciclo_do_preco_no_corte`
(motor, objeto do processo, potencial futuro e referência segura do Financeiro).

### PCs do ciclo vigente anteriores à fotografia de referência (`BP8`)

Defeito concreto encontrado ao comprovar a ausência de duplicidade exigida na RP-1: a base +
reconhecido desses PCs não estava em parcela nenhuma (abertura/posição valorizam só o
remanescente da fotografia). `BP8` passa a integrar `T25`, `T40` e `RESULTADOS_DETALHE!B83`; o
potencial do PC segue como parcela adicional (RP-1 inalterada). Python
`execucao_antes_referencia` com prova dupla (Coleta sem `BP8` só passa se o Python apurar 0).

### E6 em Financeiro/PCs demonstrável (RP-5)

Critério substituído na correção pós-auditoria (abaixo): `BI16`, célula única, sem a coluna
`BR`; espelho Python `_avaliar_e6_finpc` com prova dupla. Ciclos embutidos já formalizados **não** liberam a E6: o
oráculo não modela formalização (limitação abaixo).

### Orientações ao fiscal (RP-6)

`_orientacoes_fiscal_1236.py`, última etapa da geração: título `aditivos!G1` = “O PREÇO DO ITEM
NOVO CORRESPONDE A QUAL CICLO?” (lista C0..C4, `P` e semântica inalterados; o template mantém o
cabeçalho homologado, conferido na geração); desenho substituído na correção pós-auditoria (abaixo): só validações existentes e caixa
`financeiro!B75:L78`. Sem comentários de célula (exigência homologada).

### Esperado (oráculo independente) × obtido (Excel nativo)

| Caso | Esperado | Excel | Python |
|---|---|---|---|
| PE_S9_fin (C3 com efeito em ago/2026, corte jun/2026) | 55.693,75 | 55.693,75 | CONCILIADO |
| PE_S9_pc / PE_S9_pc_abertura | 55.693,51 | 55.693,51 | CONCILIADO |
| PE_S9_itens (E4) | 55.693,69 | 55.693,69 | CONCILIADO |
| E4_PE_S9_itens_sem_antes_c2 | fechado | BF4 BLOQUEADO | fechado |
| EPE_N_dois_pendentes_fin/pc | fechado | BI14 → BF5 BLOQUEADO | fechado |
| BP8_S1_pc_foto_deslocada | 11.390,08 | 11.390,08 (antes 11.245,46; BP8 161,84) | CONCILIADO |
| E6_AD_novo_sem_consumo_fin (R77 = Sim) | 15.330,08 | 15.330,08 | CONCILIADO |
| E6_AD_novo_sem_consumo_pc | 15.330,08 | 15.330,08 | CONCILIADO |
| E6_AD_novo_fin/pc (item novo consumido) | fechado | BF9 BLOQUEADO (`BR2` = BLOQUEIO) | fechado |
| AD_sup_pc_abertura / AD_acr_pc_abertura (aditivo entre abertura e corte) | 10.812,08 / 12.546,08 | iguais | CONCILIADO |

Retroativo reconhecido (`RESULTADOS!C9`) = oráculo em todos os emitidos (PE: 769,79; BP8 e E6:
346,68).

### Mudanças de expectativa (com a demonstração)

* `test_coleta_117…`: `CICLO_EM_EXECUCAO!E14` agora é o envoltório PE exato sobre a fórmula
  anterior — valor idêntico com `BI13` FALSE.
* `test_travas_temporais_1236.py`: células declaradas incluem `Y2:Y201`, `D32`, `D33` e
  `CICLO_EM_EXECUCAO!E13:E211` (envoltórios conferidos literalmente).
* `test_pc_vigente_anterior_a_abertura_de_referencia_segue_incorporado_com_alerta`: VTA =
  sem o PC + 700 (base, `BP8`) + 70 (potencial adicional); antes faltavam os 700.
* `test_coleta_116…` e `test_orientacao_nao_desloca_layout`: só o texto de `aditivos!G1`.
* Gate econômico 280 → 316 casos (nenhum removido); inventário RESULTADOS regravado
  (+4 ocorrências classe E, `MEMORIA_RESULTADOS`).

### Limitações — bloqueio conservador preservado (RP-3)

* **G29 (PCs com posição reconstruída) + E3:** sem cenário no oráculo que separe o consumo
  antes do efeito por PC; `BI2` segue exigindo `CONTROLE!G29 <> "Sim"`. Especificação do que
  falta: dispensar `efeito <= D5` no ramo `T49 = 1` sob G29, `_e3_bj` com
  `d = D + N(itens_Remanesc!BO)` e `comprovar_pc_temporal` aceitando `T50 = BI10`.
* **A3N:** divergência de posição sem evidência segue fechando; nenhuma compensação entre
  itens. (E3 pela abertura com aditivo no ciclo: encerrada na correção pós-auditoria.)
* **E6 com ciclos embutidos formalizados:** fechada (o oráculo não modela formalização).
* **Compatibilidade:** Coletas 12.17 anteriores a este fechamento, sem `BP8`/`BI13`/`BI16`, são
  aceitas quando a prova dupla coincide; se o novo critério mudar o resultado, o VTA fecha e a
  orientação é gerar nova Coleta e copiar os dados preenchidos. A produção 12.16 não tem a área
  `BP`. Pagamento parcial de PC continua não suportado.
* C5/Cn, arredondamento e leiaute geral: não alterados.

## Correção pós-auditoria do commit 6fe838b (13/12/2026)

Auditoria independente: REPROVADO, com base nos logs do GitHub. Causas e correções:

1. **`XlsxLimiteError` no gate econômico** (173 falhas no LibreOffice; B26 = oráculo na
   planilha, leitura barrada). O XML de worksheets recalculado passou de
   `MAX_BYTES_XML_WORKSHEETS` (48 MiB, `_seguranca_xlsx.py`); a base `5a75659` já estava rente
   ao teto e o commit acrescentou cerca de 500 KB de fórmulas por linha (coluna `BR`, envoltório
   de `Y`, termo PE em `itens_Consumidos!H/J/L/N`, envoltório de `CICLO_EM_EXECUCAO!E`, coluna
   `BQ`). Limite preservado. Fórmulas compactadas:
   * `BR`/`BQ` removidas;
   * `Y` só troca o índice do VU;
   * `itens_Consumidos!H/J/L/N` leem o modo do ciclo em `BI17:BI20`, avaliado uma vez por ciclo;
   * `BK` passa a usar `INDEX` (equivalente a `CHOOSE` para `T20` de 0 a 4).

   XML de worksheets da Coleta (openpyxl): 40.497.415 bytes, contra 40.532.487 em `5a75659`
   (que passava) e 41.257.071 em `6fe838b`.
2. **Geometria do Financeiro 18 → 25 colunas** (caixa `T2:Y11`). O texto aprovado vai na
   íntegra para `financeiro!B75:L78`, espaço livre ao lado das notas `M75:R78`. Ficam
   preservadas as 18 colunas e as 78 linhas.
3. **`CICLO_EM_EXECUCAO` lendo a memória do VTA** (contrato 29c1/29c2). `E13:E211` usa agora
   uma condição local (`parametros`/`CONTROLE`): efeito do ciclo da aba posterior ao corte. Uma
   divergência com `BI13` fecha o VTA por `BI14`. A assinatura estrutural nova é registrada com
   prova diferencial: desfeito só esse ramo, volta a assinatura 12.15 `43ba2a…`.
4. **Validações de dados alteradas** (DVs novas `aditivos!B2:B200` e `financeiro!C2:C73`).
   Nenhuma validação é criada. Há mensagens de entrada só em `itens_PC!G2:G5001` (PC integral,
   data da solicitação, valor sem os reajustes em apuração, sem divisão por item, pagamento
   parcial não suportado) e `aditivos!G2:G200`. Os conjuntos exatos de DVs ficam inalterados.
5. **E6 em Financeiro/PCs.** A ausência de consumo físico não prova a ausência de
   PC/pagamento. `BI16` exige, para cada item novo com base > C0 até o corte:
   * PCs: nenhum PC com data entre o nascimento do item e o corte;
   * Financeiro: nenhuma competência com valor diferente de zero do mês do nascimento ao corte
     (vazio conta como possível pagamento).

   Não se exige subdivisão de PCs. `E6_AD_novo_sem_consumo_fin/pc` (com PCs/pagamentos depois do
   nascimento) passam a **fechados**. Os IDs são deste PR.
6. **Frente E3 pela abertura com aditivos no ciclo vigente: encerrada.** BK/T23 medem a abertura
   em `QTD_REM_AJUSTADA_Ck`, que já contém esses aditivos. Só aditivo posterior ao corte fecha.
   Defeito encontrado e corrigido no Python: a composição somava de novo a componente
   `ALTERACAO_POSTERIOR_ABERTURA` sobre a abertura E3 (dupla contagem de Δ × VU_k).

### Esperado (oráculo) × obtido (Excel nativo, casos afetados)

| Caso | Oráculo | Excel | Python |
|---|---|---|---|
| E6_AD_novo_sem_execucao_posterior_fin (I2 nasce 15/11/2026, execução até out/2026) | 15.327,62 | 15.327,62 | CONCILIADO |
| E6_AD_novo_sem_execucao_posterior_pc | 15.327,62 | 15.327,62 | CONCILIADO |
| E6_AD_novo_sem_consumo_fin/pc (PCs/pagamentos depois do nascimento) | fechado | BF9 BLOQUEADO | fechado |
| E3R_S3_pc_abertura_acrescimo_antes_do_efeito (+300 em 10/02/2026) | 65.876,65 | 65.876,65 | CONCILIADO |
| E3R_S3_pc_abertura_supressao_apos_efeito (−200 em 15/04/2026) | 51.321,65 | 51.321,65 | CONCILIADO |
| PE_S9_fin / PE_S9_pc / PE_S9_pc_abertura / PE_S9_itens | 55.693,75 / ,51 / ,51 / ,69 | iguais | CONCILIADO |
| E3R_S3_pc_abertura / E4R_S3_itens / E6_AD_novo_itens | 57.143,65 / 57.143,57 / 15.343,65 | iguais | CONCILIADO |

Gate econômico: 316 → 332 casos (nenhum removido).

**Ajustes após o CI de `96073eb`:**
* A caixa do Financeiro foi para `B75:L78`, porque a coluna A é exclusiva das competências
  (`test_data_exata_adiantado`).
* `test_e3_saldo_documental_converge` recompunha a abertura sem os movimentos posteriores
  (`contratado_ate(início do ciclo)`). Demonstração pelo oráculo: VTA 57.143,65 sem aditivo,
  65.876,65 com +300 e 51.321,65 com −200, isto é, +Δ × VU_C3 (29,11).
* Como os aditivos são posteriores à abertura, a execução (VTA − saldo) é invariante:
  12.570,53. O saldo correto é Σ VU_k·(A + Δ − q) + q·VU_{k−1}, com A + Δ =
  `contratado_ate(corte) − consumido_antes(início)`, e dá 53.306,12 e 38.751,12, iguais ao
  `D35` do Excel.
* A fórmula antiga exigiria 44.573,12, o que implicaria execução de 21.303,53 / 6.748,53: um
  aditivo posterior alterando ciclos anteriores. Sem aditivo, as duas fórmulas coincidem
  (44.573,12).

### Limitações justificadas

* **G29 + E3:** o oráculo independente não modela a fonte temporal comum (PCs com posição
  reconstruída). Sem demonstração econômica, o bloqueio segue (`BI2` exige `G29 <> "Sim"`).
  Trata-se de insuficiência de demonstração, não de evidência do fiscal.
* **E6 no Financeiro com item nascido depois da fotografia do ciclo vigente:** a E6 cede
  (`BI16`), mas a referência segura do Financeiro (`BD6`, regra da 12.14) exige que toda linha
  de `CICLO_EM_EXECUCAO` esteja referida à fotografia do ciclo. É insuficiência do motor,
  anterior e alheia à E6. Em PCs, o mesmo cenário dá VTA = oráculo.
* **Mensagens de entrada:** só onde já há validação. Quantidades de `itens_Consumidos` e
  `financeiro!C` não recebem mensagem, porque exigiriam validação nova.
* Decisões R2, R7 a R11: reservadas para a próxima versão; não incorporadas.

## Checkpoints
- [x] Auditoria inicial: Issue #218, docs 12.33–12.35, `_travas_economicas_1233.py`, gate econômico.
- [x] F1: Excel e Python = oráculo (AD_acr 12.546,08; AD_sup 10.812,08) com R77; sem R77 fecha.
- [x] E3/E4/E6‑Itens/E7 implementadas; medição Excel nativo = oráculo (S3 PCs 57.143,65 pela
      posição e pela abertura; S3 Itens 57.143,57; S2 Itens 10.858,06; AD_acr Itens 12.546,15;
      AD_novo Itens 15.343,65), `C23 = 0`.
- [x] Testes dirigidos: `test_travas_temporais_1236.py` (22), `test_financeiro_aditivos_1236.py` (11),
      `test_travas_economicas_1233.py` (34), versionamento/A3N (36) e *sweep* de guardas de fórmula
      (157 + 4 guardas estruturais atualizadas por literal) — todos aprovados.
- [x] Invariância por célula: as camadas 12.36 só escrevem nas células declaradas; nada em
      `parametros`, `historico_VU`, `CONTROLE`, `aditivos`, `financeiro`, `itens_PC`,
      `posicao_contratual`, `CICLO_EM_EXECUCAO` ou `RESULTADOS`.
- [x] Gate econômico, lado Excel nativo: 63/63 planilhas recalculadas; B26 = oráculo (±0,01)
      em todos os positivos, fechado em todos os negativos, `C23 = 0` em todo VTA emitido.
- [x] Gate econômico completo no Excel nativo (execução sequencial, HEAD `824fd2c`, árvore
      limpa): 213 casos, 211 aprovados e 2 skips autorizados (`AD_acr_fin`/`AD_sup_fin`), 0 falhas.
      A propriedade posterior `test_e3_saldo_documental_converge` (4 casos) foi aprovada sobre as
      mesmas planilhas; a prova contrária com o runtime anterior falha.
- [x] Convergência documental (63): 0 achados após a correção do saldo E3 pela abertura;
      0 erros de documento; A3N fechado nas duas fontes.
- [x] Comparação com a produção congelada (63 cenários no Excel nativo com `b786e2d`).
- [x] Versão 12.36 / Coleta 12.17; orientação ao fiscal em `itens_Consumidos!B`.
- [x] PR #223 em rascunho; primeira rodada do CI (`d600d7e`): gate econômico Python, evidência
      documental e LibreOffice (oráculo, documental e WEB) aprovados. Reprovados: CI rápido e
      gate diferencial, com as **mesmas 5 falhas** de leiaute/inventário (nova_falha 5, removido 0,
      novo_skip 0, divergência não classificada 0).
- [x] Retomada (13/12/2026), sobre `d600d7e`. Checkpoint local:
      `checkpoint/218-retomada-d600d7e`.
  - **5 falhas do CI:** legítimas. Eram efeitos declarados da E4 (`AQ:AT`), da E7 (`D2` por
    `BN`) e da orientação em `B2`. Testes ajustados com as asserções preservadas, diff de
    leiaute produção × candidata e inventário regravado pelo mecanismo oficial. Os 4 testes de
    leiaute, os arquivos completos e a segurança/geometria/upload passam: 4 + 107 + 79 aprovados.
  - **E26:** corrigido, com tabela‑verdade e cenários no Excel nativo; propriedade no gate
    (217 → 280 casos).
  - **G29:** solução não localizada; bloqueio mantido, com o que falta especificado.
  - **WEB:** semântica e diferencial contra a produção: 0 achados, 0 divergências não
    classificadas.
  - **Versionamento:** `verificar_versionamento.py --base b786e2d` OK, sem novo incremento.
- [x] Regressão integral candidata × produção e gate diferencial no GitHub Actions (`ci-pr.yml`)
      sobre `f9c591c`: aprovados.
- [x] Correção econômica final (RP-1) e apresentação de bloqueados; homologação no Excel nativo.
- [x] CI sobre `45449fa` e `b5d7c93`: falhas analisadas e tratadas sem tocar nos gates (ver acima).
- [x] Fechamento definitivo (13/12/2026): efeito posterior ao corte, BP8, E6 Financeiro/PCs,
      orientações ao fiscal, RP-2 a RP-9, CLAUDE.md/AGENTS.md. Checkpoint
      `checkpoint/223-pre-fechamento-5a75659`.
- [ ] CI (`ci-pr.yml` e `gate-economico-cl8us.yml`) sobre o commit final — o resultado fica
      registrado na descrição do PR #223 (um commit não registra o próprio CI).
