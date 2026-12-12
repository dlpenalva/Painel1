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
abertura, nenhum aditivo a partir da abertura; zero informado com PC anterior ao efeito é
contradição.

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
| Workflow do gate: 116 → 197 casos; 40 → 63 planilhas | — | — | 23 cenários novos; nenhum removido. |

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

## Pendências avaliadas (item 6) — bloqueio preservado

| Frente | Natureza | Fundamento | Para destravar |
|---|---|---|---|
| E6 em Financeiro | **Ausência de dado** | `financeiro` registra competência, ciclo e valor pago, sem item. A parcela paga do item novo (VU já em base Ck) não é identificável; ratear por quantidade física exigiria linha do tempo de consumo por item e competência, que o método não coleta. | Campo novo por competência (parcela do item novo ou valor por base econômica) — decisão de leiaute/negócio. |
| E6 em PCs | **Ausência de dado** | `itens_PC` registra número, data, ciclo e valor do PC, sem item. Mesma impossibilidade de separar a parcela já reajustada. | Discriminação do PC por item ou por base econômica — decisão de leiaute/negócio. |
| E3 com fonte temporal comum (`CONTROLE!G29 = "Sim"`) | **Insuficiência do motor** | Os dados bastam (BP + BO + posição). A execução do ciclo vigente em `MEMORIA_RESULTADOS!AY` (`(D + BO)·VU_k`) receberia a mesma correção da BJ: `ROUND((D + BO − q)·VU_k, 2) + ROUND(q·VU_{k−1}, 2)`, com espelho em `_pc_temporal_1214.apurar_execucao_pc_temporal` e condição `q ≤ D + BO` em BI2. Não há cenário G29 positivo homologado pelo oráculo no gate; liberar o ramo sem prova independente violaria a regra de evidência. | Construir o cenário G29 positivo no oráculo (posição anterior ao corte + BO + R78) e então estender AY/BI2/espelho. |
| Efeito posterior ao corte (E3/E4) | **Decisão de regra de negócio** | Todo consumo até o corte é anterior ao efeito (valoração por VU_{k−1} é determinável), mas o saldo no corte depende de quando será executado: valorizá-lo por U_k (reajuste concedido) ou U_{k−1} (ainda não vigente no corte) não decorre dos dados nem do motor. | Definição normativa do critério de valoração do saldo quando o efeito é posterior ao corte. |
| E3 no ramo da abertura com aditivo a partir da abertura | Insuficiência do motor (restrição conservadora) | A abertura mede a quantidade antes do aditivo; o aditivo no ciclo vigente exigiria separar sua quantidade antes/depois do efeito. | Mesma evidência de BP por movimento — não coberta. |

## Ambiente (auditado em 12/12/2026)
- Interpretador: `C:\Users\danie\AppData\Local\Python\pythoncore-3.14-64\python.exe`
  (não há `.venv` no projeto); openpyxl 3.1.5, pytest 9.2.0, streamlit 1.59.2, pywin32.
- Excel nativo disponível (Office16). LibreOffice ausente: o gate do oráculo roda com
  `RUN_AUDITORIA_EXCEL=1` (um processo por arquivo).
- Infraestrutura reaproveitada: `tools/auditoria_economica/{oraculo,cenarios,harness,convergencia}.py`,
  `tests/test_economia_independente_libreoffice.py`, `tools/gate_diferencial_regressao.py`.

## Checkpoints
- [x] Auditoria inicial: Issue #218, docs 12.33–12.35, `_travas_economicas_1233.py`, gate econômico.
- [x] F1: Excel e Python = oráculo (AD_acr 12.546,08; AD_sup 10.812,08) com R77; sem R77 fecha.
- [x] E3/E4/E6‑Itens/E7 implementadas; medição Excel nativo = oráculo (S3 PCs 57.143,65 pela
      posição e pela abertura; S3 Itens 57.143,57; S2 Itens 10.858,06; AD_acr Itens 12.546,15;
      AD_novo Itens 15.343,65), `C23 = 0`.
- [x] Testes dirigidos: `test_travas_temporais_1236.py` (20), `test_financeiro_aditivos_1236.py` (11),
      `test_travas_economicas_1233.py` (34), versionamento/A3N (36) — todos aprovados.
- [x] Invariância por célula: as camadas 12.36 só escrevem nas células declaradas; nada em
      `parametros`, `historico_VU`, `CONTROLE`, `aditivos`, `financeiro`, `itens_PC`,
      `posicao_contratual`, `CICLO_EM_EXECUCAO` ou `RESULTADOS`.
- [x] Gate econômico, lado Excel nativo: 63/63 planilhas recalculadas; B26 = oráculo (±0,01)
      em todos os positivos, fechado em todos os negativos, `C23 = 0` em todo VTA emitido.
- [ ] Gate econômico, lado Python/retroativo/propriedades, convergência documental e WEB:
      execução interrompida pelo ambiente (memória insuficiente) após o recálculo Excel.
- [ ] Regressão integral candidata × produção e gate diferencial: interrompida pelo mesmo
      motivo (≈ 11–58 % de cada fatia).
- [x] Versão 12.36 / Coleta 12.17; orientação ao fiscal em `itens_Consumidos!B`.
- [ ] PR em rascunho.
