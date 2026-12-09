# 3. Relatório de divergências e propostas de correção

Escopo: C0 a C4. Métodos Financeiro, PCs e Itens Consumidos. Fontes reconstrução histórica e último VTA formalizado.
Versões: candidata 12.33/12.14 (`2dad780`) comparada com a produção 12.32/12.13 (`bf9e637`).

**Como reproduzir:** `auditoria_economica/run_cenarios.py`, `auditoria_economica/run_variantes.py` e `auditoria_economica/test_cl8us_vs_oraculo.py` (variável `RUN_AUDITORIA_LO=1`).

**Ambiente:** a Coleta foi gerada pelo gerador oficial, recalculada no LibreOffice 24.2 via UNO e lida pelo upload Python. **Limitação:** o LibreOffice substitui o Excel nativo. Os erros E1 a E4 devem ser confirmados no Excel antes da correção, mas as causas foram localizadas no texto das fórmulas, não só no valor numérico.

## Conclusão executiva
1. **A candidata 12.33 é economicamente melhor que a produção 12.32 em todos os cenários testados.** Ela corrige a dupla contagem do Financeiro (E2) e a perda dos reajustes adquiridos em ciclo precluso ou com efeito parcial (E5).
2. **Há 1 erro crítico aberto na candidata (E1) e também na produção.** No método Financeiro, sem fotografia do ciclo vigente e sem posição atual, o saldo vira zero. O VTA sai subestimado no valor de todo o saldo e é aceito sem bloqueio.
3. **Há 2 erros de alta gravidade abertos (E3 PCs e E4 Itens)** quando o efeito financeiro começa depois do início da janela do ciclo. O VTA sai superestimado pelo reajuste do próprio ciclo aplicado indevidamente ao consumo anterior ao efeito.
4. **Retroativo (Financeiro e PCs): 100% correto na candidata**, inclusive com preclusão, efeito parcial, corte no meio do ciclo, negativo e competências zero.
5. **Recomendação de publicação:** corrigir E1 antes de publicar (a correção é localizada e fail-closed). E3 e E4 podem ser contidos por bloqueio (fail-closed) na 12.33 e corrigidos depois. Se a 12.33 for publicada sem E1, ela ainda reduz o risco em relação à 12.32, mas o defeito E1 continua em produção.

## 3.1 Erros comprovados
| Id | Gravidade | Versões | Método | Entrada | Esperado | Obtido | Diferença | Causa provável | Correção recomendada | Prioridade |
|---|---|---|---|---|---|---|---|---|---|---|
| **E1** | **CRÍTICA** | 12.32 e 12.33 | Financeiro | S1 sem abertura do C4 (itens_Remanesc K) e sem CICLO_EM_EXECUCAO | VTA indisponível (saldo sem fonte); se houvesse fonte, 11.390,08 | B26 = **4.685,28**; Python VTA 4.685,28, válido, `formalizacao_bloqueada=False`; RESULTADOS F9 = −971,04 | **−6.704,80** (todo o saldo de 580 un.) | No ramo Financeiro, B26 = `D20+B21+D35` sem testar T26/T25. D35 = D32 = 0 quando falta a abertura do ciclo vigente (`T26=1`, `T25="CALCULO MANUAL REQUERIDO"`). A trava BD2 só atua com `T26=0`. O ramo PCs já testa T25. | (a) B26, ramo Financeiro: `IF(OR($T$26>0,$T$25="CALCULO MANUAL REQUERIDO",NOT(ISNUMBER(D32))),"",…)`; (b) Python: `calculo_manual_requerido` torna VTA_FINAL não confiável em qualquer método; (c) saldo negativo (F9<0) bloqueia. Teste: `test_saldo_sem_fonte_nunca_vira_zero`. | **Antes da publicação** |
| **E2** | **CRÍTICA** | só 12.32 (corrigido na 12.33) | Financeiro | S1 a S4 completos; V2 | 11.390,08 / 10.858,11 / 57.143,61 / 2.053,56 | 12.361,12 / 12.133,11 / 59.323,00 / 3.112,56, todos CONCILIADO | **+971,04 / +1.275,00 / +2.179,39 / +1.059,00** | Saldo da ÚLTIMA ABERTURA + todos os pagamentos, inclusive os posteriores à abertura (T49=0). | Já corrigido na candidata (BD2: correto ou bloqueado). Reapurar Coletas Financeiro processadas na 12.32 cujo ciclo vigente teve pagamentos após a abertura. | Publicar a correção |
| **E3** | **ALTA** | 12.32 e 12.33 | PCs | S3 (efeito do C3 em 01/03/2026, corte 30/06/2026) | 57.143,65 | 57.167,05 | **+23,40** (26 un. de jan–fev/26 × (29,11 − 28,21)) | T50 = `SUM(CICLO_EM_EXECUCAO!F)`, com `F = D×E` e E = VU do ciclo vigente para todo o consumo desde a abertura, ignorando M4. | Valorizar o consumo do ciclo vigente ao VU aplicável por data, ou usar os PCs do ciclo vigente já atualizados (H/U já aplicam o fator anterior). Enquanto isso, bloquear quando `E_vigente > I_vigente` e houver consumo nesse intervalo. | Antes da publicação, ao menos o bloqueio |
| **E4** | **ALTA** | 12.32 e 12.33 | Itens Consumidos | S2 (C3 com efeito em 01/04/2026); S3 | 10.858,06 / 57.143,57 | 10.867,51 / 57.182,61 | **+9,45 / +39,04** | `itens_Consumidos!H..N = ROUND(qtd·VU0·U_k)` com o fator acumulado integral do ciclo; não há separação do consumo anterior ao início do efeito. | Separar o consumo antes e depois do efeito (colunas), ou bloquear o método quando houver ciclo computado com `E_k > I_k` e consumo no ciclo. | Bloqueio antes da publicação; correção depois |
| **E5** | ALTA | só 12.32 (corrigido na 12.33) | Financeiro e PCs | S2, S3 | retroativo 358,11 / 911,05 | 283,11 / 819,86 | **−75,00 / −91,19** | Marca "Nao" tratada como "sem reajuste algum". | Corrigido na candidata (fator anterior); confirmado pelo oráculo. | Publicar a correção |

## 3.2 Achados funcionais e documentais (sem valor errado emitido)
| Id | Classe | Descrição e evidência | Impacto | Recomendação |
|---|---|---|---|---|
| A1 | Funcional, alta | **Financeiro bloqueado em casos comuns.** BD7 exige que a execução financeira do ciclo vigente seja igual ao consumo físico valorizado com tolerância de R$ 0,005. Arredondamento por parcela (S2: 0,24; S4: 1,20) e efeito parcial violam isso legitimamente. S2, S3 e S4 ficam sem VTA. | O método Financeiro fica inutilizável para boa parte dos contratos reais, embora seja seguro (fail-closed). | Tolerância de 0,005 × nº de parcelas, ou não exigir igualdade física×financeira (M10): usar a execução financeira + o saldo físico da mesma data. Depois da publicação. |
| A2 | Documental, média | **Itens: o RESULTADOS rotula como "RETROATIVO RECONHECIDO" a soma dos incrementos próprios de cada ciclo** (S1: 103,32), que pressupõe pagamento ao preço do ciclo anterior. Com nada formalizado, o retroativo econômico é 346,68. O Python devolve `None` (VTA-C2). | Excel e web divergem no conceito; risco de uso do 103,32 como valor devido. | Renomear para "decomposição do reajuste (não reconhecido)" ou exibir "—". Antes da publicação (texto). |
| A3 | Funcional, média | **Itens com posição oficial (BB2=1) e consumo após a abertura:** o Python reconcilia o remanescente pela abertura (900) contra o Excel (600), marca DIVERGENCIA_RELEVANTE e bloqueia a formalização. O VTA está correto. Base B: 12/12 casos com consumo. | Falso bloqueio. | O espelho Python deve adotar a mesma regra BB2/AL11. Depois da publicação. |
| A4 | Documental, média | **Modo último VTA: a composição do RESULTADOS (C17:C19) não fecha com o VTA.** Base B C1/300: 4.000 + 300 + 9.900 ≠ 10.900. "Conferência da formação" = −3.300 "VERIFICAR DIFERENÇA", com status "APURAÇÃO CONCLUÍDA/VALIDADO". | Documento contraditório. | No modo incremental, exibir a composição base + impacto + movimentos (como o Python já faz) ou ocultar as linhas históricas. Antes da publicação. |
| A5 | Integridade, média | **PCs: o objeto do upload traz `remanescente_reajustado` 7.675,84 (abertura) e `valor_executado_atualizado` 3.714,24, enquanto o Excel traz 6.704,80 e 4.685,28** (S1, CONCILIADO). Termo e Despacho conferidos imprimem os valores corretos. | Risco em outros consumidores (web e sumário). | Derivar o remanescente de D35 quando T49=1. Depois da publicação, com teste. |
| A6 | Metodológica, baixa | **Três políticas de arredondamento no mesmo VTA:** VU arredondado (saldo, historico_VU), VU não arredondado (itens_Consumidos), `round(pago×F)` (Financeiro). S4 Itens × físico M3: +1,78. | Centavos a poucos reais; quebra a equivalência M10. | Decisão de negócio: escolher uma política única. |
| A7 | Metodológica, alta sensibilidade | **Janela do IST deslocada um mês em relação a SGS/ICTI** (ver 01 §1.5). Diferença de até 1,23 p.p. no `ist.csv`. | Altera todo o reajuste se a cláusula prevê outra janela. | Decisão de negócio e jurídica; documentar a cláusula. |
| A8 | Teste, alta | Ver `04_TESTES_E_MUTATION_TESTING.md`. E1, E3 e E4 passam por toda a suíte existente; a semântica Excel só é testada em testes opt-in com Excel nativo. | Erros econômicos não são detectados em CI. | Incluir a suíte independente, opt-in com LibreOffice, como gate de homologação. |

## 3.3 Validado sem divergência
- Fechamento do percentual em 2 casas (HALF_UP) e fator acumulado por produto (`_reajuste_utils`).
- Fator anterior preservado, incluindo o limite pelo ciclo da linha (Excel e Python).
- Retroativo Financeiro e PCs nos 4 cenários; variação negativa aplicada (C4 −1,50%).
- Último VTA (AT2): base + q_elegível × (VU_novo − VU_ant), sem somar o retroativo de novo (36/36 casos da base B; fórmula revisada).
- Fail-closed em: PCs sem abertura e sem posição; Financeiro sem posição (V2, candidata); divergência Excel × Python (V1-PCs).

## 3.4 Não coberto empiricamente (dúvidas ou decisão)
- **Fora dos cenários executados:**
  - Aditivos, supressões e novos itens em ciclos diferentes (item 8 do pedido): só houve revisão de fórmulas, sem cenário executado.
  - Modalidades de pagamento pendente.
  - Movimentos G19/BJ/BM/BN.
  - C0 isolado.
- **Excel nativo:** não executado (CI Linux). Os resultados vêm do LibreOffice.
- **Documentos:** só Termo e Despacho foram conferidos; o Sumário não.
- **Decisões de negócio:**
  - Política de arredondamento (A6).
  - Janela do índice (A7).
  - Conceito de retroativo em Itens (A2).
  - Se precluso + ciclo seguinte reinicia a janela do índice.

## 3.5 Prioridades
1. **Antes da publicação da 12.33:**
   - E1 (trava no B26 Financeiro e no Python).
   - Bloqueio de E3 e E4 quando o efeito começa depois do início da janela.
   - Textos A2 e A4.
   - Confirmar E1, E3 e E4 no Excel nativo.
2. **Logo após:** A1, A3, A5. Correção definitiva de E3 e E4. Reapuração das Coletas afetadas por E2 e E5 na 12.32.
3. **Decisão de negócio:** A6, A7.
