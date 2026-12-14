# Cl8us 12.37 / Coleta 12.18 — pacote integrado (R2, R7, R8, R9, R10, R11 e E6 Financeiro)

Base: `b7f610078c612f497bd482d94ed695ced3b0e74a` (Cl8us 12.36 / Coleta 12.17).
Ponto de restauração preservado: `restauracao/producao-cl8us-1236-coleta-1217`.
As regras primárias ratificadas (`docs/REGRAS_PRIMARIAS_CL8US.md`, `CLAUDE.md`,
`AGENTS.md`) não foram alteradas. Este documento registra as decisões desta entrega.

## Decisões

### R9 — zero declarado, ausência, contradição, indeterminação, não aplicável
* Zero expressamente declarado é informação válida quando compatível com as demais
  evidências (`SUFICIENCIA_ZERO_DECLARADO`). Ausência nunca vira zero.
* Não há regra absoluta que impeça o bloqueio de um zero contraditório: a trava que
  demonstra a contradição (E7, A3N, divergência) continua prevalecendo
  (`SUFICIENCIA_CONTRADITORIO`).
* R77, G29, “declaração sem consumo” e as demais confirmações expressas: intactas.

### R11 — disponibilidade de cada resultado × autorização para emitir documentos
* Matriz por resultado (`_capacidades_apuracao.avaliar_suficiencia_resultados`):
  percentual, preços, retroativo, potencial, saldo, VTA e adequação.
* Cada bloqueio documental tem escopo (`_politica_entrega_segura.classificar_bloqueios_documentais`):
  global (compatibilidade, precisão anterior, bloco não reproduzível) ou por resultado
  (travas E1/E3/E4/E6/E7/A3N/PE/T/P e divergência 12.36, cada uma com os resultados
  que compromete).
* Bloqueio por resultado: Sumário e Despacho ficam disponíveis com “resultados
  parciais” e listam os não emitidos com o motivo; textos sem conclusão automática
  de aprovação, formalização ou pagamento. Termo, Minuta, DOU e Garantia continuam
  exigindo os resultados indispensáveis (percentual, retroativo, VTA). A Adequação
  depende do saldo elegível comprovado, nunca do VTA.
* Chamador sem escopo (legado): comportamento idêntico ao da 12.36.

### R8 — potencial positivo, negativo não confirmado, contemplado, adicional, negativo reconhecido
* As apresentações oficiais usam o potencial positivo apurado (PC a PC, mesma regra de
  `MEMORIA_RESULTADOS!BP2`); o líquido técnico permanece só como medida técnica
  (`retroativo_potencial_liquido_tecnico`).
* Parcelas separadas: positivo apurado, negativo não confirmado, positivo já
  contemplado (BP4), adicional incorporado ao VTA (BP5/T39) e reajuste negativo
  efetivamente reconhecido. RP-1 preservada.

### R2 — fotografias econômicas por referência (três métodos)
* O bloco 8 da GRAFICOS (linhas 58–67) passa a apresentar, por referência (aberturas
  C0–C4 e posição atual), data, quantidade remanescente, execução acumulada
  atualizada, saldo e VTA demonstrativo, para Financeiro, PCs e Itens.
* Abertura: posição no início da data da fotografia (sem a execução da própria
  data). Aditivos posteriores à abertura não retroagem a ela: com movimento posterior
  (`DELTA_POSTERIOR_ABERTURA_Ck ≠ 0`), o saldo é `Σ QTD_REM_BASE_Ck × VU_k`; sem
  movimento posterior, a fórmula 12.36 fica intacta (BASE = AJUSTADA).
* PCs: execução da abertura k = execução já reajustada dos ciclos anteriores
  (T21 + retroativos reconhecidos + potenciais positivos elegíveis de cada ciclo
  anterior) + PCs do ciclo k anteriores à data; o potencial atual nunca é levado a
  posições anteriores.
* Posição atual: inclui a execução do ciclo vigente até o corte, quando comprovada.
* A referência oficial converge com B26 ao centavo; fora disso as fotografias não são
  apresentadas. O VTA demonstrativo fica visualmente separado do oficial (WEB:
  expander próprio; Sumário: anexo “não oficial”; Despacho: só a remissão, sem valor).
* Prova dupla: o Python recompõe execução e saldo das fontes e confere com o Excel.
* Sem dependência circular: no Financeiro, BD2/BD7/BH4/BH5 leem GRAFICOS D/F/H/J
  60–65; o ramo do Financeiro dessas células avalia só a fórmula 12.36 (o método é
  testado em `IF` próprio, nunca dentro de `AND`).

### E6 Financeiro — item nascido depois da fotografia do ciclo vigente
* Cenário independente criado primeiro no oráculo:
  `AD_novo_item_C4_apos_fotografia` (gates `E6_AD_novo_pos_fotografia_fin/_pc`,
  oráculo 15.390,08).
* `BD6` e `auditar_referencia`/`_comparacao_consumo` aceitam a linha do item só com
  abertura zero comprovada: sem quantidade na referência (B = 0), nascimento no ciclo
  vigente, quantidade contratual zero na abertura, inclusão efetiva entre a
  fotografia e o corte e movimentos do período iguais aos aditivos posteriores à
  abertura. Faltando qualquer prova, o bloqueio permanece.

### R10 — natureza dos valores da adequação orçamentária
* Os quatro limiares (12 meses, 6 meses com movimento, 12 registros, 2 ciclos
  completos) foram mantidos e passam a valer também para o Financeiro, com motivos
  próprios; nenhum limite novo.
* Cinco naturezas separadas (WEB e texto SIGA): obrigação retroativa reconhecida;
  estimativa de impacto futuro com base no histórico; simulação indicativa com
  histórico limitado; limite máximo do impacto futuro; potencial adicional sujeito a
  confirmação (cenário). Só a obrigação reconhecida e a estimativa compõem o total a
  readequar.
* Cobertura: meses com execução, zeros declarados (execução inexistente comprovada) e
  meses sem informação (não tratados como zero), concentração no maior mês.
* Simulação indicativa só com ≥ 2 meses com execução, saldo elegível comprovado e
  vigência válida; ocorrência isolada nunca vira recomendação recorrente. Sem saldo
  elegível comprovado, nenhuma projeção; o saldo nunca é derivado do VTA.
* Resultados normativos dos casos já suportados: preservados (testes de Adequação
  inalterados).

### R7 — terminologia de deduções
* Rótulos visíveis: “Dedução definitiva”, “Valor da dedução” e
  “Pago + dedução + pendência”.
* Preservados: identificadores internos (tipo canônico `Glosa`, cabeçalho
  `financeiro!O1 = GLOSA_DEFINITIVA`), fórmulas compatíveis (aceitam o rótulo novo e
  o anterior) e a leitura dos rótulos anteriores (`Outros`, `Glosa`,
  `Pago + outros + pendência`). Usos de “Outros” sem relação com deduções: intactos.

### Pendências mantidas
* G29 + E3 e bases coexistentes continuam bloqueadas sem demonstração econômica. A
  ausência de cobertura do oráculo, isoladamente, não constitui prova de
  impossibilidade econômica: é insuficiência de demonstração.

## CI
* `ci-pr.yml`: o ramo `feat/cl8us-1237-pacote-integrado` entra nas condições dos jobs
  de evidência documental, regressão integral candidata, regressão da base e gate
  diferencial. Os demais PRs não ganham custo.
* **Melhoria futura (não implementada nesta entrega):** cache da regressão integral
  da base de produção (resultado por commit da base), para não reexecutar a base a
  cada push do PR.

## Limitações conhecidas (anteriores a esta entrega)
* `MEMORIA_RESULTADOS!BF6` (12.36) tem literais de fórmula acima de 255 caracteres; o
  Excel nativo calcula a célula. A guarda nova impede qualquer outro caso.
* `GRAFICOS!J59` é mesclagem de célula única desde a 12.36; a 12.37 não cria nenhuma.
* Dois testes de `test_formalizacao_compat_etapa3.py` (caso real golden_26) falham
  também na base 12.36, por arquivo externo fora do CI.
