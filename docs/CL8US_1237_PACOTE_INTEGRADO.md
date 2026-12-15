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

## PCs — item nascido após a fotografia e aditivo posterior à abertura (commit 0da0941)
* Cenário `E6_AD_novo_pos_fotografia_pc` (posição atual válida): execução atualizada
  R$ 3.876,08 (inclui R$ 161,84 de execução efetiva de C4), saldo atualizado R$ 11.514,00
  (inclui os R$ 4.000,00 do item novo), VTA R$ 15.390,08; saldo elegível a preços
  originais R$ 10.714,50.
* A prova da posição de PCs (`_pc_posicao_1214`) aceita a linha do item nascido após a
  fotografia só com a mesma prova de BD6 (`_nascido_apos_foto`), refeita pelas fontes; a
  composição Python valoriza o aditivo como quantidade disponível (saldo), nunca como
  execução.

## A3N — saldo executivo (RESULTADOS!F9)
* Origem: `RESULTADOS_DETALHE!B38` (`SALDO_REMANESCENTE_ATUAL`, lido por RESULTADOS!F9,
  G5 e B64) não seguia o bloqueio A3N que já esvaziava `MEMORIA_RESULTADOS!B35:D35`.
* Correção: B38 e C38 envolvidos pela mesma condição (`BF11 = "BLOQUEADO"`); B36/B37
  (executado e abertura) seguem disponíveis para conferência. Nenhuma outra situação de
  VTA indisponível foi alterada (contraprova no gate: E3_S3_pc, E4_S2_itens,
  E6_AD_novo_pc mantêm F9 = D35).
* Documentos (R11): com A3N, Sumário e Despacho podem sair com os resultados parciais
  comprovados, declarando o VTA não emitido e o motivo; Minuta e Termo seguem bloqueados.
  A convergência documental verifica as duas condições e acusa F9 numérico.

## Fechamento pré-publicação — saldo comprovado pela R11
* Auditoria de RESULTADOS!F9 nos 79 cenários e nas 10 Coletas da homologação: a R11
  dava por comprovado (Sumário/Despacho parciais e Adequação) o saldo de dois cenários
  em que ele não é o saldo no corte:
  * `E6N_AD_novo_itens_sem_posicao`: Python 10.729,34 (abertura de C4, inclui o consumo
    do ciclo) × D35 8.830,96; oráculo no corte 8.576,30. A conciliação XLS × Python já
    registrava divergência relevante em `REM_ATUALIZADO_OFICIAL`.
  * `EPE_N_dois_pendentes_pc`: 41.017,34 antecipa o reajuste C2 (efeito posterior ao
    corte); oráculo 39.258,00. O próprio motivo PE declara que o saldo não pôde ser
    valorizado pelos preços vigentes no corte, mas era classificado só para o VTA.
* Correção (sem segundo motor, sem alterar o Excel):
  * PE passa a comprometer também o saldo (`_classificar_motivo_auditoria`).
  * A matriz só dá o saldo por comprovado sem divergência relevante da conciliação
    XLS × Python existente nos campos de saldo (`QTD_REM_OFICIAL`, `REM_BASE_OFICIAL`,
    `REM_ATUALIZADO_OFICIAL`); com ela, o saldo é “informações contraditórias”.
  * A página de Adequação lê o teto da projeção da matriz: saldo não comprovado →
    saldo elegível indisponível (antes a página usava a abertura ou preço sem efeito
    mesmo com o documento bloqueado). O motivo exibido para a Adequação bloqueada é o
    do saldo.
* Alcance medido: dos 89 arquivos, só os dois cenários acima mudam de matriz e de
  documentos; os demais ficam idênticos. O teto da página de Adequação muda em 12 dos 89:
  além dos dois cenários, onde o documento já estava bloqueado (E1_V3 ×2, A1N ×2,
  AD_acr_fin, AD_sup_fin, E6_AD_novo_fin, E6_AD_novo_sem_consumo_fin,
  EPE_N_dois_pendentes_fin, homologação 04). Em 10 o teto anterior divergia do oráculo
  (E1: 0 × 5.991,40; A1N: 5.200 × 4.000; E6/E6N: 9.959,12 × 7.891,40); na homologação 04
  era a abertura (18.000). Em EPE_N_dois_pendentes_pc o saldo a preço original
  (37.033,38) estava correto; fica indisponível por coerência com a matriz (bloqueio
  conservador: o saldo atualizado do mesmo resultado não é comprovado).
* Gate: propriedade nos 79 cenários (saldo comprovado ⇒ Python = D35; não comprovado ⇒
  Adequação indisponível e sem teto): 426 → 505 casos.
* Inventário dos testes acoplados à RESULTADOS
  (`tests/baseline_resultados/inventario_testes_resultados.json`), regravado por
  `RESULTADOS_BASELINE_REGRAVAR=1`: 913 → 915 ocorrências, só acréscimos, ambas do teste
  novo `test_r11_saldo_comprovado_somente_canonico_e_adequacao_sem_teto_sem_ele`:
  a docstring cita `RESULTADOS!F9`/`D35` (classe D) e a leitura de
  `MEMORIA_RESULTADOS!D35` (classe E). Nenhuma ocorrência anterior mudou.

## Conferência dos saldos após a revisão de 7177422

A composição oficial do VTA mantém a referência que a apuração comprovou.
Na rota de PCs pela abertura, a Adequação usa uma base própria a preços
originais. Da abertura já ajustada pelos aditivos, desconta os pedidos
solicitados entre a data da fotografia e o corte, incluindo as duas datas.
O pagamento de um pedido não muda o consumo da base. Um pedido anterior à
fotografia já está refletido na quantidade de abertura. A composição por
posição oficial e a reconstrução temporal continuam com seus próprios saldos.

A tela e a exportação da Adequação usam a mesma origem, com as duas datas.
Sem prova do valor, com pedido repetido, data inválida ou consumo superior à
base, a parcela futura fica indisponível. Os bloqueios da R11 continuam a
prevalecer. O retroativo e o VTA não usam a nova base.

| Caso | Abertura ajustada | Pedidos no período | Teto a preços originais |
|---|---:|---:|---:|
| V2 do oráculo | 6.859,12 | 867,72 | 5.991,40 |
| E3R S3 pela abertura | 39.020,04 | 1.986,66 | 37.033,38 |
| PE S9 pela abertura | 39.020,04 | 1.986,66 | 37.033,38 |
| V2 da homologação | 14.000,00 | 2.500,00 | 11.500,00 |

Na V2 da homologação, 900 + 900 + 700 = 2.500, incluindo o PC-011 ainda
não pago. A conferência física independente dá 45 × 100 + 35 × 200 = 11.500.
O VTA continua em 26.882. O saldo atualizado da abertura usado no VTA é
18.282 e o saldo estimado atualizado é 15.180.

Na Coleta gerada, o cartão F9 omite o resultado para E1, A3N e preço
indeterminável (BI14). O motivo aparece em F8. A memória auxiliar B38
continua auditável e não determina o teto. Com efeito futuro único (BI13),
o cartão usa D35 com sua referência identificada. No PE S9 pela abertura
são 1.532 unidades a 28,21 = 43.217,72. A posição no corte no cenário por
itens é 1.454 × 28,21 = 41.017,34. A diferença de 78 unidades corresponde
aos pedidos do período. Os valores não são intercambiáveis.

A suíte econômica preserva os 505 casos e acrescenta verificações dentro
dos cenários existentes. A comparação independente usa quantidades e VUs
originais do oráculo. O inventário passou de 915 para 922 referências em 112 arquivos.
As sete novas ocorrências cobrem a apresentação, a memória e a verificação
econômica. Duas referências do teste estrutural passaram da classe E para D
porque o mesmo teste agora também verifica o título dinâmico da aba executiva.
As classes A, B e C permanecem iguais. A comparação literal cobre F8, F9, B19
e D19, preservando o ramo incremental dos movimentos líquidos.
O modelo binário permanece intacto. Os novos rótulos aparecem nas Coletas
geradas pela versão candidata.

## Fechamento definitivo: data do rótulo do saldo (F8)

Na rota de Itens sem posição física, o cartão F9 mostrava o saldo no corte
(abertura menos o consumo declarado do ciclo em `itens_Consumidos`), mas o
rótulo F8 o datava pela fotografia de abertura do ciclo. Exemplos:
A3_sem_posicao (6.704,80) e E6N_AD_novo_itens_sem_posicao (8.576,30), ambos com
"Saldo estimado 01/01/2027" em vez de 31/12/2027. Os valores já eram iguais
ao oráculo no corte.

Causa: o rótulo usava `RESULTADOS_DETALHE!B35`, a data da posição de
referência (`posicao_referencia!I5`, que sem posição informada recai na
abertura). B35 e I5 têm consumidores canônicos próprios (C31, H33, C35, o
filtro de data de B36 em Financeiro e PCs, `cobertura_temporal`, as colunas
C e M da posição de referência e a memória B268) e não mudam. A correção fica
só na apresentação. O rótulo "Saldo estimado" passa a ser datado pelo
horizonte da execução deduzida em B36:

* com posição no ciclo vigente (W49 = 1), a data da posição (W70);
* em Itens sem posição, o corte (`CONTROLE!B3`);
* nos demais casos, B35, como antes. Nos PCs sem posição, essa é a cobertura
  dos PCs, que filtra B36.

Alcance medido nas 89 Coletas recalculadas no Excel nativo para o 6e39be7:
uma avaliação independente reproduziu os 89 rótulos atuais sem divergência,
e só três rótulos mudam:

| Cenário | F9 | Antes | Depois |
|---|---:|---|---|
| A3_sem_posicao | 6.704,80 | Saldo estimado 01/01/2027 | Saldo estimado 31/12/2027 |
| E6N_AD_novo_itens_sem_posicao | 8.576,30 | Saldo estimado 01/01/2027 | Saldo estimado 31/12/2027 |
| E6_AD_novo_sem_execucao_posterior_fin | 11.777,68 | Saldo estimado 01/12/2027 | Saldo estimado 31/12/2027 |

No terceiro, Financeiro com posição, B36 é a execução medida na posição de
31/12/2027, não a competência de 01/12/2027. Nenhum valor, fórmula de
cálculo, documento ou tela muda. A WEB e os documentos não leem F8.

Conferências complementares:

* Financeiro sem posição (B35 = competência, dia 01): nenhuma das 89 Coletas
  usa esse ramo para o rótulo. Sem inconsistência comprovada, nada mudou.
* PE_S9_pc_abertura: o cartão traz "Saldo na abertura 01/01/2026" (1.532 ×
  28,21 = 43.217,72), e D19 explica que o consumo posterior reduz o saldo
  elegível. O oráculo, no corte, dá 1.454 × 28,21 = 41.017,34. São conceitos
  diferentes, e cada um vem identificado.
* E3R_S3_pc_abertura (F9 42.326,12 × oráculo 42.325,94): a diferença vem da
  ordem de arredondamento e já existia antes (igual em 1c3baac). A Coleta
  deduz os PCs pelo valor atualizado de cada pedido: 6 × 378,40, sendo 378,40 =
  331,11 × 1,14281409 arredondado, num total de 2.270,40. O oráculo valora as
  78 unidades pelo VU arredondado: 78 × 29,11 = 2.270,58. Por pedido, 13 ×
  29,11 = 378,43 × 378,40. O saldo elegível da Adequação (quantidade × VU) é
  exato.
* C31 ("Data de referência do ciclo em execução") continua sendo a data da
  posição usada para medir o ciclo, como descreve D31. Em Itens sem posição,
  é a fotografia de abertura.

Gate: novo `test_rotulo_do_saldo_datado_pelo_horizonte_do_valor`, com 11
cenários: os dois corrigidos (B35 intacta e F9 = oráculo no corte); Itens com
posição; Financeiro com posição; físico em Financeiro e PCs; saldo no corte;
saldo na abertura; PCs sem posição; ausência de fonte; e preço indeterminado.
São 505 → 516 casos. O contrato literal de F8 (`tests/_extensoes_coleta_1214.py`)
acompanha a fórmula. O inventário foi regravado por
`RESULTADOS_BASELINE_REGRAVAR=1` e passou de 922 para 925 ocorrências, só com
acréscimos do teste novo (classe D: 115 → 118).
