# Cl8us 12.38 / Coleta 12.19 — correções econômicas, temporais e visuais

Base: `0e7318b` (Cl8us 12.37 / Coleta 12.18). Ponto de restauração:
`restauracao/producao-cl8us-1237-coleta-1218`. Regras primárias (RP-1 a RP-9)
inalteradas; R2, R7, R9, R10 e R11 integradas. Nenhum segundo motor: a
conferência lê as fontes já existentes e não altera o VTA.

## 1. Conferência econômica obrigatória (PCs e Financeiro)

Compara, na data da fotografia física do ciclo vigente, o consumo físico
valorizado pelos preços contratuais com a execução informada:

* consumo físico = Σ ROUND((quantidade contratada − remanescente na fotografia) × VU original; 2);
* PCs: Σ VALOR_PC dos pedidos com data anterior à fotografia (demanda emitida);
* Financeiro: Σ pago + pendente + dedução definitiva das competências anteriores à
  fotografia (exige fotografia no 1º dia da competência).

Tolerância de arredondamento: máx(R$ 0,01; R$ 0,005 × nº de itens).

| Estado | Quando | Efeito |
|---|---|---|
| Validado | diferença dentro da tolerância (arredondamento identificado) | nenhum |
| Validado com ressalva | Financeiro: diferença explicada por deduções/pendências informadas | nenhum |
| Pendente de confirmação | diferença efetiva, em qualquer sentido | VTA só para análise; formalização bloqueada |
| Bloqueado | remanescente maior que a quantidade contratada | idem |
| Não foi possível conferir | bases não comparáveis: sem fotografia, movimentos anteriores à fotografia, reajuste anterior formalizado, competência parcial, itens ou registros incompletos | nenhum (sem bloqueio genérico) |

* Nenhuma compensação automática; a causa da diferença não é presumida.
* Prova dupla: Excel (`MEMORIA_RESULTADOS!BQ:BS`, oculta) e Python
  (`_conferencias_execucao.conferir_consumo_execucao`) — divergência deixa a
  conferência pendente. Coletas anteriores à 12.19 são conferidas pelo Python.
* R9/R11: o bloqueio tem escopo `vta` (categoria `pendente_confirmacao`);
  percentual, preços, retroativo, potencial, saldo e adequação seguem avaliados
  pela própria evidência. Sumário e Despacho podem sair com resultados parciais.
* Alertas com os textos aprovados em `RESULTADOS!C13` (junto ao VTA, antes da
  composição), no status (`B3`/`G6`/`C27`) e na WEB (página 03, abaixo dos cards
  do VTA).

Caso real (C1 IST; contrato 18.918.796,23): fotografia 09/04/2026; consumo
11.695.648,95; PCs anteriores 11.748.710,72; diferença 53.061,77 (0,45%) →
pendente de confirmação; VTA 19.194.331,04 inalterado, disponível para análise.

## 2. Demanda, consumo e pagamento

* PC emitido indica demanda; não comprova consumo nem pagamento (texto de
  `RESULTADOS!D17` e título "PCs PAGOS — EXECUÇÃO RECONHECIDA POR CICLO").
* PC sem efeito financeiro (`EFEITO_FINANCEIRO_PC = Nao`) entra pelo valor
  original (+ incremento já devido) no "valor atualizado considerado"
  (`itens_PC!I`, `P2:P8`; card "em análise" da WEB). A coluna F (identificador
  `VALOR_ATUALIZADO`, regra 26C) permanece como cálculo auxiliar, esmaecida.

## 3. Referências temporais

* Fotografia física deslocada do início do ciclo (`parametros!I ≠ C`) é
  "Fotografia física Ck", nunca "Abertura Ck" (RESULTADOS 68–71, GRAFICOS 61–64,
  fotografias econômicas do Python).
* Datas e moeda em `TEXT` usam formato independente do idioma do Excel.

## 4. Valores hipotéticos

Fora da apresentação: valor "com o reajuste" e diferença dos PCs sem efeito
financeiro (`RESULTADOS_DETALHE` G17:H20 e linha 23; `RESULTADOS` D57:E60) e o
cenário "contrato original integralmente reajustado" (`RESULTADOS_DETALHE` linha
12). Os cálculos auxiliares internos (`MEMORIA_RESULTADOS` T88/T89/T29/T30,
`comparativo_VTA!B208`, `referencias_vta.forma3`) foram mantidos. Retroativo
potencial e estimativa da adequação (R10) preservados.

## 5. Gráfico 03

Ciclo computado sem impacto determinável: "Impacto monetário não apurado", com
motivo (datas do efeito e da fotografia) e orientação; o impacto reconstruído é
exibido como número; zero continua zero; "—" indica ciclo fora da apuração.
Nenhum valor é preenchido automaticamente.

## 6. Quadros de conferência (FORMA 1 × FORMA 2)

`MEMORIA_RESULTADOS!W48`/`W50` omitiam `BP8` (PCs do ciclo vigente anteriores à
fotografia), parcela que o VTA (`T25`) já soma: as duas formas davam
13.480.021,88 e "coincidiam" sem corresponder ao VTA. Com `BP8`, ambas dão
19.194.331,04 no caso real.

## 7. Terminologia

Diretriz registrada em `CLAUDE.md`/`AGENTS.md`: sem as famílias "reconciliação"
e "glosa" em conteúdo visível. A geração da Coleta falha se sobrar ocorrência
fora dos literais de compatibilidade (`"Glosa"`, `"Pago + glosa + pendência"`,
aceitos só como entrada de Coletas anteriores). Cabeçalho
`financeiro!O1 = DEDUCAO_DEFINITIVA` (leitura aceita o anterior).

## 8. CONTROLE

"EM TESTE" removido do quadro do VTA (mantidos "opcional" e "comece pela linha
17"); contorno comum para as tabelas da coluna D e para Orientador +
Diagnóstico + pedido ao fiscal; versões (`A16:B17`) com a tipografia do resumo.
Posições preservadas (`CONTROLE!B16` é lido como marcador de versão).

## Limitações

* O Financeiro só é conferido com fotografia no 1º dia de uma competência.
* Movimentos contratuais anteriores à fotografia tornam a conferência "não foi
  possível conferir" (sem reconstrução automática).
* Objetos internos não renderizados (`objeto_processo`, painel/assistente/dossiê)
  mantêm a soma integral da coluna F para compatibilidade.
