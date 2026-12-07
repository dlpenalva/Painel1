# Revisão integrada do VTA — contrato de implementação e homologação

Baseline: Cl8us 12.32 / Coleta 12.13, bf9e6379bae86312ca256ed3a2e2f5b72f52fe1b. Desenvolvimento isolado; sem publicação parcial. Escopo inicial C1–C4; C5+ não faz parte desta entrega.

## Princípios
- Percentual aplicável individual fechado a dois decimais de pontos percentuais (política existente de _reajuste_utils.py). Fator próprio e composto mantêm precisão suficiente; valores monetários e VU seguem a política contratual existente, sem trocar silenciosamente a base econômica ou a sequência de arredondamento. Percentuais históricos declarados devem coincidir com os instrumentos formalizados. 3,92% não equivale a 3,93%.
- O método de apuração (Financeiro, PCs ou Itens/Consumidos) não se confunde com a fonte do VTA. Não substituir automaticamente uma fonte por outra.
- Abertura: execução econômica anterior à fotografia + saldo integral valorizado na fotografia + movimentos posteriores não incluídos. Posição atual: execução econômica até a mesma data + saldo valorizado dessa posição + movimentos não incluídos. A parcela consumida após a abertura nunca entra simultaneamente na execução e no saldo da abertura. Datas de competência não provam data de execução dentro do mês.
- A equivalência exige mesmo universo, preços, aditivos, elegibilidade, corte e tratamento de pendências. Pagamentos podem diferir do consumo físico; não supor que a diferença seja erro ou zero. Valor contratado não é projeção de consumo mensal.
- Último VTA: base formalizada anterior + diferenças econômicas das parcelas elegíveis (valor novo menos valor anterior) + alterações contratuais não incluídas na base, contabilizadas uma única vez. Retroativo é parte do impacto, não acréscimo adicional. Não multiplicar VTA integral pelo percentual do novo ciclo. Base formalizada isolada não prova quais parcelas são elegíveis.
- Histórico anterior incompleto não implica execução zero. No modo último VTA, história já contemplada pode ser dispensada mediante confirmação explícita de escopo, referência e pendências anteriores. Dados suficientes para retroativo não tornam VTA automaticamente válido.

## Evidência observada (cache Excel; não recálculo)
Na Coleta 12.13 analisada, MEMORIA_RESULTADOS!D35 aponta para D32 por T49=0 (T26=0). B26 soma D20+B21+D35. A posição atual é válida estruturalmente (W49=1). W48 inclui execução por competência do ciclo vigente até a fotografia via W67, não necessariamente anterior à fotografia. W50 usa E do financeiro até a posição atual, mais saldo. W51 e W52 mostram decomposições divergentes. CICLO_EM_EXECUCAO!F13+G13 coincide com o saldo de abertura valorizado até arredondamento de centavo, mas F13 não coincide com financeiro E do C4. Não promover W50 ou W48 automaticamente.
O campo CONTROLE!G8 atualmente é documental; _ler_historico_valor_contratual não altera VTA. As entradas fornecidas pelo usuário devem ser preservadas.

## Integração planejada (um pacote)
1. Reproduzir caso e variantes sintéticas; formalizar equivalência e bloqueios por referência, método, aditivos, parcelas sem efeito e pendentes. O oráculo independente em tools/vta_referencia_economica.py é apenas instrumento de teste até a integração.
2. Corrigir Excel gerado e motor web juntos: B26/VTA_FINAL, decomposições W48/W50 e diagnósticos, comparativos e documentos. Manter contrato de retroativo reconhecido/potencial e compatibilidade com arquivos anteriores; não reescrever automaticamente arquivos preenchidos.
3. CONTROLE: seleção explícita da fonte do VTA (reconstrução histórica / último valor formalizado), último VTA, data e instrumento de referência, confirmações de abrangência e movimentos não incluídos. Campos em destaque azul claro quando exigidos, cinza quando dispensados; histórico opcional continua possível como conferência, sem duplicidade.
4. parametros: diferenciar visualmente ciclos históricos formalizados e ciclos da apuração; instruções curtas; percentual oficial a 2 casas, cadeia acumulada sem arredondar fatores. Alertar divergência sem alterar documento formalizado.
5. financeiro/itens_PC/itens_Consumidos/itens_Remanesc/CICLO_EM_EXECUCAO: orientar obrigatoriedade por método e fonte; saldo de abertura/posição com datas claras; evitar exigir execução histórica já consolidada no último VTA, sem dispensar dados indispensáveis à apuração atual.
6. RESULTADOS: preservar leiaute; acrescentar apenas alerta condicional de base temporal/financeira insuficiente ou decomposições divergentes, indicando qual informação falta e quais resultados estão sustentados. Não misturar retroativo apurado e VTA não validado.
7. Gate: testes reais de Excel e web, cenários C1–C4, três métodos, duas fontes, consumo integral no último mês, saldo zero, pagamentos não coincidentes com execução, fotografias ausentes e fora do corte, aditivos, preclusão, efeito parcial, retroativo pendente, compatibilidade, documentos; comparação centesimal e aprovação do usuário antes de merge. Incrementar Cl8us e Coleta somente no pacote final. Sem publicar dados dos arquivos reais no repositório.

## Limites
Nenhum valor de VTA é declarado correto apenas porque uma fórmula o produz. Oráculo não é motor produtivo, não inclui automaticamente as regras específicas de cada método, e não substitui homologação Excel/Web.


## Diretriz autorizada: prioridade das fotografias e cobertura financeira

1. Reconstrução histórica, nos três métodos: priorizar CICLO_EM_EXECUCAO quando a fotografia for válida, completa e compatível com a execução da mesma referência. Na ausência ou invalidade, usar a última abertura válida de itens_Remanesc, ajustando a execução àquela referência, sem dupla contagem. Se nenhuma base for suficiente, VTA indisponível. Não substituir execução financeira por consumo físico silenciosamente.
2. Último VTA formalizado: mesma preferência de fonte física, mas reconstruir o saldo elegível na data dos efeitos do novo reajuste quando a fotografia for posterior ou anterior. Não aplicar o novo índice ao saldo atual isoladamente se houve consumo elegível desde a abertura. Aceitar fotografia de outra data se houver confirmação de ausência de movimentos no intervalo ou evidência dos movimentos para reconstrução. Não inferir ausência de consumo de ausência de pagamento.
3. R$ 0,00 é entrada válida. Competências vazias dentro de período confirmado como completo podem ser tratadas como zero, respeitando o escopo da confirmação. Fora da cobertura, ausência não significa zero. Não exigir consumo ou pagamento mensal uniforme.
4. Exibir referência escolhida e motivo da alternativa, com as datas. Comparar as duas fotografias somente quando suas decomposições forem compatíveis. Não promover divergência ao valor oficial automaticamente.
5. Testes de homologação obrigatórios: ambas as fotografias válidas; somente abertura; posição atual inválida; nenhuma válida; saldo zero; consumo integral no último mês; ausência de movimento entre datas distintas; movimentos comprovados entre datas distintas; pagamentos zero ou competências vazias sob cobertura confirmada; ausência de cobertura. Manter os três métodos, retroativo independente e a base de último VTA. Sem entrega ou merge parcial.
