# Cl8us 12.30 — Documentos de pagamentos pendentes e leiaute

Baseline publicada: Cl8us 12.29 / Coleta 12.12, 60a738031f8706225b929411e5cc18983d7db5c6. CI pós-publicação #424 aprovado. Branch isolada; sem alteração da main.

## Escopo e critérios de aceite

1. Usar a memória canônica homologada como fonte dos valores; não alterar motor financeiro ou estender ciclos. Preservar Valor pago e Outros legados. Não tratar consumo como pagamento confirmado.
2. Evidenciar, por ciclo, consumo base, pago, dedução definitiva, principal pendente, retroativo sobre pago, retroativo potencial e atualização do pendente. Conferir cache Excel contra a memória sem copiar cache para o motor. Ausência não vira zero.
3. Decompor o VTA canônico sem dupla contagem: execução atualizada sem parcelas pendentes + principal pendente + retroativo potencial + saldo remanescente. A parcela pendente não é saldo físico futuro nem obrigação administrativa reconhecida. Se o potencial for negativo, manter VTA indisponível até decisão metodológica.
4. Liberar Apostila, Despacho e Sumário somente após gate integrado, mantendo demais bloqueios materiais e o fluxo de confirmação da área gestora/GCC. Adaptar textos ao método e aos ciclos efetivamente demonstrados; não chamar retroativo sem evidência de pagamento de reconhecido a pagar.
5. Auditar painel, Assistente Fiscal, Adequação Orçamentária e demais saídas; não liberar consumo de valor incorreto. Testes de invalidação por novo upload e ausência de cache.
6. Aplicar diretrizes visuais aprovadas nas abas itens_Consumidos e CONTROLE (histórico), sem alterar coordenadas, fórmulas, validações, proteção ou orientador. Entradas amarelo suave; cálculos azul/cinza; pendentes âmbar; negativos/deduções em vermelho com sinal. Não foi recuperado o protótipo gráfico original; não afirmar reprodução pixel a pixel. Revisar WEB com mesma hierarquia sem alterar módulos não relacionados.
7. Regredir todas as funcionalidades da 12.29; validar Excel COM, documentos PDF/DOCX renderizados e valores. Em caso de qualquer falha, corrigir na branch e repetir os gates necessários. Sem aprovação intermediária de decisões técnicas. Publicação exige autorização explícita.

## Estado
A primeira implementação adiciona prova de valores e decomposição da memória, incorporadas ao leitor oficial, e acabamento local das duas áreas de planilha. A emissão formal continua bloqueada até a integração completa. Não confundir prova numérica com confirmação administrativa. C5, C6 e Cn continuam fora do escopo.

## Integração documental em desenvolvimento
A decisão central exige prova por parcela, ausência de bloqueios da política e conclusão efetiva do XLS. As três minutas consomem o mesmo quadro de parcelas, com VTA e deduções demonstrados. Arquivos 12.12 que conservam a conclusão REVISE não são aprovados automaticamente. As demais saídas continuam protegidas. Resta homologar o status na Coleta nova, a integração dos consumidores WEB e os documentos renderizados.
