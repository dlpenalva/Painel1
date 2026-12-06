# Cl8us 12.30 — Documentos de pagamentos pendentes

Baseline publicada: Cl8us 12.29 / Coleta 12.12, 60a738031f8706225b929411e5cc18983d7db5c6. CI pós-publicação #424 aprovado. Branch isolada; sem alteração da main.

## Escopo e critérios de aceite

1. Usar a memória canônica homologada como fonte dos valores; não alterar motor financeiro ou estender ciclos. Preservar Valor pago e Outros legados. Não tratar consumo como pagamento confirmado.
2. Evidenciar, por ciclo, consumo base, pago, dedução definitiva, principal pendente, retroativo sobre pago, retroativo potencial e atualização do pendente. Conferir cache Excel contra a memória sem copiar cache para o motor. Ausência não vira zero.
3. Decompor o VTA canônico sem dupla contagem: execução atualizada sem parcelas pendentes + principal pendente + retroativo potencial + saldo remanescente. A parcela pendente não é saldo físico futuro nem obrigação administrativa reconhecida. Se o potencial for negativo, manter VTA indisponível até decisão metodológica.
4. Liberar Apostila, Despacho e Sumário somente após gate integrado, mantendo demais bloqueios materiais e o fluxo de confirmação da área gestora/GCC. Adaptar textos ao método e aos ciclos efetivamente demonstrados; não chamar retroativo sem evidência de pagamento de reconhecido a pagar.
5. Auditar painel, Assistente Fiscal, Adequação Orçamentária e demais saídas; não liberar consumo de valor incorreto. Testes de invalidação por novo upload e ausência de cache.
6. PRESERVAR o leiaute da Coleta 12.12 e do WEB 12.29. Por determinação expressa do usuário em 06/12/2026, retirar a revisão visual geral e o acabamento localizado não aprovado. Alterações exclusivamente funcionais de rótulos/status e apresentação dos valores dos documentos devem respeitar a estrutura visual vigente. Nenhuma reformulação estética poderá ser publicada sem validação visual e autorização específica.
7. Regredir todas as funcionalidades da 12.29; validar Excel COM, documentos PDF/DOCX renderizados e valores. Em caso de qualquer falha, corrigir na branch e repetir os gates necessários. Sem aprovação intermediária de decisões técnicas. Publicação exige autorização explícita.

## Estado
A primeira implementação adiciona prova de valores e decomposição da memória, incorporadas ao leitor oficial, (sem revisão visual). A emissão formal continua bloqueada até a integração completa. Não confundir prova numérica com confirmação administrativa. C5, C6 e Cn continuam fora do escopo.

## Integração documental em desenvolvimento
A decisão central exige prova por parcela, ausência de bloqueios da política e conclusão efetiva do XLS. As três minutas consomem o mesmo quadro de parcelas, com VTA e deduções demonstrados. Arquivos 12.12 que conservam a conclusão REVISE não são aprovados automaticamente. As demais saídas continuam protegidas. Resta homologar o status na Coleta nova, a integração dos consumidores WEB e os documentos renderizados.

## Decisão de escopo — 06/12/2026
O usuário conferiu a Coleta candidata e prefere o leiaute vigente. A reformulação geral de todas as abas não foi implementada; não foi localizado protótipo integral executável. Retirados o módulo de acabamento localizado, sua chamada no gerador e o novo bloco visual WEB. Preservados os testes de layout da versão 12.12, a geração de documentos, a validação por parcela e a evolução funcional. C5/C6/Cn e potencial negativo continuam fora do escopo. O layout não será reformulado sem apresentação prévia e autorização explícita do usuário. A produção permanece na 12.29.

## Evidência Excel real — divergência temporal de F36
Nos quatro cenários válidos novos, o Excel retornou B32/C32/D32 = 1500/150000/162000 (fotografia de abertura C1) e B33/C33/D33 = 500/50000/54000 (saldo após consumo). F44=H44=0, posição física em 31/12/2024 validada. F36 comparava posições distintas. Acrescentada prova restrita às modalidades explícitas, somente para a divergência da comparação histórica: data da posição = data de corte, ciclo e fotografia completos, itens únicos correspondentes, consumo conferido e saldo por item, VU original e total atualizado conferidos. Se a prova faltar, a conclusão histórica permanece. Nenhuma fórmula de valor ou leiaute alterada. Contraexemplos COM de quantidade e data divergentes devem continuar bloqueados.

## Diagnóstico do arquivo Excel recebido
A fotografia física efetivamente gravada confirmou I1, abertura 1500, consumo 1000, saldo 500, VU original 100, VU atualizado 108, posição em 31/12/2024, K13=OK, R13=TRUE, N13=1, M13=0, G13=54000, I10=VALIDADO. Todas as identidades foram verificadas também sobre os caches do XML. A expressão matricial de conferência não liberou F36 no Excel; seguindo o precedente VTA-C2.1 (evitar coerção matricial), as mesmas verificações passam a ser escalares por item em AH/AI na aba técnica oculta. A hipótese de coerção ainda depende da confirmação COM. Preservam-se as condições de data, ciclo, quantidade, VU e demais travas.