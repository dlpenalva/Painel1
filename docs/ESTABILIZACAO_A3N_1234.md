# Frente A — A3N: saldo único e proteção de posição física

Base de produção: `42eaf2911961f69939f7b1a2cafc36cf483aec5d` (Cl8us 12.33 / Coleta 12.14). Branch exclusiva `feat/a3n-estabilizacao-1234`. A issue #218 permanece aberta.

## Causa e regra

O cenário original tem uma fotografia física com cinco unidades a menos que o saldo derivado do consumo. Na 12.33, BB2 recusava a fotografia e o XLS mantinha o saldo derivado (D33/D35), mas o adaptador Python podia usar a fotografia de abertura ao preencher o saldo documental. A diferença registrada 7.675,84 versus 6.704,75 compara referências distintas, não é o valor monetário das cinco unidades contraditórias.

A3N não autoriza escolher uma fonte sem comprovação. A memória BF11 testa discrepância item a item na mesma data, com as precondições de BB2; erros de sinais opostos não se compensam. O gate BF5 fecha B26 e os saldos B35:D35. D33, AL11:AL13 e BA permanecem diagnósticos. A prova Python preserva o bloqueio mesmo para arquivos 12.14 que ainda não possuem BF11. Sem posição comparável, a fonte independente de Itens pode continuar, desde que válida. O saldo que integra o VTA canônico passa a ser compartilhado pela apresentação e reconciliação. O Sumário não reapresenta cache como prévia no conflito. Fonte incremental, regras E1–E7, Financeiro com aditivos e pendências da auditoria permanecem restritos.

## Testes e gate

Adicionar casos positivo/negativo, sinais opostos, dois itens consistentes, saldo zero e ausência. Exigir os novos testes no gate Python, e 40 planilhas / 116 nós no oráculo econômico (95 anteriores; 21 adicionais). Nenhuma exceção de divergência A3N permanece no gate documental. Dois skips antigos Financeiro/aditivos preservados. Rodar também Excel nativo no SHA final, verificar regressões diferenciais na integração com a frente B, e preservar a política de versões. Esta candidata 12.34/12.15 não é publicação.

## Integração com a Frente B

Não tratar as 73 falhas antigas, COM, efeitos parciais, Financeiro com aditivos, IST, arredondamento, C5+ ou leiaute nesta branch. A outra IA pode identificar defeitos em arquivos também alterados aqui; consolidar com revisão por hunk, sem sobrescrever proteção ou atualizar snapshots sem prova. Bump e compatibilidade das duas versões devem ser conciliados na integração. Exigir aprovação final de todos os gates e autorização antes de qualquer publicação.
