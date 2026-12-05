# Solução 2 — Consumo físico e pagamento pendente (proposta experimental)

Baseline homologada: 96540728bfbcd5a706bef16d6d7411097a02dc8a (Cl8us 12.27 / Coleta 12.11).
Não publicar antes de homologação econômica, XLS/Excel, documentos e gate explícito.
C5/C6/Cn fora do escopo.

## Semântica e entradas
Preservar as opções existentes, inclusive o significado histórico de "Valor pago" (diferença glosada) e "Glosa". Não migrar retroativamente.
Proposta de opções adicionais: "Pago + pendência" e "Pago + glosa + pendência".
Reutilizar o bloco de ajustes por ciclo em itens_Consumidos (X:AG); acrescentar somente a entrada de glosa adicional para o caso misto, em coordenada a definir após inventário de ocupação e dependências. Para "Glosa", o valor informado continua sendo a glosa; para as demais opções, o pago. Reusar a base calculada Y e o fator novo AD, sem aplicar novamente reajustes anteriores. Campo vazio não equivale a zero; não presumir pagamento nem pendência. Zero explícito permitido. Caso misto exige glosa explicitamente informada. Rejeitar negativos, não numéricos, inconsistências, base/fator ausentes e pago + glosa superior à base. Quantidade física e remanescente não mudam por situação de pagamento.
Não inferir quantitativos de valores agregados multi-item; utilizar vínculo itemizado documental se necessário. Demanda não entregue não se confunde com consumo já realizado e não pago.

## Identidades propostas para consumo comprovado
B = base monetária anterior ao novo reajuste, conforme mecanismo existente; P = pago considerado; G = glosa definitiva; N = B-P-G (principal pendente). P+G+N=B.
Retroativo reconhecido = P x percentual novo elegível, observado o critério vigente; potencial apurado = N x percentual novo elegível. Arredondamento por parcela a centavos, harmonizar XLS e Python.
Execução econômica deve incluir P+N e reajustes elegíveis exatamente uma vez, sem deslocar N para o remanescente. Preservar regra de potencial positivo por PC; tratamento de potencial negativo para Consumidos ainda precisa de aprovação, não copiar automaticamente a regra PC. Não criar VTA paralelo. Não inferir obrigação válida só por diferença financeira. Conferir data de corte, efeito financeiro, glosas e ciclos preclusos.
Sem ajuste novo, manter exatamente os resultados anteriores.

## Layout
Entradas separadas das saídas, títulos claros e alinhados, fundo amarelo suave para edição, azul claro/cinza para fórmulas, âmbar para principal/retroativo pendente, vermelho suave só para inconsistência. Não depender apenas de cor; rótulos explícitos, valores monetários alinhados, instruções curtas e sem siglas técnicas visíveis desnecessárias. Quadro histórico CONTROLE: preservar D5:H12 e campos G7/G8/G9, validações, proteção e leitura; revisar acabamento visual sem deslocar referências. Preservar todo o Orientador e os avisos existentes. Prototipagem visual separada não é template oficial.
Verificar cabimento sem rolagem excessiva e legibilidade em Excel; não sacrificar dados nem fórmulas por estética.

## Integração a auditar e implementar
Leitor: _ler_ajustes_execucao_consumidos e OPCOES_AJUSTE_TIPO.
Motor: _aplicar_ajustes_execucao_consumidos e _montar_memoria_por_ciclo em _objeto_processo_reajuste.py.
XLS: _coleta_oficial.py, bloco X:AG, fórmulas em MEMORIA_RESULTADOS, RESULTADOS_DETALHE, RESULTADOS e nomes definidos; conferir todos os consumidores do valor pago, glosa, potencial e VTA.
Saídas: _resultado_consolidado, painel, Assistente Fiscal, Apostila, Despacho, Sumário Executivo e Adequação Orçamentária, formatos DOCX/PDF. Usar fonte canônica única e evitar declarar potencial como obrigação reconhecida.
PC: reutilizar status existente; parcial de um PC exige desenho próprio, sem mudança automática. Financeiro: só derivar diferenças com base de execução comprovada. Ambos permanecem inalterados na primeira implementação.

## Casos de aceitação (base de consumo 100.000, fator novo 1,08, saldo atualizado 54.000)
| Caso | Pago | Glosa | Pendente | Reconhecido | Potencial apurado | VTA ilustrativo |
|---|---:|---:|---:|---:|---:|---:|
| Valor pago legado | 90000 | 10000 | 0 | 7200 | 0 | 151200 |
| Glosa legado | 90000 | 10000 | 0 | 7200 | 0 | 151200 |
| Pago + pendência | 90000 | 0 | 10000 | 7200 | 800 | 162000 |
| Misto | 85000 | 5000 | 10000 | 6800 | 800 | 156600 |
| Pago zero, pendente integral | 0 | 0 | 100000 | 0 | 8000 | 162000 |
| Pago 95000 + glosa 10000 | inválido | inválido | inválido | — | — | indisponível |
Além: ausência e zero; reajuste negativo; sem efeito; múltiplos ciclos e preços; arredondamento; compatibilidade legada; PC/Financeiro intactos; conciliação XLS/Python/documentos; abertura Excel sem reparo; listas, proteções e avisos preservados.

Esta especificação é uma proposta de implementação, não uma alteração do motor oficial nem aprovação para publicação.

## Regra 1 — Preservação do cerne (determinação expressa do usuário)
Nenhuma premissa, regra financeira, metodologia, fórmula homologada ou função preexistente pode ter seu comportamento alterado para entradas legadas. A Solução 2 é uma extensão de ativação explícita: sem selecionar uma nova modalidade, o resultado integral deve ser idêntico à baseline 96540728bfbcd5a706bef16d6d7411097a02dc8a. Não inferir premissas ausentes nem ampliar por analogia as regras de PC aos demais métodos. Qualquer regra nova não sustentada pela metodologia existente permanece pendente de decisão e não pode ser publicada. Dados incompletos ou incompatíveis não são convertidos silenciosamente em valores. O teste diferencial dedicado ao PR compara a memória integral em 144 combinações legadas, além dos testes sentinela existentes; não substitui regressão integral, conferência do XLS real nem homologação documental. O ponto de restauração permanece intacto; sem merge antes de aprovação expressa.

## Diretriz de apresentação (05/12/2026)
Na prévia experimental, exibir “Outros” no lugar do rótulo de glosa. O rótulo designa somente as deduções definitivas da base já previstas na regra G; não autoriza classificar outros eventos como desconto. A magnitude G permanece positiva na entrada e no motor. Na apresentação, dedução efetiva recebe sinal negativo e fonte vermelha (#C00000), assim como retroativo efetivamente negativo já apurado; zero e pendência não recebem esse tratamento. Não alterar identificadores, opções históricas ou fórmulas do XLS por substituição textual. Na integração da Coleta, separar rótulos visíveis e valores técnicos, garantindo compatibilidade com arquivos antigos. Evitar nos textos visíveis do site e documentos a palavra vetada pelo usuário e suas flexões, sem substituir por declaração de aprovação indevida.

## Correções pós-CI #422
A Coleta gerada 12.12 acrescenta exclusivamente AM:AP ao bloco existente da aba itens_Consumidos, chegando a 42 colunas; o template binário de referência permanece com 38 colunas. Preservar os limites gerais de segurança do upload. Instruções ficam em células comuns protegidas no bloco AM9:AP12, sem comentários de célula, pois o leitor oficial rejeita esses comentários. O teste estrutural exige a geometria exata de ambos os modelos e o gate de segurança continua ativo. O painel experimental utiliza a mesma projeção do Sumário e as saídas financeiras formais permanecem bloqueadas. Gate Excel COM preparado com opt-in; execução efetiva no Windows/Excel continua obrigatória antes de publicação.
