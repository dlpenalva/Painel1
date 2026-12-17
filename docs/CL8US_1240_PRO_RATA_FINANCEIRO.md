# Pro rata da remuneração mensal fixa

## Integral — mês cheio

No Financeiro, com remuneração mensal fixa e critério Integral, informe
as datas exatas dos efeitos em G56:G59. O fator da competência é o que
vigora no seu primeiro dia e incide sobre o pagamento informado. Um efeito
em 16/04 alcança a competência de maio por inteiro, enquanto abril conserva
o preço de abertura. Com efeito em 01/04, o novo fator já alcança abril.
Essa convenção não desloca a data do efeito nem o preço do saldo na data
de corte. A marca “Não” continua preservando os reajustes anteriores
adquiridos, sem aplicar o reajuste próprio da competência.

PCs e Itens seguem a apuração própria do método quando a lista estiver
preenchida com Pro rata. O Excel e a WEB avisam que a escolha é inaplicável
e a memória diária fica restrita ao Financeiro com remuneração mensal fixa.

## Pro rata — dias corridos

Na Coleta 12.21, selecione o método Financeiro e a combinação de remuneração
mensal fixa e pro rata em CONTROLE!B18:B19. No quadro da linha 50, informe
a mensalidade integral na base dos pagamentos, o início efetivo da vigência
e seu encerramento. Informe em G56:G59 as datas exatas dos efeitos em
apuração. A competência oficial continua sendo definida pela Calculadora.
O dia exato deve pertencer a essa competência e respeitar o intervalo de
12 meses entre efeitos de reajustes da apuração.

Registre em A56:B65 o início de cada alteração formalizada e a nova
mensalidade integral, com referência ao instrumento na coluna D. As datas
evidenciam a mudança de mensalidade e preservam o tratamento de aditivos
sobre quantidades e saldo nas abas já existentes. Confirme em B54 a
conferência dos movimentos quando houver aditivos até o corte.

O divisor é o número de dias corridos do próprio mês. O período elegível
vai da data de início até o menor valor entre o encerramento da vigência e
o corte, ambos inclusivos. Cada alteração de preço ou início de efeito abre
uma faixa. Os valores da competência são arredondados a centavos, com
eventual centavo de fechamento demonstrado na última faixa. A indicação
“Não” em financeiro!G continua preservando os reajustes anteriores e
excluindo o reajuste próprio da competência.

O pagamento da coluna C permanece como evidência. A competência alimenta
o retroativo e o VTA quando o pagamento corresponde à base proporcional e o
Excel e o leitor confirmam o cálculo. A memória da página Valor Global
mostra as faixas, dias, divisor, preços, valores e diferenças. Pagamentos
sob demanda, pedidos e consumos seguem seus registros efetivos. Parcelas
pendentes sem segregação comprovada pelo período permanecem sem apuração
proporcional.

## Evidência dirigida do PR #228

- **Integral, efeito em 16/04, mensalidade de R$ 100.000,00 e reajuste de 5%.**
  A candidata anterior calculava R$ 105.000,00 em abril. Após a correção,
  Excel e WEB conferiram abril por R$ 100.000,00 e maio por R$ 105.000,00,
  com reajustes de R$ 0,00 e R$ 5.000,00, respectivamente.
- **Calendário e ciclos.** Excel e leitor produziram R$ 102.321,43 em
  fevereiro/2023 (28 dias), R$ 107.027,59 em fevereiro/2024 (29 dias) e
  R$ 114.483,87 em março/2025 (31 dias). No último caso, a competência
  sem efeito próprio preservou o fator 1,092 dos dois reajustes anteriores.
- **Dados obrigatórios e métodos.** Sem mensalidade-base no pro rata, o
  Excel e a WEB deixaram retroativo e VTA indisponíveis. Em PCs e Itens, o
  Excel e a WEB exibiram o aviso de inaplicabilidade e a memória diária
  permaneceu ausente.

O diferencial local usou a árvore exata da produção Cl8us 12.39,
commit 7d44af44458f80c701b94f1d6aa2e7fbab53b171. As quatro Coletas
fictícias da homologação operacional foram recalculadas no Excel nativo
da base e os mesmos arquivos passaram pelo fluxo oficial de upload de
ambas as árvores. A Coleta real da R19 foi usada nas duas árvores a partir
dos mesmos bytes, mantidos fora do repositório. Em cada entrada foram
comparados dez campos, incluindo VTA, retroativo, potencial, composição,
formalização, estado da apuração, bloqueios e conferência econômica.

| Cenário | VTA em ambas as versões | Retroativo em ambas |
| --- | ---: | ---: |
| Financeiro | R$ 23.800,00 | R$ 250,00 |
| PCs | R$ 26.882,00 | R$ 978,00 |
| Itens | R$ 23.232,00 | Indisponível |
| Financeiro bloqueado | Indisponível | R$ 250,00 |
| Coleta real da R19 | Preservado | Preservado |

As cinco comparações tiveram zero diferenças. A regressão integral já
existente e o gate diferencial foram habilitados especificamente para o
PR #228. O workflow compara a candidata com o SHA da base do PR e
publica os relatórios JUnit e o resultado diferencial.
