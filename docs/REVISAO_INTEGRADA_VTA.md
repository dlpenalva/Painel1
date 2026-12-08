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

## Conferência financeira por referência (desenvolvimento)
A aba GUIA_VISUAL apresenta C0–C4 e posição atual, em caráter de conferência. Excel e Python apuram a execução no mesmo recorte. A cobertura mensal confirmada admite zeros em lacunas, mas não permite ratear valores do mês em fotografia intermediária. Aberturas de ciclos anteriores são referências históricas, não substitutos automáticos do VTA vigente sem reconstrução dos movimentos seguintes. A prévia exclui aditivos/ajustes até integrar essas regras. O VTA oficial permanece intocado durante a homologação; a CI rápida não substitui recálculo no Excel real.

## Base formalizada: tratamento dos casos com movimentos
O campo CONTROLE!G19 recebe somente o valor líquido comprovado de alterações ainda não incorporadas no VTA anterior nem no impacto elegível do reajuste. Em presença de aditivos, ausência do campo não equivale a zero. Zero explicitamente informado é válido. A ausência de movimentos entre o início dos efeitos e a fotografia é confirmada separadamente, identificando a referência. Se houve movimentos, a quantidade elegível comprovada por item pode ser informada em itens_Remanesc!BJ, sem exigir coincidência artificial de datas. Prioridade: evidência direta da quantidade elegível, posição atual compatível, abertura compatível. Estas regras não alteram a classificação do retroativo ou a política histórica de potencial por PC. A promoção para VTA oficial exige o gate Excel/Python e documental integral.


## Revisão de equivalência — critérios de aceitação

Equivalência entre abertura e posição atual só é exigível quando ambas têm o
mesmo escopo econômico, preços aplicáveis, movimentos e tratamento das
parcelas de execução. A igualdade entre métodos não é presumida: pagamento
e consumo físico podem representar evidências diferentes. A diferença entre
os dois pode ter origem legítima, que deve ser demonstrada.

Achados da revisão do código vigente:
- Financeiro: B26 soma todos os pagamentos e retroativos com D35; T49 exige
  ausência de abertura, não a prioridade da posição atual. W67 inclui a
  competência inteira da data da abertura. Não promover W48 ou W50 sem
  qualificar a cobertura. A conferência candidata agora verifica C/D/G
  independentemente dos caches E/F, inclusive efeito Não, valor zero e
  reajuste negativo reconhecido.
- PC: o motor Python usa o consumo físico quando a posição é válida; a
  fórmula Excel T49 só troca a referência se faltar a abertura. A igualdade
  do total em cenário sem alterações depende de consumo valorizado + saldo
  valorizado = saldo de abertura, respeitado o arredondamento. Não substituir
  a política de potencial positivo por PC, nem contar o principal pendente
  duas vezes.
- Itens: F20+D33 é composição específica de consumo, com deduções e
  modalidades de pagamento pendente. W50 não é o espelho desse método.
  Priorizar a fotografia exige que a execução valorizada corresponda à
  mesma abrangência, sem reaplicar fatores ou perder deduções.
- Base formalizada: base + diferença de valores das quantidades elegíveis +
  movimentos não incorporados. Retroativo é parte do impacto. O valor
  anterior e os movimentos são fechados a centavos antes da soma, em Excel
  e Python; não admitir VTA negativo.

O teste opt-in tests/test_vta_equivalencia_excel_real.py executa a mesma
base sintética nos três métodos em C1 e C4, com consumo zero, parcial ou
integral; compara a prévia incremental, a conferência financeira (quando
aplicável), VTA_FINAL e resultado do upload com o oráculo independente.
O teste deve falhar enquanto o VTA oficial não tiver sido integrado.
CI Linux não comprova recálculo nativo Excel; a execução explícita desse
gate e os cenários de aditivos, pendências e C2/C3 são requisitos da
homologação, não resultados já aprovados. Não publicar dados contratuais
reais no repositório.

A memória da composição incremental é itemizada em BK:BL de itens_Remanesc (ocultas e protegidas), preservando o limite nativo de 8.192 caracteres por fórmula Excel e a distinção entre zero e célula sem dado. A prova de posição atual também exige o ciclo da fotografia compatível com o vigente.


## Regressão geral CI 470 (base 7a25eb0)
Resultado efetivo: 806 aprovados, 6 falhas, 56 skips. As falhas registradas
foram tratadas sem relaxar a segurança de upload: comentários substituídos
por mensagens de validação de dados, apresentação de RESULTADOS idempotente,
descritor da apresentação 12.14 separado do template legado e simulações
11.2/11.3 sem a guia introduzida na 12.14. A regressão precisa ser reexecutada
na revisão corrigida. CI 471 não criou jobs (startup_failure); tentativa de
reexecução retornou 403. Não há aprovação de regressão até execução concluída.


## Rodada seguinte — movimentos e seleção PC (12.14)
A composição incremental candidata aceita agora a reconstrução por item com consumo
e alteração líquida comprovados no intervalo selecionado em CONTROLE!G18.
BM e BN são entradas opcionais; BK/BL continuam ocultas e protegidas. Não se
infere movimento de pagamento, nem se trata célula vazia como zero. BJ mantém
a precedência da evidência direta. A promoção incremental a B26 ainda depende
de integração documental e gates dos métodos.

Nos PCs, somente na Coleta 12.14, com abertura completa, a posição atual é
preferida quando ciclo, data da referência e consumo/saldo de todos os itens
são comprovados e não há aditivo posterior à posição. Excel T49/T50 e Python
usam a mesma condição; quando a prova falta, usam a abertura. O saldo zero
explícito permanece número. Não se altera a regra de potencial positivo
PC a PC, nem o caminho legado de ausência de abertura nesta rodada.


## Ampliação solicitada — escopo de negócio e terminologia
Na versão candidata, incluir execução comprovada ainda não paga no método
Financeiro, distinguindo principal pendente, retroativo potencial e eventual
glosa. Aproveitar a modalidade de pagamento pendente já existente em Itens
Consumidos, preservando o tratamento dos PCs. Solicitação ainda não executada
é compromisso do saldo, não execução nem retroativo reconhecido. A mudança
de classificação no pagamento não pode acrescentar o mesmo principal ou
retroativo novamente ao VTA. O tratamento do potencial negativo exige regra
expressa e teste; não promover automaticamente a política PC aos demais
métodos. Essas ampliações são requisitos pendentes, não entregas concluídas.

Padronização de apresentação: usar “conferência de valores”, “conferência
de evidências” ou “conferência de consistência”, conforme o objeto. Em
diagnóstico de composições diferentes, usar “divergentes”. Chaves históricas,
nomes de funções/módulos e códigos internos mantêm compatibilidade; não
reescrever arquivos já emitidos nem alterar regras econômicas por troca de
vocabulário. A geração da nova Coleta e os alertas identificados recebem
essa padronização; a revisão integral dos documentos renderizados permanece
no gate final.


## Diagnóstico Excel local e revisão gráfica
Em 07/12/2026 a planilha de diagnóstico recalculada apresentou 46 de 56 condições verdadeiras; dez retornaram #VALOR!: precisão do percentual e três verificações financeiras repetidas em três referências. Substituídas operações matriciais de DAY/ROUND por validações escalares, agregação COUNTIFS/SUMIFS e memória oculta AJ:AK. Não considerar resolvido o gate Excel nativo até novo recálculo. G8 recebe formato monetário. GUIA_VISUAL passa à última posição, com barras gráficas em células, sem objetos externos. Tabelas e caches anteriores permanecem em linhas ocultas e protegidas por compatibilidade; a impressão termina na linha 27. B26 não é alterado nesta revisão.


## Execução pendente no Financeiro — primeira integração delimitada
M:R da aba financeiro: principal pendente, efeito independente, glosa definitiva, saldo comprometido atualizado, potencial calculado e status. Confirmação explícita em R76. A memória AL:AM compõe B26/B35/C35/D35 somente quando a modalidade é usada e todas as provas são atendidas. A classificação não usa a diferença físico-financeira. Sem novos dados, preservar o ramo anterior. Python recompõe por competência e verifica caches por parcela; sem prova, não emitir VTA por fallback. A modalidade está bloqueada para documentos formalizadores durante homologação. Potencial negativo fora de PC continua bloqueado. Escopo conservador: sem aditivos/ajustes manuais e com cobertura e posição itemizada na data de corte; integrar esses casos exige testes adicionais. Consumidos e PC mantêm as regras prévias; a classificação comum não presume principal pago ou comprometido onde não há evidência.


## GRAFICOS e prova de upload
A aba passa a GRAFICOS, última, com três gráficos em células: percentual por ciclo (sinal, seleção da apuração), saldo valorizado por referência e diferença de execução por ciclo. Não rotular esta última como impacto total de reajuste. Valores ausentes ficam sem barra; zero numérico distinto de ausência. GUIA_VISUAL anterior permanece aceito como único apoio opcional e as duas juntas são rejeitadas. Tabelas técnicas anteriores permanecem ocultas por compatibilidade. Exige teste Windows e diagnóstico visual.


Apresentação RESULTADOS diferencia principal pago/pendente e retroativos na composição financeira; sem nova entrada, preserva fórmulas anteriores. Retentativa COM limitada para chamadas rejeitadas/ocupadas; não suprimir falha original. A conferência local continua obrigatória.


O saldo comprometido opcional passa a ser informado em CONTROLE!G28 para PCs/Itens, sem somar ao VTA; o Financeiro usa P. O quadro usa campos comuns e distingue subtotais pagos comprovados de execução sem evidência de pagamento. Testes da fronteira de leitura usam caches sintéticos identificados como tais e recusam valores adulterados, ausência de prova e duplicidade de referência. Incluído um novo gate nativo para execução financeira parcial e pendente. Não equivale à validação Excel real.


## Ampliação da modalidade financeira com movimentos
Acréscimos/supressões são admitidos no corte atual mediante validação dos registros de aditivos e conferência da quantidade líquida por item entre a referência e o corte. O valor dos aditivos refletidos é informativo, não é acrescentado novamente. Ajustes B24 e complementos N263 são parcelas separadas quando registros C:G/H em RESULTADOS_DETALHE estão comprovados e R77 confirma ausência de sobreposição. VTA e retroativo manual substitutivos ficam fora da composição automática. A homologação documental permanece bloqueada. Foram acrescentados testes sintéticos de acréscimo, supressão, ajustes assinados e divergência de movimentos. A chamada repetida da rotina de conferências reconhece GRAFICOS e GUIA_VISUAL legado.


## Referências temporais distintas — Financeiro pendente
A fotografia itemizada anterior, dentro do ciclo vigente, pode ser transportada ao corte com consumo efetivo posterior por item (BO), movimentos quantitativos assinados por data e confirmação R78. Quantidade no corte = fotografia + acréscimos − supressões − consumo comprovado. Memória AQ:AS oculta, com prova por item e totais AL11:AL13; diferenças físico-financeiras nunca alimentam a reconstrução. Não permite fotografia posterior nem consumo inferido. A prova de movimentos até a fotografia usa a data original da posição, e não o corte posterior. Cenário sintético de acréscimo depois da fotografia e execução posterior adicionado.


## Fonte incremental da candidata
A escolha explícita Último VTA formalizado alimenta B26 por AT2:AT4, não por GRAFICOS. A memória histórica permanece em AT3 e a diferença em AT5, sem ajuste automático. Python recompõe os dados e confere AT2 e B26. Quando a composição histórica não coincide, o total incremental não inventa distribuição de execução/saldo; modalidades pendentes exigem demonstração da mesma identidade. Emissão formal continua bloqueada durante homologação. A escolha histórica permanece padrão e a versão anterior é lida como prévia. Teste sintético cobre ausência da aba visual e divergência.


## Apresentação e orçamento
GRAFICOS mantém o leiaute e troca a diferença de execução por impacto monetário elegível na data de cada efeito (AU:AX), com zero explícito e ausência distintos. Caso o próprio ciclo tenha aditivo antes/na fotografia sem abrangência demonstrada, o gráfico não fabrica valor; a fonte incremental comprovada pode suprir essa lacuna no ciclo vigente. Adequação lê retroativo potencial dos três métodos quando provado, principal pendente e saldo comprometido como informação; não soma principal nem saldo ao delta do reajuste. Consumidos com evidência de pagamento parcial não transformam o subtotal em reconhecimento integral. Novos testes da identidade de pagamento parcial/posterior e de orçamento. Emissão formal das novas modalidades segue bloqueada durante a homologação.

CI #484: 136 + 26 + 261 aprovados, 9 falhas na leitura retrocompatível (oito arquivos sem MEMORIA_RESULTADOS e um sem guia em modo histórico). Guardas estruturais restauradas e teste explícito acrescentado; exige novo CI. Nenhum resultado dessa bateria autoriza publicação.


## Gate integral e revisão de fronteiras
A correção das nove falhas retrocompatíveis do CI #484 inclui tratamento da ausência de memória técnica. A fonte incremental não permite fallback se escolhida sem seu marcador; fotografia sem aditivos do próprio ciclo exige quantidade direta comprovada se houver movimento até a data da foto. A validação dos movimentos usa valores efetivos, não contagem de fórmulas vazias. O saldo financeiro preserva precisão de quantidade e preço até o arredondamento da parcela. A conferência física/financeira continua informativa mesmo se a composição exigir validação adicional de movimentos. O CI recebe job de regressão integral exclusivo do PR #217, com relatório JUnit e Excel nativo desligado. O cenário C4 é reproduzido aritmeticamente pelos valores relatados, não por arquivo fiscal original.


## CI #487 — sentinelas
141 + 26 + 275 testes dirigidos aprovados; sentinelas 809 aprovados, 56 pulados, 6 falhas. Dois testes exigiam B26 idêntica ao template sem considerar as duas extensões deliberadas; agora exigem a fórmula histórica integral e os dois ramos exatos, além das travas. Dois simulavam legado removendo só GUIA_VISUAL (renomeada para GRAFICOS), sem alterar a regra de aceitação. Dois exigiam a geometria e DVs antigas do Financeiro; passaram a exigir a extensão M:R exata, proteção e gate de geometria. Corrigido também o bloqueio T58=1 na fonte incremental, com teste negativo. Regressão integral da revisão b78e673 ainda em execução na consulta; nova revisão exige repetição.


## Conferência temporal compartilhada e fronteira documental
PCs/Itens podem preencher BO e confirmar G29 em CONTROLE para reconstrução da posição física no corte, dentro do ciclo vigente, reutilizando AQ:AS/AL19. A validação quantitativa dos aditivos foi extraída para uso independente dos ajustes monetários do Financeiro. A reconstrução exige cache e prova individual; a diferença por item com Consumidos é informativa e não altera o VTA. A composição histórica de PC/Itens ainda não é substituída por esta posição: a fonte incremental já pode usar quantidades comprovadas na data de efeito nos três métodos, e a promoção da fotografia ao motor histórico requer conferência nativa da cadeia T49:T53 e da abrangência de consumo. O objeto canônico transporta as novas provas; o Sumário disponibiliza quadro econômico não somável de homologação; os geradores diretos de Termo e Saneador bloqueiam a emissão quando novas modalidades estão ativas, sem alterar o caminho homologado de Consumidos. Testes de identidade por item, reconstrução comum, rejeição de ausência e bloqueio documental acrescentados. Nenhuma equivalência monetária artificial.

### PC temporal: composição histórica com prova explícita
G29 habilita a recomposição PC na mesma referência do corte com abertura completa, movimentos comprovados e consumo adicional BO declarado. AY guarda a execução física acumulada, AQ:AS o saldo. T49:T53 usam essa posição somente com AY202=OK. T25/T40 não recorrem ao histórico alternativo se a seleção explícita não estiver comprovada. PCs anteriores e retroativo potencial preservados. W50 compara execução e saldo na mesma referência sem ajuste pela diferença. Itens Consumidos mantém sua própria execução; a posição reconstruída é conferência por item. Emissão formal bloqueada. Recálculo nativo indispensável.


## Estabilização técnica (CI #492 → revisão seguinte)
Onze falhas exclusivas da candidata no CI #492 classificadas individualmente.
Regressões reais corrigidas no código: (1) o upload passava a avisar que
RESULTADOS deixou de ser a última aba em toda Coleta 12.14 (GRAFICOS é a
última por construção); o aviso agora só ignora a aba de apoio delimitada;
(2) `_gate_vta_canonico` deixava de reconhecer o gate de aditivos na própria
Coleta gerada; agora atravessa somente os envoltórios exatos da 12.14 e exige
o gate no núcleo homologado; (3) cálculo (ROUND/SUM) introduzido na aba
executiva RESULTADOS (C9, D9, C21), contrário ao contrato homologado e
mascarado pela falha preexistente de contagem; os cálculos passaram para a
memória oculta MEMORIA_RESULTADOS!AL20:AL22, com a mesma semântica.
Expectativas legadas atualizadas apenas com a forma exata das extensões
auditadas no diferencial célula a célula produção × candidata
(tests/_extensoes_coleta_1214.py): fórmula homologada integral no ramo
padrão, ramos condicionais literais, BJ:BO acrescentadas à direita de
itens_Remanesc sem deslocamento, GRAFICOS como única aba após RESULTADOS.
As conferências da página de upload foram isoladas em função própria
(sem duplicar os quatro cards). A falha exclusiva da produção dependia da
ordem de execução (stub de pythoncom criado por outro arquivo); o teste
passou a criar seus próprios stubs locais.
CI do PR 217: regressão integral da candidata e da produção em quatro fatias
determinísticas (crc32 do arquivo), com PYTHONHASHSEED fixo, e gate
diferencial (tools/gate_diferencial_regressao.py) que reprova falha nova,
divergência não classificada, teste removido ou skip novo. Falhas
preexistentes idênticas continuam falhas e dependem de decisão do usuário;
as divergências classificadas estão em docs/regressao_pr217_classificacao.json.

## Rodada consolidada de estabilização (pós-CI #495)
Adequação (tests/test_adequacao_web_golden.py): o motor estava correto. Pela
regra vigente desde a 12.20 (PR #204), a projeção futura só é determinada com
saldo contratual elegível demonstrado e nunca o supera; a fixture do golden
não trazia saldo, e a página exibiu corretamente o total parcial (R$ 16.888,59,
só o retroativo). Memória independente: média = 557.972,10 / 39 meses =
14.306,98; referência = round(média bruta × 1,1201; 2) = 16.025,24; diferença
= 16.025,24 − 14.306,98 = 1.718,26; 11 meses = 18.900,86; 2026 = 16.888,59 +
6 × 1.718,26 = 27.198,15; 2027 = 5 × 1.718,26 = 8.591,30. A fixture recebeu
saldo explícito e o teste prova os três regimes (saldo suficiente, saldo de
R$ 10.000,00 → 16.888,59 + 10.000 × 12,01% = 18.089,59, e sem saldo).
Baseline de RESULTADOS: as fotografias dos 12 cenários são idênticas na
candidata e na produção (bf9e637); a diferença para o snapshot do PR 0 é
estrutural/textual, sem nenhum valor monetário alterado na web e nos documentos.
Gate diferencial: classificação vinculada à assinatura SHA-256 do corpo
normalizado (candidata e base); falha que vira skip, teste removido e
classificação órfã bloqueiam; a versão só é normalizada entre aspas exatas ou
após "Cl8us"/"Coleta", nunca em números soltos.
CICLO_EM_EXECUCAO: o template alcança a aba só por INDIRECT protegido; a
Coleta gerada acrescenta referências diretas (1.404 na 12.14). Sem a aba e com
referência direta ou #REF!, o upload bloqueia com orientação; arquivos sem
referência direta continuam aceitos.
Itens Consumidos: no template homologado T49 = 0 e D35 = D33 para Itens; a
posição reconstruída (G29) é conferência por item (oficial = False) e não
altera o VTA. A diretriz de priorizar CICLO_EM_EXECUCAO "nos três métodos" não
se cumpre para Itens nem na produção; limitação pendente de decisão.
Modalidade escolhida sem prova: B26/T25/T40 devolvem "" ou CALCULO MANUAL
REQUERIDO e o Python devolve VTA indisponível (sem recair no histórico).

## Fechamento do PR 217 — preclusão, Itens, gráfico 04 (Coleta 12.14)
Causa raiz (comprovada no Excel nativo): a marca de efeito "Nao" era tratada
como "sem reajuste algum". financeiro!E=C para G<>"Sim"; itens_PC!H/J=0 para
L="Nao"; MEMORIA_RESULTADOS!B10:B14 somava só G="Sim". O gerador marca "Nao"
no ciclo precluso e nas competências anteriores ao início do efeito — a
parcela voltava ao preço original, embora historico_VU mostrasse o preço já
reajustado (C1 5%, C2 4%, C3/C4 preclusos: VU 109,20; execução de C3/C4 a
100,00; VTA 6.170,40 em vez de 6.391,20 no caso sonda).
Regra aplicada: "Nao" = sem reajuste PRÓPRIO; a parcela conserva o fator dos
reajustes já ADQUIRIDOS na data — último ciclo computado cujo início do efeito
(parametros!H) é <= data, lido em parametros!E11:E15. O fim da janela não é
usado (o início do efeito desloca as janelas seguintes; comprovado no cenário
"efeito_parcial"). Ciclos formalizados (COMPUTAR = Nao) não entram: pagamento
já pelo preço atualizado não é reajustado de novo. Fator anterior 1 reproduz a
forma homologada. A expressão é escalar (quatro termos IF), porque fórmula
gravada pelo openpyxl é avaliada com interseção implícita no Excel e uma forma
matricial sobre H2:H6 lia só a linha corrente.
Mudança de regra a ratificar: o PC anterior ao início do efeito do próprio
ciclo (Etapa 26C, PC-C3-PRE de 10/04/2025) deixa de ter retroativo zero e
conserva o reajuste de C2 computado (20,00 sobre 1.000,00). O template bruto
não recebe a instalação; a Coleta gerada sim.
Espelhos Python: leitor do Financeiro (parcela sombra), leitor de PCs, motor
por ciclo (fator dos reajustes adquiridos na data do PC), conferência AK e
Financeiro pendente. Sem cache de E11:E15 o fator é derivado de parametros!A/E.
Coleta anterior à correção (cache sem o fator) é bloqueada no upload.
Itens Consumidos: posição de CICLO_EM_EXECUCAO válida, completa, no ciclo
vigente e coincidente item a item com contratado − consumido declarado
(|dif| <= 0,005) passa a ser o saldo oficial (D35 = AL11, prova BB2); senão o
saldo derivado D33 é mantido; Excel × Python divergentes fecham o VTA. A
tolerância é concatenada ao critério do COUNTIF ("<"&-0,005): o literal
"<-0.005" é lido com o separador decimal do Excel (pt-BR) e contava as "".
GRAFICOS 04 (linhas 69-80): VU por ciclo do item selecionado (historico_VU),
percentual próprio, variação acumulada, precluso destacado; sem média entre
itens; aba segue delimitada (A1:J80, sem objetos), 01-03 preservados.
Reconciliação (defeito já presente na produção 7fad1be/bf9e637): no método PC
sem abertura/posição completa (T26 = 1) o Excel devolve "CALCULO MANUAL
REQUERIDO" e B26 vazio, mas o Python apresentava VTA (414,20 na produção para
o cenário dirigido) como CONCILIADO e sem bloqueio, porque o VTA vazio era lido
como "sem cache". Com T25 = "CALCULO MANUAL REQUERIDO", VTA vazio no Excel com valor no
Python passa a ser DIVERGENCIA_RELEVANTE: formalização bloqueada e VTA_FINAL
deixado em branco nos documentos, sem escolher nenhum dos lados. Coleta sem
cache mantém o status RESULTADO_XLS_INDISPONIVEL_POR_CACHE.
Limite pelo ciclo da linha: o índice do fator anterior nunca passa do ciclo
anterior ao da própria linha (financeiro!B, itens_PC!C). Uma marca "Nao"
gravada depois do início do efeito do próprio ciclo continua sem o reajuste
PRÓPRIO (regra homologada EF-G1, "o cálculo respeita G"), mas conserva os
ciclos anteriores. Baseline 11 (PC-2025-003, C2, posterior ao corte): delta
potencial 0 -> 7.436,80 = 145.250,00 x 5,12% de C1, vigente desde 01/07/2024
— consequência direta da correção, não regressão.
