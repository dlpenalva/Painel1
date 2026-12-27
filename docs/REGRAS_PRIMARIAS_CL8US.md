# Regras primárias de negócio — Cl8us

Regras permanentes. Nenhuma correção, refatoração ou otimização pode eliminá-las
ou descaracterizá-las; mudança só com decisão expressa da liderança técnica,
registrada aqui. Cada regra é protegida por testes automatizados permanentes.

# Parte A — Princípios de desenvolvimento

Dizem como o sistema pode ser alterado. Não são regras do contrato: não criam
direito, valor, prazo ou premissa econômica.

## PD-1 — Fundamentação obrigatória (decisão expressa, 12.43)

1. É proibido inventar premissas, regras financeiras, tolerâncias, quantidades,
   datas ou exceções para reproduzir um resultado.
2. Planilha externa, instrumento publicado ou VTA estimado são dados a conferir.
   Podem estar incorretos e nunca são, por si sós, o resultado esperado.
3. Teste anterior, documento do próprio desenvolvimento e comportamento legado
   não bastam para comprovar a validade econômica de uma regra.
4. Toda alteração com repercussão econômica registra: regra aplicada;
   fundamentação; referência documental existente; arquivo, função ou fórmula;
   comportamento anterior e posterior; premissas a confirmar. Referência não se
   inventa.
5. Sem fundamentação localizada, isso é declarado e a decisão fica com a área de
   negócio; o sistema não a supre por suposição.
6. Faltando elementos, o resultado é indisponível, com motivo e orientação. Os
   resultados independentes que forem válidos permanecem visíveis.

A diretriz vale para mudanças a partir da 12.43. Ela não atesta as regras
anteriores: o que não tiver referência localizada continua sujeito a confirmação.

## PD-2 — Independência dos cálculos e de sistemas externos (decisão expressa, 12.43)

1. O resultado decorre só dos dados contratuais, financeiros e físicos previstos
   nos métodos do Cl8us. Planilha, documento formalizado ou cálculo externo é
   objeto de conferência; não comprova o resultado nem serve de alvo.
2. O Cl8us não depende de nenhum sistema corporativo. Saldo mantido em outro
   sistema não é fonte de cálculo, não valida resultado, não condiciona o VTA e
   não tem campo, importação ou atalho próprio, nem sob nome genérico. Onde o
   usuário consulta seus dados não interessa ao motor.
3. É proibido presumir pagamento, transformar mês vazio em zero, inferir
   quantidade a partir de valor, alterar data, ratear por dias, escolher a
   referência mais conveniente ou criar exceção para contrato usado em teste.

## PD-3 — Classificação da fundamentação

Toda regra com efeito econômico recebe uma categoria: **A** norma ou contrato
comprovado; **B** regra de negócio aprovada; **C** identidade matemática ou
financeira; **D** decisão técnica justificada; **E** hipótese a confirmar; **F** sem
fundamentação identificada. E e F não viram regra oficial sem decisão expressa.
Decisão técnica não é regra jurídica.

## PD-4 — Aviso, falta de informação e bloqueio

Distinguir: conferência aprovada; não aplicável; não realizada por falta de
informação; divergência econômica. Só bloqueiam o VTA a divergência e a falta de
elemento indispensável. Conferência auxiliar indisponível não bloqueia o que outro
mecanismo admitido já provou, e não aparece como falha ao lado de uma aprovação.
A mensagem diz o que ocorreu, onde, o que conferir e o que continua disponível.

## PD-5 — Proibição de duplicidade econômica (decisão expressa, 25/12/2026)

Nada pode ser contado duas vezes: reajuste, preço unitário, aditivo, retroativo, pagamento, execução
ou saldo. Qualquer indício ou insegurança de duplicidade gera alerta explícito, com o valor quando ele
é determinável. Risco relevante não esclarecido impede o VTA oficial e a formalização. A declaração
do fiscal não supera evidência concreta. Quando os dados não permitem detectar uma duplicidade, o
alerta diz isso: a ausência de indício não prova que ela não exista.

# Parte B — Regras econômicas e de apuração

## RP-1 — Retroativo potencial dos Pedidos de Compra (12.36 / Coleta 12.17)

**Metodologia.** A incorporação prudencial do retroativo potencial ao Valor Total
Atualizado (VTA) continua válida. O que a RP-1 elimina é apenas a dupla contagem:
cada parcela econômica entra no VTA uma única vez.

**Obrigações** (Excel, Python, WEB, RESULTADOS, Sumário Executivo, Despacho e
Termo de Apostila, de forma coerente):

1. calcular e demonstrar integralmente o retroativo potencial apurado;
2. incorporar ao VTA apenas a parcela ainda não contemplada na execução
   atualizada ou no saldo valorizado (**parcela adicional**);
3. manter o potencial sempre destacado, com a identificação visual (card âmbar,
   rótulo POTENCIAL) e os avisos;
4. distinguir **potencial apurado total**, **parcela já contemplada** e
   **parcela adicional incorporada ao VTA**;
5. informar que o retroativo potencial está sujeito à confirmação da área gestora
   e não representa valor reconhecido nem autorizado para pagamento;
6. preservar a regra dos potenciais negativos: permanecem visíveis, nunca reduzem
   o VTA e nunca compensam parcela positiva;
7. mesmo quando não houver parcela adicional, o potencial apurado continua
   visível e destacado.

**Onde cada parcela está.** Para cada PC elegível (dentro do corte, no cálculo,
ciclo identificado, `itens_PC!J` > 0):

| PC | Onde está a base + reajuste | Potencial |
|---|---|---|
| Ciclo anterior ao vigente (pago ou não) | `T21`/`T22` = base + reconhecido (`itens_PC!O+Q`) | não está em parcela nenhuma → **parcela adicional** (`T39`) |
| Ciclo vigente, data ≥ abertura física de referência (`parametros!I`) | valorização do ciclo vigente ao VU atualizado: abertura (`T23 = ΣY`), posição física (`T50 = ΣCICLO_EM_EXECUCAO!F`), E3 (`ΣBJ`/`ΣBK`) ou fonte temporal (`AY201`/`AL11`) | **já contemplado** (`BP4`) — não é somado de novo |
| Ciclo vigente no ramo “posição atual sem fotografia” (`T26 > 0`, `T49 = 1`, `BP3 = 1`) | `T50` soma os PCs até a posição pelo valor ORIGINAL + reconhecido | PCs até a posição → **adicional**; posteriores (no saldo) → **já contemplado** |
| Ciclo vigente com data anterior à abertura de referência | fora da abertura/posição valorizada: base + reconhecido integram a execução por `BP8` (12.36, fechamento) | **adicional** (conservador) + alerta e contagem (`BP6`) |

Pago × não pago, com tudo o mais idêntico, resultam no mesmo VTA: o reajuste do
PC pago entra como reconhecido (`itens_PC!H`) e o do não pago como potencial
(`itens_PC!J`) — `H` e `J` são mutuamente exclusivos por construção.

**Causa raiz corrigida.** A regra PC-VTA-POT-TOTAL-1 fazia `T39 = ΣT42:T46`
(potencial positivo de todos os ciclos, inclusive o vigente). Como o ciclo
vigente nunca é valorizado pelos PCs, e sim pela posição/abertura ao VU
atualizado, o potencial de um PC não pago do ciclo vigente era contado duas
vezes. Exemplo homologado (cenário 02): PC-011, R$ 700,00, fator 1,32 —
R$ 924,00 já na execução física de C4 + R$ 224,00 de potencial somados de novo:
VTA 27.106,00 em vez de 26.882,00.

**Implementação.** Camada de runtime `_potencial_pc_cobertura_1236.py`
(instalada por `_coleta_oficial.obter_coleta_oficial_bytes`):

* `MEMORIA_RESULTADOS!BP` (oculta): BP2 potencial positivo apurado, BP3 ramo sem
  fotografia, BP4 já contemplado, BP5 adicional, BP6 PCs anteriores à abertura,
  BP7 data da abertura de referência;
* `T39 = BP5` (parcela adicional); `T47 = T41 − BP2` (negativo inalterado);
* cards: `RESULTADOS!D9` espelha o positivo apurado (`BP2` = `T39 + BP4`; a aba RESULTADOS não calcula) e `E9`
  (`T66`) soma o reconhecido ao positivo apurado — o potencial nunca some do card;
* Python: `_motor_composicao_vta._composicao_vta_pc` reproduz a cobertura a partir
  das entradas (`cobrir_potencial_vigente`) e faz a **prova dupla** com `BP4`:
  divergência fecha a composição (VTA não emitido);
* publicação: `retroativo_potencial_apurado` (líquido, visível),
  `retroativo_potencial_positivo_apurado`, `retroativo_potencial_contemplado`,
  `retroativo_potencial_vta` (parcela adicional), `tem_potencial_contemplado`.

**Testes permanentes.** `tests/test_potencial_pc_cobertura_1236.py` (regra,
consolidado, documentos, estrutura da Coleta, inventário dos consumidores de
`T39`), `tests/test_vta_potencial_pc.py` (regra pátria, expectativas revistas
com a demonstração da dupla contagem), `tests/test_compatibilidade_coleta_retroativa.py`
(Coletas anteriores com potencial do ciclo vigente: XLS − Python = `T39` antigo, formalização
bloqueada) e `tests/test_homologacao_operacional_1236.py` (seis Coletas da homologação e variantes
dirigidas, recalculadas no Excel nativo ou LibreOffice).

**Limites conhecidos.** Pagamento parcial de PC não é suportado pelo modelo
(`itens_PC!G`/`AD` só aceitam Sim/Não). No ramo “posição atual sem fotografia”
o Python não reproduz a valorização por PCs: havendo potencial do ciclo vigente
até a posição, a prova dupla diverge e o VTA não é emitido (fail-closed).
Coletas geradas antes da 12.36 corrigida (inclusive 11.x e anteriores, com
`T39 = ΣT42:T46`) divergem do Python quando há potencial de PC do ciclo vigente e têm
a formalização bloqueada pela reconciliação — é preciso gerar a Coleta novamente; o
valor do XLS nunca é adotado.

**Complemento (fechamento 12.36, `BP8`).** O PC do ciclo vigente com data
anterior à fotografia de referência não estava em parcela nenhuma: sua base
saía do VTA. `BP8` (soma de `itens_PC!D+H` do ciclo vigente com data anterior a
`BP7` e até o corte, sem IFERROR) passa a integrar `T25`, `T40` e
`RESULTADOS_DETALHE!B83`; o potencial do mesmo PC segue como parcela adicional
(conservador), sem dupla contagem. Python: `execucao_antes_referencia`, com prova
dupla contra `BP8`. Coleta anterior sem `BP8` só é aceita quando o Python também
apura zero; caso contrário fecha e orienta gerar nova Coleta.

---

# Regras permanentes do fechamento 12.36 / Coleta 12.17

Determinações da liderança técnica no fechamento do pacote econômico e
funcional. Valem como a RP-1: só mudam por decisão expressa registrada aqui.

## RP-2 — Fonte temporal comum (consumo × efeito financeiro)

O consumo anterior ao início do efeito financeiro de um ciclo é valorizado ao
preço anterior; a partir do efeito, ao novo preço. A posição física entre datas
distintas (fotografia, posição, corte) é reconstruída pelos consumos
declarados, nunca estimada. Excel, Python, oráculo, AY, BI2 e o motor 12.14
usam a mesma fonte. Sem dado para separar as parcelas, a trava correspondente
(E3/E4) fecha — sem rateio.

## RP-3 — Bloqueio conservador sem demonstração

Quando a cobertura econômica não puder ser demonstrada parcela a parcela, o
bloqueio é preservado, com motivo específico e orientação ao fiscal. É vedado
ratear, estimar ou compensar entre itens. Bloqueio desnecessário (base
demonstrável) deve ser eliminado — sempre com cenário no oráculo independente.

## RP-4 — Efeito financeiro posterior ao corte

Se o efeito do ciclo vigente começa depois da data de corte, nada do ciclo
vigente foi executado ao novo preço: **VTA = execução histórica atualizada +
saldo futuro aos preços vigentes na data de corte (VU do ciclo anterior) +
potencial adicional não contemplado**. O reajuste não é antecipado nem na
execução nem no saldo. Vale para Financeiro, PCs e Itens (`BI13` ativo; `BI14`
fecha quando há mais de um efeito pendente ou falta VU anterior; `BI15` conta as
lacunas de VU). Python: `ciclo_do_preco_no_corte`.

## RP-5 — Base de preços dos valores informados (E6)

* Valores informados sem os reajustes em apuração; havendo reajuste
  formalizado, a partir da última atualização formalizada.
* **Financeiro:** competência = mês da **solicitação** do serviço/fornecimento
  (não o da execução nem o do pagamento). Competência sem valor: R$ 0,00.
* **PCs:** cada PC é uma unidade integral, enquadrada no ciclo pela data de
  solicitação; não se exige subdivisão por item. Pagamento parcial de PC não é
  suportado (inalterado).
* **Itens:** apuração itemizada.
* **Aditivos:** o nascimento físico do item (data) e a base econômica do preço
  (coluna G — “O PREÇO DO ITEM NOVO CORRESPONDE A QUAL CICLO?”, lista C0..C4,
  último ciclo já contemplado no preço) são informações distintas. Aplicam-se
  só os reajustes não incorporados; nenhuma coluna redundante.
* Bases distintas num valor agregado sem dado por parcela: bloqueio E6
  específico, sem rateio e sem exigir subdivisão de PCs. Em Financeiro/PCs a E6
  cede só quando nenhum valor de execução pode conter o item novo: nenhum PC com
  data entre o nascimento do item e o corte (PCs), ou nenhuma competência com
  valor diferente de zero do mês do nascimento ao corte (Financeiro; vazio conta
  como possível pagamento). A ausência de consumo físico, isoladamente, não prova
  a ausência de PC/pagamento (solicitação feita e ainda não executada)
  (`MEMORIA_RESULTADOS!BI16`, célula única; espelho Python `_avaliar_e6_finpc`).

## RP-6 — Orientações ao fiscal

Os campos de preenchimento trazem orientação em linguagem simples, dentro da
geometria homologada: mensagem de entrada (caixa amarela do Excel) só em
validações de dados já existentes — nenhuma validação criada ou alterada
(`itens_PC!G2:G5001`, `aditivos!G2:G200`) — e o texto aprovado do Financeiro na
íntegra no espaço livre `financeiro!B75:L78` (coluna A só de competências), ao lado das notas homologadas
(18 colunas e 78 linhas preservadas, gate de upload). Sem comentários de célula.
Colunas sem validação existente (por exemplo, quantidades de
`itens_Consumidos`) não recebem mensagem: exigiria validação nova.
Texto aprovado (Financeiro), na íntegra: “Como preencher o valor mensal?
Informe o valor pago na competência em que o serviço ou fornecimento foi
solicitado, independentemente da data de execução ou de pagamento. Exemplo: se
o serviço foi solicitado em março/2025, executado em agosto/2025 e pago em
setembro/2025, registre o valor na competência março/2025. Para competências sem
valores a informar, preencha com R$ 0,00. Não deixe campos vazios.” Camada:
`_orientacoes_fiscal_1236.py`.

## RP-7 — Data-base móvel (regra pétrea)

O próximo efeito financeiro só ocorre 12 meses após o início do efeito
anterior. Pedido anterior ao marco segue tempestivo (adiantado), sem antecipar
o efeito. Nenhuma competência é perdida. Admissibilidade, tempestividade,
preclusão, arredondamento, janela de 12 meses com 13 referências e a lista
C0..C4 são intocáveis; C5/Cn não são implementados.

## RP-8 — Compatibilidade

Coletas anteriores são aceitas quando a prova dupla demonstra o mesmo valor;
se a nova regra mudar o resultado e não for possível reconstruí-lo, o VTA fecha
com orientação para gerar nova Coleta, aproveitando os dados já preenchidos. O
valor do XLS antigo nunca é adotado.

## RP-9 — Processo

Oráculo independente preservado (nunca ajustado ao motor); nenhum teste
excluído ou enfraquecido; mudança de expectativa só com demonstração; nenhum
segundo motor; gates e travas nunca desativados; main e produção intocadas até
autorização expressa.

### Decisão expressa do PR #229 — exclusão definitiva de R12 e R13

Para o Cl8us 12.41 / Coleta 12.22, fica decidida a exclusão definitiva de R12
(tratamento temporal integrado) e R13 (mês cheio ou pro rata), introduzidas no
PR #228. A apuração por competência mensal integral da Coleta 12.20
(`7d44af44`) volta a ser a referência. A Coleta 12.21 é rejeitada com
orientação para gerar uma nova Coleta.

A exceção à RP-9 autoriza, exclusivamente neste PR, a retirada de
`tests/test_metodologia_coleta.py` e dos seus 12 casos, incluindo as variantes
parametrizadas. Esses casos dependem dos campos, critérios ou rotinas
exclusivos de R12/R13. A exceção se estende apenas às asserções e aos
auxiliares que verificavam essas mesmas rotinas nos testes compartilhados.
Os IDs e as asserções independentes permanecem protegidos pela RP-9, incluindo
os testes da competência mensal e de rejeição da Coleta 12.21. O oráculo
independente, as guardas e os critérios do gate diferencial permanecem
integralmente aplicáveis.
### Reconciliação na data de corte

A data da fotografia física permanece a data histórica exata. O pagamento
mensal conserva a competência integral. A comparação entre abertura e corte
é auxiliar e pode ficar indisponível para uma fotografia intermediária.

No Financeiro C1, quando o pago e o saldo físico podem ser comparados a preços
originais, conferir ao centavo se sua soma recompõe o valor original. Exigir
cobertura das competências, posição válida na data do corte e compatibilidade
da execução atualizada com os pagamentos e o retroativo. O VTA pela posição
atual soma essa execução ao saldo atualizado no corte uma única vez. Uma
diferença na base original requer conferência fiscal antes da formalização.
Manter separados o retroativo calculado e o valor demonstrativo. Movimentos,
deduções, ajustes e bases anteriormente formalizadas exigem suas provas próprias.

### VTA oficial independente da aba GRAFICOS (12.42)

GRAFICOS é apresentação. Nenhuma fórmula oficial lê a prévia de GRAFICOS:
`BD7`, `BH4` e `BH5` usam o espelho `MEMORIA_RESULTADOS!BV:BZ`, gerado pelas
mesmas funções do bloco 8, e o leitor Python confere o valor por `BZ8`. A prova
econômica não muda: cobertura das competências, identidade A1 desde a abertura
do ciclo vigente, execução igual a `D20 + B21` e, havendo aditivos, a prova
específica `BH3`. No último VTA formalizado (`AT2`) permanece a exigência de
comprovar a quantidade elegível na mudança de preço: fotografia na data do
efeito, contagem confirmada, movimentos informados ou quantidade informada
(`itens_Remanesc!BJ`). Célula vazia não equivale a zero. Testes permanentes:
`tests/test_vta_financeiro_sem_graficos_1242.py`.

## RP-10 — Quantidades, saldo indisponível e conferências (12.43 / Coleta 12.24)

**Precisão.** Quantidade não é valor monetário: conserva as casas informadas da
entrada até o cálculo (Excel e Python); `ROUND(...;10)` elimina apenas resíduo
binário. O formato `#,##0.00########` só altera a exibição. Continuam ao centavo
os valores em reais e com a precisão própria os valores unitários contratuais. A
folga física é 0,0000001; Coletas anteriores à 12.24 são lidas com 0,005, porque
foram gravadas com quantidades a duas casas. Marcador:
`MEMORIA_RESULTADOS!CB1`. Fonte única: `_precisao_quantidades.py`.

**Saldo indisponível.** Se a posição física foi informada e está inconsistente ou
incompleta, ou se a estimativa pela abertura resulta negativa, `RESULTADOS!F9`
não exibe valor: não é zero, nem valor absoluto. O motivo aparece no cartão, na
situação da apuração e em `CICLO_EM_EXECUCAO!A10`. As parcelas intermediárias
(`RESULTADOS_DETALHE!B36:B37`) permanecem para auditoria, e o retroativo, que não
depende do saldo, continua disponível. Posição ainda não informada mantém a
estimativa pela abertura. `A9` é numérica ou vazia; nunca recebe texto.

**Possível inversão.** É alerta, não trava. Aparece quando o saldo atual supera o
disponível (referência mais movimentos registrados do período) e cabe na
quantidade contratada na data. Nenhuma quantidade é alterada ou invertida.

**itens_Remanesc.** Aba protegida sem senha; entradas liberadas, fórmulas
bloqueadas. Coletas antigas com valores digitados em `F/H/J/L` continuam aceitas;
a leitura aponta as células e preserva os dados.

**Bloco M:R do financeiro.** Opcional. O identificador técnico é a última linha do
cabeçalho. `M74` informa o que falta, a partir das condições exigidas em
`MEMORIA_RESULTADOS!AL9`. Saldo comprometido é parte do saldo disponível, não
parcela do VTA. Preencher o bloco não dispensa a conferência econômica (RP-11).

**Confirmação do histórico financeiro.** É digitada em `financeiro!J3`, ao lado
das competências. `cobertura_temporal!B13` passa a ser fórmula que só repete J3:
há uma única fonte. A declaração vale até a data escrita; mudar o corte não a
altera nem cria outra. Mês em branco continua em branco. Coleta anterior, sem o
quadro, é lida por B13; se J3 e B13 divergirem, o histórico não é considerado
confirmado. J3 é necessária quando há competência em branco até o corte. Com todas
preenchidas é dispensável, também no bloco M:R (antes exigia data igual ao corte).
R$ 0,00 só se informa onde não houve pagamento: pagamento ocorrido nunca é trocado
por zero para liberar o cálculo. Módulo: `_confirmacao_cobertura_1243.py`.

**Folga do método Itens (0,005 → 0,0000001).** Correção técnica com efeito
prático. A folga 0,005 entrou no commit `b3fc882` (12.33), quando as quantidades
eram gravadas com duas casas: era metade da última casa. Com a precisão integral
resta só o resíduo binário. Efeito: diferença física de até 0,005 unidade, antes
aceita, passa a ser apontada. Não se aplica a reais, que seguem ao centavo.
A confirmar pela área de negócio: não foi localizada norma que admita folga física.

**Precisão × tolerância (categoria C).** Dois limites, nenhum econômico:

- *0,0000001 unidade.* Depois de `ROUND(...;10)`, a subtração de poucas parcelas em
  ponto flutuante erra menos que isso para quantidades de até dezenas de milhões.
  Não absorve diferença de quantidade informada.
- *0,0100001 real* (`_ciclo_em_execucao`). Consumido, remanescente e disponível são
  fechados em centavos separadamente. Se `x + y = z`, cada arredondamento desvia
  até 0,005, e `|R(x) + R(y) − R(z)| ≤ 0,015`. O resultado é múltiplo de 0,01; logo,
  o máximo possível é **0,01**. O 0,0000001 é a representação binária. Exemplo: 0,5 + 0,5
  unidade a R$ 0,01 dá 0,01 + 0,01 contra 0,01. Vale por item; não é somado
  entre itens nem aplicado ao VTA, cuja conferência é ao centavo. O Excel confere a
  mesma igualdade em quantidade (`J`/`K`), sem folga monetária.

**CONTROLE.** Linha 20 vazia; Orientador em `A21:H50`. As confirmações passam de
`G28/G29` para `G29/G30`; a leitura (`coordenada_controle`) reconhece os dois
layouts.

**Complemento à RP-6.** São admitidas validações só com mensagem de entrada (sem
regra) para orientar datas e referências: `financeiro!C2:C73`, `parametros!H3:H6` e
`I2:I6`, e as colunas de quantidade e de cálculo de `itens_Remanesc`.

Testes: `tests/test_precisao_alertas_1243.py`; precisão literal de cada célula em
`tests/_precisao_literal_1243.py`.

## RP-11 — Conferência econômica do bloco M:R (12.43 / Coleta 12.24)

**Regra.** Usar o bloco opcional do financeiro não afasta a conferência entre o
que foi pago, o que não foi pago, o que foi deduzido e o saldo físico. A
comparação é feita ao centavo, sem folga, e em uma única base por vez.

| Situação | Comparação |
|---|---|
| Pagamentos a preços originais: C1 sem movimento, ou qualquer ciclo com abertura no meio do mês | pago + não pago + deduções confirmadas + saldo a preço original = contrato original + movimentos |
| Demais casos de C1 a C4 | execução informada desde a abertura do ciclo = consumo físico no mesmo período, ao preço então pago |
| C0 ou último VTA formalizado | não se aplica, como já ocorria no caminho sem M:R |

**Parcelas.** Principal pago (C); principal executado e não pago (M), sem o
reajuste; dedução definitiva (O), nos termos abaixo, que nunca entra no VTA;
saldo físico, com os movimentos registrados entre a posição e o corte. O
comprometido (P) já está no saldo: é exibido e não é somado. Complemento
histórico (`R77`) e ajuste autorizado (`R78`) não explicam execução faltante.

**Deduções (coluna O).** Só entra na coluna a dedução definitiva sobre serviço já
executado, cuja quantidade saiu do saldo. Isso não é presumido: havendo valor em O,
o fiscal confirma em `financeiro!K11`; sem dedução, nada é pedido. Serviço não
executado continua no saldo e não pertence à coluna, para não ser contado duas
vezes. Outras modalidades não têm tratamento definido. Coleta anterior, sem o
campo, é lida como foi emitida. Módulo: `_confirmacao_deducao_1243.py`.

**Resultado.** `OK`: prossegue. `DIVERGENTE`: VTA não emitido, com parcelas e
diferença em `RESULTADOS`; o retroativo, que depende só dos pagamentos, permanece.
`INDISPONIVEL`: falta elemento (abertura, posição, cobertura, confirmação) e nada é
presumido.

**Fundamentação.** A igualdade decorre da definição das parcelas: o executado foi
pago, está pendente ou foi definitivamente deduzido; o não executado é saldo.
Referências internas: `docs/SOLUCAO_2_PAGAMENTO_PENDENTE.md` (P + G + N = B),
proposta feita para Itens e, portanto, não suficiente sozinha; seção
“Reconciliação na data de corte” deste documento, que já a exigia sem o bloco.
Não foi localizada norma ou cláusula contratual que a enuncie.

**Onde.** `_conferencia_mr_1243.py`; `MEMORIA_RESULTADOS!CF1:CF10` e `AL9`;
`_financeiro_pendente_1214.py`.

**Antes e depois.** Antes, um zero em M ou um comprometido em P bastava para
emitir o VTA com diferença não explicada (contrato sintético de R$ 10.000,00 com
R$ 100,00 faltantes: R$ 10.790,00). Agora fica indisponível e mostra os R$ 100,00.
Casos em que as parcelas fecham mantêm o mesmo VTA.

Testes: `tests/test_conferencia_mr_1243.py`.

## RP-12 — Datas reais: início do contrato, abertura e corte (12.43 / Coleta 12.24)

**Início em qualquer dia.** A exigência de início no dia 1º (`7d5729a`, 07/12/2026)
não tinha fundamentação e foi eliminada. A primeira competência é o mês do início;
a data contratual não muda. PCs e aditivos seguem comparados à data real.

**Abertura no meio do mês (categoria C).** O pagamento mensal reúne execução anterior
e posterior à abertura e não é rateado. Isso só torna indisponível a comparação
“desde a abertura”, que é auxiliar. Se todos os pagamentos estão a preços originais,
a prova é o contrato inteiro: pago + saldo = contrato + movimentos, a preços
originais e ao centavo. É a identidade já exigida no C1, não depende da data de
abertura e alcança os ciclos anteriores. Módulo: `_abertura_intermediaria_1243.py`.

Com reajuste anterior já formalizado, os pagamentos têm mais de uma base de preço.
Se não houve pagamento no mês da abertura, vale a comparação do ciclo. Se houve e a
falta cabe nesse valor, o caso é de informação insuficiente, não de divergência; a
referência já admitida é o último VTA formalizado.

**Corte no meio do mês.** Não se exige J3 na data exata onde também é exigida a
igualdade ao centavo entre pagamentos e consumo físico até a mesma data.

**Ciclos anteriores (C2 a C4).** Aprovar o ciclo vigente não prova os anteriores:

| Situação | O que fundamenta as parcelas anteriores |
|---|---|
| Abertura no meio do mês, pagamentos a preços originais | contrato inteiro (acima); divergência bloqueia |
| Abertura no dia 1º, mesmos preços, sem movimento anterior | conferência 12.38 até a abertura; divergência deixa o VTA pendente de confirmação |
| Último VTA formalizado | o valor formalizado informado em CONTROLE |
| Reajuste ou movimento anterior à abertura | histórico financeiro, competência a competência; **não há comparação com o consumo físico**, e a mensagem diz isso |

O último caso é limitação metodológica declarada (categoria E): exigir ou não prova
física dos ciclos anteriores depende de decisão de negócio.

Testes: `tests/test_abertura_intermediaria_1243.py`.


### Referência formalizada no C4 e conferências da 12.24

Com um único ciclo em apuração, o último VTA válido, suficiente e compatível
é a referência econômica de partida (decisão de negócio, categoria B).
Em CONTROLE, G7:G9 identificam a existência, o valor e o instrumento, G14
registra a data e G15:G16 confirmam abrangência e elegibilidade. G17 seleciona
a fonte. A data do instrumento deve anteceder ou coincidir com o início dos
efeitos, que por sua vez deve estar dentro do corte.

O fiscal comprova o preço imediatamente anterior, o novo preço e a quantidade
elegível de cada item na data de efeito. A origem pode ser a abertura, a
posição compatível, a reconstituição por movimentos documentados ou BJ em
itens_Remanesc. G19 recebe o valor líquido dos movimentos ainda não incorporados.
O impacto de cada item é a diferença entre os valores totais aos dois preços.
A execução e o saldo elegíveis integram a mesma quantidade uma única vez.

AT2 calcula a soma da base formalizada, dos impactos e dos movimentos. AT4
condiciona a comparação com a composição histórica à modalidade que utiliza
pendências. Com a fonte incremental comum, a ausência de AT3 é admissível.
B26 entrega o total e o leitor recalcula a composição antes de aceitá-lo.
Os pagamentos e saldos de C0–C3 exclusivamente usados para refazer o total
podem ser dispensados. Dados do método vigente, preços, retroativos e
pendências continuam sujeitos às respectivas provas. As condições para o valor ser
oficial estão em "VTA pelo último valor formalizado: quando é oficial (12.43)".

Na posição física coincidente com o corte, W50 inclui principal pendente e
seu reajuste quando M:R está validado. O saldo comprometido já integra o
saldo físico. Uma resposta negativa em K11 mantém a pendência e requer
conferência da natureza da dedução no documento de origem. O valor informado
deve ser preservado. Quando a declaração J3 alcança uma data posterior ao
corte intermediário e existe pagamento na competência do corte, a declaração
não comprova quanto havia sido pago até o corte.


## RP-13 — Situação da apuração e diferença entre consumo e financeiro (12.43 / Coleta 12.24)

**Três situações do VTA.** O nome é o mesmo em `RESULTADOS!B8` e na Web.

| Situação | Quando ocorre | Onde fica o valor |
|---|---|---|
| `VTA OFICIAL VALIDADO` | todas as evidências positivas existem | campos oficiais |
| `VTA PRELIMINAR — NÃO VALIDADO` | há valor calculado, mas falta evidência ou há diferença | só em `vta_preliminar` |
| `VTA INDISPONÍVEL — BASE INSUFICIENTE` | falta informação indispensável ao cálculo | nenhum; a tela diz o que falta |

No Excel, `MEMORIA_RESULTADOS!CH5` guarda a situação, lida por B8, C13, C14, B20 e D27. No
Python, a decisão é de `_seguranca_documental.situacao_vta`. O status da apuração (G6)
continua próprio: `BASE INSUFICIENTE` numa conferência complementar não torna o VTA
indisponível. `REVISE` continua reservado às travas impeditivas e tem prioridade.

Quando a Coleta recalculada declara o VTA indisponível, a Web também não mostra valor. Exemplo:
método ainda em `SELECIONE AQUI`; a Web pede a seleção em `CONTROLE!B1` em vez de supor Financeiro.

**Proteção dos documentos.** `_seguranca_documental.py` é a trava única.

- *Formalização:* Termo de Apostila, minuta de apostilamento e extrato do DOU só saem
  com autorização expressa. A recusa ocorre na tela e no próprio gerador
  (`VtaNaoOficialError`). Modelo em branco e extrato sem apuração, com campos a
  preencher, continuam disponíveis porque não trazem VTA.
- *Autorização expressa (24/12/2026):* o VTA só é oficial com todas as evidências
  positivas: valor numérico; nenhum bloqueio ao cálculo; conferência econômica sem pendência; selo
  próprio do VTA; suficiência demonstrada para o VTA; e conclusão `VALIDADO` ou `VALIDADO
  COM RESSALVAS` gravada na Coleta. Evidência ausente e status desconhecido não autorizam.
  A formalização exige ainda os demais resultados obrigatórios (percentual e retroativo).
- *Homologação:* modalidade em homologação (principal pendente no Financeiro, fonte
  incremental, saldo temporal) impede os três documentos, mas não desqualifica um VTA com
  todas as evidências. `oficial` qualifica o valor; `formaliza` autoriza o documento.
- *Fonte incremental:* não se exige reconstruir os ciclos anteriores ao último VTA
  formalizado. Com `BASE INSUFICIENTE`, o valor fica preliminar até a homologação da modalidade.
- *Situações que não autorizam:* `CONFERIR` indica diferença encontrada nas decomposições
  do VTA ou na execução de um período; `ESTIMADO` indica saldo estimado dentro do VTA. As
  duas atingem o próprio VTA. `BASE INSUFICIENTE` também impede, com uma única exceção:
  quando execução e saldo físico recompõem o contrato, ao centavo e até o corte, a falta de
  base de um período isolado é complementar. Desde 25/12/2026, a exceção alcança também a
  ausência da abertura do ciclo vigente no Financeiro (ver adiante).
- *Pendência complementar:* ressalva, comparação não aplicável ou campo alheio ao VTA não
  impede a formalização de um VTA validado.
- *Análise:* Sumário, Saneador e Relatório continuam disponíveis e identificam o valor
  como "preliminar, não validado". O Saneador não declara inexistência de pendências
  enquanto houver resultado não emitido.
- *Arquivos anteriores:* trocar a Coleta ou reprocessá-la descarta os documentos já
  gerados. A Central de Arquivos não entrega Termo nem DOU sem VTA oficial na apuração
  atual.
- *VTA preliminar:* fica em campo próprio, só descreve a situação e nunca libera formalização.
- *Pendência histórica:* a fotografia de testes da Coleta de 25/08
  (`goldens/financeiro_ciclo_vigente_validado.json`) está parada desde a 11.1, com 67
  diferenças e o VTA antigo de 8.713.821,69. As diferenças foram classificadas em
  `docs/diagnostico_goldens_1234.md`. Não foi regravada.

Até o commit `ea11e1e`, esta regra afirmava que o valor em análise ficava fora dos
documentos, mas a minuta, o DOU, o Saneador e o Sumário ainda o recebiam.

**C1 simples, método Financeiro.** Sem movimentos, reajuste anterior, M:P ou pagamento
em mês posterior à fotografia, compara-se, a preços originais e ao centavo, o consumo
dos itens com o total pago. A fotografia no meio do mês não impede a comparação.
R$ 0,01 é diferença. A causa não é presumida e nada é compensado.

**Qual prova vale.** Com posição física no corte (`CICLO_EM_EXECUCAO!D5`) e pagamento
desde o mês da fotografia, vale a prova do corte; a fotografia intermediária não a
derruba. Sem essa posição, permanece a trava que exige informá-la.

**Precedência.** `COMPARAÇÃO NÃO APLICÁVEL` não gera `BASE INSUFICIENTE`. Uma diferença
já calculada, em qualquer ciclo ou método, precede `ESTIMADO`. A estimativa secundária
do saldo não rebaixa a identidade integral provada até o corte. Zero explícito em todas
as competências do ciclo comprova execução zero, sem segunda declaração.

**Mesma base de comparação.** Uma conferência só aponta diferença entre grandezas iguais:

- *Financeiro, ciclos encerrados:* a quantidade executada é avaliada ao preço em que o ciclo
  foi pago (original mais os reajustes já concedidos). O reajuste em apuração não é diferença
  de execução. Item incluído por aditivo não tem execução antes de existir.
- *Financeiro, ciclo vigente:* a posição física no corte encerra o período. Sem ela, continua
  `BASE INSUFICIENTE`. Sem a abertura do ciclo, vale a regra a seguir.
- *Itens:* a abertura do ciclo não é comparada com o saldo no corte. Vale a prova item a item
  entre a posição física no corte e o consumo declarado. Sem posição, nada muda.
- *PCs:* a abertura é avaliada com cada quantidade ao seu preço, antes e depois do efeito.

Diferença de R$ 0,01 continua a impedir. Fórmulas em `_mesma_base_1243.py`; testes em
`tests/test_mesma_base_1243.py`.

**Financeiro sem a abertura do ciclo vigente (decisão de 25/12/2026).** A abertura só separa o
ciclo vigente do anterior. O VTA pode ser oficial sem ela quando os dois ciclos, em conjunto,
fecham ao centavo até o corte: contratado menos posição física, ao preço original, igual ao total
pago. São exigidos, ao mesmo tempo:

- C2, C3 ou C4 vigente, com os ciclos anteriores conferidos um a um;
- posição física de todos os itens na data de corte e preço original de todos eles;
- cobertura financeira comprovada até o corte (`BT3`) e retroativo validado;
- nenhum reajuste já concedido no preço pago, nenhum aditivo, ajuste manual ou lançamento em M:P.

Fora disso, a abertura é indispensável para separar preços ou quantidades e o VTA continua
preliminar. Diferença de R$ 0,01 é `CONFERIR`. A abertura não é estimada nem preenchida: C3 e C4
aparecem como `COMPARAÇÃO NÃO APLICÁVEL`, com o aviso de que foram conferidos em conjunto. Um
pagamento lançado no ciclo errado, entre os dois, não é percebido por essa prova. Em C1, a
fotografia continua exigida.

Sem a abertura, pagamento lançado no ciclo errado entre os dois não é detectável: o total não muda, mas
o retroativo e o VTA podem mudar. A Coleta e a Web alertam e informam o efeito máximo: o maior total
pago entre os dois ciclos × a maior diferença entre os fatores aplicáveis (`MEMORIA_RESULTADOS!CH21`).

**PCs e posição física (decisão de 25/12/2026).** PC emitido não prova consumo nem pagamento. Com
posição física informada, os PCs do ciclo vigente são comparados com o consumo físico do mesmo
período (da fotografia de abertura até a data da posição), ao preço pago e com os aditivos do
período. A tolerância é a da conferência de abertura (`BQ21`: meio centavo por item, mínimo de
R$ 0,01).

| Resultado | Situação |
|---|---|
| Período fecha | nada muda |
| Período não fecha | `CONFERIR`: VTA preliminar e documentos bloqueados |
| Sem a abertura do ciclo | `BASE INSUFICIENTE`; se o acumulado do contrato já diverge, `CONFERIR` |

Sem a abertura, o valor preliminar é PCs até a data da posição + saldo físico, no Excel e na Web. Sem
também a posição física, o VTA é indisponível: saldo ausente nunca vale zero.
| Reajuste já concedido no meio do ciclo, sem preço único | não comparável; não impede, como na conferência de abertura |

PC emitido depois da data da posição, ou antes da abertura e já consumido nela, pertence a outro
período e não gera diferença. PC de um ciclo consumido no seguinte gera: ele entraria no VTA pelo PC
e pelo consumo. A Coleta não registra a data de execução do PC. Por isso, PC emitido e ainda não executado no corte
deixa o VTA preliminar: a diferença existe e a causa não é presumida. Sem posição física, o VTA já é
preliminar (`ESTIMADO`). Na modalidade do último VTA formalizado valem as conferências próprias dela.

Excel em `MEMORIA_RESULTADOS!CH14:CH20`; Python em `_posicao_fisica_1243.py`, a partir das entradas.
Se discordarem, o VTA fica pendente. Testes em `tests/test_posicao_fisica_1243.py`.

**Financeiro.** O preenchimento comum é só a coluna C. M:P é opcional e só fica
amarelo quando usado. A coluna L diz o que conferir em cada linha. Vazio não é zero.
Fórmulas protegidas sem senha; entradas livres.

**Onde.** `_conferencia_fiscal_1243.py`; `MEMORIA_RESULTADOS!BQ16` e `BQ24:BQ39`;
`RESULTADOS!B85:G92`; `_financeiro_complementar_1243.py`; `pages/03_Valor_Global.py`.

Testes: `tests/test_conferencia_fiscal_1243.py` e `tests/test_cenarios_fiscal_1243.py`.

### Quadros comparativos (Coleta 12.24, só no Excel)

`RESULTADOS!B94:G102` mostra os valores sem atualização e `B104:G113`, com atualização. Cada
quadro traz Executado, Saldo e Total nas bases financeira e física, com a diferença.

- As contas ficam em `MEMORIA_RESULTADOS!CI:CK`, na mesma linha do quadro; `RESULTADOS` só
  espelha. Nenhuma dessas células alimenta o VTA.
- O saldo financeiro sem atualização é calculado (base ajustada menos executado) e assim
  identificado. Fechar com a base, por construção, não é prova.
- `CONFERE` e `DIVERGÊNCIA` só aparecem quando datas, cobertura e preços já foram demonstrados
  na mesma base. Fora disso, `NÃO COMPARÁVEL`.
- Os quadros não existem na Web nem nos documentos.

### Preço unitário ausente (12.43)

Item com quantidade no ciclo vigente e preço original vazio, em texto ou negativo impede o VTA
nos métodos Financeiro, PCs e Itens (`MEMORIA_RESULTADOS!CH4` e `itens_sem_preco`). Antes, a
parcela sumia da soma: com R$ 1.000,00 pagos e um único item sem preço, o VTA saía R$ 1.000,00.
Zero digitado é preço válido. A fonte incremental usa o preço vigente e já falha fechada.

Testes: `tests/test_integracao_vta_1243.py`.

### VTA pelo último valor formalizado: quando é oficial (12.43)

Homologação autorizada em 24/12/2026. O cálculo não mudou: base formalizada + impacto sobre a
quantidade elegível na data do efeito + movimentos ainda não incorporados. Se falta informação
indispensável, continua indisponível. `MEMORIA_RESULTADOS!CH6` e `conferir_incremental` (Python)
decidem separadamente e precisam coincidir. O resultado é preliminar quando:

- `BASE`: o saldo elegível, aos preços anteriores, supera o último valor formalizado (mais acréscimos);
- `EXECUCAO`: a execução do ciclo, a partir do efeito, supera o valor elegível (Financeiro e PCs);
- `SALDO`: no método Itens, a quantidade elegível menos o consumo do ciclo não é igual, em algum item,
  à posição física na data de corte, ou essa posição não foi informada (`MEMORIA_RESULTADOS!CL`);
  no Financeiro e nos PCs, não há valor registrado no ciclo até o corte e a posição física informada
  não é a própria quantidade elegível, mesmo com PCs de ciclos anteriores ou data de conferência;
- `DUPLICIDADE` (PD-5): o último valor formalizado supera o contrato inteiro, com os acréscimos
  registrados, ao maior preço anterior (folga de meio centavo por unidade, o arredondamento do preço);
  ou o histórico completo é igual à própria base, isto é, o reajuste em apuração já está nela;
- `ADITIVO` (PD-5): há valor em `CONTROLE!G19` e todos os aditivos registrados têm data igual ou
  anterior à do último valor formalizado, que já deveria contê-los;
- `HISTORICO`: o histórico está completo e chega a outro valor;
- `REVISAR`: Excel e Python não concordam.

A pergunta G15 exige que a base inclua os reajustes já formalizados e **não** inclua o que está em
apuração; "Não" deixa o VTA indisponível. O teto é complementar: base abaixo dele não prova nada. Sem
histórico, base repetida abaixo do teto é indistinguível de base correta; por isso a Coleta e a Web
sempre mostram quanto seria contado duas vezes (`MEMORIA_RESULTADOS!CH22`). Aditivo registrado junto
com valor em G19 sempre gera alerta, mesmo quando não impede.

O histórico não é exigido. Só serve de conferência com o saldo do ciclo vigente demonstrado e, em
todos os ciclos anteriores, cobertura financeira confirmada, Pedido de Compra ou consumo informado.
Histórico incompleto não aprova nem reprova. No Financeiro e nos PCs a comparação usa a posição na
abertura do ciclo (`W66+W53+W54` ou `W48`), e só quando a abertura coincide com o início dos efeitos: `AT3` somaria a
execução do ciclo ao saldo da abertura. As demais travas da RP-13 continuam valendo. Coleta
gerada sem `CH6` permanece em homologação.

No método Itens, a prova `SALDO` substitui, só nesta modalidade, a comparação da abertura com o
contratado menos o consumo de todos os ciclos (`F36`). Essa comparação exigia o histórico anterior
e acusava como divergência o próprio consumo do ciclo vigente. É preciso informar a abertura do
ciclo vigente, o consumo do ciclo e a posição física no corte. Provada a posição, ela é também o
remanescente oficial (`B35:D35`).

**Retroativo do método Itens (correção emergencial, 26/12/2026).** Um VTA correto não comprova que o
retroativo está correto; ele tem validação própria (`_retroativo_itens.py`). O devido é o consumo a partir
do efeito × (preço do ciclo − último preço formalizado). O preço formalizado é o do ciclo sem os reajustes
em apuração, nunca o preço original. Ciclo fora da apuração não gera retroativo. Consumo anterior ao efeito
(`itens_Consumidos!AQ:AT`) só recebe o reajuste em apuração dos ciclos anteriores, se houver. Ciclos em
apuração conjunta se encadeiam sem sobreposição. Situações: validado, zero comprovado, pendente e
indisponível; só as duas primeiras formalizam. Sem retroativo publicável, Termo, minuta e DOU ficam
bloqueados, o VTA oficial continua exibido e o Saneador traz a ressalva. Vazio não vira zero e o texto
nunca diz que não há consumo quando há. `MEMORIA_RESULTADOS!D11:D14` da Coleta 12.24 não serve de prova:
não desconta o consumo anterior ao efeito e, em ciclos conjuntos, mede só o percentual do próprio ciclo.

Precisão do preço unitário (decisão de 26/12/2026). O retroativo segue o preço unitário de faturamento,
com a regra de casas do contrato. São operações distintas: índice (duas casas oficiais), fator acumulado
(sem arredondar), preço anterior, preço novo e total em reais (ao centavo). O valor sem arredondar o preço
é comparado, item a item, com o valor pelos preços a duas casas. Se coincidem, nada se pede. Se divergem, o
retroativo fica pendente, com os dois valores e a diferença. Exemplo: 1.000.000 × R$ 0,37 a 5% dá
R$ 18.500,00 sem arredondar e R$ 20.000,00 pelo preço de R$ 0,39. Arredondar (0,39) e cortar (0,38) são
regras diferentes; nenhuma é presumida. Preço digitado em `historico_VU` é **informado**, não comprovado:
aparece na mensagem e não resolve a divergência. A Coleta 12.24 não tem campo que ateste a regra
(`CONTROLE!G8:G9` identificam o último VTA, não a precisão do preço).

**Consolidação do retroativo de Itens (Cl8us 12.45 / Coleta 12.26).** `_retroativo_itens.py` é a única fonte em
Python; `MEMORIA_RESULTADOS!D11:D14` aplica a mesma regra, por `_consolidacao_1245.py`, e os dois são
comparados ao centavo. Pendência em qualquer dos lados impede o valor. A repetição da fórmula antiga em
`_reconciliacao_xls_python.py` serve só para provar a integridade de Coletas até a 12.25; nunca é publicada.

1. *Preço formalizado.* `itens_Remanesc!BQ`, quando informado no modo "Último VTA formalizado"; senão, preço
   original × reajustes já formalizados.
2. *Ciclo "Não" não é sinônimo de precluso.* Só importa quando há reajuste anterior ainda em apuração. Com
   percentual 0 (precluso ou sem reajuste), o consumo do ciclo recebe os reajustes anteriores em apuração, sem
   índice próprio e sem marcar "Sim". Exemplo: R$ 100,00, C1 de 10% em apuração, C2 precluso, 70 un. pagas a
   R$ 100,00 em C2: R$ 700,00, devidos por C1. Se C1 já foi formalizado e pago a R$ 110,00, zero. Com outro
   percentual, falta saber se o ciclo foi formalizado e sobre qual preço; sem percentual, falta o percentual.
   Consumo não informado também é pendência, e não zero. O percentual 0 só é aceito com a indicação PRECLUSO em
   `parametros!G`, datas contínuas e fatores coerentes desde o primeiro reajuste em apuração; ciclo marcado "Sim" e
   descrito como formalizado é indício de duplicidade.
3. *Ciclos conjuntos.* O consumo anterior ao efeito do segundo ciclo recebe o reajuste do primeiro.
4. *Casas do preço.* Comparam-se o valor sem arredondar, a duas casas e cortado em duas casas. Só quando a
   diferença, item a item e sem compensação, chega a um centavo, ou muda o centavo devido por item ou por parcela
   (antes e depois do efeito), ou muda o saldo que compõe o VTA mesmo sem retroativo, aparecem dois
   campos: `CONTROLE!B20` (arredondar ou cortar em 2, 3 ou 4 casas, ou sem arredondar) e `G20` (cláusula ou
   documento). A regra sem documento não vale. O preço de cada ciclo é calculado direto do preço formalizado,
   como em `historico_VU`. O preço original e o comprovado em BQ não são arredondados de novo.
   Item criado por aditivo não tem preço original: nele a diferença é medida pelo preço de ingresso, e não pela
   cadeia desde C0. Preço digitado em `historico_VU` ou ausente no ciclo com consumo mantém o VTA preliminar.
5. *Um só preço em toda a Coleta.* Com a regra e o documento (B20 e G20), `historico_VU` calcula o preço uma única
   vez, sem arredondamento intermediário, e retroativo, execução, saldo, VTA, memórias e documentos usam esse preço.
   A regra atual só vale para os ciclos em apuração: o preço original e o último preço formalizado (BQ) não são
   arredondados de novo. Se o preço anterior não está comprovado e a regra não é a de duas casas, pede-se o BQ.
   Exemplo (5.000 un., último VTA de R$ 50.300,00, R$ 10,06 com 10%, 1.000 un. consumidas): duas casas,
   R$ 54.340,00; três casas, R$ 54.324,00; corte em duas casas, R$ 54.300,00. O retroativo já está nesses valores.
   Sem a regra, os valores seguem como antes; se ela puder mudar o VTA, nos três métodos, ele é **preliminar**.
   Em Financeiro e PCs a verificação só alcança quantidades multiplicadas por preço (saldo ou quantidade elegível);
   o retroativo segue pelo fator sobre o valor pago, e nenhum quantitativo é deduzido de valor em reais.
6. *Situações separadas.* A pendência do retroativo que não altera o VTA não muda a classificação dele (`CH5`), mas o painel
   (`RESULTADOS!G6` e Web) mostra PENDENTE DE CONFIRMAÇÃO, `RESULTADOS!C13` diz o que falta e Termo, minuta e
   DOU ficam bloqueados. O Saneador segue disponível para análise, com a ressalva ou com o valor validado.

7. *Efeito de reajuste anterior iniciado dentro de um ciclo posterior.* O reajuste só alcança o consumo desde o próprio
   efeito. O consumo anterior vem de informação que a Coleta já tem, nesta ordem: efeitos na mesma data, a coluna
   "antes do efeito" de `itens_Consumidos` (AQ:AT); datas diferentes, o remanescente do ciclo em `itens_Remanesc`
   contado na data desse efeito (a data fica em `parametros!I`), comparado com a posição no corte ou com a abertura do
   ciclo seguinte. Exemplo (R$ 110,00; C2 e C3 de 10%; 500 un. na abertura de C3 e 400 no corte): os dois efeitos em
   01/04, com 460 un., R$ 1.386,00; C2 em 01/04 (460) e C3 em 01/07 (430), R$ 1.023,00. AQ:AT e `BJ` medem a mesma
   quantidade: são comparadas, nunca somadas, e a divergência deixa o ciclo pendente. Aditivo posterior à contagem é
   somado uma vez; aditivo do ciclo até a contagem impede a conta, porque pode já estar nela. Não há rateio nem
   presunção de consumo uniforme. Faltando a posição, pede-se só ela, com data e local. Se o efeito alcança o início
   do ciclo seguinte, a abertura do próprio ciclo não é a quantidade nessa data, e o VTA que dependa dela não é
   validado; o retroativo tem validação própria. A geração não produz essa situação: pela RP-7, o ciclo seguinte começa
   12 meses depois do efeito. Ela só surge com datas alteradas à mão em `parametros`, e os dois valores do exemplo são
   testes de cálculo, não casos de negócio. O intervalo que a RP-7 abre entre as janelas não interrompe a sequência.

8. *Conferência independente em Financeiro e PCs (requisito).* O retroativo segue pelo fator (RP-5). Quando houver
   informações físicas e financeiras suficientes e comparáveis, o valor pelos preços unitários deve ser conferido à parte.
   Exemplo: 1.000 un., de R$ 10,06 para R$ 11,07: R$ 1.006,00 pelo fator e R$ 1.010,00 pelos preços. O valor correto depende
   da forma contratual de remuneração e da composição comprovada do consumo; o remanescente, sozinho, não a comprova, e
   nenhuma quantidade é deduzida de valor em reais.

Testes: `tests/test_retroativo_itens_1244.py` e `tests/test_consolidacao_1245.py`.

**Consumo zero no ciclo vigente (decisão de 24/12/2026).** Só nesta modalidade. Consumo
comprovadamente zero dá retroativo zero e não impede, por si só, o VTA oficial. O saldo elegível
continua a ser atualizado. `MEMORIA_RESULTADOS!CH8` e `_consumo_zero` decidem separadamente e
precisam coincidir. Se a posição física for informada, tem de ser a própria quantidade elegível.

| Método | O que comprova o zero |
|---|---|
| Itens | `0` digitado em todos os itens do ciclo, ou "Não" em `CICLO_EM_EXECUCAO!D6`; em ambos, posição física provada item a item (`CH7`) |
| Financeiro | R$ 0,00 em todas as competências do ciclo até o corte, ou histórico conferido em `financeiro!J3` até o corte; sem valor em C, M ou O |
| PCs | nenhum PC com valor no ciclo até o corte e `cobertura_temporal!B15` com data igual ou posterior ao corte |

Campo vazio, sozinho, não é zero: o retroativo continua sem base e o VTA não é oficial. Zero com
posição física diferente da quantidade elegível é divergência e permanece preliminar. A falta de
consumo físico não prova a falta de PC; por isso os PCs exigem a data de conferência.

Na reconstrução histórica, ciclo em apuração sem consumo continua sem base para o retroativo, e o VTA é
preliminar, como na 12.43. A 12.45 não altera esse limite (`RESULTADOS_DETALHE!H14`).

No Termo e no Saneador, a composição desta modalidade é base, impacto e movimentos.

Testes: `tests/test_incremental_homologado_1243.py` e `tests/test_integracao_vta_1243.py`.

### Data de início do efeito alterada na planilha (12.45 / Coleta 12.26)

A data de início do efeito (`parametros!H`) vem da geração da Coleta. Se a data gerada for trocada ou apagada na
planilha, o VTA deixa de ser oficial nos três métodos, e Termo, minuta e DOU ficam bloqueados. Para corrigir a data,
gere nova Coleta. Preencher a data de ciclo que veio vazia continua permitido. A planilha decide por
`MEMORIA_RESULTADOS!F339`; o Python, pela cópia de integridade da geração, que Coletas anteriores também têm.

### Alteração contratual repetida (12.45 / Coleta 12.26)

Mesmo item, data, tipo e quantidade em mais de uma linha de `aditivos` pode contar a quantidade contratual em
dobro. O VTA deixa de ser oficial nos três métodos e nenhum valor é excluído. Se forem duas alterações
legítimas, some-as em uma linha. `MEMORIA_RESULTADOS!B336` e `linhas_de_aditivo_repetidas` decidem
separadamente; basta uma das duas apontar a repetição.

### Diagnóstico das divergências físico-financeiras (12.45)

`_diagnostico_divergencias_1245.py` só lê as diferenças que as conferências já apontaram. Não altera VTA,
retroativo, saldo nem situação. O quadro lado a lado continua só em `RESULTADOS`.

- Hipótese exige valor igual ao centavo, quantidade inteira e quantidade possível para o item.
- Itens, meses e hipóteses nunca são combinados. Duas ou três coincidências do mesmo tipo viram indício; com
  mais de três, nenhuma é listada. No máximo quatro hipóteses por diferença.
- Competência vazia é apontada como vazia, nunca como zero.
- "CUIDADO" acompanha o resultado e não cria situação nova para o VTA.
- A mensagem ao fiscal só faz perguntas, não atribui causa e não é enviada pelo Cl8us. Contrato e contratada
  ficam para preenchimento.

Testes: `tests/test_diagnostico_divergencias_1245.py`.

### Continuidade dos reajustes já formalizados (12.44 / Coleta 12.25)

Autorização expressa de 25/12/2026. A fórmula continua única:

`Novo VTA = último VTA formalizado − redução da adequação metodológica, se adotada + impacto dos ciclos em apuração + movimentos não incorporados`

| Entrada | Regra |
|---|---|
| `CONTROLE!G15` | último ciclo já somado ao valor informado (`Nenhum`, `C1` a `C4`). Tem de alcançar todo reajuste anterior e nenhum em apuração. Ciclo precluso (0%) não muda a resposta. `Sim`/`Não` das Coletas antigas continuam aceitos |
| `CONTROLE!G14` | instrumento posterior ao início do efeito só é aceito com o ciclo declarado em G15 |
| `parametros!A` | mais de um ciclo em apuração exige a abertura comprovada de cada um; o impacto é somado por ciclo, sobre a quantidade daquele ciclo |
| `itens_Remanesc!BQ` | preço anterior do instrumento, opcional. Quando informado, é a base do novo reajuste; a diferença para o preço calculado é mostrada, não tolerada em silêncio |
| `aditivos!Q` | `Sim` quando o aditivo já está no último VTA. Aditivo pendente com G19 zerado, ou aditivo incluído com diferença de preço não informada, deixa o VTA preliminar |

**Adequação metodológica (fluxo excepcional).** Quando a metodologia de reajustes já formalizados
divergir da atual, o sistema preserva o valor contratual anterior, demonstra a recomposição e identifica
em separado a diferença metodológica apurada. A redução integra o novo VTA uma única vez, depois de
validadas a origem e a quantificação e de adotada a metodologia, sem novo reajuste sobre o excesso. Enquanto
houver insuficiência, risco de duplicidade ou falta da escolha, o resultado é preliminar ou indisponível.

- A resposta em `CONTROLE!G11` é declaração auxiliar: `Sim` não deduz nada e `Não` não afasta
  diferença demonstrada pela conta.
- **Duplicidade não é diferença metodológica (PD-5).** Diferença igual ao impacto dos ciclos em apuração, ou
  dos primeiros deles, indica que o último VTA já contém o reajuste. O VTA fica preliminar e `B18` não é
  oferecida, com ou sem histórico de consumo: mantê-la somaria o reajuste duas vezes.
- **Contrato inteiro reajustado (decisão de 26/12/2026).** Base igual ao contrato inteiro × fator é indício e
  deixa o VTA preliminar. O indício só cai com prova: quantidades na data de cada efeito que reproduzam a
  base, datas comprovadas e nenhuma execução registrada antes do último reajuste. Vazio não vale zero.
- **Sem autorização prévia (decisão expressa, Prompt 04).** O cálculo não exige repetir o valor da redução,
  despacho nem documento. Com diferença demonstrada, o analista escolhe em `CONTROLE!B18` a "Metodologia
  adotada para a proposta de formalização": `Manter o valor anteriormente formalizado.` (Resultado A, sem
  dedução) ou `Aplicar a adequação metodológica.` (Resultado B). Sem diferença, a pergunta não aparece.
- **Validade da escolha (decisão de 26/12/2026).** Cada opção de `B18` traz os valores do cálculo atual: VTA
  resultante, último VTA e diferença (`A19:B19`, que são a própria lista). A seleção guarda esse texto. Se um
  dos valores mudar, por ciclo, percentual, quantidade, preço, data ou aditivo, o texto deixa de coincidir, a
  escolha perde a validade e o VTA volta a ser preliminar até nova seleção. Mudança que não altera nenhum deles
  não exige nova escolha. Não há macro nem memória oculta; o Python refaz a comparação.
- O VTA fica preliminar até a escolha. Depois dela, é oficial o resultado da metodologia adotada, desde que
  as demais conferências estejam validadas. A escolha não afasta inconsistência, duplicidade ou falta de base.
- RESULTADOS, Web e Saneador mostram os dois resultados com as mesmas parcelas; o Saneador registra a opção
  e os fundamentos. A aprovação ocorre na tramitação do Termo: a minuta não é instrumento formalizado e
  nenhum documento afirma aprovação que ainda não existe.
- Recomposição acima do valor formalizado (sinal oposto) não é aumento do contrato.
- Datas de saldo não comprovadas ou pagamentos incompatíveis com a execução impedem a dedução.
- `CONTROLE!G9` (instrumento) é obrigatório ao usar o último VTA: sem ele, o VTA fica indisponível.

**Painel.** `RESULTADOS!G6` e o selo da Web consultam a classificação do VTA: sem VTA oficial, nunca
mostram `VALIDADO`. `RESULTADOS_DETALHE!B3` continua como conclusão técnica que alimenta a classificação.

**Retroativo × impacto no VTA (decisão expressa, Prompt 04).** O retroativo reúne todos os reajustes devidos
e ainda não pagos; o impacto de cada ciclo no VTA contém só a diferença de preço daquele ciclo. Exemplo: em
um consumo de C4 pago a R$ 762,30 (preço de C2), com C3 (4%) e C4 (3%) em apuração, o retroativo é
762,30 × (1,04 × 1,03 − 1) = R$ 54,28. O valor de R$ 23,78 (792,79 × 3%) é só a parcela de C4 e supõe pago o
preço de C3; os R$ 30,49 restantes são o C3 devido sobre o mesmo consumo.

**Retroativo por itens.** O consumo está ao último preço formalizado, nos dois modos de cálculo
(`base × (F − F/E)`, E = acumulado da apuração). Com VU formalizado diferente em `itens_Remanesc!BQ`, a base
é o consumo ao VU do instrumento. Vale igual no Excel (`itens_Consumidos!AD`, `MEMORIA_RESULTADOS!D11:D14`),
no Python e nos documentos. Coletas anteriores à 12.25 seguem a regra com que foram geradas.

O consumo anterior ao início do efeito (`itens_Consumidos!AQ:AT`) não gera retroativo, como já não gerava
impacto no VTA. Exemplo: 100 un. consumidas em C3, 40 antes do efeito, preço de R$ 121,00 para R$ 133,10:
retroativo de 60 × 12,10 = R$ 726,00, e não R$ 1.210,00. Efeito posterior ao corte: retroativo zero. Dedução
com parte do consumo anterior ao efeito, ou quantidade anterior maior que a do ciclo: cálculo manual.

**Consumo atualizado e Saneador, em Itens.** `RESULTADOS_DETALHE!C16:C20` e `C22` são o consumo aos preços
aplicáveis a cada ciclo (preclusão, BQ e início do efeito); a coluna D é o retroativo do ciclo, não C − B.
Financeiro e PCs mantêm pago + diferença. O Saneador mostra o mesmo retroativo do Termo, identificado como
"Retroativo apurado sobre o consumo declarado": o consumo não prova o pagamento, e por isso o valor pago e o
devido continuam a preencher.

**Arredondamento de preços (decisão de 26/12/2026).** Não há tolerância por unidade que libere o VTA.
A diferença só é explicada por arredondamento quando demonstrada:

| Situação | Tratamento |
|---|---|
| Demonstrada | base igual, ao centavo, à recomposição com preços sem arredondamento; ou pagamento igual, ao centavo, ao consumo físico ao preço formalizado, restando exatamente o arredondamento dos preços novos |
| Só compatível com o limite de meio centavo por unidade | aviso com o valor; VTA preliminar |
| Sem origem demonstrada | divergência; VTA preliminar ou indisponível |

Nenhum item pode ter posição física maior que a quantidade elegível, para que um não compense outro. A
recomposição usa preços a centavos (regra homologada) e mostra, quando diferente, o valor sem
arredondamento: o instrumento antigo pode ter usado preços com mais casas. `itens_Remanesc!BQ` guarda o
último preço formalizado com todas as casas digitadas; preços de ciclos anteriores a ele são reconstruídos.

**Regra Econômica nº 1 — equivalência (decisão expressa, Prompt 04).** Com bases suficientes, confiáveis e
equivalentes, o VTA é o mesmo qualquer que seja a quantidade de histórico informada. Histórico adicional não
muda o resultado, mas o erro que ele revelar é considerado. Histórico nunca é exigido só para conferir.
Valem a mesma soma: histórico completo e último VTA + ciclos novos; C3 + C4 juntos e C3 seguido de C4.
Por item: `Q3 (P3 − P2) + Q4 (P4 − P3) = (Q3 − Q4)(P3 − P2) + Q4 (P4 − P2)`.

**Conferência cruzada.** Resultado principal: último VTA + impacto + movimentos. Conferência: execução
registrada ao preço de cada ciclo + remanescente atualizado + movimentos. A conferência não lê o último VTA,
o resultado principal nem execução ou saldo obtidos por diferença. Quantidade elegível e preços novos são
comuns aos dois métodos: erro nesses dados não é revelado por ela.

| Situação | Quando | Efeito |
|---|---|---|
| CONFERIDO | os dois métodos coincidem ao centavo, ou a diferença é demonstrada como arredondamento (em Itens, só com quantidades e remanescentes de todas as aberturas iguais ao consumo, item a item) | nenhum |
| DIVERGÊNCIA IDENTIFICADA | bases completas e comparáveis com resultados diferentes | VTA preliminar; quadro amarelo com valores, causa provável e onde conferir |
| CONFERÊNCIA INDISPONÍVEL | falta execução de ciclo anterior | não impede o VTA oficial e nunca aparece como CONFERIDO |
| BASES NÃO COMPARÁVEIS | aditivo considerado em datas diferentes nos dois métodos | não impede; a diferença não é tratada como erro |

São situações da conferência, não classificações do VTA. Diferença metodológica já demonstrada é histórica e
sai da comparação. Quando ela é mantida, os dois métodos não resultam no mesmo VTA: a mensagem é "Conferência
concluída com diferença metodológica identificada de R$ X", com o VTA adotado e o da reconstrução. Diferença
com datas ou pagamentos contraditórios não está demonstrada e aparece como divergência.

Totais auxiliares: com preço anterior comprovado em `itens_Remanesc!BQ`, o valor consumido
(`itens_Consumidos!H, J, L, N`), a base do valor pago (`Y`) e o saldo atualizado (`MEMORIA_RESULTADOS!D33`) usam
esse preço a partir do último ciclo formalizado. Ciclos anteriores a ele não mudam.

Ciclo em apuração sem reajuste devido (fator 1, como o precluso) tem retroativo zero e não exige consumo.

BASES NÃO COMPARÁVEIS trata só da conferência adicional. Dúvida sobre o aditivo no próprio cálculo principal
(`MEMORIA_RESULTADOS!CN24`) é verificada à parte e impede o VTA oficial, qualquer que seja essa situação. Coincidência de valor é indício, não confirmação da causa. O quadro
fica em `RESULTADOS!B13:G13`; a Web e o Saneador trazem a explicação e o Termo não a recebe.

Memória: `MEMORIA_RESULTADOS!CM:CS`. O Python refaz a conta em `_continuidade_1244.py` e
`_conferencia_cruzada_1244.py` e precisa coincidir com o Excel. Testes: `tests/test_continuidade_1244.py`.

**Cobertura do gate LibreOffice (12.43): 516 → 674 casos.** A RP-13 acrescentou dois testes em cada
um dos 79 cenários: classificação do VTA e exigência de VTA oficial nos documentos (2 × 79 = 158).
Nenhum caso anterior foi removido. A guarda exige exatamente 674 casos, sem falhas nem erros, e só
admite os skips `AD_acr_fin` e `AD_sup_fin` de `test_composicao_resultados_fecha_com_vta`.
