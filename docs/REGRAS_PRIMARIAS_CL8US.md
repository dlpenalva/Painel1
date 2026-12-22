# Regras primárias de negócio — Cl8us

Regras permanentes. Nenhuma correção, refatoração ou otimização pode eliminá-las
ou descaracterizá-las; mudança só com decisão expressa da liderança técnica,
registrada aqui. Cada regra é protegida por testes automatizados permanentes.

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
bloqueadas. Saldo do SAP ou de outro sistema vai em `BQ`, com a base em `BR`; `BS`
e `BT` comparam na mesma base. É conferência: não substitui a posição física nem
altera o VTA. Coletas antigas com valores digitados em `F/H/J/L` continuam aceitas;
a leitura aponta as células e preserva os dados.

**Bloco M:R do financeiro.** Opcional. O identificador técnico é a última linha do
cabeçalho. `M74` informa o que falta, a partir das condições já exigidas em
`MEMORIA_RESULTADOS!AL9` — inclusive `cobertura_temporal!B13` igual ao corte.
Saldo comprometido é parte do saldo disponível, não parcela do VTA.

**CONTROLE.** Linha 20 vazia; Orientador em `A21:H50`. As confirmações passam de
`G28/G29` para `G29/G30`; a leitura (`coordenada_controle`) reconhece os dois
layouts.

**Complemento à RP-6.** São admitidas validações só com mensagem de entrada (sem
regra) para orientar datas e referências: `financeiro!C2:C73`, `parametros!H3:H6` e
`I2:I6`, e as colunas de quantidade e de cálculo de `itens_Remanesc`.

Testes: `tests/test_precisao_alertas_1243.py`.
