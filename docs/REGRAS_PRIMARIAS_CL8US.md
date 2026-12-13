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
| Ciclo vigente com data anterior à abertura de referência | cobertura não demonstrável | **adicional** (conservador) + alerta e contagem (`BP6`) |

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
