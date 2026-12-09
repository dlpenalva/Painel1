# 2. Matriz de cenários e resultados esperados

Os valores esperados vêm do oráculo independente (Decimal, ROUND_HALF_UP). Os valores obtidos vêm da Coleta gerada pelo próprio Cl8us, recalculada no LibreOffice 24.2 (proxy do Excel, ver limitações no relatório) e lida pelo upload Python (`processar_coleta_oficial_runtime`).
"Fechado" significa que o sistema não emitiu VTA: B26 vazio e VTA Python ausente ou formalização bloqueada.
Dados 100% sintéticos: um item, data-base 01/01/2023, ciclos anuais. Nenhum dado contratual real.

## 2.1 Cenários
| Id | Ciclos (p, início do efeito) | VU0 / Q0 / consumo | Corte | O que testa |
|---|---|---|---|---|
| S1 | C1 5,12% (jan/24), C2 4,00% (jan/25), C3 3,92% (jan/26), C4 −1,50% (jan/27) | 10,33 / 1.000 / 7 por mês | 31/12/2027 | C4, VU quebrado, negativo aplicado |
| S2 | C1 5% (jan/24), C2 PRECLUSO, C3 3% (efeito 01/04/2026), C4 4% (jan/27) | 10,00 / 1.000 / 10 por mês | 31/12/2027 | preclusão intercalada, efeito parcial |
| S3 | C1 6% (jan/24), C2 4,5% (efeito 01/02/2025), C3 3,17% (efeito 01/03/2026) | 25,47 / 2.000 / 13 por mês | 30/06/2026 | corte no meio do ciclo, efeito parcial no ciclo vigente |
| S4 | C1 8,33% (jan/24), C2 2,91% (jan/25) | 3,17 / 600 / 12 por mês em 2023–24, 0 em jan–nov/25, 300 em dez/25 | 31/12/2025 | consumo integral no último mês, competências zero |
| V1 | S1 sem abertura do C4 | — | — | fotografia do ciclo vigente ausente |
| V2 | S1 sem posição atual (CICLO_EM_EXECUCAO) | — | — | posição ausente |
| V3 | S1 sem abertura do C4 e sem posição atual | — | — | saldo sem nenhuma fonte |
| B | base sintética do próprio repositório (C1 e C4, consumo 0/300/900), 3 métodos × 2 fontes | 10,00 / 1.000 | — | 36 casos |

## 2.2 Esperado (oráculo)
| Id | Retroativo (M6) | Saldo no corte (M7) | VTA Financeiro (M8) | VTA PCs* | VTA Itens (M3') |
|---|---|---|---|---|---|
| S1 | 346,68 | 6.704,80 | 11.390,08 | 11.390,08 | 11.390,15 |
| S2 | 358,11 | 4.500,00 | 10.858,11 | 10.858,35 | 10.858,06 |
| S3 | 911,05 | 42.325,94 | 57.143,61 | 57.143,65 | 57.143,57 |
| S4 | 147,24 | 42,36 | 2.053,56 | 2.052,36 | 2.053,54 |
| B (todos) | 0 / 300 / 900 | 9.900 / 6.600 / 0 | 10.900,00 | 10.900,00 | 10.900,00 |

\* PCs: ciclos anteriores pela execução financeira e ciclo vigente pela posição física ao VU APLICÁVEL de cada mês. É a política do Cl8us, reconstruída de forma independente.

## 2.3 Obtido — candidata 12.33 (2dad780)
| Id | Financeiro VTA | PCs VTA | Itens VTA | Retroativo Fin/PC | Observação |
|---|---|---|---|---|---|
| S1 | 11.390,08 ✔ | 11.390,08 ✔ | 11.390,15 ✔ (bloqueado no Python) | 346,68 ✔ | Itens: divergência Python de remanescente (A4) |
| S2 | fechado | 10.858,35 ✔ | **10.867,51 ✘ (+9,45)** | 358,11 ✔ | Financeiro fechado por BD7 (A3) |
| S3 | fechado | **57.167,05 ✘ (+23,40)** | **57.182,61 ✘ (+39,04)** | 911,05 ✔ | efeito parcial no ciclo vigente (E3, E4) |
| S4 | fechado | 2.052,36 ✔ | 2.053,54 ✔ | 147,24 ✔ | — |
| V1 | 11.390,08 ✔ | Excel 11.390,08, Python 3.714,24 → bloqueado | — | — | fail-closed correto |
| V2 | fechado | 11.390,08 ✔ | — | — | — |
| V3 | **4.685,28 ✘ (−6.704,80), NÃO bloqueado** | fechado | — | — | **E1 crítico** |
| B | 10.900 ✔ (36/36) | 10.900 ✔ | 10.900 ✔ | ✔ | Itens com consumo: Python bloqueia (A4); RESULTADOS em modo último VTA: composição não fecha (A5) |

## 2.4 Obtido — produção 12.32 (bf9e637)
| Id | Financeiro VTA | Diferença | PCs VTA | Retroativo Fin/PC |
|---|---|---|---|---|
| S1 | **12.361,12** (CONCILIADO, sem bloqueio) | **+971,04** | 11.390,08 | 346,68 ✔ |
| S2 | **12.133,11** | **+1.275,00** | 10.783,35 (−75,00) | **283,11 (−75,00)** |
| S3 | **59.323,00** | **+2.179,39** | 57.147,18 | **819,86 (−91,19)** |
| S4 | **3.112,56** | **+1.059,00** | 2.052,36 | 147,24 ✔ |
| V2 | **12.361,12** | **+971,04** | 11.390,08 | — |
| V3 | **4.685,28** | **−6.704,80** | fechado | — |

## 2.5 Suíte independente automatizada (`auditoria_economica/test_cl8us_vs_oraculo.py`, candidata)
- **Resultado:** 25 aprovados, 4 falhas e 3 pulados (os pulados são os casos em que o sistema falhou fechado).
- **Falhas:**
  - S2-Itens
  - S3-PCs
  - S3-Itens
  - V3-Financeiro
- **O que isso mostra:** as falhas são os erros E1, E3 e E4 do relatório. Nenhuma tolerância foi relaxada.
