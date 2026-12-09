# 1. Metodologia econômica independente — Cl8us 12.33 / Coleta 12.14

Referência auditada: PR #217, commit `2dad78079f9b39d9c80ae638907c11186e18e256`. Produção comparada: `bf9e637` (Cl8us 12.32).
Esta metodologia foi construída antes do confronto com o código. O oráculo (`auditoria_economica/oraculo.py`) não importa nenhum módulo do Cl8us.

## 1.1 Notação
- `VU0(i)`: preço unitário original do item i; `Q0(i)`: quantidade contratada.
- Ciclos C1..Cn, com percentual `p_k`, início da janela `I_k` e início do efeito financeiro `E_k`. Ciclo precluso: `E_k` inexistente.
- `q(i,m)`: quantidade executada no mês m; `pago(m)`: valor pago na competência m.
- Corte `T`: data de corte da apuração.

## 1.2 Premissas e fórmulas
| # | Regra | Fórmula | Condição de validade |
|---|---|---|---|
| M1 | Percentual oficial | `p_k = round_half_up(100·var_k, 2)/100` | O percentual é fechado ANTES da composição. 3,92% ≠ 3,93%. |
| M2 | Fator acumulado | `F_k = Π_{j≤k, j não precluso} (1+p_j)` | É produto, nunca soma. O ciclo precluso contribui com 1. |
| M3 | VU do ciclo | `VU_k = round(VU0·F_k, 2)`, calculado sempre a partir do VU0 | Política de VU arredondado (é a do `historico_VU`). Variante M3': VU não arredondado, com arredondamento só no valor da parcela. |
| M4 | Fator aplicável na data d | `F(d) = F_a`, onde `a = max{k ≤ ciclo(d) : E_k ≤ d}` | Parcela sem reajuste próprio (precluso ou anterior a `E_k`) conserva os reajustes já ADQUIRIDOS e nunca recebe o reajuste do próprio ciclo. |
| M5 | Execução atualizada (Financeiro) | `A(m) = round(pago(m)·F(m), 2)` | Pressupõe que o pago está no preço sem reajuste. Se o pago já incorpora ciclos formalizados, só entram os ciclos não formalizados. |
| M6 | Retroativo reconhecido | `R = Σ_m (A(m) − pago(m))` | Só parcelas pagas. Parcela não paga é potencial, não reconhecida. |
| M7 | Saldo no corte | `S = Σ_i round((Q0_i − Σ_{m≤T} q(i,m))·VU_i(T), 2)` | Exige quantidade remanescente comprovada NA DATA T. Ausência de dado ≠ zero. |
| M8 | VTA por reconstrução | `VTA = Σ_m A(m) + S` | Execução e saldo devem ser DISJUNTOS e na MESMA referência. Saldo de abertura + pagamentos posteriores à abertura = dupla contagem. |
| M9 | VTA pelo último formalizado | `VTA = VTA_ant + Σ_i round(qe_i·VU_novo) − round(qe_i·VU_ant) + Mov` | `qe_i` é a quantidade elegível na data do efeito. O retroativo já está no impacto e não se soma de novo. Não multiplicar o VTA inteiro pelo percentual. |
| M10 | Equivalência entre métodos | Financeiro ≡ PCs ≡ Itens somente se pagamento = consumo valorizado, mesmo universo, mesmos preços e mesmo corte | Fora disso, a diferença pode ser legítima e precisa ser demonstrada. Nunca é presumida zero. |
| M11 | Variação negativa | Aplicar ou neutralizar por decisão expressa | Sem decisão, o ciclo fica pendente (fail-closed). |
| M12 | Aditivo/supressão | Quantidade líquida valorizada ao VU aplicável do ciclo em que produz efeito | Sem dupla contagem com o saldo da fotografia. |

## 1.3 Métodos e quando cada um vale
- **Financeiro**: a execução é medida pelo pagamento. Vale quando todas as competências até o corte estão cobertas (zero explícito ≠ vazio) e o saldo vem de uma fotografia na mesma data do último pagamento considerado.
- **Pedidos de Compra**: a execução é medida por PC (data e valor). A mesma regra M4 vale por PC. O saldo vem da abertura ou da posição atual e não pode sobrepor PCs posteriores à fotografia.
- **Itens Consumidos**: a execução é medida pela quantidade consumida por ciclo. Sem granularidade mensal, NÃO consegue aplicar M4 quando o efeito começa depois do início da janela, a menos que o consumo seja separado antes e depois do efeito.
- **Reconstrução histórica × último VTA**: as duas fontes são equivalentes somente se o VTA anterior formalizado for igual à reconstrução histórica até a data do efeito com os preços anteriores.

## 1.4 Arredondamento e propagação
- O arredondamento por parcela (M5) difere da valorização física (M3) em até R$ 0,005 por parcela. Em 12 meses pode chegar a alguns reais. Por isso, comparar Financeiro com o físico usando tolerância de R$ 0,005 no total (BD7) não é uma condição economicamente válida.
- VU arredondado (M3) × VU não arredondado (M3'): o Cl8us usa M3 no saldo e no `historico_VU` e M3' em `itens_Consumidos`. É uma escolha de negócio, mas precisa ser uma só dentro de um mesmo VTA.

## 1.5 Janela do índice (dúvida metodológica de alta sensibilidade)
- **IST** (`_indice_utils.calcular_ist_numero_indice`): `I(M+12)/I(M)`.
- **IPCA/IGP-M/INPC (SGS) e ICTI**: taxas de M a M+11, equivalente a `I(M+11)/I(M−1)`.
- As duas janelas ficam deslocadas em um mês. No `ist.csv` versionado a diferença chega a 1,23 p.p. (base 06/2022: 0,90% × 2,13%).
- A janela correta depende da cláusula contratual. O IST da competência do aniversário normalmente ainda não está publicado na data do aniversário. **Decisão de negócio pendente.**
