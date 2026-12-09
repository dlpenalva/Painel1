# 4. Testes automatizados independentes e mutation testing

## 4.1 Testes entregues (`auditoria_economica/`)
| Arquivo | O que faz | Execução |
|---|---|---|
| `oraculo.py` | Oráculo econômico em Decimal (premissas M1–M12). Não importa o Cl8us. | — |
| `test_oraculo_propriedades.py` | Fechamento 3,92% ≠ 3,93%, identidade VTA = original + retroativo + ajuste do saldo, monotonicidade, preclusão, efeito parcial, negativo, equivalência Financeiro = físico com VU exato, sensibilidade ao arredondamento, 300 casos aleatórios | `pytest codigo/test_oraculo_propriedades.py` (0,2 s) |
| `cenarios.py` | S1 a S4 e conversão para as entradas da Coleta (3 métodos) | — |
| `harness.py` + `lo_recalc.py` | Gera a Coleta pelo gerador oficial, recalcula no LibreOffice (UNO) e lê B26, RESULTADOS e o upload Python | precisa de `soffice` e `python3-uno` |
| `test_cl8us_vs_oraculo.py` | VTA = oráculo ou falha fechada; retroativo = oráculo; saldo sem fonte nunca vira zero | `RUN_AUDITORIA_LO=1 pytest codigo/test_cl8us_vs_oraculo.py` (~10 min) |
| `run_cenarios.py`, `run_variantes.py`, `run_eqbase.py` | Execução bruta para candidata e produção (`CL8US_REPO=…`) | — |

**Resultado na candidata `2dad780`:**
- **Total:** 25 aprovados, 4 falhas e 3 pulados (os pulados falharam fechado).
- **Falhas:** S2-Itens (E4), S3-PCs (E3), S3-Itens (E4) e V3-Financeiro (E1).
- **Princípio:** nenhuma expectativa foi ajustada ao sistema. As tolerâncias são de R$ 0,01. As políticas de valorização aceitas estão declaradas no cabeçalho do teste.

## 4.2 Linha de base da suíte existente (15 arquivos econômicos)
- **Resultado:** 389 aprovados, 1 falha e 33 pulados, em 16 min 43 s.
- **Falha:** `test_coleta_124_precisao_saldo.py::test_agregacoes_monetarias_fecham_em_duas_casas`. Pode ser preexistente; está na thread de falhas preexistentes.
- **Pulados:** 60 arquivos de teste dependem de `RUN_EXCEL_INTEGRATION=1` (Excel COM no Windows). **A CI não verifica a semântica das fórmulas Excel.**

## 4.3 Mutation testing (11 mutantes econômicos)
| Mutante | Resultado | Morto por |
|---|---|---|
| M01/M01b fechamento HALF_UP → HALF_EVEN | morto | teste de 2 casas |
| M02 fator acumulado = soma de percentuais | morto | teste de 2 casas |
| M03 fator anterior inclui o reajuste PRÓPRIO | morto | espelho Python |
| M04 fator anterior volta a 1 (defeito 12.32) | morto | espelho Python |
| M05 `financeiro!E` sem fator anterior | morto | igualdade de TEXTO da fórmula |
| M06 limite do ciclo removido no Excel | morto | igualdade de TEXTO da fórmula |
| M07 oráculo do repositório soma o retroativo 2× | morto | teste do oráculo |
| M08 `valor_com_fator_anterior` sem arredondar | morto | espelho Python |
| M09 trava BD do B26 removida (reabre E2) | morto | igualdade de TEXTO da fórmula |
| M10 prova físico×financeiro sempre verdadeira | morto | igualdade de TEXTO da fórmula |

**Leitura crítica:**
- Os mutantes do motor Python foram mortos por asserções semânticas. **Bom.**
- Os mutantes de fórmula Excel (M05, M06, M09, M10) só morreram porque os testes comparam o TEXTO exato da fórmula. Esses testes também matariam uma correção certa e não provam o resultado econômico.
- **Prova mais forte:** os defeitos reais E1, E3 e E4 passam por toda a suíte existente. A CI não detecta erros econômicos nas fórmulas Excel.
- **Recomendação:** adotar a suíte independente (LibreOffice, opt-in) como gate obrigatório de homologação, sem substituir o gate Excel nativo.
- **Testes autorreferentes:** há testes que derivam o esperado do próprio sistema. Exemplo: `test_preclusao_fator_anterior_1214.py`, `B26 == total_e + D35`, que lê D35 da própria Coleta. Esses testes devem passar a usar o oráculo.
