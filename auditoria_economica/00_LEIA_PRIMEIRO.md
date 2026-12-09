# Auditoria econômica independente — Cl8us 12.33 / Coleta 12.14 (PR #217, 2dad780)

| Arquivo | Entregável |
|---|---|
| `01_METODOLOGIA_ECONOMICA_INDEPENDENTE.md` | 1. Metodologia, fórmulas, premissas e condições de validade |
| `02_MATRIZ_CENARIOS_E_RESULTADOS.md` | 2. Matriz de cenários, esperado × obtido (candidata e produção) |
| `03_RELATORIO_DIVERGENCIAS_E_CORRECOES.md` | 3 e 5. Erros comprovados, achados e correções por gravidade e prioridade |
| `04_TESTES_E_MUTATION_TESTING.md` | 4. Testes independentes, linha de base e mutation testing |
| `auditoria_economica/` | Oráculo, cenários, harness LibreOffice e testes (dados 100% sintéticos) |

Resumo:
- **E1 (crítico, candidata e produção):** Financeiro sem fonte de saldo emite VTA sem o saldo (−R$ 6.704,80 no cenário) e sem bloqueio.
- **E2 (crítico, só produção):** dupla contagem no Financeiro (+R$ 971 a +R$ 2.179); a candidata corrige.
- **E3 e E4 (altos, candidata e produção):** PCs e Itens superestimam o VTA quando o efeito começa depois do início da janela.
- **Retroativo Financeiro e PCs:** correto na candidata em todos os cenários.

Restrições respeitadas:
- Sem alterações em main, no PR #217, nos testes do PR ou na CI.
- Sem merge e sem deploy.
- Sem dados reais.
- Código em branch exclusiva `claude/project-thread-5jubi5`, pasta `auditoria_economica/`.
