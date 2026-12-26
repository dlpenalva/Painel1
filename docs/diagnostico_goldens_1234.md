# Diagnóstico — goldens reais (12.34)

Arquivo: `tests/fixtures_reais/goldens/Coleta_Reajuste_C1_C2_C3_ICTI_26-08-2026.xlsx`
(anonimizado: creator/lastModifiedBy = "anonimo"). O teste agora lê `tests/fixtures_reais/goldens`
por padrão; `CL8US_GOLDENS_DIR` / `CL8US_GOLDENS_PC_DIR` continuam valendo.

## Resultado
- 1 passa, 5 pulam (faltam `Coleta_Reajuste_C3_ICTI_25agosto2026.xlsx` e `Coleta_SMOKE_PR78_79.xlsx`), 7 falham.
- Mais 2 testes de `test_percentual_oficial_duas_casas.py` importam o mesmo golden e falham pelo mesmo motivo (9 no total).
- As mesmas 9 falham na produção 42eaf29. Em 9864e97 (01/10) as 8 passam: o arquivo é o golden correto.
- Bisect dentro do PR #217 (bf9e637..4a86096): primeiro commit ruim = **4e34c4f**
  "fix(vta): protege referencia financeira e cadeia C4; gate economico".

## Causa
`_vta_referencia_financeiro_segura.auditar_referencia` bloqueia o VTA Financeiro:
"pagamento em competência alcançada pela fotografia de abertura" (foto 13/02/2026, corte 12/08/2026, linha 45).
Com isso VTA = None, status DIVERGENCIA_RELEVANTE, remanescente 0.

## Risco documental
Com o VTA bloqueado, o sumário ainda recomenda "Metodologia: Financeiro … R$ 7.325.569,74"
(só execução). Valor recomendado não deveria aparecer enquanto o VTA está bloqueado.

## Decisão
Testes NÃO foram rebaselinados nem relaxados (falha preexistente não é aprovada automaticamente).
Motor não foi alterado. Opções para o responsável:
- A) manter a trava e regravar a fotografia para provar o bloqueio (66 diferenças a justificar);
- B) refinar a trava para aceitar este caso homologado (mexe no motor; exige diagnóstico próprio).
Em qualquer opção: suprimir o "valor recomendado" quando o VTA estiver bloqueado.

## Decisão aplicada (11/12/2026): manter a trava e registrar
- Testes do golden passam a provar o bloqueio; valores de agosto ficam como referência.
- Novo teste: `test_trava_de_referencia_financeira_bloqueia_o_golden_de_agosto`.
- `_motor_metodologias`: com `auditoria_c4_referencia.bloqueado`, `valor_recomendado` = None,
  `bloqueado_por_trava` = True; dossiê e assistente escrevem "nenhum, porque o VTA está bloqueado".
- Fotografia regravada; 66 diferenças justificadas em `docs/goldens_1234_justificativa_diferencas.md`.

## Classificação da fotografia de 25/08 (12.43, 24/12/2026)

Arquivo: `financeiro_ciclo_vigente_validado.json`. A Coleta de origem não é versionada; o teste
só compara quando ela está em `CL8US_GOLDENS_DIR`. Cada diferença foi atribuída à primeira
versão em que aparece, processando a mesma Coleta em cada uma.

| Versão | Total | Novas | Origem | Classe |
|---|---|---|---|---|
| 11.1 (`9864e97`) e `cf0b9d3` | 0 | 0 | — | fotografia íntegra |
| 12.29 (`60a7380`) | 2 | 2 | texto da comunicação à contratada e do resumo executivo | mudança de texto |
| 12.33 (`42eaf29`) | 66 | 62 | trava da referência financeira: há pagamento em mês alcançado pela fotografia de abertura | regra de segurança, mantida por decisão de 11/12/2026 |
| 12.42 (`cdaf897`) | 66 | 2 | linhas do Despacho Saneador e campo de retroativo contemplado | mudança de texto e de campo |
| 12.43 (`c4f1e47`) | 67 | 1 | Termo de Apostila recusado sem VTA oficial | segurança documental |
| 12.43 integrada | 69 | 2 | `vta_oficial` e `vta_calculado` vazios quando o VTA não é oficial | separação oficial × preliminar |

Nenhuma diferença é regressão de cálculo da 12.43: 66 das 67 já existiam na produção. O VTA
antigo de R$ 8.713.821,69 deixou de sair por causa da trava, e não por erro numérico.

A fotografia não foi regravada: o valor antigo é a referência do caso homologado em agosto.
Regravar ou refinar a trava continua sendo decisão do responsável pelo projeto.

`pc_com_retroativo_revise.json` não pôde ser comparada: o arquivo real de Pedidos de Compra
(`Coleta_SMOKE_PR78_79.xlsx`) não está disponível.
