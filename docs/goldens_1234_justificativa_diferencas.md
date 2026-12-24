# Golden de agosto — justificativa das 66 diferenças da fotografia (12.34)

Decisão do usuário (11/12/2026): **manter a trava e registrar**.
Arquivo: `tests/baseline_resultados/goldens/financeiro_multiciclo_validado.json`.
Todas as 66 diferenças têm **uma única causa**: a trava de referência financeira
do PR #217 (commit 4e34c4f, já em produção na 12.33) bloqueia o VTA deste golden
("pagamento em competência alcançada pela fotografia de abertura"). Nenhuma
diferença vem de mudança de cálculo: os números que sobrevivem são os mesmos.

| Grupo | Qtde | O que mudou | Por quê |
|---|---|---|---|
| VTA e status (web) | 13 | `vta_oficial`, `valor_atualizado_contrato`, `execucao_atualizada_do_ciclo` → vazio; `vta_origem` → indisponivel; status → PENDENTE/BLOQUEADO_PARA_FORMALIZACAO; formalização → BLOQUEADA | consequência direta do bloqueio |
| Composição do VTA (web e sumário) | 13 | composição indisponível, sem linhas nem total | sem VTA não há composição a exibir |
| Convergência XLS × Python | 18 | 3 campos voltam de COMPATIBILIZADA para RELEVANTE; VTA_FINAL fica só com o lado XLS | a compatibilização só libera um VTA canônico; com o VTA bloqueado ela não se aplica. As diferenças de centavos continuam as mesmas |
| Síntese do sumário | 10 | VTA, retroativo e saldo não exibidos; VTA do XLS só como PRÉVIA; resumo sem valor recomendado | bloqueio + decisão de não publicar valor recomendado com VTA bloqueado |
| Documentos | 6 | Despacho e Termo deixam o retroativo a preencher; DOU com 0,00; mais linhas de ressalva | bloqueio. No app esses documentos ficam desabilitados |
| Avisos e bloqueios | 6 | +2 avisos, +6 bloqueios, +4 campos não confiáveis, +1 ressalva, −1 informação | o motivo da trava e as divergências passam a ser listados |

Valores homologados em agosto (VTA 8.713.820,26 / regra vigente 8.713.821,69; retroativo
24.678,92 / 24.679,47; remanescente 1.388.251,07 / 1.388.251,95) continuam no teste como
referência histórica. Nenhum é publicado como VTA.

Ponto para revisão: com o VTA bloqueado, a regra 26H ainda mostra o VTA do XLS como
"R$ 8.713.820,26 — PRÉVIA" no Despacho/Termo da fotografia. No app esses documentos estão
desabilitados; o teste garante que esse valor nunca aparece sem o rótulo PRÉVIA.

## Efeito colateral esperado: cenário sintético 11 (`11_pcs_sem_efeito_financeiro`)
1 diferença: o resumo executivo deixa de dizer "Valor recomendado pela metodologia: R$ 421.750,00"
e passa a dizer "nenhum, porque o VTA esta bloqueado pela trava de seguranca". Nesse cenário o
VTA já não era emitido (trava "VTA PCs não emitido: há consumo entre a fotografia do ciclo vigente
e o início do efeito financeiro") e a formalização já estava bloqueada. É a mesma regra da decisão.

## 12.43 (24/12/2026): três situações do VTA
Nenhum cálculo mudou. Foram atualizadas só as linhas abaixo; as demais seguem como estavam.

| Fotografia | Campo | O que mudou | Por quê |
|---|---|---|---|
| `financeiro_multiciclo_validado` (26/08) | `web.status_resultados_xls.valores.vta_calculado` e `vta_oficial` | valor lido do XLS → vazio | o VTA está indisponível; o total antigo não pode ficar em campo exclusivo do oficial. O espelho do arquivo continua na auditoria XLS × Python (`VTA_FINAL`) |
| `financeiro_multiciclo_validado` (26/08) e cenário `11_pcs_sem_efeito_financeiro` | `documentos.termo_apostila.erro` | mensagem genérica → motivo real da trava | o Termo já era recusado; agora diz o que precisa ser resolvido |

A fotografia de 25/08 (`financeiro_ciclo_vigente_validado`) não foi regravada: ver
`docs/diagnostico_goldens_1234.md`.
