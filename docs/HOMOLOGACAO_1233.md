# Homologação Cl8us 12.33 / Coleta 12.14 — restrições e evidências

Referência de código econômico homologada nos testes: `2f1752d463fa1845608d9528941c69a5cbecd210`. PR #217 permanece em rascunho até decisão de publicação.

## Orientação ao fiscal

Em `itens_Consumidos`, informe QTD_CONTRATADA vigente na data de corte, por item: quantidade original + acréscimos − supressões formalizados e eficazes até o corte. Registre os aditivos na aba `aditivos` nas respectivas datas. Não inclua movimentos posteriores ao corte nem some novamente o aditivo à quantidade já consolidada. Em `itens_Remanesc`, mantenha a quantidade base original; item novo nasce com quantidade base original zero e deve ser cadastrado conforme a orientação dessa aba, com a base econômica do seu VU identificada. Não confunda quantidade contratada com saldo remanescente.

Não substitua o método de apuração apenas para contornar um bloqueio. Financeiro com aditivos na reconstrução histórica permanece restrito; use outra fonte/método apenas se sua documentação comprovar os dados e as condições exigidas. E3, E4, E6 e E7 impedem emissão de valores não comprovados; não representam cálculo completo daqueles cenários. Quando houver aviso, confira a fonte, datas e dados; não altere números para forçar a formalização.

## Evidências

- CI #516: 3751 aprovados, 73 falhas preexistentes (67 idênticas, seis divergentes classificadas após reauditoria dos XMLs), 566 pulados; zero novas falhas, remoções ou novos skips em testes existentes. A comparação com produção não equivale a aprovação dos 73 testes.
- Gate econômico #12: 77/77 Python; oráculo LibreOffice 93 aprovados e dois skips previstos (Financeiro com acréscimo/supressão); convergência 35 cenários; evidência documental aprovada.
- Excel nativo Windows/Python 3.13.6: ZIP de evidências do usuário, commit 2f1752d; sete testes básicos aprovados, 93/95 oráculo, dois skips previstos; zero falhas/erros JUnit. 35 cenários de convergência, 21 emitem VTA, 14 não emitem. A3N emite valor de saldo derivado, mas formalização bloqueada; divergência de saldo registrada (7675,84 x 6704,75), sem liberação indevida. Nenhum erro de geração documental.
- Instabilidade COM 0x80010108 durante limpeza do teste Financeiro 1092-ATUAL, que terminou aprovado. O script marcou homologação incompleta por esse log. Necessário repetir somente esse caso em processo isolado, sem exceção fatal, e preservar os resultados anteriores. A mesma condição também foi testada e aprovada dentro do oráculo nativo, sem ocorrência fatal no log do oráculo.
- Versões mantidas 12.33/12.14: ainda não publicadas; produção 12.32/12.13. Issue #218 concentra evolução funcional e dívida técnica.
- Aprovação final exige gate diferencial sem novos bloqueios, confirmação da integridade COM, decisão explícita quanto à dívida preexistente e às restrições, e autorização de merge/deploy. Não publicar automaticamente.

