# Mapa de fontes para o diagnóstico físico-financeiro (Cl8us 12.45 / Coleta 12.26)

Preparação do Bloco 2. Não há aqui quadro novo, hipótese de causa nem mensagem ao fiscal: só o que cada
método informa, o que já é conferido e o que falta para comparar.

## Fontes por método

| Grandeza | Itens | Financeiro | PCs | Compartilhada |
|---|---|---|---|---|
| Quantidade contratada | `itens_Consumidos!B` | — | — | `itens_Remanesc!B`, `aditivos!E` |
| Preço original | `itens_Consumidos!C` | — | — | `itens_Remanesc!C` |
| Preço formalizado | — | — | — | `itens_Remanesc!BQ` (excepcional), `historico_VU!C:G` |
| Quantidade executada | `itens_Consumidos!E,G,I,K,M` | — | — | — |
| Executado antes do efeito | `itens_Consumidos!AQ:AT` | competência `financeiro!A` × `parametros!H` | data `itens_PC!B` × `parametros!H` | — |
| Valor pago | `itens_Consumidos!Z:AA` | `financeiro!C` | `itens_PC!D`, com `G` = "Sim" | — |
| Valor a pagar | `itens_Consumidos!AN` | `financeiro!M` | `itens_PC!D`, com `G` = "Nao" | — |
| Dedução definitiva | `itens_Consumidos!AM` | `financeiro!O` | — | — |
| Remanescente na abertura | — | — | — | `itens_Remanesc!E,G,I,K` |
| Posição física no corte | — | — | — | `CICLO_EM_EXECUCAO!C13:C211`, data em `D5` |
| Última competência coberta | — | `financeiro!J3` | `cobertura_temporal!B15` | `CONTROLE!B3` |
| Último VTA formalizado | — | — | — | `CONTROLE!G8,G9,G14,G15` |

## O que é independente e o que não é

- **Independentes entre si:** último VTA formalizado; quantidades executadas; valores pagos; posição física no corte.
- **Derivados, não servem de prova:** preços de `historico_VU` (percentuais sobre o preço original ou BQ), saldo
  calculado por contratado menos executado, e o retroativo da planilha em relação ao do Python (mesmos dados,
  duas implementações: prova o cálculo, não os dados).

## Conferências existentes

| Conferência | Compara | Onde |
|---|---|---|
| Incremental × reconstrução | último VTA + impacto × execução + saldo | `MEMORIA_RESULTADOS!CN46:CN63`, `_conferencia_cruzada_1244.py` |
| Posição física por item | abertura − consumo × posição no corte | `MEMORIA_RESULTADOS!CH6` |
| Pago × posição física | valor pago × quantidades ao preço da época | `MEMORIA_RESULTADOS!W52` |
| Retroativo | planilha × `_retroativo_itens.py` | `MEMORIA_RESULTADOS!B302:E323` |
| Planilha × Python | valores oficiais e situação | `_reconciliacao_xls_python.py` |

## Como classificar uma diferença

| Classe | Quando | Efeito no cálculo principal |
|---|---|---|
| Divergência real | duas fontes independentes, na mesma data e base, não coincidem | impede a validação |
| Limitação | falta uma das fontes; nada a comparar | nenhum, se o cálculo principal tem base suficiente |
| Diferença metodológica | mesmos fatos, critérios diferentes (casas do preço, aditivo em base distinta) | demonstrar em reais e registrar o critério |

## O que falta para o diagnóstico

- Financeiro e PCs não trazem quantidade por item: a comparação com a posição física só é possível no total.
- Itens não prova pagamento. Sem `Z:AA`, "executado" e "pago" não podem ser comparados.
- Não há data em cada consumo de Itens; dentro do ciclo só existe a separação antes e depois do efeito próprio.
- Efeito de reajuste anterior iniciado dentro de ciclo posterior não tem onde ser separado (fica pendente).
