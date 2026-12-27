# Homologação local do Cl8us no Windows

Use o mesmo Python do projeto, com as dependências da aplicação e pytest instalados. O comando usa o Python do PATH. Para escolher outro, defina CL8US_PYTHON com o caminho completo do executável. Python 3.11 ou superior é necessário para a leitura de hashes. Execute a integral em worktree limpa, no SHA que será homologado, quando o Excel estiver livre.

## Comandos no CMD

Cada linha é uma operação independente. A primeira inicia a integral local. A segunda retoma a última execução da mesma worktree.

```cmd
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" iniciar
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" continuar
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" situacao
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" dirigidos --python --alvo tests/test_homologacao_recursos.py
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" dirigidos --python --base origin/main
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" intermediaria
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" plano --modalidade integral
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" repetir
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" parar
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" relatorio
```

## Modalidades

| Modalidade | Comando | O que executa | O que comprova |
|---|---|---|---|
| Dirigida | `dirigidos` | Testes afetados pela alteração (`--base`) ou arquivos escolhidos (`--alvo`) | Só a alteração verificada |
| Intermediária | `intermediaria` | Estrutura, núcleo econômico e críticos completos, mais as integrações afetadas desde `origin/main` | Antecipa falhas graves. Não substitui a integral |
| Integral | `iniciar` | Catálogo completo, em ordem de risco | Única que pode homologar a versão |

**Consulta prévia.** `plano --modalidade dirigida|intermediaria|integral` mostra os casos selecionados por dependência e por etapa e grava a lista em `PLANO.txt`. Só estima tempo com histórico suficiente. Não executa testes nem muda a execução em andamento.

**Excel do usuário aberto.** Por padrão, qualquer Excel aberto pausa o perfil Office. Para manter uma planilha própria aberta, informe o PID dela antes de iniciar: `set "CL8US_HOMOLOG_EXCEL_DO_USUARIO=1234"`. A automação usa uma instância privada e nunca encerra a do usuário. Outro Excel continua pausando.

Cada início ou dirigida cria uma pasta própria e atualiza o ponteiro ATUAL. Para intercalar uma dirigida com uma integral suspensa, abra outro CMD e defina um diretório de estado externo distinto antes da dirigida. Volte ao primeiro CMD para continuar a integral.

```cmd
set "HOMOLOGACAO_ESTADO=C:\_DesktopReal\evidencias-cl8us-dirigidas"
"C:\_DesktopReal\234_Consolidacao_Dev\HOMOLOGAR.cmd" dirigidos --python --alvo tests/test_homologacao_recursos.py
```

**Evidências.** O padrão é a pasta Cl8us\homologacao em LOCALAPPDATA, separada por worktree. O comando situacao informa o diretório da execução. Ali ficam meta.json, evidencias.sqlite3, RESULTADOS.csv, RELATORIO_FINAL.txt e o log do pytest por tentativa. Para arquivar, copie a pasta inteira depois de parar. Uma reprovação ou pendência produz código diferente de zero. O SQLite registra início, fases, diagnóstico, duração e fim em transações individuais com synchronous=FULL. O hook do auxiliar COM e o grupo de continuidade registram a planilha salva antes de fechar o livro. As asserções posteriores, inclusive do runtime Web, continuam necessárias. Outros auxiliares usam os eventos normais do pytest.

**Retomada.** A aprovação requer setup, call e teardown aprovados e o fechamento do mesmo teste na mesma tentativa. O manifesto vincula SHA, estado da árvore, fontes coletadas, template, configuração, Python, versões dos pacotes e binários Office detectados. O executor verifica hashes dos registros e integridade do banco. O histórico de outras execuções alimenta apenas o tempo estimado. A repetição automática de falhas fica restrita a sinais específicos de memória ou RPC ocupado, até três inícios por teste. Uma reprovação econômica exige diagnóstico e, havendo correção, nova execução no novo SHA.

**Sem LibreOffice.** Os casos do gate econômico recalculam no LibreOffice. Se ele não estiver instalado, defina `set "RUN_AUDITORIA_EXCEL=1"` antes de iniciar: os mesmos casos e asserções rodam no Excel nativo. O gate remoto com LibreOffice continua sendo prova própria.

**Agrupamento.** Arquivos com preparo compartilhado (o oráculo recalcula todas as Coletas uma vez) rodam em um só processo. Os demais testes com Office rodam em processo próprio.

**Memória e concorrência.** A reserva padrão é o maior valor entre 1 GiB e 15% da RAM física. O limite dos processos monitorados é 60% da RAM. Essas margens deixam espaço para o Windows, outros aplicativos e a próxima planilha. Use as variáveis CL8US_HOMOLOG_MIN_MIB, CL8US_HOMOLOG_LIVRE_PCT, CL8US_HOMOLOG_RSS_PCT e CL8US_HOMOLOG_ESPERA_S para dimensionar o ambiente antes do início. A espera padrão é 30 s. Pressão persistente ou telemetria indisponível impede abrir novos casos. O monitor usa a memória física disponível do sistema e os PIDs conhecidos do supervisor, pytest e Excel privado. A pausa é cooperativa. Um recálculo em andamento pode ultrapassar a reserva antes da próxima fronteira segura. A trava serial evita concorrência entre executores desta instalação. Se houver Excel aberto, o perfil Office pausa. Um processo órfão sem propriedade comprovada exige verificação local.

**Etapas e abrangência.** O plano integral coleta tests/ e os dois casos complementares históricos da homologação 12.44, inclusive parâmetros. Ele abrange mais testes que a antiga lista de 400 nativos. Ordena estrutura, núcleo econômico, críticos da versão, integrações, compatibilidade e regressão. Uma etapa impeditiva com teste reprovado ou incompleto conserva as seguintes como pendentes. Skips e xfail permanecem visíveis e impedem a aprovação integral. Um catálogo que dependa de arquivos externos, de opt-ins adicionais ou de exceções nominais dos gates pode exigir análise para o fechamento. O plano local não certifica a execução dos workflows remotos. O CI rápido, os gates econômicos e as provas específicas de convergência continuam tendo resultados próprios.

**Seleção dirigida.** O executor considera o diff desde o ancestral comum, índice, alterações locais, arquivos novos, referências entre módulos e nove áreas do projeto. Alteração desconhecida amplia a recomendação. O filtro opera apenas em dirigidos. O progresso apresenta estimativa quando cada grupo restante tem pelo menos três observações. A mediana inclui os tempos de teste e não modela separadamente o custo variável de coleta e abertura do processo.

## Medição e limites desta entrega

No histórico da 12.44 havia 21 aprovados, uma falha e 378 casos sem execução após 30min54s. O executor anterior dependia de pasta, SHA, Python e catálogo específicos e relia o jornal completo a cada consulta. No grupo de continuidade, vários cenários operavam sobre o mesmo livro, com restauração parcial das células. O fluxo atual preserva a instância privada do grupo, abre uma cópia da mesma base recalculada a cada cenário e fecha sem salvar sobre a base. O cache de teste da conferência M:R guarda apenas os bytes de uma base por processo.

Em Windows, duas preparações e aberturas da mesma base sintética passaram de **148,54 s para 70,18 s** no ensaio Python. Foram comparadas as 26 partes internas do pacote XLSX, descontando somente os horários em docProps/core.xml. O consumo de C0 alterado no primeiro livro voltou vazio na abertura seguinte. A medição inclui leitura, comparação e descarte dos livros. Não houve medição de desempenho COM, LibreOffice, CI remoto ou integral.

Os testes de interrupção usam um Git temporário, encerram o próprio pytest após o cálculo sintético e conferem a preservação da aprovação anterior. Cobrem mudança de SHA, árvore alterada, registro adulterado, falha econômica, retry de memória, seleção conservadora, ETA e isolamento de C0. A equivalência final no Excel requer observar os mesmos valores e asserções nos cenários nativos da versão consolidada. Permanecem para avaliação com Excel disponível o custo de reabertura dos livros, leituras COM por intervalo e possíveis recálculos redundantes. Os cenários econômicos e expectativas foram preservados.
