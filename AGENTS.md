# AGENTS — Cl8us (mesmo conteúdo de CLAUDE.md)

**Leitura obrigatória antes de qualquer alteração:** `docs/REGRAS_PRIMARIAS_CL8US.md`
(RP-1 a RP-9). Nenhuma correção, refatoração ou otimização pode eliminar ou
descaracterizar essas regras; mudança só com decisão expressa registrada no
próprio documento.

Também obrigatórios:

* `docs/VERSIONAMENTO.md` — gate de versão (Cl8us × Coleta);
* `docs/FINANCEIRO_ADITIVOS_TRAVAS_TEMPORAIS.md` — travas E3/E4/E6/E7, efeito
  posterior ao corte e BP8;
* `docs/CL8US_1238_CONFERENCIA_ECONOMICA.md` — conferência entre consumo físico
  valorizado e execução financeira, referências temporais e terminologia.

Regras de trabalho:

* não alterar `main` nem a produção; não fazer merge nem publicar sem autorização;
* corrigir a causa raiz; não criar segundo motor; não reformular o leiaute;
* preservar o oráculo independente (`tools/auditoria_economica`) — nunca ajustar
  seus resultados ao motor;
* não excluir nem enfraquecer testes; não remover nem renomear IDs de teste (o
  gate diferencial trata ausência como remoção);
* sem demonstração econômica, manter o bloqueio conservador e registrar a
  insuficiência;
* `git add` só de arquivos explícitos; nunca expor credenciais ou dados
  contratuais reais;
* terminologia (12.38): nenhum conteúdo visível ao usuário (WEB, Coleta inclusive
  abas ocultas, documentos, mensagens e alertas) usa as famílias “reconciliação”
  (reconciliar, reconciliado, conciliação, inconciliável…) ou “glosa”. Usar
  “conferência”, “comparação”, “valores correspondentes”, “não comparável” e
  “dedução definitiva”. Identificadores internos antigos só quando necessários à
  compatibilidade e nunca exibidos; a geração da Coleta falha se sobrar ocorrência
  fora dos literais de compatibilidade (`_apresentacao_1238.ocorrencias_terminologia`).
