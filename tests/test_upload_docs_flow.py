import sys
import hashlib
from pathlib import Path
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

PAGINA = (ROOT / "pages" / "03_Valor_Global.py").read_text(encoding="utf-8")

from _capacidades_apuracao import SEIS_DOCUMENTOS_CANONICOS


class TestFluxoUploadDocs(unittest.TestCase):
    def test_antes_do_upload_exibe_somente_o_uploader(self):
        self.assertNotIn('"Baixar Arquivo Coleta Oficial"', PAGINA)
        self.assertNotIn("Baixar arquivo de trabalho", PAGINA)
        self.assertNotIn(
            "Use o modelo oficial com fórmulas para registrar a apuração contratual.",
            PAGINA,
        )
        self.assertIn("Enviar Arquivo Coleta Oficial preenchido", PAGINA)
        self.assertIn('key="upload_coleta_documentos"', PAGINA)
        trecho = PAGINA[PAGINA.index("if arquivo is None:"):PAGINA.index("conteudo_upload =")]
        self.assertIn("st.stop()", trecho)
        self.assertNotIn("processar_coleta_oficial_runtime", trecho)
        self.assertNotIn("render_documentos_funcionais_upload", trecho)

    def test_apos_upload_exige_processamento_explicito(self):
        inicio = PAGINA.index("conteudo_upload =")
        botao = PAGINA.index('if st.button("Processar"', inicio)
        trecho = PAGINA[inicio:botao]
        self.assertIn('st.caption(f"Arquivo enviado: {arquivo.name}")', trecho)
        self.assertIn("assinatura_conteudo_upload(conteudo_upload)", trecho)
        self.assertIn(
            "invalidar_estado_caso(st.session_state, assinatura_upload)", trecho
        )
        self.assertNotIn("processar_coleta_oficial_runtime", trecho)
        self.assertNotIn("render_documentos_funcionais_upload", trecho)

        bloco_processar = PAGINA[botao:PAGINA.index('if st.session_state.get("assinatura_processada_upload_docs")', botao)]
        self.assertIn("processar_coleta_oficial_runtime(conteudo_upload)", bloco_processar)
        self.assertIn('st.session_state["assinatura_processada_upload_docs"] = assinatura_upload', bloco_processar)

    def test_troca_invalida_no_callback_antes_do_rerun(self):
        callback = PAGINA[PAGINA.index("def _invalidar_caso_antes_do_rerun_upload"):]
        uploader = callback[:callback.index("if arquivo is None:")]
        self.assertIn("getattr(novo_arquivo, \"size\", 0) > TAMANHO_MAXIMO_ARQUIVO", callback)
        self.assertIn("assinatura_conteudo_upload(novo_arquivo.getvalue())", callback)
        self.assertIn(
            "invalidar_estado_caso(st.session_state, nova_assinatura)", callback
        )
        self.assertIn(
            "on_change=_invalidar_caso_antes_do_rerun_upload", uploader
        )

    def test_paineis_redundantes_nao_podem_ser_reintroduzidos(self):
        self.assertNotIn("render_status_apuracao", PAGINA)
        self.assertNotIn("render_status_documentos", PAGINA)
        self.assertNotIn("Status da Apuração", PAGINA)
        self.assertNotIn("Documentos da Apuração", PAGINA)

    def test_apos_processar_exibe_exatamente_seis_cards_funcionais(self):
        self.assertEqual(len(SEIS_DOCUMENTOS_CANONICOS), 6)
        self.assertEqual(
            tuple(nome for _, nome in SEIS_DOCUMENTOS_CANONICOS),
            (
                "Sumário Executivo",
                "Adequação Orçamentária",
                "Despacho Saneador",
                "Termo de Apostila",
                "Garantia Contratual",
                "DOU",
            ),
        )
        # DOCUMENTOS_FUNCIONAIS_UPLOAD deve referenciar o registro canônico
        self.assertIn("DOCUMENTOS_FUNCIONAIS_UPLOAD = SEIS_DOCUMENTOS_CANONICOS", PAGINA)
        guarda = PAGINA.index('if st.session_state.get("assinatura_processada_upload_docs")')
        render = PAGINA.index("render_documentos_funcionais_upload(resultado)", guarda)
        parada = PAGINA.index("st.stop()", render)
        self.assertLess(guarda, render)
        self.assertLess(render, parada)

    def test_ausencia_dos_cinco_acessos_antigos_na_interface(self):
        for titulo in (
            '"Planilha Executiva"',
            '"Itens por Ciclo"',
            '"Relatório Executivo"',
            '"Memória de Cálculo e Marcos"',
            '"Checklist Processual"',
        ):
            self.assertNotIn(titulo, PAGINA)

    def test_apos_processar_exibe_cards_antes_do_resultado_consolidado(self):
        inicio = PAGINA.index("if resultado:", PAGINA.index("diagnostico_coleta ="))
        render = PAGINA.index("render_documentos_funcionais_upload(resultado)", inicio)
        trecho = PAGINA[inicio:render]
        self.assertEqual(trecho.count(".metric("), 4)
        pos_cards = [
            trecho.index('resumo_indice.metric("Índice"'),
            trecho.index('resumo_ciclos.metric("Ciclos analisados"'),
            trecho.index('resumo_retro.metric("Retroativo reconhecido"'),
            trecho.index('resumo_acum.metric("Percentual acumulado"'),
        ]
        pos_resultado = trecho.index(
            "render_resultado_consolidado(resultado, diagnostico_coleta)"
        )
        self.assertEqual(pos_cards, sorted(pos_cards))
        self.assertLess(pos_cards[-1], pos_resultado)
        self.assertIn('st.caption(f"ID da apuração:', trecho)

    def test_pendencias_multiplas_usam_chaves_semanticas_unicas(self):
        inicio = PAGINA.index("def _render_pendencia_documento")
        fim = PAGINA.index("def _render_acao_documento_upload", inicio)
        helper = PAGINA[inicio:fim]
        self.assertIn('key=f"upload_docs_{chave}_pendencia"', helper)

        render_inicio = PAGINA.index("def render_documentos_funcionais_upload")
        render_fim = PAGINA.index("# Interface", render_inicio)
        render = PAGINA[render_inicio:render_fim]
        self.assertIn("_render_acao_documento_upload(chave, documento, resultado)", render)
        self.assertIn("except Exception as exc:", render)

        labels_links = (
            "Abrir Adequação Orçamentária",
            "Abrir Garantia Contratual",
            "Abrir DOU",
        )
        self.assertEqual(len(labels_links), len(set(labels_links)))
        for label in labels_links:
            self.assertIn(label, PAGINA)

    def test_widgets_dinamicos_com_key_explicita_nao_repetem_chave(self):
        inicio = PAGINA.index("def _render_pendencia_documento")
        fim = PAGINA.index("def render_documentos_funcionais_upload", inicio)
        trecho = PAGINA[inicio:fim]
        chaves = (
            'key=f"upload_docs_{chave}_pendencia"',
            'key="upload_docs_sumario_executivo"',
            'key="upload_docs_despacho_saneador"',
            'key="upload_docs_termo_apostila"',
        )
        for chave in chaves:
            self.assertEqual(trecho.count(chave), 1)

    def test_grade_tres_colunas_na_renderizacao(self):
        render_inicio = PAGINA.index("def render_documentos_funcionais_upload")
        render_fim = PAGINA.index("# Interface", render_inicio)
        render = PAGINA[render_inicio:render_fim]
        self.assertIn("st.columns(3)", render)
        self.assertNotIn("st.columns(4)", render)

    def test_novos_geradores_importados(self):
        self.assertIn("from _sumario_executivo import gerar_sumario_executivo", PAGINA)
        self.assertIn("from _templates_documentos import gerar_despacho_saneador, gerar_termo_apostila", PAGINA)
        self.assertIn("from _capacidades_apuracao import SEIS_DOCUMENTOS_CANONICOS", PAGINA)

    def test_backend_oficial_permanece_no_fluxo_sem_gerador_de_download(self):
        self.assertNotIn("TEMPLATE_COLETA_OFICIAL", PAGINA)
        self.assertNotIn("assinatura_template_coleta", PAGINA)
        self.assertNotIn("_coleta_oficial_cacheada", PAGINA)
        self.assertIn("processar_coleta_oficial_runtime", PAGINA)
        self.assertIn("resultado_valor_global", PAGINA)
        self.assertIn("diagnostico_coleta_v2", PAGINA)

    def test_card_do_termo_contem_apenas_titulo_e_download(self):
        """O card documental nao hospeda comunicacao nem container auxiliar."""
        inicio = PAGINA.index('elif chave == "termo_apostila":')
        fim = PAGINA.index('elif chave == "garantia_contratual":', inicio)
        bloco = PAGINA[inicio:fim]
        self.assertIn('key="upload_docs_termo_apostila"', bloco)
        self.assertIn('"Baixar DOCX"', bloco)
        self.assertNotIn("st.expander", bloco)
        self.assertNotIn("st.container(", bloco)
        self.assertNotIn("Após a formalização", bloco)
        self.assertNotIn("E-mail", bloco)

    def test_grade_nao_renderiza_os_novos_expanders(self):
        """Nada de expander logo apos a grade: ela so devolve o sinal."""
        inicio = PAGINA.index("def render_documentos_funcionais_upload(")
        fim = PAGINA.index("def _invalidar_caso_antes_do_rerun_upload(", inicio)
        bloco = PAGINA[inicio:fim]
        self.assertNotIn("st.expander", bloco)
        self.assertNotIn("_render_comunicados_pos_documentos()", bloco)
        self.assertIn("return termo_disponivel", bloco)
        self.assertNotIn("Comunicações e providências", PAGINA)
        self.assertNotIn("Após a formalização", PAGINA)

    def test_ordem_do_fluxo_da_pagina(self):
        """6 cards -> validacao -> comunicado interno -> separador -> novos."""
        grade = PAGINA.index("= render_documentos_funcionais_upload(resultado)")
        validacao = PAGINA.index(
            "render_validacao_contratada(resultado, diagnostico_coleta)", grade
        )
        interno = PAGINA.index(
            "render_comunicado_interno(resultado, diagnostico_coleta)", validacao
        )
        novos = PAGINA.index("_render_comunicados_pos_documentos()", interno)
        self.assertLess(grade, validacao)
        self.assertLess(validacao, interno)
        self.assertLess(interno, novos)
        # So aparecem quando a minuta do Termo existe nesta execucao.
        self.assertIn("if termo_disponivel:", PAGINA[interno:novos])

    def test_separador_precede_os_tres_expanders(self):
        inicio = PAGINA.index("def _render_comunicados_pos_documentos()")
        fim = PAGINA.index("def render_documentos_funcionais_upload(", inicio)
        secao = PAGINA[inicio:fim]
        divisor = secao.index("st.divider()")
        tad = secao.index(
            '"E-mail ao fiscal — conferência final do Termo de Apostila"'
        )
        rc = secao.index('"E-mail solicitando RC ao fiscal"')
        contratada = secao.index(
            '"E-mail à contratada — envio do Termo de Apostila assinado e "'
        )
        self.assertLess(divisor, tad)
        self.assertLess(tad, rc)
        self.assertLess(rc, contratada)
        # Titulo anterior nao sobrevive em lugar nenhum da pagina.
        self.assertNotIn("verificação final do TAD pelo fiscal", PAGINA)
        self.assertNotIn("RC atualizada", PAGINA)
        # Fechados por padrao, copiaveis, sem TXT e sem container auxiliar.
        self.assertEqual(secao.count("expanded=False"), 3)
        self.assertIn("st.code(TEXTO_EMAIL_VERIFICACAO_TERMO, language=None)", secao)
        self.assertIn("st.code(TEXTO_EMAIL_REQUISICAO_SAP, language=None)", secao)
        self.assertIn("st.code(TEXTO_EMAIL_APOSTILA_CONTRATADA, language=None)", secao)
        self.assertNotIn("text/plain", secao)
        self.assertNotIn(".txt", secao.lower())
        self.assertNotIn("st.container(", secao)
        # Nenhum titulo de secao: os unicos markdown do bloco sao o CSS
        # escopado e o marcador invisivel de cada expander.
        self.assertNotIn('st.markdown("', secao)
        self.assertEqual(secao.count("st.markdown("), 4)

    def test_png_continua_dentro_do_expander_de_rc(self):
        inicio = PAGINA.index("def _render_comunicados_pos_documentos()")
        fim = PAGINA.index("def render_documentos_funcionais_upload(", inicio)
        secao = PAGINA[inicio:fim]
        rc = secao.index("E-mail solicitando RC ao fiscal")
        contratada = secao.index("E-mail à contratada")
        bloco_rc = secao[rc:contratada]
        self.assertIn("CAMINHO_ORIENTACAO_SAP.read_bytes()", bloco_rc)
        self.assertIn('href="data:image/png;base64,', bloco_rc)
        self.assertIn("base64.b64encode(dados_png)", bloco_rc)
        self.assertIn("components.html(", bloco_rc)
        self.assertNotIn("st.download_button(", bloco_rc)
        self.assertIn('download="RC_imagem.png"', bloco_rc)
        self.assertNotIn(".txt", bloco_rc)
        self.assertIn(
            "Orientação visual do SAP indisponível nesta instalação.", bloco_rc
        )
        # A imagem anterior nao e mais referenciada neste fluxo.
        self.assertNotIn(
            "Atualização da Requisição de Compra_E-MAIL.png", PAGINA
        )

    def test_textos_aprovados_das_comunicacoes_do_termo(self):
        self.assertIn(
            "[PREENCHER: Bom dia / Boa tarde!] Encaminho a minuta do Termo de ",
            PAGINA,
        )
        self.assertIn(
            "Apostila para verificação final => TMP-1026436.\\n\\n", PAGINA
        )
        self.assertIn(
            "Com a formalização do reajuste e a assinatura do Termo de Apostila, ",
            PAGINA,
        )
        self.assertIn(
            "Após a conclusão, favor informar a GCC para vinculação da Requisição de ",
            PAGINA,
        )

    def test_texto_rc_usa_criacao_sem_atualizacao(self):
        self.assertIn(
            "faz-se necessária a criação da Requisição de Compras no SAP, ",
            PAGINA,
        )
        self.assertNotIn("criação/atualização", PAGINA)

    def test_novo_expander_email_apostila_contratada(self):
        """Terceiro expander: envio do Termo assinado + endosso da garantia."""
        self.assertIn(
            '"E-mail à contratada — envio do Termo de Apostila assinado e "',
            PAGINA,
        )
        self.assertIn('"endosso da garantia"', PAGINA)
        inicio = PAGINA.index("TEXTO_EMAIL_APOSTILA_CONTRATADA = (")
        fim = PAGINA.index("\n)", inicio)
        texto = PAGINA[inicio:fim]
        self.assertIn("Termo de Apostila", texto)
        self.assertIn("devidamente assinado pela Telebras", texto)
        self.assertIn("endosso da garantia ", texto)
        self.assertIn(
            "contratual, observando os valores e prazos previstos no "
            "Contrato",
            texto,
        )
        self.assertIn("posterior envio do respectivo documento", texto)
        self.assertIn("[PREENCHER: nº do Termo de ", texto)
        self.assertIn("Apostila], devidamente assinado", texto)
        self.assertIn("formaliza o reajuste ", texto)
        self.assertIn('"contratual.\\n\\n"', texto)
        self.assertNotIn("C1", texto)
        self.assertNotIn("R$", texto)

    def test_saudacao_dos_tres_novos_emails_e_placeholder(self):
        """A saudacao vira campo a preencher; o resto do texto nao muda."""
        saudacao = "[PREENCHER: Bom dia / Boa tarde!]"
        inicio = PAGINA.index("TEXTO_EMAIL_VERIFICACAO_TERMO = (")
        constantes = PAGINA[inicio:PAGINA.index("try:", inicio)]
        self.assertEqual(constantes.count(saudacao), 3)
        self.assertNotIn("Boa tarde!", constantes.replace(saudacao, ""))
        # Restante do conteudo aprovado, intacto.
        self.assertIn("final => TMP-1026436.", constantes)
        self.assertIn(
            "Solicito a confer\u00eancia e, n\u00e3o havendo ressalvas, a confirma\u00e7\u00e3o de ",
            constantes,
        )
        self.assertIn(
            "Ap\u00f3s a conclus\u00e3o, favor informar a GCC para vincula\u00e7\u00e3o da Requisi\u00e7\u00e3o de ",
            constantes,
        )
        self.assertIn('"Obrigado."', constantes)

    def test_comunicados_antigos_sao_apenas_expanders(self):
        """Os 2 primeiros viram expander puro: sem container, titulo ou legenda."""
        for inicio_marca, fim_marca, rotulo in (
            (
                "def render_validacao_contratada",
                "# <<< VALIDACAO_CONTRATADA_POS_COLETA_V1",
                "Validação com a contratada",
            ),
            (
                "def render_comunicado_interno",
                "# <<< COMUNICADO_INTERNO_CONFERENCIA_V1",
                "Comunicado interno",
            ),
        ):
            inicio = PAGINA.index(inicio_marca)
            bloco = PAGINA[inicio:PAGINA.index(fim_marca, inicio)]
            # O proprio expander nomeia o bloco.
            self.assertIn(f'with st.expander("{rotulo}"):', bloco)
            self.assertNotIn("st.container(", bloco)
            self.assertNotIn("st.markdown(", bloco)
            self.assertNotIn("st.caption(", bloco)
            self.assertNotIn("Visualizar comunicado", bloco)
            # Entrega copiavel, sem download de texto.
            self.assertIn("language=None", bloco)
            self.assertNotIn("st.download_button", bloco)
            self.assertNotIn("Baixar TXT", bloco)
            self.assertNotIn("text/plain", bloco)
            self.assertNotIn(".txt", bloco)
            # Estilo padrao: o marcador do destaque azul nao chega aqui.
            self.assertNotIn("comunicado-fiscal", bloco)
            self.assertNotIn("_MARCADOR_COMUNICADO_FISCAL", bloco)
        self.assertNotIn("baixar_validacao_contratada_txt", PAGINA)
        self.assertNotIn("baixar_comunicado_interno_txt", PAGINA)

    def test_destaque_suave_escopado_aos_dois_novos_expanders(self):
        """O CSS so alcanca os expanders que carregam o marcador."""
        inicio = PAGINA.index("_CSS_COMUNICADOS_FISCAL = ")
        css = PAGINA[inicio:PAGINA.index("_MARCADOR_COMUNICADO_FISCAL", inicio)]
        self.assertIn("#EEF5FA", css)
        self.assertIn("#C8D9E8", css)
        # Escopo: todo seletor de expander passa pelo marcador.
        for linha in css.splitlines():
            if '[data-testid="stExpander"]' in linha:
                self.assertIn(":has(.comunicado-fiscal)", linha)
        # Sem seletor posicional fragil, sem JS e sem cor de alerta.
        self.assertNotIn("nth-child", css)
        self.assertNotIn("<script", css)
        for proibida in ("red", "green", "yellow", "#FF", "#F00", "#0F0"):
            self.assertNotIn(proibida, css)

    def test_marcador_presente_nos_tres_expanders(self):
        secao_ini = PAGINA.index("def _render_comunicados_pos_documentos()")
        secao_fim = PAGINA.index("def render_documentos_funcionais_upload(", secao_ini)
        secao = PAGINA[secao_ini:secao_fim]
        self.assertEqual(secao.count("_MARCADOR_COMUNICADO_FISCAL"), 3)
        # Fora desta secao o marcador nao e emitido em lugar nenhum.
        fora = PAGINA[:secao_ini] + PAGINA[secao_fim:]
        self.assertNotIn("st.markdown(_MARCADOR_COMUNICADO_FISCAL", fora)

    def test_asset_png_do_sap_e_downloadavel(self):
        asset = ROOT / "assets" / "Orientacao_Criar_RC_no_SAP.png"
        dados = asset.read_bytes()
        self.assertTrue(dados.startswith(b"\x89PNG\r\n\x1a\n"))
        self.assertGreater(len(dados), 100)
        self.assertEqual(
            hashlib.sha256(dados).hexdigest(),
            "1d5f87b1ebbef90f1f4493127c91f83a0c9f029b7989d22f50b5cac13f9bc731",
        )
        self.assertIn("CAMINHO_ORIENTACAO_SAP.read_bytes()", PAGINA)
        self.assertIn(
            "Baixar orientação visual — Criar RC no SAP", PAGINA
        )
        self.assertIn('href="data:image/png;base64,', PAGINA)
        self.assertIn('download="RC_imagem.png"', PAGINA)
        self.assertNotIn("Atualização", PAGINA[PAGINA.index(
            "def _render_comunicados_pos_documentos()"
        ):PAGINA.index("def render_documentos_funcionais_upload(")])
        self.assertFalse(
            (ROOT / "assets" / "Atualização da Requisição de Compra_E-MAIL.png").exists()
        )


if __name__ == "__main__":
    unittest.main()
