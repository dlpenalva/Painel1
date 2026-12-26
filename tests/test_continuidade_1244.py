"""Cl8us 12.44 / Coleta 12.25 — continuidade a partir do último VTA formalizado e
adequação metodológica excepcional. Dados sintéticos; valores calculados à mão.

Contrato: I1 = 1.000 x R$ 10,00 e I2 = 500 x R$ 4,00 (R$ 12.000,00). Remanescentes na data de
cada efeito: C1 900/450, C2 600/300, C3 400/200, C4 200/100. Reajustes: 10%, 5%, 4% e 3%.
Preços a 2 casas: I1 10 / 11 / 11,55 / 12,01 / 12,37; I2 4 / 4,40 / 4,62 / 4,80 / 4,95 (4,9489).
Cada VTA correto é o anterior mais remanescente x diferença de preço:
12.000 -> 13.080 (C1) -> 13.476 (C2) -> 13.696 (C3) -> 13.783 (C4).
Metodologia inadequada: contrato inteiro x 1,155 = 13.860, isto é, 384 acima de 13.476.
"""
from __future__ import annotations

import io
import os
from datetime import datetime as D

import pytest
from openpyxl import load_workbook

nativo = pytest.mark.skipif(os.environ.get("RUN_EXCEL_INTEGRATION") != "1",
                            reason="defina RUN_EXCEL_INTEGRATION=1 para executar o Excel COM")

V="Último VTA formalizado"
ITENS="Itens Consumidos"
def base(n,g8,g15=None):
    ab={1:(900,450),2:(600,300),3:(400,200),4:(200,100)}; pos={2:(450,220),3:(250,120),4:(150,60)}
    d={('CONTROLE','B1'):ITENS,('CONTROLE','B2'):f'C{n}',('CONTROLE','G7'):'Sim',('CONTROLE','G8'):g8,('CONTROLE','G9'):'Apostila sintética 1',
     ('CONTROLE','G11'):'Não',('CONTROLE','G14'):D(2022+n,6,1),('CONTROLE','G15'):g15 or f'C{n-1}',('CONTROLE','G16'):'Sim',('CONTROLE','G17'):V,
     ('CONTROLE','G18'):None,('CONTROLE','G19'):None,('CONTROLE','B18'):None,('CONTROLE','B19'):None,
     ('CICLO_EM_EXECUCAO','D5'):D(2023+n,12,31),('CICLO_EM_EXECUCAO','D6'):None}
    for i,(item,q,vu) in enumerate((("I1",1000,10),("I2",500,4))):
        r=2+i
        d.update({('itens_Remanesc',f'A{r}'):item,('itens_Remanesc',f'B{r}'):q,('itens_Remanesc',f'C{r}'):vu,('itens_Remanesc',f'BQ{r}'):None,('itens_Remanesc',f'BJ{r}'):None,
          ('itens_Consumidos',f'A{r}'):item,('itens_Consumidos',f'B{r}'):q,('itens_Consumidos',f'C{r}'):vu,
          ('CICLO_EM_EXECUCAO',f'C{13+i}'):pos[n][i]})
        for k,c in enumerate("EGIK",1): d[('itens_Remanesc',f'{c}{r}')]=ab[k][i] if k==n else None
        for k,c in enumerate("GIKM",1): d[('itens_Consumidos',f'{c}{r}')]=ab[n][i]-pos[n][i] if k==n else None
    for c in "ABDEHQ": d[('aditivos',f'{c}2')]=None
    P={1:.10,2:.05,3:.04,4:.03}
    for k in range(1,n+1): d[('parametros',f'E{k+2}')]=P[k]; d[('parametros',f'A{k+2}')]='Sim' if k==n else 'Nao'
    return d
def ab(*ks):
    v={1:(900,450),2:(600,300),3:(400,200),4:(200,100)}
    return {('itens_Remanesc',f'{"EGIK"[k-1]}{2+i}'):v[k][i] for k in ks for i in (0,1)}
def adt(q=None,data=D(2026,6,1)):
    return {('aditivos','A2'):'I1',('aditivos','B2'):data,('aditivos','D2'):'Acrescimo',('aditivos','E2'):50,('aditivos','H2'):'Sim',('aditivos','Q2'):q,('CICLO_EM_EXECUCAO','C13'):300}
def cons(*ks):
    q={2:(200,100),3:(200,100)}
    return {('itens_Consumidos',f'{"GIKM"[k-1]}{2+i}'):q[k][i] for k in ks for i in (0,1)}
C=lambda **k:{('CONTROLE',a):v for a,v in k.items()}
P=lambda **k:{('parametros',a):v for a,v in k.items()}
O,PR,IN="VTA OFICIAL VALIDADO","VTA PRELIMINAR — NÃO VALIDADO","VTA INDISPONÍVEL — BASE INSUFICIENTE"
# nome:(n, base, alterações, rótulo, valor, situação CN26)
INTEIRO={('itens_Remanesc',f'{c}{r}'):q for c in "EG" for r,q in ((2,1000),(3,500))}
CEN={
 "A_c1_c2":(2,13080,{},O,13476,"OK"),
 "B_c1c2_c3":(3,13476,{},O,13696,"OK"),
 "B_assinado_depois":(3,13476,C(G14=D(2026,3,1)),O,13696,"OK"),
 "B_legado_sim":(3,13476,C(G15="Sim"),O,13696,"OK"),
 "B_legado_sim_data_posterior":(3,13476,C(G15="Sim",G14=D(2026,3,1)),IN,None,"INDISPONIVEL"),
 "B_ciclo_repetido":(3,13476,C(G15="C3"),IN,None,"INDISPONIVEL"),
 "B_ciclo_faltante":(3,13476,C(G15="C1"),IN,None,"INDISPONIVEL"),
 "C_c1_precluso":(3,12360,P(E3=0),O,12562,"OK"),
 "D_c2_precluso":(3,13080,P(E4=0),O,13292,"OK"),
 "E_c3_c4":(4,13696,{},O,13783,"OK"),
 "F_c3c4_conjunto":(4,13476,{**P(A5="Sim"),**C(G15="C2"),**ab(3),**cons(3)},O,13783,"OK"),
 "F_sem_abertura_c3":(4,13476,{**P(A5="Sim"),**C(G15="C2")},IN,None,"INDISPONIVEL"),
 "F_quantidade_cresce":(4,13476,{**P(A5="Sim"),**C(G15="C2"),**ab(3),('itens_Remanesc','I2'):150},PR,13668,"CICLOS"),
 "F_sem_consumo_c3":(4,13476,{**P(A5="Sim"),**C(G15="C2"),**ab(3)},PR,13783,"OK"),
 "G_c3_precluso_conjunto":(4,13080,{**P(A4="Sim",A5="Sim",E5=0),**C(G15="C1"),**ab(2),**cons(2,3)},O,13560,"OK"),
 "H_posterior_g19_zero":(3,13476,{**adt(),**C(G19=0)},PR,13696,"ADITIVO_PENDENTE"),
 "H_posterior_informado":(3,13476,{**adt(),**C(G19=600.5)},O,14296.5,"OK"),
 "H_incluido_sem_diferenca":(3,14053.5,{**adt("Sim"),**C(G19=0,G14=D(2026,7,1))},PR,14273.5,"ADITIVO_PRECO"),
 "H_incluido_com_diferenca":(3,14053.5,{**adt("Sim"),**C(G19=23,G14=D(2026,7,1))},O,14296.5,"OK"),
 "I_preco_formalizado":(3,13470,{('itens_Remanesc','BQ2'):11.54},O,13690,"OK"),
 "J_consumo_zero":(3,13476,{('itens_Consumidos','K2'):0,('itens_Consumidos','K3'):0,('CICLO_EM_EXECUCAO','C13'):400,('CICLO_EM_EXECUCAO','C14'):200},O,13696,"OK"),
 "K_proposto":(3,13860,{**C(G11="Sim"),**ab(1,2)},PR,14080,"PROPOSTO"),
 "K_autorizado":(3,13860,{**C(G11="Sim",B18=384,B19="Despacho sintético 7"),**ab(1,2)},O,13696,"OK"),
 "K_autorizado_valor_errado":(3,13860,{**C(G11="Sim",B18=380,B19="Despacho sintético 7"),**ab(1,2)},PR,14080,"PROPOSTO"),
 "K_nao_com_divergencia":(3,13860,{**C(G11="Não"),**ab(1,2)},PR,14080,"PROPOSTO"),
 "K_datas_nao_provadas":(3,13860,{**C(G11="Sim",B18=384,B19="Doc"),**ab(1,2),('parametros','I3'):D(2024,2,1)},PR,14080,"CONTRADICAO"),
 "L_c4_apos_ajuste":(4,13696,{**ab(1,2,3)},O,13783,"OK"),
 "L_c4_valor_antigo_nao_repete":(4,13696,{**ab(1,2,3),**C(B18=384,B19="Despacho sintético 7")},O,13783,"OK"),
 # Nada executado antes dos efeitos: com as quantidades integrais, o reajuste integral é legítimo...
 "B_integral_comprovado":(3,13860,INTEIRO,O,14080,"OK"),
 # ...mas não com execução registrada em C0, nem (N_indicio) com as quantidades em branco.
 "N_integral_com_execucao":(3,13860,{**INTEIRO,('itens_Consumidos','E2'):50},PR,14080,"INDICIO"),
 # C3 a 12,012 e 4,8048: 13.476 + 400 x 0,462 + 200 x 0,1848 = 13.697,76, em vez de 13.696,00.
 "Q_arredondamento_demonstrado":(4,13697.76,ab(1,2,3),O,13784.76,"OK"),
 # R$ 1,00 cabe no limite de meio centavo por unidade (R$ 6,75), mas nada o demonstra.
 "Q_arredondamento_so_compativel":(4,13697,ab(1,2,3),PR,13784,"PROPOSTO"),
 "M_nao_sei_suficiente":(3,13476,{**C(G11="Não sei"),**ab(1,2)},O,13696,"OK"),
 "N_sim_insuficiente":(3,13860,C(G11="Sim"),PR,14080,"INSUFICIENTE"),
 "N_indicio":(3,13860,{},PR,14080,"INDICIO"),
 "N_nao_sei":(3,13500,C(G11="Não sei"),PR,13720,"NAO_SEI"),
 "N_sem_resposta":(3,13476,C(G11=None),PR,13696,"SEM_RESPOSTA"),
 "N_sinal_oposto":(3,13000,{**ab(1,2)},PR,13220,"SINAL_OPOSTO"),
}

RETRO={"A_c1_c2":100.10,"B_c1c2_c3":84.08,"K_autorizado":84.08,"E_c3_c4":23.78,"F_c3c4_conjunto":110.88+54.28,"G_c3_precluso_conjunto":132+132+59.17,"C_c1_precluso":round(1820*(1.092-1.05),2),"D_c2_precluso":round(1820*(1.144-1.10),2),"J_consumo_zero":0}


# Financeiro e PCs: o que foi pago está ao preço formalizado de C2 (11,55 e 4,62).
# C3 em execução: 150 x 11,55 + 80 x 4,62 = 2.102,10. C3 inteiro: 200 x 11,55 + 100 x 4,62 = 2.772,00;
# C4 em execução: 50 x 11,55 + 40 x 4,62 = 762,30. Retroativos: 4% e, em C4, 7,12% (1,04 x 1,03).
def pago(metodo, **por_ano):
    d = {('itens_Consumidos', f'{c}{r}'): None for c in "ABCGIKM" for r in (2, 3)}
    d.update({('financeiro', f'C{r}'): None for r in range(2, 74)})
    d.update({('itens_PC', f'{c}{r}'): None for c in "ABDG" for r in (2, 3)})
    d[('CONTROLE', 'B1')] = metodo
    for i, (ano, valor) in enumerate(por_ano.items()):
        ano = int(ano[1:])
        if metodo.startswith("PC"):
            d.update({('itens_PC', f'A{2+i}'): f'PC{i}', ('itens_PC', f'B{2+i}'): D(ano, 12, 15),
                      ('itens_PC', f'D{2+i}'): valor, ('itens_PC', f'G{2+i}'): 'Sim'})
        else:
            primeira = 2 + 12 * (ano - 2023)  # competências mensais desde janeiro de 2023
            d.update({('financeiro', f'C{r}'): 0 for r in range(primeira, primeira + 12)})
            d[('financeiro', f'C{primeira + 11}')] = valor
            d.update({('financeiro', f'G{r}'): 'Sim' for r in range(primeira, primeira + 12)})
    return d
FIN, PCS = "Financeiro (Mensalidade)", "PC (Pedidos de Compra)"
AUT = {**C(G11="Sim", B18=384, B19="Despacho sintético 7"), **ab(1, 2)}
CONJ = {**P(A5="Sim"), **C(G15="C2"), **ab(3)}
CEN_METODOS = {f"{sigla}_{nome}": (n, g8, {**alt, **pago(metodo, **anos)}, rot, vta, sit)
               for sigla, metodo in (("FIN", FIN), ("PC", PCS))
               for nome, n, g8, alt, anos, rot, vta, sit in (
                   ("c3", 3, 13476, {}, dict(a2026=2102.10), O, 13696, "OK"),
                   ("c3_proposto", 3, 13860, {**C(G11="Sim"), **ab(1, 2)}, dict(a2026=2102.10), PR, 14080, "PROPOSTO"),
                   ("c3_autorizado", 3, 13860, AUT, dict(a2026=2102.10), O, 13696, "OK"),
                   ("c3c4", 4, 13476, CONJ, dict(a2026=2772, a2027=762.30), O, 13783, "OK"))}
# Pago x posição física: 2.102,10 = consumo ao preço formalizado; os R$ 0,68 restantes são, ao centavo,
# o arredondamento dos preços novos. Um pagamento R$ 0,40 maior (dentro de meio centavo por unidade)
# ou R$ 10,00 maior não tem essa prova, e o VTA continua preliminar.
CEN_METODOS["FIN_pago_centavos"] = (3, 13476, pago(FIN, a2026=2102.50), PR, 13696, "OK")
CEN_METODOS["FIN_pago_diverge"] = (3, 13476, pago(FIN, a2026=2112.10), PR, 13696, "OK")
RETRO.update({f"{s}_{k}": v for s in ("FIN", "PC") for k, v in dict(
    c3=84.08, c3_proposto=84.08, c3_autorizado=84.08, c3c4=110.88 + 54.28).items()})


def _dados(n):
    pct = {1: .10, 2: .05, 3: .04, 4: .03}
    return dict(origem="Sintético", indice="IST", data_base_original="01/01/2023", data_corte=D(2023 + n, 12, 31).date(),
                contexto_contratual_anterior={"ultimo_ciclo_concedido": f"C{n - 1}"} if n > 1 else {},
                ciclos=[dict(ciclo=f"C{k}", data_inicio=D(2023 + k, 1, 1).date(), data_fim=D(2023 + k, 12, 31).date(),
                             data_pedido=D(2023 + k, 1, 1).date(), financeiro_inicio=D(2023 + k, 1, 1).date(),
                             data_abertura_fisica_exata=D(2023 + k, 1, 1).date(), percentual_aplicado=pct[k],
                             ciclo_ja_concedido=k != n, objeto_analise_atual=k == n, situacao="TEMPESTIVO")
                        for k in range(1, n + 1)])


# ------------------------------------------------------------------ Excel e Python
def _calcular(app, origem, destino, casos):
    """Todo proxy COM vive só aqui; ao retornar, o Excel pode encerrar."""
    from tests._excel_com import com_abrir, com_metodo
    pasta = com_abrir(app, origem)
    com_metodo(app, "CalculateFullRebuild")
    app.Calculation = -4135  # manual: recalcula uma vez por cenário
    corte, lidos = pasta.Worksheets("parametros").Range("I3").Value2, {}
    for nome, (n, g8, alteracoes, *_) in casos.items():
        for (aba, cel), v in {**base(n, g8), ("parametros", "I3"): corte, **alteracoes}.items():
            w = pasta.Worksheets(aba)
            if w.ProtectContents and w.Range(cel).Locked:
                assert (aba, cel) == ("CONTROLE", "B2"), f"{aba}!{cel} deveria ser editável"
                w.Unprotect()
            w.Range(cel).Value2 = (v - D(1899, 12, 30)).days if isinstance(v, D) else v
        com_metodo(app, "Calculate")
        lidos[nome] = tuple(pasta.Worksheets(aba).Range(cel).Value2 for aba, cel in (
            ("RESULTADOS", "B8"), ("RESULTADOS", "B9"), ("MEMORIA_RESULTADOS", "CN26"), ("RESULTADOS_DETALHE", "D22"),
            ("RESULTADOS", "G6")))
        pasta.SaveCopyAs(str((destino / f"{nome}.xlsx").resolve()))
    com_metodo(pasta, "Close", False)
    return lidos


@nativo
@pytest.mark.parametrize("n,parte", [(2, 0), (3, 0), (3, 1), (3, 2), (4, 0), (3, "metodos"), (4, "metodos")])
def test_excel_e_python_coincidem(tmp_path, n, parte):
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _seguranca_documental import rotulo_situacao_vta, situacao_vta, vta_para_exibicao
    from tests._excel_com import excel_privado

    fonte = CEN_METODOS if parte == "metodos" else CEN
    do_ciclo = [k for k, v in fonte.items() if v[0] == n]
    casos = {k: fonte[k] for k in (do_ciclo[parte::3] if n == 3 and parte != "metodos" else do_ciclo)}
    origem, falhas = tmp_path / "base.xlsx", []
    origem.write_bytes(gerar_coleta_oficial_preenchida(_dados(n)))
    with excel_privado() as sessao:
        lidos = _calcular(sessao.app, origem, tmp_path, casos)
    for nome, (_, _, _, rotulo, valor, situacao) in casos.items():
        b8, b9, cn26, retro, painel = lidos[nome]
        r, _ = processar_coleta_oficial_runtime((tmp_path / f"{nome}.xlsx").read_bytes())
        py = vta_para_exibicao(r)
        ok = (b8 == rotulo == rotulo_situacao_vta(r) and cn26 == situacao
              and (b9 == "—" and py is None if valor is None else abs(b9 - valor) < .005 and abs(py - valor) < .005)
              and situacao_vta(r)["formaliza"] is (rotulo == O) and (painel == "VALIDADO") is (rotulo == O)
              and (nome not in RETRO or abs(retro - RETRO[nome]) < .006))
        if not ok:
            falhas.append((nome, b8, b9, cn26, retro, painel, rotulo_situacao_vta(r), py))
    assert not falhas


# ------------------------------------------------------------------ estrutura da Coleta
@pytest.fixture(scope="module")
def coleta():
    from _coleta_oficial import gerar_coleta_oficial_preenchida
    return load_workbook(io.BytesIO(gerar_coleta_oficial_preenchida(_dados(3))))


def _dv(ws, cel):
    return next(d for d in ws.data_validations.dataValidation if cel in d.sqref)


def test_entradas_novas_sao_opcionais_editaveis_e_vazias(coleta):
    c, ir, a = coleta["CONTROLE"], coleta["itens_Remanesc"], coleta["aditivos"]
    assert _dv(c, "G15").formula1 == '"Nenhum,C1,C2,C3,C4"' and _dv(c, "G11").formula1 == '"Sim,Não,Não sei"'
    assert "opcional" in ir["BQ1"].value and "opcional" in a["Q1"].value
    for ws, cel in ((c, "G11"), (c, "G15"), (c, "B18"), (c, "B19"), (ir, "BQ2"), (ir, "BQ200"), (a, "Q2")):
        assert ws[cel].value is None and not ws[cel].protection.locked, cel


def test_ciclo_da_calculadora_so_orienta_g15(coleta):
    c = coleta["CONTROLE"]
    assert "Na Calculadora foi informado C2" in _dv(c, "G15").prompt and len(_dv(c, "G15").prompt) <= 255
    assert c["G15"].value is None  # inferência nunca vira resposta


def test_retroativo_de_itens_parte_do_ultimo_preco_formalizado(coleta):
    assert coleta["itens_Consumidos"]["AD6"].value.startswith(
        '=IF(CONTROLE!$G$17="Último VTA formalizado",IF(AND(ISNUMBER(parametros!$D15)')
    assert "parametros!$D15" not in coleta["MEMORIA_RESULTADOS"]["D14"].value


def test_painel_nao_diz_validado_com_ressalva_e_alerta_mede_o_impacto(coleta):
    assert coleta["RESULTADOS_DETALHE"]["B3"].value.count('"VALIDADO","CONFERIR")') == 1
    # A redução deduzida não diminui o valor em risco de duplicidade (PD-5).
    assert "+N($CN$21)-" in coleta["MEMORIA_RESULTADOS"]["CH22"].value


# ------------------------------------------------------------------ retroativo em Python
def test_fator_da_apuracao_nao_repete_reajuste_formalizado():
    from _objeto_processo_reajuste import _fator_da_apuracao as f
    def ciclos(*sim):
        return {f"C{k}": dict(percentual_reajuste=p, computar_nesta_apuracao="Sim" if k in sim else "Nao")
                for k, p in ((1, .10), (2, .05), (3, .04), (4, .03))}
    assert f("C3", ciclos(3)) == 1.04
    assert f("C4", ciclos(3, 4)) == round(1.04 * 1.03, 12)
    assert f("C2", ciclos(3)) == 1.0
    assert f("C3", {}) is None


# ------------------------------------------------------------------ documentos
def _doc(**ajuste):
    base_ = dict(estado="AUTORIZADO", autorizado=True, quantificado=True, ciclos=["C1", "C2"], recomposto=13476.0,
                 diferenca=384.0, valor_deduzido=384.0, documento="Despacho 7", sobre_valor_integral=True, motivo="")
    return {"vta": 13696.0, "continuidade_vta": {"ajuste": {**base_, **ajuste}, "base": 13860.0, "ciclos": ["C3"], "impacto": 220.0,
                                                 "movimentos": 0.0, "valor": 13696.0}}


def test_termo_traz_os_subitens_so_com_ajuste_validado():
    from _templates_documentos import _paragrafos_ajuste_termo as f
    t = f(_doc())
    assert len(t) == 3 and "(C0)" in t[0] and "redução de R$ 384,00" in t[1] and "Despacho 7" in t[1]
    assert t[2] == ("Em razão da redução mencionada no item anterior e do reajuste referente ao terceiro ciclo contratual "
                    "(C3), o valor total atualizado do contrato passa de R$ 13.860,00 para R$ 13.696,00.")
    assert "indevido" not in " ".join(t) and "arredondamento" not in " ".join(t)
    assert f(_doc(autorizado=False, estado="PROPOSTO")) == []
    assert f({**_doc(), "vta": None}) == [] and f({"vta": 1.0}) == []


def test_termo_nao_afirma_causa_nem_c0_sem_comprovacao_e_flexiona_o_plural():
    from _templates_documentos import _paragrafos_ajuste_termo as f
    assert "C0" not in f(_doc(ciclos=["C2"]))[0]
    sem_causa = f(_doc(sobre_valor_integral=False))
    assert "metodologia anterior" not in " ".join(sem_causa)
    d = _doc()
    d["continuidade_vta"].update(ciclos=["C3", "C4"], movimentos=600.5)
    assert ("anterior, dos reajustes referentes ao terceiro ciclo contratual (C3) e ao quarto ciclo contratual (C4) e das "
            "alterações contratuais") in f(d)[2]


@pytest.mark.parametrize("ajuste,presentes,ausentes", [
    ({}, ("Diferença metodológica apurada", "Autorização da redução", "13.696,00", "Novo VTA oficial", "não caracteriza pagamento indevido"), ("PENDÊNCIA",)),
    (dict(estado="PROPOSTO", autorizado=False, motivo="Falta autorizar."), ("ainda não foi deduzida", "VTA projetado após adequação metodológica (preliminar)", "Falta autorizar."),
     ("Novo VTA oficial", "Autorização da redução")),
    (dict(estado="INSUFICIENTE", autorizado=False, quantificado=False, motivo="Faltam dados."), ("Faltam dados.",),
     ("Quadro 2-A", "EFEITOS FINANCEIROS")),
    (dict(sobre_valor_integral=False), ("não está comprovada",), ("aplicou o percentual acumulado",)),
])
def test_saneador_secao_condicional(ajuste, presentes, ausentes):
    from docx import Document
    from _templates_documentos import _ds_ajuste_historico
    doc = Document()
    _ds_ajuste_historico(doc, _doc(**ajuste))
    texto = " ".join(p.text for p in doc.paragraphs) + " ".join(
        c.text for t in doc.tables for linha in t.rows for c in linha.cells)
    assert all(x in texto for x in presentes) and not any(x in texto for x in ausentes)


def test_saneador_sem_ajuste_nao_ganha_secao():
    from docx import Document
    from _templates_documentos import _ds_ajuste_historico
    doc = Document()
    antes = len(doc.element.body)
    for dados in ({}, {"continuidade_vta": {}}, _doc(estado="ARREDONDAMENTO")):
        _ds_ajuste_historico(doc, dados)
    assert len(doc.element.body) == antes


# ------------------------------------------------------------------ composição
def test_ajuste_autorizado_entra_uma_unica_vez_com_sinal_negativo():
    from _integracao_vta_incremental import montar_composicao_incremental as f
    previa = dict(modo_integrado=True, base=13860.0, ajuste=384.0, impacto=220.0, movimentos=0.0, valor=13696.0,
                  homologada=True)
    vta = dict(disponivel=True, fonte_vta="ultimo_formalizado", metodo="consumidos", decomposicao_historica_comprovada=False)
    linhas = f({}, previa, vta)["linhas"]
    assert [x["valor_atualizado"] for x in linhas] == [13860.0, -384.0, 220.0, 0.0]
    assert sum(x["valor_atualizado"] for x in linhas) == 13696.0
    assert len(f({}, {**previa, "ajuste": 0}, vta)["linhas"]) == 3


def test_quadro_antes_e_depois_da_autorizacao():
    from _continuidade_1244 import demonstracao as f
    a = dict(recomposto=13476.0, diferenca=384.0, autorizado=False)
    antes = f(a, base=13860.0, impacto=220.0, movimentos=0.0, valor=14080.0, oficial=False)
    assert [v for _, v, _ in antes] == [13860.0, 13476.0, 384.0, 220.0, 14080.0, 13696.0]
    assert all("preliminar" in r for r, _, _ in antes[-2:]) and "oficial" not in [p for *_, p in antes]
    depois = f({**a, "autorizado": True}, base=13860.0, impacto=220.0, movimentos=0.0, valor=13696.0, oficial=True)
    assert depois[-1] == ("Novo VTA oficial, com a redução autorizada", 13696.0, "oficial")
    preliminar = f({**a, "autorizado": True}, base=13860.0, impacto=220.0, movimentos=0.0, valor=13696.0, oficial=False)
    assert preliminar[-1][2] == ""  # o verde é só do VTA oficial


def test_painel_segue_a_classificacao_do_vta(monkeypatch):
    import _seguranca_documental as s
    for situacao, esperado in ((s.VTA_OFICIAL, "VALIDADO"), (s.VTA_PRELIMINAR, "CONFERIR"),
                               (s.VTA_INDISPONIVEL, "BASE INSUFICIENTE")):
        monkeypatch.setattr(s, "situacao_vta", lambda r, x=situacao: {"situacao": x})
        assert s.status_do_painel({}, "VALIDADO") == esperado and s.status_do_painel({}, "REVISE") == "REVISE"


def test_terminologia_e_sinal_unico():
    import inspect
    import re
    import _continuidade_1244 as ct
    from _templates_documentos import _parcela_com_sinal, formatar_moeda
    textos = [x for _, f in ct.formulas_memoria().values() for x in str(f).split('"')[1::2]]
    textos += [*ct.MOTIVOS.values(), *ct.BOX.values(), ct.PERGUNTA]
    assert not [t for t in textos if re.search(r"\b[Aa]justes?\b", t)]
    assert not re.search(r"[Aa]juste (hist|valid|propo|autor|decorr)", inspect.getsource(ct))
    assert formatar_moeda(-384) == "−R$ 384,00" and formatar_moeda(-0.001) == "R$ 0,00"
    assert _parcela_com_sinal(ct._REDUCAO, -384.0) == (f"(−) {ct._REDUCAO}", 384.0)


def test_instrumento_quebra_e_painel_na_coleta(coleta):
    c, r = coleta["CONTROLE"], coleta["RESULTADOS"]
    assert "obrigatório ao usar o último VTA" in c["D9"].value and 'CONTROLE!$G$9<>""' in coleta["MEMORIA_RESULTADOS"]["AT2"].value
    assert [b.id for b in r.row_breaks.brk] == [14, 35] and r["B27"].value == "Soma das parcelas do VTA"
    assert '$CH$5<>"OFICIAL"' in r["G6"].value
