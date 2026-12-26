"""Convergência Excel × Python × RESULTADOS × documentos (auditoria 12.33).

Uso: AUD_TMP=<dir> python3 convergencia.py <gate_*.xlsx ...>
Os arquivos precisam estar recalculados (LibreOffice/Excel). Para cada um:
  - Excel: MEMORIA_RESULTADOS!B26 (VTA), D35 (saldo), BF5 (trava 12.33),
    RESULTADOS!C9/F9;
  - Python: valor_atualizado_contrato, remanescente_reajustado, bloqueios;
  - Documentos: Termo, Despacho e Sumário gerados como a página gera.
Regra: VTA emitido só quando Excel e Python coincidem; bloqueado => nenhum
documento formalizador habilitado e nenhum valor de VTA nos documentos.
RP-13 (12.43): cada cenário tem uma única situação esperada (oficial, preliminar ou
indisponível), declarada em classificacao_esperada.py. Fora do oficial, o Termo tem de
ser recusado por VtaNaoOficialError; qualquer outro erro de documento é achado.
"""
from __future__ import annotations

import json
import sys
from pathlib import Path

REPO = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(REPO))
sys.path.insert(0, str(REPO / "tests"))

from openpyxl import load_workbook  # noqa: E402

DOCS = ("minuta_apostilamento", "sumario_executivo", "despacho_saneador", "termo_apostila")


def _moeda(v: float) -> str:
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s


def _texto_docx(conteudo: bytes) -> str:
    import io
    from docx import Document
    d = Document(io.BytesIO(conteudo))
    partes = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            partes.extend(c.text for c in row.cells)
    return "\n".join(partes)


def avaliar(caminho: Path, esperada: tuple[str, str | None] | None = None) -> dict:
    from classificacao_esperada import (
        INDISPONIVEL, OFICIAL, PRELIMINAR, classificacao_esperada, conferir_situacao, ler_situacao)
    from _seguranca_documental import VtaNaoOficialError, situacao_vta
    from _coleta_reajuste_documentos import processar_coleta_oficial_runtime
    from _templates_documentos import gerar_despacho_saneador, gerar_termo_apostila
    from _sumario_executivo import montar_dados_sumario_executivo

    esperada = esperada or classificacao_esperada(caminho.name)
    situacao = esperada[0]
    wb = load_workbook(caminho, data_only=True)
    m, r = wb["MEMORIA_RESULTADOS"], wb["RESULTADOS"]
    xl = {"B26": m["B26"].value, "D35": m["D35"].value, "BF5": m["BF5"].value,
          "BF6": m["BF6"].value, "BF11": m["BF11"].value, "C9": r["C9"].value, "F9": r["F9"].value,
          "E26": m["E26"].value, **ler_situacao(wb)}
    resultado, _ = processar_coleta_oficial_runtime(caminho.read_bytes())
    decisao = situacao_vta(resultado)
    py = {"vta": resultado.get("valor_atualizado_contrato"),
          "vta_preliminar": resultado.get("vta_preliminar"),
          "situacao": decisao["situacao"], "formaliza": decisao["formaliza"], "motivo": decisao["motivo"],
          "saldo": resultado.get("remanescente_reajustado"),
          "bloqueios": len(resultado.get("bloqueios_formalizacao") or []),
          "formal_bloqueada": bool(resultado.get("formalizacao_bloqueada")),
          "bloqueado_c4": bool((resultado.get("auditoria_c4_referencia") or {}).get("bloqueado"))}
    mem = (resultado.get("objeto_processo") or {}).get("memoria_por_ciclo") or {}
    py["a3n"] = bool(mem.get("a3n_bloqueado"))
    docs = (resultado.get("capacidades") or {}).get("documentos") or {}
    habil = {d: bool((docs.get(d) or {}).get("habilitado")) for d in DOCS}
    textos, recusados = {}, []
    for nome, f in (("termo", gerar_termo_apostila), ("despacho", gerar_despacho_saneador)):
        try:
            textos[nome] = _texto_docx(f(resultado))
        except VtaNaoOficialError as e:
            recusados.append(nome)
            textos[nome] = f"RECUSADO: {e}"
        except Exception as e:  # registrado, nunca engolido
            textos[nome] = f"ERRO {type(e).__name__}: {e}"
    sumario = {}
    try:
        sumario = montar_dados_sumario_executivo(resultado)
        textos["sumario"] = json.dumps(sumario, default=str, ensure_ascii=False)
    except Exception as e:
        textos["sumario"] = f"ERRO {type(e).__name__}: {e}"
    achados = conferir_situacao(xl, resultado, esperada)
    b26 = xl["B26"]
    # O Saneador é documento de análise e nunca é recusado; o Termo, só sem autorização.
    if recusados != ([] if decisao["formaliza"] else ["termo"]):
        achados.append(f"recusas de documento {recusados} com formaliza={decisao['formaliza']}")
    sintese_vta = sumario.get("sintese") or {}
    if situacao != OFICIAL and sintese_vta.get("vta") is not None:
        achados.append(f"Sumário publica VTA {situacao} como oficial: {sintese_vta['vta']}")
    if situacao == INDISPONIVEL and sintese_vta.get("vta_previa") is not None:
        achados.append(f"Sumário publica prévia de VTA indisponível: {sintese_vta['vta_previa']}")
    if situacao == PRELIMINAR:
        previa = sintese_vta.get("vta_previa")
        if previa is None or abs(float(previa) - float(b26)) > 0.005:
            achados.append(f"prévia do Sumário {previa} != Excel {b26}")
        if "preliminar, não validado" not in textos["despacho"]:
            achados.append("Despacho sem identificar o VTA como preliminar, não validado")
    if b26 in (None, ""):
        if py["vta"] is not None:
            achados.append(f"Excel fechado mas Python emite VTA {py['vta']}")
        if habil.get("minuta_apostilamento") or not py["formal_bloqueada"]:
            achados.append(f"formalização liberada com VTA fechado: {habil}")
    else:
        # O campo lido é o da situação ESPERADA: preliminar nunca vale como oficial, nem o inverso.
        vta_py = py["vta_preliminar"] if situacao == PRELIMINAR else py["vta"]
        if vta_py is None or abs(float(vta_py) - float(b26)) > 0.005:
            achados.append(f"VTA {situacao} Excel {b26} != Python {vta_py}")
        else:
            alvo = _moeda(float(b26))
            for nome in ("despacho",) if "termo" in recusados else ("termo", "despacho"):
                if alvo not in textos[nome]:
                    achados.append(f"{nome}: VTA {alvo} ausente do texto")
        if isinstance(xl["D35"], (int, float)) and py["saldo"] is not None \
                and abs(float(py["saldo"]) - float(xl["D35"])) > 0.005:
            achados.append(f"saldo Python {py['saldo']} != D35 {xl['D35']} (A5)")
    # Selo do VTA (E26): erro no selo é achado (rebaixava indevidamente a prévia); selo não
    # validado nunca pode publicar VTA como calculado no Sumário. Selo validado com prévia é
    # possível por outro motivo conservador (ex.: natureza indeterminada na referência C4).
    selo = xl["E26"]
    if isinstance(selo, str) and selo.startswith("#"):
        achados.append(f"selo do VTA em erro: E26 = {selo}")
    if b26 not in (None, "") and sumario.get("disponivel"):
        from _sumario_executivo import _selo_vta_validado
        if not _selo_vta_validado({"vta": selo}) and (sumario.get("sintese") or {}).get("vta") is not None:
            achados.append(f"Sumário publica VTA com selo não validado: E26 = {selo!r}")
    if py["bloqueado_c4"]:
        sintese = sumario.get("sintese") or {}
        if sintese.get("vta") is not None or sintese.get("vta_previa") is not None:
            achados.append("Trava impeditiva: VTA ou prévia publicada no Sumário")
    if xl["BF11"] == "BLOQUEADO" or py["a3n"]:
        if not (xl["BF11"] == "BLOQUEADO" and py["a3n"]):
            achados.append("A3N: prova Excel × Python não coincide")
        if b26 not in (None,"") or xl["D35"] not in (None,"") or py["vta"] is not None or py["saldo"] is not None:
            achados.append("A3N: saldo/VTA oficial indevidamente emitido")
        if isinstance(xl["F9"], (int, float)):
            achados.append(f"A3N: saldo executivo RESULTADOS!F9 = {xl['F9']} com fontes contraditórias")
        # R11 (12.37): Sumário e Despacho podem sair com resultados parciais; Minuta e
        # Termo continuam bloqueados, e o Despacho declara o VTA não emitido, sem concluir
        # aprovação, formalização ou pagamento.
        formalizacao = {d: v for d, v in habil.items()
                        if d not in ("sumario_executivo", "despacho_saneador")}
        if not py["formal_bloqueada"] or any(formalizacao.values()):
            achados.append("A3N: documento liberado apesar do conflito")
        despacho = textos.get("despacho") or ""
        if habil.get("despacho_saneador") and not (
                "RESULTADO NÃO EMITIDO: Valor Total Atualizado (VTA)" in despacho
                and "não fundamentam aprovação" in despacho):
            achados.append("A3N: Despacho parcial sem declarar o VTA não emitido")
        sintese = sumario.get("sintese") or {}
        if not sumario.get("disponivel") or any(sintese.get(k) is not None for k in
                ("vta","vta_previa","vta_saldo_remanescente_atualizado")):
            achados.append("A3N: Sumário não suprime VTA/saldo e prévia")
    return {"arquivo": caminho.name, "esperada": situacao, "recusados": recusados, "excel": xl, "python": py, "habilitados": habil,
            "erros_docs": [k for k, v in textos.items() if v.startswith("ERRO")],
            "achados": achados}


if __name__ == "__main__":
    saida = [avaliar(Path(a)) for a in sys.argv[1:]]
    for s in saida:
        print(json.dumps(s, default=str, ensure_ascii=False))
    print("TOTAL", len(saida), "COM_ACHADOS", sum(1 for s in saida if s["achados"]))
