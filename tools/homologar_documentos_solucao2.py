"""Gera evidências sintéticas para homologação visual; não usa dados reais."""
from pathlib import Path
import re
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT), str(ROOT / "tests")]

from _consumo_pagamento_pendente import OPCOES_PENDENCIA
from _sumario_executivo import gerar_sumario_executivo
from _templates_documentos import _renderizar_termo_apostila as gerar_termo_apostila, gerar_despacho_saneador
from test_consumo_pendente_integracao import leitura, _objeto_documental
from test_templates_documentos import (
    CAMPOS_TERMO, CAMPOS_SANEADOR, _leitura_financeiro,
    _leitura_pc_sem_potencial, _leitura_consumidos_bruta,
)
from test_consumo_glosa_1 import _ajuste

OUT = ROOT / "evidencias_documentais"


def pdf_text(path):
    return " ".join(subprocess.check_output(
        ["pdftotext", "-layout", str(path), "-"], text=True, encoding="utf-8"
    ).split())


def main():
    OUT.mkdir(exist_ok=True)
    casos = [
        ("pago_parcial", leitura(), ["R$ 90.000,00", "R$ 10.000,00", "R$ 7.200,00", "R$ 800,00"]),
        ("misto", leitura(pago=85000, tipo=OPCOES_PENDENCIA[1], glosa=5000),
         ["R$ 85.000,00", "−R$ 5.000,00", "R$ 10.000,00", "R$ 6.800,00", "R$ 800,00"]),
        ("zero_pago", leitura(pago=0), ["R$ 0,00", "R$ 100.000,00", "R$ 8.000,00"]),
        ("invalido", leitura(pago=95000, tipo=OPCOES_PENDENCIA[1], glosa=10000),
         ["Base indisponível ou inconsistente"]),
        ("potencial_negativo", leitura(taxa=-.05), ["Potencial negativo", "VTA não publicado"]),
    ]
    for nome, dados, esperados in casos:
        objeto = _objeto_documental(dados)
        pdf = OUT / f"previa_{nome}.pdf"
        pdf.write_bytes(gerar_sumario_executivo(objeto))
        texto = pdf_text(pdf)
        assert "NÃO UTILIZAR PARA FORMALIZAÇÃO" in texto, (nome, texto)
        for esperado in esperados:
            assert esperado in texto, (nome, esperado, texto)
        assert "Valor total atualizado (VTA)" not in texto, nome
        assert not re.search(r"\bconciliad[oa]s?\b", texto, re.IGNORECASE), nome
        if nome == "invalido":
            assert not re.search(r"R\$\s*-?\d", texto), nome
        else:
            # R7 (12.37): rótulo visível "Valor da dedução"; o antigo não reaparece.
            assert "Valor da dedução" in texto and not re.search(r"\bGlosa\b", texto), nome
            assert not re.search(r"Outros\s+R\$", texto), nome
        if nome == "misto":
            assert re.search(r"Valor da dedução\s+R\$ -5\.000,00", texto), texto
        if nome == "pago_parcial":
            assert re.search(r"Valor da dedução\s+R\$ 0,00", texto), texto
        if nome == "potencial_negativo":
            assert "−R$ 500,00" in texto, texto
        for gerador in (gerar_termo_apostila, gerar_despacho_saneador):
            try:
                gerador(objeto)
            except ValueError as exc:
                assert "Emissão bloqueada" in str(exc), (nome, str(exc))
            else:
                raise AssertionError(f"{nome}: emissão não bloqueada")
        print(f"OK prévia e bloqueio: {nome}")

    # Evidências de renderização das novas minutas; prova simulada apenas
    # para a homologação dos renderizadores (Excel real permanece obrigatório).
    from test_minutas_pagamento_pendente import _objeto as objeto_minuta
    objeto = objeto_minuta()
    pdf = OUT / "sumario_pendente_misto.pdf"
    pdf.write_bytes(gerar_sumario_executivo(objeto))
    texto = pdf_text(pdf)
    for valor in ("85.000,00", "-5.000,00", "10.000,00", "6.800,00", "800,00", "156.600,00"):
        assert valor in texto, valor
    assert "NÃO UTILIZAR PARA FORMALIZAÇÃO" not in texto
    (OUT / "termo_pendente_misto.docx").write_bytes(gerar_termo_apostila(objeto, campos_manuais=CAMPOS_TERMO))
    (OUT / "saneador_pendente_misto.docx").write_bytes(gerar_despacho_saneador(objeto, campos_manuais=CAMPOS_SANEADOR))
    print("OK minutas candidatas: caso misto")

    for nome, dados in (
        ("financeiro", _leitura_financeiro()),
        ("pc", _leitura_pc_sem_potencial()),
        ("consumidos_legado", _leitura_consumidos_bruta(ajustes={"C1": _ajuste("Glosa", 10000.0)})),
    ):
        pdf = OUT / f"sumario_{nome}.pdf"
        pdf.write_bytes(gerar_sumario_executivo(dados))
        texto = pdf_text(pdf)
        assert "NÃO UTILIZAR PARA FORMALIZAÇÃO" not in texto, nome
        assert "Documento não gerado" not in texto, nome
        assert not re.search(r"\bconciliad[oa]s?\b", texto, re.IGNORECASE), nome
        (OUT / f"termo_{nome}.docx").write_bytes(gerar_termo_apostila(dados, campos_manuais=CAMPOS_TERMO))
        (OUT / f"saneador_{nome}.docx").write_bytes(gerar_despacho_saneador(dados, campos_manuais=CAMPOS_SANEADOR))
        print(f"OK documentos legados: {nome}")


if __name__ == "__main__":
    main()
