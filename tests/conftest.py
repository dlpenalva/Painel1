"""Configuracao comum de testes.

§9 (IST/Anatel): os testes NAO dependem da internet. Por padrao, a consulta a
Anatel fica "indisponivel", forcando o fallback local do IST — comportamento
deterministico e identico ao anterior para todos os testes existentes. Os testes
especificos de IST/Anatel re-patcham `carregar_ist_anatel` para injetar fixtures.
"""
from __future__ import annotations

import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))


@pytest.fixture(autouse=True)
def _espaco_inseparavel_lido_como_espaco(monkeypatch):
    """12.44: nos documentos, "R$" usa espaço inseparável (U+00A0) antes do valor.

    Os testes comparam o texto como o leitor o vê. A presença do espaço inseparável é
    verificada no XML por test_continuidade_1244.py::test_leiaute_dos_documentos.
    """
    from docx.text.paragraph import Paragraph
    original = Paragraph.text
    monkeypatch.setattr(Paragraph, "text", property(
        lambda self: original.fget(self).replace("R$\u00a0", "R$ "), original.fset))


@pytest.fixture(autouse=True)
def _ist_offline_por_padrao(monkeypatch):
    import _indice_utils

    _indice_utils._resetar_cache_ist()

    def _sem_rede(*args, **kwargs):
        raise RuntimeError("Anatel indisponivel nos testes (rede desabilitada por padrao).")

    monkeypatch.setattr(_indice_utils, "carregar_ist_anatel", _sem_rede, raising=False)
    yield
    _indice_utils._resetar_cache_ist()
