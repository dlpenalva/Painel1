"""Revisão do jornal e dos limites de propriedade COM com objetos sintéticos."""
from types import SimpleNamespace
from unittest.mock import Mock

import pytest

from tools.homologacao import plugin_homologacao as plugin


@pytest.mark.parametrize("sql", [
    "delete from eventos where id=1",
    "delete from eventos where id=2",
    "update eventos set dados='{}' where id=2",
    "update eventos set id=3 where id=2",
    "delete from controle",
])
def test_jornal_recusa_supressao_e_troca_de_registro(tmp_path, sql):
    contexto = dict(execucao="x", identidade="y", sha="abc", cl8us="12", coleta="12", tentativa="t")
    plugin.iniciar_banco(tmp_path)
    plugin.gravar(tmp_path, contexto, "inicio", teste="a")
    plugin.gravar(tmp_path, contexto, "fim", teste="a")
    assert [n for n, _ in plugin.eventos(tmp_path, contexto, depois=1)] == [2]
    with plugin.banco(tmp_path) as db:
        db.execute(sql)
    with pytest.raises(ValueError):
        plugin.eventos(tmp_path, contexto)


def test_transacao_abortada_preserva_ultima_evidencia(tmp_path):
    contexto = dict(execucao="x", identidade="y", sha="abc", cl8us="12", coleta="12", tentativa="t")
    plugin.iniciar_banco(tmp_path)
    plugin.gravar(tmp_path, contexto, "inicio", teste="a")
    with pytest.raises(RuntimeError), plugin.banco(tmp_path) as db:
        db.execute("delete from eventos")
        raise RuntimeError("interrupção antes do commit")
    assert [e["evento"] for _, e in plugin.eventos(tmp_path, contexto)] == ["inicio"]


def test_exc_de_limpeza_identificada_mesmo_quando_e_assercao():
    erro = AssertionError("fechamento do Excel")
    erro.cl8us_encerramento_excel = True
    assert plugin.classificar(erro, "economia", "teardown") == "ENCERRAMENTO_EXCEL"
    original = AssertionError("divergência de R$ 700")
    original.add_note("Falha de infraestrutura durante o encerramento")
    assert plugin.classificar(original, "economia", "call") == "ECONOMICA"


def test_coleta_nao_ativa_excel_nem_se_anexa_a_sessao(monkeypatch):
    cliente = SimpleNamespace(Dispatch=Mock(), DispatchEx=Mock(), GetObject=Mock(), GetActiveObject=Mock(),
                              gencache=SimpleNamespace(EnsureDispatch=Mock()))
    liberar = []
    config = SimpleNamespace(option=SimpleNamespace(collectonly=True), add_cleanup=liberar.append)
    processo = Mock()
    jornal = Mock()
    anterior = cliente.DispatchEx
    plugin._proteger_com(cliente, processo, config, jornal)
    monkeypatch.setenv("RUN_EXCEL_INTEGRATION", "1")
    with pytest.raises(RuntimeError):
        cliente.DispatchEx(dispatch="Excel.Application")
    with pytest.raises(RuntimeError):
        cliente.gencache.EnsureDispatch(prog_id="Excel.Application")
    with pytest.raises(RuntimeError):
        cliente.Dispatch("{00024500-0000-0000-C000-000000000046}")
    with pytest.raises(RuntimeError):
        cliente.GetActiveObject("Excel.Application")
    with pytest.raises(RuntimeError):
        cliente.GetObject(Pathname="exemplo.xlsx")
    anterior.assert_not_called()
    config.option.collectonly = False
    processo.GetWindowThreadProcessId.return_value = (1, 2)
    anterior.return_value.Hwnd = 17
    app = cliente.DispatchEx("Excel.Application")
    assert app is anterior.return_value
    jornal.registrar.assert_called_once_with("excel", teste=jornal.atual, pid=2)
    for limpar in reversed(liberar):
        limpar()
    assert cliente.DispatchEx is anterior
