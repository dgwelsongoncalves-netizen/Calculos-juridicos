"""Testes do registro gerencial (analytics_nash). Usam pastas temporárias e dados sintéticos."""
import json
from datetime import datetime

import pytest

import analytics_nash


@pytest.fixture
def ambiente(tmp_path, monkeypatch):
    """Isola a pasta local, a configuração e a 'rede' em diretórios temporários."""
    local = tmp_path / "local"
    rede = tmp_path / "rede"
    rede.mkdir()
    monkeypatch.setattr(analytics_nash, "PASTA_LOCAL", local)
    monkeypatch.setattr(analytics_nash, "ARQUIVO_CONTROLE_ENVIO", local / ".enviados_rede.txt")
    monkeypatch.setattr(analytics_nash, "ARQUIVO_CONFIG", tmp_path / "cfg" / "config.json")
    monkeypatch.delenv(analytics_nash.VARIAVEL_AMBIENTE_PASTA_REDE, raising=False)
    return local, rede


REGISTRO = {"processo": "0000000-00.0000.0.00.0000", "total_creditos": 100.0, "cliente": "FULANO SINTETICO", "adversa": "EMPRESA SINTETICA"}


def test_registro_nao_guarda_nomes_das_partes(ambiente):
    caminho = analytics_nash.gravar_registro(REGISTRO, "usuario1", datetime(2026, 1, 5, 9, 0, 0))
    dados = json.loads(caminho.read_text(encoding="utf-8"))
    assert "cliente" not in dados and "adversa" not in dados
    assert dados["processo"] == REGISTRO["processo"]
    assert dados["usuario_maquina"] == "usuario1"


def test_config_da_pasta_de_rede(ambiente):
    _, rede = ambiente
    assert analytics_nash.obter_pasta_rede() is None
    analytics_nash.salvar_pasta_rede(rede)
    assert analytics_nash.obter_pasta_rede() == rede


def test_sincroniza_uma_vez_e_respeita_exclusao_na_rede(ambiente):
    local, rede = ambiente
    analytics_nash.gravar_registro(REGISTRO, "usuario1")
    assert analytics_nash.sincronizar_com_rede("usuario1", rede) == 1
    enviados = list((rede / "usuario1").glob("*.json"))
    assert len(enviados) == 1
    # O administrador apaga na rede: a máquina de origem não pode reenviar.
    enviados[0].unlink()
    assert analytics_nash.sincronizar_com_rede("usuario1", rede) == 0
    assert not list((rede / "usuario1").glob("*.json"))


def test_sincronizacao_remove_nomes_de_registros_antigos(ambiente):
    local, rede = ambiente
    local.mkdir()
    # Registro no formato antigo (v4.6.3), com nomes das partes.
    (local / "calc_usuario1_20251110_100000.json").write_text(json.dumps(REGISTRO), encoding="utf-8")
    analytics_nash.sincronizar_com_rede("usuario1", rede)
    copiado = json.loads(next((rede / "usuario1").glob("*.json")).read_text(encoding="utf-8"))
    assert "cliente" not in copiado and "adversa" not in copiado


def test_rede_inacessivel_nao_gera_erro(ambiente, tmp_path):
    analytics_nash.gravar_registro(REGISTRO, "usuario1")
    assert analytics_nash.sincronizar_com_rede("usuario1", tmp_path / "nao_existe") == 0


def test_listagem_junta_maquinas_sem_duplicar(ambiente):
    local, rede = ambiente
    analytics_nash.gravar_registro(REGISTRO, "usuario1", datetime(2026, 1, 5, 9, 0, 0))
    analytics_nash.sincronizar_com_rede("usuario1", rede)
    outra_maquina = rede / "usuario2"
    outra_maquina.mkdir()
    (outra_maquina / "calc_usuario2_20260105_100000_abc123.json").write_text(json.dumps({"processo": "1"}), encoding="utf-8")
    arquivos = analytics_nash.listar_arquivos_registro(rede)
    assert len(arquivos) == 2  # o arquivo do usuario1 existe local e na rede, mas conta uma vez


def test_exclusao_apaga_local_e_rede(ambiente):
    local, rede = ambiente
    analytics_nash.gravar_registro(REGISTRO, "usuario1")
    analytics_nash.sincronizar_com_rede("usuario1", rede)
    apagados = analytics_nash.excluir_registros(lambda d: d.get("processo") == REGISTRO["processo"], rede)
    assert apagados == 2
    assert analytics_nash.listar_arquivos_registro(rede) == []
