"""Registro e consolidação dos indicadores de cálculos (painel gerencial do escritório).

Cada cálculo concluído gera um JSON com os totais (créditos, custas a recuperar, custas
irrecuperáveis por justiça gratuita, honorários e êxito). O arquivo é gravado:

1. na pasta local do usuário (~/.nash_analytics), que funciona como cópia de segurança
   quando a rede está fora do ar; e
2. na pasta compartilhada da rede do escritório, em uma subpasta por usuário.

O painel do administrador lê as duas fontes. Isso substitui o envio semanal por ZIP via
Telegram, que dependia de um token ausente nas máquinas instaladas (o .env não vai no
instalador).

Desde a v4.7.0, os cálculos do modo 4 (sucumbência do cliente) gravam também o desfecho
(`resultado`) e os valores agregados da perda (ver CAMPOS_SUCUMBENCIA). Nesse modo, créditos,
custas a recuperar e honorários a receber são gravados como zero, para não inflar os recebíveis.

LGPD (minimização): o JSON não guarda nome de cliente nem de parte adversa. Guarda apenas o
número do processo (para identificar o caso e evitar contagem dupla) e valores agregados.
"""
from __future__ import annotations

import json
import logging
import os
import sys
from urllib.parse import unquote, urlparse
import uuid
from datetime import datetime
from pathlib import Path
from typing import Iterable

PASTA_LOCAL = Path.home() / ".nash_analytics"
ARQUIVO_CONFIG = Path.home() / ".nash" / "config.json"
CHAVE_CONFIG_PASTA_REDE = "pasta_analytics_rede"
# Variável de ambiente opcional: se definida, tem prioridade sobre o arquivo de configuração.
VARIAVEL_AMBIENTE_PASTA_REDE = "NASH_PASTA_ANALYTICS"
PREFIXO_ARQUIVO = "calc_"
EXTENSAO = ".json"
FORMATO_DATA_HORA = "%Y-%m-%d %H:%M:%S"
# Campos com dados pessoais que versões anteriores gravavam. São descartados ao ler arquivos antigos.
CAMPOS_PESSOAIS_LEGADOS = ("cliente", "adversa")
# Lista dos arquivos já enviados à rede. Impede que um registro apagado pelo administrador
# na rede seja copiado de novo pela máquina de origem.
ARQUIVO_CONTROLE_ENVIO = PASTA_LOCAL / ".enviados_rede.txt"

# Campos do modo sucumbência do cliente (v4.7.0). Registros anteriores não os têm: valem zero.
CAMPO_RESULTADO = "resultado"
CAMPO_PERDA = "perda_sucumbencia"          # perda exigível: custas da cliente + devido à parte adversa
CAMPO_PERDA_SUSPENSA = "perda_suspensa"    # devido à parte adversa com exigibilidade suspensa (JG, art. 98, §3º, CPC)
CAMPO_PRETENSAO = "pretensao_nao_acolhida" # informativo, fora da perda
CAMPOS_SUCUMBENCIA = (CAMPO_RESULTADO, CAMPO_PERDA, CAMPO_PERDA_SUSPENSA, CAMPO_PRETENSAO)

log = logging.getLogger("nash.analytics")

# No Linux (GNOME), compartilhamentos SMB abertos pelo gerenciador de arquivos ficam montados aqui.
PASTA_GVFS_LINUX = Path(f"/run/user/{os.getuid()}/gvfs") if hasattr(os, "getuid") else None
ARQUIVO_TESTE_ESCRITA = ".nash_teste_escrita"


def normalizar_caminho_rede(texto: str) -> Path:
    """Converte o que o usuário colou num caminho que o Python consegue abrir.

    Aceita caminho comum, \\\\servidor\\pasta (Windows) e endereços smb:// ou file:// copiados do
    gerenciador de arquivos. Um endereço smb:// vira \\\\servidor\\compartilhamento\\... no Windows
    e o ponto de montagem do GVFS no Linux (/run/user/<uid>/gvfs/smb-share:server=...,share=...).
    """
    texto = texto.strip().strip('"')
    if texto.lower().startswith("file:"):
        return Path(unquote(urlparse(texto).path))
    if not texto.lower().startswith("smb:"):
        return Path(texto)
    # "smb://servidor/share/a%20b" (ou "smb:/servidor/..." com uma barra só)
    partes = [unquote(p) for p in texto[4:].lstrip("/").split("/") if p]
    if len(partes) < 2:
        return Path(texto)
    servidor, compartilhamento, resto = partes[0], partes[1], partes[2:]
    if sys.platform.startswith("win"):
        return Path(f"\\\\{servidor}\\{compartilhamento}", *resto)
    base = PASTA_GVFS_LINUX or Path("/run/user/1000/gvfs")
    return base.joinpath(f"smb-share:server={servidor.lower()},share={compartilhamento.lower()}", *resto)


def validar_pasta_rede(pasta: Path) -> str | None:
    """Confere se a pasta existe e aceita gravação. Retorna a mensagem de erro, ou None se estiver ok."""
    if not pasta.is_dir():
        return f"A pasta não foi encontrada ou não está conectada:\n{pasta}"
    teste = pasta / ARQUIVO_TESTE_ESCRITA
    try:
        teste.write_text("ok", encoding="utf-8")
        teste.unlink()
    except OSError as erro:
        return f"Sem permissão para gravar na pasta:\n{pasta}\n({erro})"
    return None


def obter_pasta_rede() -> Path | None:
    """Retorna a pasta de rede configurada nesta máquina, ou None se não houver."""
    valor = os.environ.get(VARIAVEL_AMBIENTE_PASTA_REDE, "").strip()
    if not valor and ARQUIVO_CONFIG.exists():
        try:
            valor = str(json.loads(ARQUIVO_CONFIG.read_text(encoding="utf-8")).get(CHAVE_CONFIG_PASTA_REDE, "")).strip()
        except (OSError, ValueError) as erro:
            log.warning("evento=ler_config resultado=falha erro=%s", type(erro).__name__)
    return normalizar_caminho_rede(valor) if valor else None


def salvar_pasta_rede(pasta: Path | str) -> None:
    """Grava no arquivo de configuração local o caminho da pasta de rede."""
    ARQUIVO_CONFIG.parent.mkdir(parents=True, exist_ok=True)
    config = {}
    if ARQUIVO_CONFIG.exists():
        try:
            config = json.loads(ARQUIVO_CONFIG.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            config = {}
    config[CHAVE_CONFIG_PASTA_REDE] = str(pasta)
    ARQUIVO_CONFIG.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding="utf-8")
    log.info("evento=configurar_pasta_rede resultado=ok")


def _subpasta_usuario(pasta_rede: Path, usuario: str) -> Path:
    usuario_seguro = "".join(c for c in usuario if c.isalnum() or c in "-_.") or "desconhecido"
    return pasta_rede / usuario_seguro


def gravar_registro(dados: dict, usuario: str, agora: datetime | None = None) -> Path:
    """Grava o registro na pasta local e retorna o caminho. Não toca na rede (ver sincronizar_com_rede)."""
    agora = agora or datetime.now()
    PASTA_LOCAL.mkdir(parents=True, exist_ok=True)
    registro = {k: v for k, v in dados.items() if k not in CAMPOS_PESSOAIS_LEGADOS}
    registro.setdefault("id_registro", uuid.uuid4().hex)
    registro.setdefault("data_hora", agora.strftime(FORMATO_DATA_HORA))
    registro.setdefault("usuario_maquina", usuario)
    usuario_seguro = "".join(c for c in usuario if c.isalnum() or c in "-_.") or "desconhecido"
    caminho = PASTA_LOCAL / f"{PREFIXO_ARQUIVO}{usuario_seguro}_{agora.strftime('%Y%m%d_%H%M%S')}_{registro['id_registro'][:6]}{EXTENSAO}"
    caminho.write_text(json.dumps(registro, ensure_ascii=False, indent=4), encoding="utf-8")
    log.info("evento=gravar_registro_local resultado=ok arquivo=%s", caminho.name)
    return caminho


def sincronizar_com_rede(usuario: str, pasta_rede: Path | None = None) -> int:
    """Copia para a pasta de rede os registros locais que ainda não estão lá.

    Roda após cada cálculo e na abertura do programa, para enviar o que ficou pendente
    enquanto a rede estava indisponível. Retorna a quantidade de arquivos copiados.
    """
    pasta_rede = pasta_rede or obter_pasta_rede()
    if pasta_rede is None or not PASTA_LOCAL.exists():
        return 0
    if not pasta_rede.exists():
        log.warning("evento=sincronizar_rede resultado=pasta_inacessivel")
        return 0
    destino = _subpasta_usuario(pasta_rede, usuario)
    enviados = _ler_controle_envio()
    copiados = 0
    try:
        destino.mkdir(parents=True, exist_ok=True)
        for origem in sorted(PASTA_LOCAL.glob(f"*{EXTENSAO}")):
            if origem.name in enviados:
                continue
            alvo = destino / origem.name
            if not alvo.exists():
                # Regrava sem os campos pessoais: registros de versões antigas tinham nomes de partes.
                try:
                    alvo.write_text(json.dumps(ler_registro(origem), ensure_ascii=False, indent=4), encoding="utf-8")
                except ValueError:
                    log.warning("evento=sincronizar_rede resultado=json_invalido arquivo=%s", origem.name)
                    continue
                copiados += 1
            _registrar_envio(origem.name)
    except OSError as erro:
        log.warning("evento=sincronizar_rede resultado=falha copiados=%d erro=%s", copiados, erro)
        return copiados
    log.info("evento=sincronizar_rede resultado=ok copiados=%d", copiados)
    return copiados


def _ler_controle_envio() -> set[str]:
    if not ARQUIVO_CONTROLE_ENVIO.exists():
        return set()
    return {linha.strip() for linha in ARQUIVO_CONTROLE_ENVIO.read_text(encoding="utf-8").splitlines() if linha.strip()}


def _registrar_envio(nome_arquivo: str) -> None:
    with ARQUIVO_CONTROLE_ENVIO.open("a", encoding="utf-8") as controle:
        controle.write(nome_arquivo + "\n")


def listar_arquivos_registro(pasta_rede: Path | None = None) -> list[Path]:
    """Lista os JSON da pasta local e da rede (todas as máquinas), sem repetir o mesmo arquivo."""
    pasta_rede = pasta_rede if pasta_rede is not None else obter_pasta_rede()
    vistos: dict[str, Path] = {}
    fontes: list[Iterable[Path]] = []
    if pasta_rede is not None and pasta_rede.exists():
        fontes.append(pasta_rede.rglob(f"*{EXTENSAO}"))
    if PASTA_LOCAL.exists():
        fontes.append(PASTA_LOCAL.glob(f"*{EXTENSAO}"))
    for fonte in fontes:
        try:
            for caminho in fonte:
                vistos.setdefault(caminho.name, caminho)
        except OSError as erro:
            log.warning("evento=listar_registros resultado=falha erro=%s", erro)
    return sorted(vistos.values(), key=lambda p: p.name)


def ler_registro(caminho: Path) -> dict:
    """Lê um registro e descarta campos pessoais de versões antigas."""
    dados = json.loads(caminho.read_text(encoding="utf-8"))
    return {k: v for k, v in dados.items() if k not in CAMPOS_PESSOAIS_LEGADOS}


def excluir_registros(filtro, pasta_rede: Path | None = None) -> int:
    """Apaga, na pasta local e na rede, os registros cujo conteúdo satisfaz filtro(dados)."""
    pasta_rede = pasta_rede if pasta_rede is not None else obter_pasta_rede()
    caminhos = list(PASTA_LOCAL.glob(f"*{EXTENSAO}")) if PASTA_LOCAL.exists() else []
    if pasta_rede is not None and pasta_rede.exists():
        caminhos += list(pasta_rede.rglob(f"*{EXTENSAO}"))
    apagados = 0
    for caminho in caminhos:
        try:
            if filtro(ler_registro(caminho)):
                caminho.unlink()
                apagados += 1
        except (OSError, ValueError) as erro:
            log.warning("evento=excluir_registro resultado=falha arquivo=%s erro=%s", caminho.name, type(erro).__name__)
    log.info("evento=excluir_registros resultado=ok apagados=%d", apagados)
    return apagados


def valor_monetario(dados: dict, campo: str) -> float:
    """Lê um campo numérico do registro. Ausente, vazio ou ilegível vale 0.0 (registros antigos)."""
    try:
        return float(dados.get(campo) or 0.0)
    except (TypeError, ValueError):
        return 0.0


def perda_sucumbencia(dados: dict) -> tuple[float, float]:
    """Devolve (perda exigível, perda com exigibilidade suspensa) de um registro."""
    return valor_monetario(dados, CAMPO_PERDA), valor_monetario(dados, CAMPO_PERDA_SUSPENSA)
