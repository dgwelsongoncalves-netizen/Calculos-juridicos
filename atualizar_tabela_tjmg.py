"""Publica a tabela mensal do TJMG: valida, grava, faz o commit e envia ao GitHub.

Uso (depois de baixar a planilha do portal do TJMG, a partir da segunda quinzena do mês):

    venv/bin/python atualizar_tabela_tjmg.py ~/Downloads/<planilha baixada>.xlsx

O que o script faz:
1. Lê a planilha baixada e a tabela publicada hoje (a do último commit, não a da pasta).
2. Valida com tabela_tjmg.update_problems: formato que o nash.py espera, meses em sequência,
   validade coerente e cada fator histórico = fator antigo × K (regra do TJMG, ver
   tabela_tjmg.py). Se algo não bater, para sem alterar nada.
3. Mostra o resumo e pede confirmação (pule com --sim).
4. Grava Tabelas_Oficiais/tabela_tjmg.xlsx, o hash em tabela_tjmg.xlsx.sha256 (que o Nash
   instalado confere antes de aceitar a tabela) e uma linha em historico_tjmg.csv.
5. Faz um commit só com esses três arquivos e envia ao GitHub (git push, nunca --force).
   O envio da tabela não gera instalador novo (paths-ignore na CI).

Opções:
    --sim          não pede confirmação (exceto se houver outros commits ainda não enviados)
    --sem-envio    faz o commit, mas não envia; rode "git push" depois

Código de saída: 0 publicado; 1 tabela recusada ou operação cancelada; 2 erro de execução.
"""

from __future__ import annotations

import argparse
import datetime as dt
import logging
import logging.handlers
import subprocess
import sys
import uuid
from pathlib import Path

import tabela_tjmg as tj

__version__ = "1.0.0"

PROJECT_DIR = Path(__file__).resolve().parent
TABLE_RELATIVE = Path("Tabelas_Oficiais") / "tabela_tjmg.xlsx"
TABLE_FILE = PROJECT_DIR / TABLE_RELATIVE
HASH_FILE = TABLE_FILE.with_name(TABLE_FILE.name + ".sha256")
HISTORY_FILE = TABLE_FILE.with_name("historico_tjmg.csv")
HISTORY_HEADER = "valida_para;publicado_em;sha256;meses_acrescentados;versao_script\n"

BRANCH = "main"
REMOTE = "origin"
LOG_FILE = PROJECT_DIR / "logs" / "atualizar_tabela_tjmg.log"
LOG_MAX_BYTES = 1_000_000
LOG_BACKUP_COUNT = 5
GIT_TIMEOUT_S = 120


class Abort(Exception):
    """Interrupção prevista (tabela recusada, repositório fora do esperado, cancelamento)."""


def setup_logging(run_id: str) -> logging.Logger:
    """Log em logs/ com rotação e run_id. Só meses, hashes e nomes de arquivo."""
    LOG_FILE.parent.mkdir(exist_ok=True)
    handler = logging.handlers.RotatingFileHandler(
        LOG_FILE, maxBytes=LOG_MAX_BYTES, backupCount=LOG_BACKUP_COUNT, encoding="utf-8")
    handler.setFormatter(logging.Formatter(
        f"%(asctime)s %(levelname)s %(module)s run_id={run_id} %(message)s"))
    logger = logging.getLogger("atualizar_tabela_tjmg")
    logger.setLevel(logging.INFO)
    logger.addHandler(handler)
    return logger


def git(*args: str, binary: bool = False) -> str | bytes:
    """Roda um comando git no projeto. Erro do git vira Abort com a mensagem dele."""
    result = subprocess.run(["git", *args], cwd=PROJECT_DIR, capture_output=True,
                            text=not binary, timeout=GIT_TIMEOUT_S, check=False)
    if result.returncode != 0:
        stderr = result.stderr.decode(errors="replace") if binary else result.stderr
        raise Abort(f"git {args[0]} falhou: {stderr.strip()}")
    return result.stdout if binary else result.stdout.strip()


def check_repository() -> list[str]:
    """Confere branch e sincronia com o GitHub. Devolve os commits locais ainda não enviados."""
    branch = git("rev-parse", "--abbrev-ref", "HEAD")
    if branch != BRANCH:
        raise Abort(f"Você está na branch '{branch}'. Troque para '{BRANCH}' (git switch {BRANCH}).")
    git("fetch", "--quiet", REMOTE, BRANCH)
    behind = int(git("rev-list", "--count", f"HEAD..{REMOTE}/{BRANCH}"))
    if behind:
        raise Abort(f"O GitHub tem {behind} commit(s) que esta máquina não tem. "
                    f"Rode 'git pull --ff-only' e tente de novo.")
    pending = git("log", "--format=%h %s", f"{REMOTE}/{BRANCH}..HEAD")
    return pending.splitlines() if pending else []


def published_table() -> tj.TjmgTable:
    """Tabela do último commit: é contra ela que a nova é conferida, não contra a pasta local."""
    content = git("show", f"HEAD:{TABLE_RELATIVE.as_posix()}", binary=True)
    return tj.read_table(content)


def confirm(question: str) -> bool:
    """Pergunta s/N no terminal."""
    return input(f"{question} [s/N] ").strip().lower() in {"s", "sim"}


def publish(content: bytes, new: tj.TjmgTable, added: list[tj.YearMonth]) -> str:
    """Grava tabela, hash e histórico e faz o commit só desses arquivos. Devolve o hash."""
    digest = tj.sha256_bytes(content)
    tj.write_atomically(TABLE_FILE, content)
    HASH_FILE.write_text(f"{digest}  {TABLE_FILE.name}\n", encoding="utf-8")
    if not HISTORY_FILE.exists():
        HISTORY_FILE.write_text(HISTORY_HEADER, encoding="utf-8")
    months_text = ",".join(tj.month_name(m) for m in added)
    with HISTORY_FILE.open("a", encoding="utf-8") as history:
        history.write(f"{tj.month_name(new.valid_for)};{dt.date.today().isoformat()};{digest};"
                      f"{months_text};{__version__}\n")

    paths = [str(p.relative_to(PROJECT_DIR)) for p in (TABLE_FILE, HASH_FILE, HISTORY_FILE)]
    git("add", "--", *paths)
    # "git commit -- <arquivos>" grava só estes arquivos, mesmo que haja outras mudanças
    # preparadas no repositório (ex.: cache_bcb.csv).
    git("commit", "--quiet", "-m",
        f"chore(tabelas): tabela TJMG válida para {tj.month_name(new.valid_for)}",
        "-m", f"Meses acrescentados: {months_text}. SHA-256: {digest}. "
              f"Validada por atualizar_tabela_tjmg.py v{__version__}.",
        "--", *paths)
    return digest


def run(downloaded: Path, assume_yes: bool, push: bool, logger: logging.Logger) -> None:
    """Fluxo completo. Levanta Abort quando precisa parar sem publicar."""
    if not downloaded.is_file():
        raise Abort(f"Arquivo não encontrado: {downloaded}")
    content = downloaded.read_bytes()
    logger.info("evento=entrada arquivo=%s sha256=%s", downloaded.name, tj.sha256_bytes(content))

    pending = check_repository()
    try:
        new = tj.read_table(content)
        old = published_table()
    except tj.TableError as error:
        raise Abort(f"Tabela recusada: {error}") from error
    problems, added = tj.update_problems(old, new)
    if problems:
        logger.warning("evento=validacao resultado=recusada problemas=%d", len(problems))
        raise Abort("Tabela recusada:\n  - " + "\n  - ".join(problems))
    logger.info("evento=validacao resultado=aceita valida_para=%s meses=%s k=%.7f",
                tj.month_name(new.valid_for), [tj.month_name(m) for m in added],
                new.factors[added[0]])

    print(f"Tabela atual:  válida para {tj.month_name(old.valid_for)} ({len(old.factors)} meses)")
    print(f"Tabela nova:   válida para {tj.month_name(new.valid_for)} ({len(new.factors)} meses)")
    print(f"Acrescentado:  {', '.join(tj.month_name(m) for m in added)}")
    print(f"Conferência:   {len(old.factors)} fatores históricos = fator antigo × "
          f"{new.factors[added[0]]:.7f}, dentro do arredondamento. OK.")
    if pending and push:
        print(f"\nAtenção: o envio levará também {len(pending)} commit(s) ainda não enviados:")
        print("\n".join(f"  {line}" for line in pending))
        if not confirm("Enviar esses commits junto com a tabela?"):
            raise Abort("Cancelado. Nada foi alterado.")
    elif not assume_yes and not confirm("\nPublicar a tabela?"):
        raise Abort("Cancelado. Nada foi alterado.")

    digest = publish(content, new, added)
    logger.info("evento=commit sha256=%s commit=%s", digest, git("rev-parse", "--short", "HEAD"))
    if not push:
        print("Commit feito. Para enviar ao GitHub: git push")
        return
    try:
        git("push", "--quiet", REMOTE, BRANCH)
    except Abort as error:
        logger.error("evento=push resultado=falha")
        raise Abort(f"{error}\nO commit foi feito localmente. Rode 'git push' depois.") from error
    logger.info("evento=push resultado=ok")
    print("Publicada. As máquinas com o Nash instalado baixam a tabela nova na próxima abertura "
          "de cálculo (o GitHub pode levar alguns minutos para servir o arquivo novo).")


def main() -> int:
    """Ponto de entrada: argumentos, log e códigos de saída."""
    parser = argparse.ArgumentParser(description=__doc__.split("\n", 1)[0])
    parser.add_argument("planilha", type=Path, help="planilha .xlsx baixada do portal do TJMG")
    parser.add_argument("--sim", action="store_true", help="não pede confirmação")
    parser.add_argument("--sem-envio", action="store_true", help="faz o commit sem enviar")
    args = parser.parse_args()

    run_id = uuid.uuid4().hex[:12]
    logger = setup_logging(run_id)
    logger.info("evento=inicio versao=%s sim=%s sem_envio=%s", __version__, args.sim, args.sem_envio)
    try:
        run(args.planilha.expanduser(), args.sim, not args.sem_envio, logger)
    except Abort as reason:
        logger.info("evento=fim resultado=interrompido")
        print(f"\n{reason}", file=sys.stderr)
        return 1
    except Exception:
        logger.exception("evento=erro resultado=abortado")
        raise
    logger.info("evento=fim resultado=publicado")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        sys.exit(1)
    except Exception as error:  # noqa: BLE001 - erro inesperado vira código 2, traceback no log
        print(f"Erro: {error}", file=sys.stderr)
        sys.exit(2)
