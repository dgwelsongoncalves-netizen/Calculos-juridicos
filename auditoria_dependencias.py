"""Auditoria das bibliotecas de terceiros usadas pelo Nash System (cadeia de suprimentos).

O que este script verifica, nesta ordem:

1. Fixação de versões: cada linha do requirements.txt deve usar "==" e a versão instalada no
   ambiente deve ser igual à fixada. Versões soltas ("pyasn1>=0.6.1") deixam o pip instalar
   qualquer versão nova, inclusive uma comprometida.
2. Integridade local: recalcula o SHA-256 de cada arquivo instalado e compara com o hash que o
   próprio pacote gravou no arquivo RECORD na instalação (PEP 376 / PEP 627). Uma diferença
   indica arquivo alterado depois da instalação.
3. Uso real: cruza os imports do código do projeto com os pacotes instalados. Aponta import sem
   pacote instalado (funcionalidade quebrada) e pacote declarado que ninguém importa
   (superfície de ataque sem benefício).
4. Vulnerabilidades conhecidas: roda o pip-audit, que consulta a base PyPA/OSV.
5. Versões desatualizadas: pergunta ao PyPI a versão mais recente de cada pacote e exige uma
   justificativa em docs/dependencias.toml para cada pacote que não estiver na mais recente.

As etapas 4 e 5 enviam ao PyPI e à base OSV somente nomes e versões de pacotes públicos.
Nenhum dado de processo, cliente ou configuração sai da máquina. Use --offline para pular.

Uso:
    venv/bin/python auditoria_dependencias.py            # auditoria completa
    venv/bin/python auditoria_dependencias.py --offline  # só verificações locais (1 a 3)

Código de saída: 0 sem pendências; 1 com achado CRÍTICO ou PENDÊNCIA; 2 erro de execução.
"""

from __future__ import annotations

import argparse
import ast
import base64
import datetime as dt
import hashlib
import importlib.metadata as metadata
import json
import logging
import logging.handlers
import platform
import re
import subprocess
import sys
import tomllib
import uuid
from dataclasses import asdict, dataclass
from pathlib import Path

__version__ = "1.0.0"

PROJECT_DIR = Path(__file__).resolve().parent
REQUIREMENTS_FILE = PROJECT_DIR / "requirements.txt"
JUSTIFICATIONS_FILE = PROJECT_DIR / "docs" / "dependencias.toml"
LOG_FILE = PROJECT_DIR / "logs" / "auditoria_dependencias.log"
REPORT_DIR = PROJECT_DIR / "Relatorios_Auditoria"

LOG_MAX_BYTES = 1_000_000
LOG_BACKUP_COUNT = 5
SUBPROCESS_TIMEOUT_S = 300
HASH_CHUNK_BYTES = 1 << 16

# Pastas que não são código do projeto (ambiente virtual, caches, artefatos de build).
EXCLUDED_DIRS = {"venv", ".venv", "__pycache__", ".git", "build", "dist", ".pytest_cache"}

# Níveis de severidade. CRITICO e PENDENCIA fazem o script terminar com código 1.
CRITICAL = "CRITICO"
PENDING = "PENDENCIA"
WARNING = "AVISO"
FAILING_SEVERITIES = {CRITICAL, PENDING}
SEVERITY_ORDER = {CRITICAL: 0, PENDING: 1, WARNING: 2}

# Categorias aceitas para justificar uma versão mantida (ver docs/dependencias.toml).
JUSTIFICATION_CATEGORIES = {
    "incompatibilidade",          # a versão nova quebra o sistema ou o build
    "bug",                        # a versão nova tem defeito conhecido que nos afeta
    "bloqueado-por-dependencia",  # outro pacote exige a versão antiga
    "aguardando-teste",           # atualização prevista, falta validar com os testes
}

PIN_PATTERN = re.compile(r"^([A-Za-z0-9][A-Za-z0-9._-]*)==([^\s;#]+)")


@dataclass(frozen=True)
class Finding:
    """Um achado da auditoria: qual verificação, gravidade, pacote e explicação."""

    check: str
    severity: str
    package: str
    message: str


# --------------------------------------------------------------------------- utilidades


def normalize_name(name: str) -> str:
    """Normaliza o nome de um pacote conforme a PEP 503 ("Foo_Bar" -> "foo-bar")."""
    return re.sub(r"[-_.]+", "-", name).lower()


def sha256_file(path: Path) -> str:
    """Devolve o SHA-256 hexadecimal de um arquivo, lido em blocos."""
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(HASH_CHUNK_BYTES), b""):
            digest.update(chunk)
    return digest.hexdigest()


def record_hash_matches(path: Path, record_hash: str) -> bool:
    """Compara um arquivo com o hash do RECORD ("sha256=<base64url sem padding>")."""
    algorithm, _, expected = record_hash.partition("=")
    digest = hashlib.new(algorithm)
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(HASH_CHUNK_BYTES), b""):
            digest.update(chunk)
    actual = base64.urlsafe_b64encode(digest.digest()).rstrip(b"=").decode("ascii")
    return actual == expected


def git_revision() -> str:
    """Commit atual do repositório, para rastrear qual versão do código gerou o relatório."""
    try:
        result = subprocess.run(
            ["git", "rev-parse", "--short", "HEAD"],
            cwd=PROJECT_DIR, capture_output=True, text=True, timeout=10, check=True,
        )
        return result.stdout.strip()
    except (OSError, subprocess.SubprocessError):
        return "indisponivel"


# --------------------------------------------------------------------------- 1. fixação


def marker_applies(marker: str) -> bool:
    """Diz se um marcador de ambiente (ex.: sys_platform == "win32") vale nesta máquina.

    Usa a biblioteca packaging (já instalada como dependência do pip-audit). Sem ela, considera
    que o marcador vale, o que no pior caso gera um achado a mais, nunca um a menos.
    """
    try:
        from packaging.markers import Marker
    except ImportError:
        return True
    return Marker(marker).evaluate()


def parse_requirements(text: str) -> tuple[dict[str, str], list[str]]:
    """Separa as linhas do requirements em fixadas (nome -> versão) e não fixadas.

    Linhas com marcador de outra plataforma (ex.: só Windows) são ignoradas nesta máquina.
    """
    pinned: dict[str, str] = {}
    unpinned: list[str] = []
    for raw_line in text.splitlines():
        line = raw_line.split("#", 1)[0].strip()
        if not line or line.startswith("-"):
            continue
        line, _, marker = line.partition(";")
        line = line.strip()
        if marker.strip() and not marker_applies(marker.strip()):
            continue
        match = PIN_PATTERN.match(line)
        if match:
            pinned[normalize_name(match.group(1))] = match.group(2)
        else:
            unpinned.append(line)
    return pinned, unpinned


def check_pins(
    pinned: dict[str, str], unpinned: list[str], installed: dict[str, str], requirements_text: str
) -> list[Finding]:
    """Confere se tudo está fixado com "==" e se o ambiente corresponde ao requirements."""
    findings: list[Finding] = []
    for line in unpinned:
        name = normalize_name(re.split(r"[<>=!~;\[\s]", line, maxsplit=1)[0])
        findings.append(Finding("fixacao", PENDING, name,
                                f"Versão não fixada no requirements ('{line}'). Use '=='."))
    for name, version in sorted(pinned.items()):
        if name not in installed:
            findings.append(Finding("fixacao", PENDING, name,
                                    f"Fixado em {version} mas não está instalado no ambiente."))
        elif installed[name] != version:
            findings.append(Finding("fixacao", PENDING, name,
                                    f"Fixado em {version} mas o ambiente tem {installed[name]}."))
    declared = set(pinned) | {f.package for f in findings if f.check == "fixacao"}
    for name in sorted(set(installed) - declared - {"pip"}):
        findings.append(Finding("fixacao", WARNING, name,
                                f"Instalado ({installed[name]}) mas ausente do requirements."))
    if "--hash=" not in requirements_text:
        findings.append(Finding("fixacao", WARNING, "requirements.txt",
                                "Sem hashes (--hash=sha256:...). O pip não confere a integridade "
                                "do que baixa; veja 'Limitações' no README."))
    return findings


# --------------------------------------------------------------------------- 2. integridade


def check_record(dist: metadata.Distribution) -> tuple[int, list[Finding]]:
    """Recalcula os hashes de um pacote instalado e compara com o RECORD dele."""
    name = normalize_name(dist.metadata["Name"])
    findings: list[Finding] = []
    verified = 0
    for file in dist.files or []:
        if file.hash is None:  # RECORD não traz hash do próprio RECORD nem dos .pyc
            continue
        path = Path(dist.locate_file(file))
        if not path.exists():
            findings.append(Finding("integridade", CRITICAL, name, f"Arquivo ausente: {file}"))
            continue
        if not record_hash_matches(path, f"{file.hash.mode}={file.hash.value}"):
            findings.append(Finding("integridade", CRITICAL, name,
                                    f"Arquivo alterado após a instalação: {file}"))
        verified += 1
    return verified, findings


# --------------------------------------------------------------------------- 3. uso real


def collect_imports(project_dir: Path) -> dict[str, set[str]]:
    """Lê os .py do projeto (sem executá-los) e devolve módulo importado -> arquivos."""
    imports: dict[str, set[str]] = {}
    for path in sorted(project_dir.rglob("*.py")):
        if EXCLUDED_DIRS.intersection(path.relative_to(project_dir).parts):
            continue
        try:
            tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
        except (SyntaxError, UnicodeDecodeError):
            continue
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                names = [alias.name for alias in node.names]
            elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
                # "from google import genai" importa o módulo google.genai, não "google".
                # resolve_module usa o prefixo mais longo, então "bcb.sgs" continua achando bcb.
                names = [f"{node.module}.{alias.name}" for alias in node.names]
            else:
                continue
            for name in names:
                imports.setdefault(name, set()).add(path.name)
    return imports


def build_module_index(dists: list[metadata.Distribution]) -> dict[str, str]:
    """Mapeia nome de módulo importável -> pacote que o fornece, a partir dos arquivos instalados.

    Usa os arquivos e não só o primeiro nome do módulo porque pacotes como "google" são
    namespaces compartilhados: "google.genai" e "google.api_core" vêm de pacotes diferentes.
    """
    index: dict[str, str] = {}
    for dist in dists:
        name = normalize_name(dist.metadata["Name"])
        for file in dist.files or []:
            parts = file.parts
            if not parts or parts[0] == ".." or ".dist-info" in parts[0]:
                continue
            if file.suffix not in {".py", ".so", ".pyd"}:
                continue
            stem = parts[-1].split(".", 1)[0]
            module_parts = list(parts[:-1]) if stem == "__init__" else [*parts[:-1], stem]
            if module_parts:
                index[".".join(module_parts)] = name
    return index


def resolve_module(module: str, index: dict[str, str]) -> str | None:
    """Encontra o pacote de um import pelo prefixo mais longo ("a.b.c" -> "a.b" -> "a")."""
    parts = module.split(".")
    for size in range(len(parts), 0, -1):
        candidate = ".".join(parts[:size])
        if candidate in index:
            return index[candidate]
    return None


def _requirement_name_and_extras(requirement: str) -> tuple[str, set[str]]:
    """Extrai nome e extras de uma linha como 'CacheControl[filecache] >= 0.13.0'."""
    head = requirement.split(";", 1)[0]
    name = normalize_name(re.split(r"[\s<>=!~\[(]", head, maxsplit=1)[0])
    extras_match = re.search(r"\[([^\]]+)\]", head)
    extras = {e.strip().lower() for e in extras_match.group(1).split(",")} if extras_match else set()
    return name, extras


def reverse_dependencies(dists: list[metadata.Distribution]) -> dict[str, set[str]]:
    """Para cada pacote, quais outros pacotes instalados dependem dele.

    Considera extras pedidos por outro pacote: pip-audit pede CacheControl[filecache], e o extra
    "filecache" é que traz o filelock. Extras que ninguém pediu (ex.: "test") são ignorados.
    """
    requested_extras: dict[str, set[str]] = {}
    for dist in dists:
        for requirement in dist.requires or []:
            if "extra ==" not in requirement:
                name, extras = _requirement_name_and_extras(requirement)
                requested_extras.setdefault(name, set()).update(extras)

    required_by: dict[str, set[str]] = {}
    for dist in dists:
        parent = normalize_name(dist.metadata["Name"])
        for requirement in dist.requires or []:
            extra_match = re.search(r"""extra\s*==\s*["']([^"']+)["']""", requirement)
            if extra_match and extra_match.group(1).lower() not in requested_extras.get(parent, set()):
                continue
            child, _ = _requirement_name_and_extras(requirement)
            required_by.setdefault(child, set()).add(parent)
    return required_by


def check_usage(
    imports: dict[str, set[str]],
    index: dict[str, str],
    pinned: dict[str, str],
    required_by: dict[str, set[str]],
    tools: set[str],
    local_modules: set[str],
) -> list[Finding]:
    """Aponta imports sem pacote instalado e pacotes declarados que ninguém usa."""
    findings: list[Finding] = []
    used: set[str] = set()
    for module, files in sorted(imports.items()):
        top = module.split(".", 1)[0]
        if top in sys.stdlib_module_names or top in local_modules:
            continue
        package = resolve_module(module, index)
        if package is None:
            findings.append(Finding("uso", PENDING, module,
                                    f"Importado em {', '.join(sorted(files))}, mas nenhum pacote "
                                    "instalado fornece este módulo."))
        else:
            used.add(package)
    for name in sorted(pinned):
        if name in used or name in tools or required_by.get(name):
            continue
        findings.append(Finding("uso", WARNING, name,
                                "Declarado no requirements, mas nenhum arquivo do projeto o importa "
                                "e nenhum outro pacote depende dele. Candidato a remoção."))
    return findings


# --------------------------------------------------------------------------- 4. vulnerabilidades


def run_pip_audit() -> list[Finding]:
    """Executa o pip-audit no ambiente atual e converte o JSON dele em achados."""
    command = [sys.executable, "-m", "pip_audit", "--local", "--format", "json",
               "--progress-spinner", "off"]
    try:
        result = subprocess.run(command, capture_output=True, text=True,
                                timeout=SUBPROCESS_TIMEOUT_S, check=False)
        report = json.loads(result.stdout)
    except (OSError, subprocess.SubprocessError, json.JSONDecodeError) as error:
        return [Finding("vulnerabilidades", CRITICAL, "pip-audit",
                        f"Não foi possível executar o pip-audit: {error}")]
    findings: list[Finding] = []
    for dep in report.get("dependencies", []):
        vulns = dep.get("vulns", [])
        if not vulns:
            continue
        # Uma linha por pacote: a versão mínima que corrige todas é o que importa para agir.
        ids = sorted(alias for v in vulns for alias in v.get("aliases", []) or [v["id"]])
        fixes = {fix for v in vulns for fix in v.get("fix_versions") or []}
        fix_text = ", ".join(sorted(fixes)) if fixes else "sem correção publicada"
        findings.append(Finding("vulnerabilidades", CRITICAL, normalize_name(dep["name"]),
                                f"{dep['version']}: {len(vulns)} vulnerabilidade(s) conhecida(s). "
                                f"Corrigidas em: {fix_text}. IDs: {', '.join(ids)}"))
    return findings


# --------------------------------------------------------------------------- 5. desatualizados


def fetch_outdated() -> dict[str, str]:
    """Pergunta ao PyPI (via pip) quais pacotes têm versão mais nova. Devolve nome -> versão."""
    result = subprocess.run(
        [sys.executable, "-m", "pip", "list", "--outdated", "--format", "json",
         "--disable-pip-version-check"],
        capture_output=True, text=True, timeout=SUBPROCESS_TIMEOUT_S, check=True,
    )
    return {normalize_name(item["name"]): item["latest_version"]
            for item in json.loads(result.stdout)}


def load_policy(path: Path) -> tuple[set[str], dict[str, dict]]:
    """Lê docs/dependencias.toml: ferramentas de desenvolvimento e justificativas."""
    if not path.exists():
        return set(), {}
    data = tomllib.loads(path.read_text(encoding="utf-8"))
    tools = {normalize_name(name) for name in data.get("ferramentas", {}).get("pacotes", [])}
    justifications = {normalize_name(name): entry
                      for name, entry in data.get("justificativas", {}).items()}
    return tools, justifications


def check_justifications(
    outdated: dict[str, str],
    installed: dict[str, str],
    justifications: dict[str, dict],
    today: dt.date,
) -> list[Finding]:
    """Exige justificativa válida e no prazo para cada pacote fora da versão mais recente."""
    findings: list[Finding] = []
    for name, latest in sorted(outdated.items()):
        current = installed.get(name, "?")
        entry = justifications.get(name)
        if entry is None:
            findings.append(Finding("versoes", PENDING, name,
                                    f"{current} -> {latest} disponível, sem justificativa. "
                                    "Atualize ou justifique em docs/dependencias.toml."))
            continue
        problems = _justification_problems(entry, current, today)
        if problems:
            findings.append(Finding("versoes", PENDING, name,
                                    f"{current} -> {latest}: justificativa inválida "
                                    f"({'; '.join(problems)})."))
    for name in sorted(set(justifications) - set(outdated)):
        findings.append(Finding("versoes", WARNING, name,
                                "Justificativa sobrando: o pacote já está na versão mais recente "
                                "ou não está instalado. Remova a entrada."))
    return findings


def _justification_problems(entry: dict, current: str, today: dt.date) -> list[str]:
    """Lista o que falta ou está vencido numa entrada de justificativa."""
    problems: list[str] = []
    if not str(entry.get("motivo", "")).strip():
        problems.append("campo 'motivo' vazio")
    if entry.get("categoria") not in JUSTIFICATION_CATEGORIES:
        problems.append(f"categoria deve ser uma de {sorted(JUSTIFICATION_CATEGORIES)}")
    if entry.get("versao") != current:
        problems.append(f"escrita para a versão {entry.get('versao')}, instalada é {current}")
    review = entry.get("revisar_em")
    if not isinstance(review, dt.date):
        problems.append("campo 'revisar_em' ausente (formato AAAA-MM-DD, sem aspas)")
    elif review < today:
        problems.append(f"prazo de revisão vencido em {review.isoformat()}")
    return problems


# --------------------------------------------------------------------------- relatório


class RunIdFilter(logging.Filter):
    """Acrescenta o run_id da execução a todas as linhas de log."""

    def __init__(self, run_id: str) -> None:
        super().__init__()
        self.run_id = run_id

    def filter(self, record: logging.LogRecord) -> bool:
        record.run_id = self.run_id
        return True


def setup_logging(run_id: str) -> logging.Logger:
    """Log estruturado em logs/, com rotação. Só nomes e versões de pacotes, nunca dados."""
    LOG_FILE.parent.mkdir(exist_ok=True)
    handler = logging.handlers.RotatingFileHandler(
        LOG_FILE, maxBytes=LOG_MAX_BYTES, backupCount=LOG_BACKUP_COUNT, encoding="utf-8")
    handler.setFormatter(logging.Formatter(
        "%(asctime)s %(levelname)s %(module)s run_id=%(run_id)s %(message)s"))
    handler.addFilter(RunIdFilter(run_id))
    logger = logging.getLogger("auditoria_dependencias")
    logger.setLevel(logging.INFO)
    logger.addHandler(handler)
    return logger


def print_report(findings: list[Finding], verified_files: int, offline: bool) -> None:
    """Mostra os achados no terminal, agrupados por gravidade."""
    print(f"\nAuditoria de dependências v{__version__}"
          f"{' (offline: etapas 4 e 5 puladas)' if offline else ''}")
    print(f"Arquivos de pacotes conferidos contra o RECORD: {verified_files}\n")
    if not findings:
        print("Nenhum achado.")
        return
    for finding in sorted(findings, key=lambda f: (SEVERITY_ORDER[f.severity], f.check, f.package)):
        print(f"[{finding.severity:<9}] {finding.check:<16} {finding.package:<28} {finding.message}")
    counts = {sev: sum(f.severity == sev for f in findings) for sev in SEVERITY_ORDER}
    print(f"\nTotal: {counts[CRITICAL]} crítico(s), {counts[PENDING]} pendência(s), "
          f"{counts[WARNING]} aviso(s).")


def write_report(run_id: str, findings: list[Finding], verified_files: int, offline: bool) -> Path:
    """Grava o relatório JSON com versão do código, parâmetros e hashes das entradas."""
    REPORT_DIR.mkdir(exist_ok=True)
    now = dt.datetime.now().astimezone()
    report = {
        "ferramenta": "auditoria_dependencias.py",
        "versao_ferramenta": __version__,
        "commit": git_revision(),
        "run_id": run_id,
        "data": now.isoformat(timespec="seconds"),
        "python": platform.python_version(),
        "sistema": platform.platform(),
        "parametros": {"offline": offline},
        "entradas_sha256": {
            path.name: sha256_file(path)
            for path in (REQUIREMENTS_FILE, JUSTIFICATIONS_FILE) if path.exists()
        },
        "arquivos_conferidos": verified_files,
        "achados": [asdict(f) for f in findings],
    }
    path = REPORT_DIR / f"dependencias_{now:%Y%m%d_%H%M%S}_{run_id}.json"
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


# --------------------------------------------------------------------------- execução


def audit(offline: bool, logger: logging.Logger) -> tuple[list[Finding], int]:
    """Executa as cinco verificações e devolve os achados e o total de arquivos conferidos."""
    dists = list(metadata.distributions())
    installed = {normalize_name(d.metadata["Name"]): d.version for d in dists}
    requirements_text = REQUIREMENTS_FILE.read_text(encoding="utf-8")
    pinned, unpinned = parse_requirements(requirements_text)
    tools, justifications = load_policy(JUSTIFICATIONS_FILE)

    findings = check_pins(pinned, unpinned, installed, requirements_text)
    logger.info("evento=fixacao resultado=%d_achados", len(findings))

    verified_files = 0
    for dist in dists:
        verified, record_findings = check_record(dist)
        verified_files += verified
        findings.extend(record_findings)
    logger.info("evento=integridade arquivos=%d resultado=%d_achados", verified_files,
                sum(f.check == "integridade" for f in findings))

    local_modules = {p.stem for p in PROJECT_DIR.glob("*.py")}
    usage = check_usage(collect_imports(PROJECT_DIR), build_module_index(dists), pinned,
                        reverse_dependencies(dists), tools, local_modules)
    findings.extend(usage)
    logger.info("evento=uso resultado=%d_achados", len(usage))

    if not offline:
        vulns = run_pip_audit()
        findings.extend(vulns)
        logger.info("evento=vulnerabilidades resultado=%d_achados", len(vulns))
        outdated = fetch_outdated()
        versions = check_justifications(outdated, installed, justifications, dt.date.today())
        findings.extend(versions)
        logger.info("evento=versoes desatualizados=%d resultado=%d_achados",
                    len(outdated), len(versions))

    for finding in findings:
        logger.info("evento=achado verificacao=%s gravidade=%s pacote=%s",
                    finding.check, finding.severity, finding.package)
    return findings, verified_files


def main() -> int:
    """Ponto de entrada: interpreta argumentos, audita, mostra e grava o relatório."""
    parser = argparse.ArgumentParser(description=__doc__.split("\n", 1)[0])
    parser.add_argument("--offline", action="store_true",
                        help="não consulta PyPI nem a base de vulnerabilidades")
    args = parser.parse_args()

    run_id = uuid.uuid4().hex[:12]
    logger = setup_logging(run_id)
    logger.info("evento=inicio versao=%s commit=%s python=%s offline=%s",
                __version__, git_revision(), platform.python_version(), args.offline)
    try:
        findings, verified_files = audit(args.offline, logger)
    except Exception:
        logger.exception("evento=erro resultado=abortado")
        raise
    print_report(findings, verified_files, args.offline)
    report_path = write_report(run_id, findings, verified_files, args.offline)
    print(f"Relatório: {report_path.relative_to(PROJECT_DIR)}")

    failed = any(f.severity in FAILING_SEVERITIES for f in findings)
    logger.info("evento=fim resultado=%s relatorio=%s",
                "pendencias" if failed else "ok", report_path.name)
    return 1 if failed else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as error:  # noqa: BLE001 - erro inesperado vira código 2, com traceback no log
        print(f"Erro na auditoria: {error}", file=sys.stderr)
        sys.exit(2)
