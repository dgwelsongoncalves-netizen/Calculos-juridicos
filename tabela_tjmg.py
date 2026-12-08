"""Leitura e validação da tabela de fatores de atualização monetária do TJMG.

Fonte: tabela mensal da Contadoria Judicial do TJMG ("Fatores de Atualização Monetária
Baseados em: ICGJ (TJMG)"), publicada a partir da segunda quinzena de cada mês.

Como a tabela muda de um mês para o outro (conferido nas versões de jul. a nov./2026 do
histórico do Git): o TJMG acrescenta o(s) mês(es) novo(s) e multiplica TODOS os fatores
antigos por um mesmo número K, que é o fator do primeiro mês acrescentado; depois arredonda
para 7 casas decimais. Então, para cada mês que já existia:

    fator_novo ≈ fator_antigo × K   (diferença máxima observada: 5×10⁻⁸, o arredondamento)

Essa regra permite conferir, fator por fator, que nenhum valor histórico foi alterado. Uma
tabela corrompida, digitada errado ou adulterada é recusada.

Este módulo é usado por atualizar_tabela_tjmg.py (quem publica) e por nash.py (quem baixa).
Usa openpyxl e não pandas, para não atrasar a abertura do programa.
"""

from __future__ import annotations

import hashlib
import io
import os
import re
import tempfile
import unicodedata
from dataclasses import dataclass
from pathlib import Path

import openpyxl

SHEET_NAME = "Plan1"
# O nash.py lê a tabela com pd.read_excel(skiprows=8): o cabeçalho tem de estar na linha 9.
HEADER_ROW = 9
HEADER = ("ANO", "MÊS", "ÍNDICE")
HEADER_SCAN_ROWS = 8  # o texto "Tabela Válida para: ..." fica nas linhas acima do cabeçalho

# Tolerância de arredondamento (7 casas decimais; meia unidade = 5×10⁻⁸). Cada tabela mensal
# é arredondada a partir da anterior, então, com n meses acrescentados de uma vez:
# - erro absoluto acumulado dos arredondamentos do fator: (n + 1) × 5×10⁻⁸;
# - erro do K, que também chega arredondado n vezes e multiplica o fator antigo: fator × n × 5×10⁻⁸.
# Com 1 mês e fator 9,0, tolera 5,5×10⁻⁷, ou seja, 6 centavos em R$ 1 milhão. Conferido contra
# as versões de jul. a nov./2026 do histórico, inclusive pulando até 4 meses.
HALF_UNIT = 5e-8


def rounding_tolerance(old_factor: float, months_added: int) -> float:
    """Maior diferença aceitável entre o fator novo e fator_antigo × K (ver comentário acima)."""
    return (months_added + 1) * HALF_UNIT + abs(old_factor) * months_added * HALF_UNIT


MIN_MONTHS = 12
MAX_PROBLEMS_LISTED = 5

MONTHS = {
    "JANEIRO": 1, "FEVEREIRO": 2, "MARCO": 3, "ABRIL": 4, "MAIO": 5, "JUNHO": 6,
    "JULHO": 7, "AGOSTO": 8, "SETEMBRO": 9, "OUTUBRO": 10, "NOVEMBRO": 11, "DEZEMBRO": 12,
}
VALID_FOR_PATTERN = re.compile(r"V[AÁ]LIDA\s+PARA:\s*([A-ZÇÃÁÉÍÓÚÂÊÔ]+)\s+DE\s+(\d{4})",
                               re.IGNORECASE)

YearMonth = tuple[int, int]


class TableError(ValueError):
    """A planilha não tem o formato esperado da tabela do TJMG."""


@dataclass(frozen=True)
class TjmgTable:
    """Tabela lida: mês de validade e fatores por (ano, mês), na ordem da planilha."""

    valid_for: YearMonth
    factors: dict[YearMonth, float]

    @property
    def months(self) -> list[YearMonth]:
        return list(self.factors)


def month_name(year_month: YearMonth) -> str:
    """(2026, 11) -> 'novembro/2026'."""
    names = {number: name for name, number in MONTHS.items()}
    return f"{names[year_month[1]].lower().replace('marco', 'março')}/{year_month[0]}"


def next_month(year_month: YearMonth) -> YearMonth:
    """Mês seguinte: (2026, 12) -> (2027, 1)."""
    year, month = year_month
    return (year + 1, 1) if month == 12 else (year, month + 1)


def _month_number(text: str) -> int:
    plain = unicodedata.normalize("NFKD", text.strip()).encode("ascii", "ignore").decode().upper()
    if plain not in MONTHS:
        raise TableError(f"Mês desconhecido: '{text}'.")
    return MONTHS[plain]


def sha256_bytes(content: bytes) -> str:
    """SHA-256 hexadecimal de um conteúdo."""
    return hashlib.sha256(content).hexdigest()


def read_table(source: Path | bytes) -> TjmgTable:
    """Lê a planilha do TJMG (caminho ou bytes baixados). Levanta TableError se o formato mudar."""
    handle = io.BytesIO(source) if isinstance(source, bytes) else source
    try:
        workbook = openpyxl.load_workbook(handle, read_only=True, data_only=True)
    except Exception as error:  # zip corrompido, HTML de erro no lugar da planilha etc.
        raise TableError(f"Não é uma planilha .xlsx legível: {error}") from error
    try:
        if SHEET_NAME not in workbook.sheetnames:
            raise TableError(f"Aba '{SHEET_NAME}' não encontrada.")
        rows = list(workbook[SHEET_NAME].iter_rows(values_only=True))
    finally:
        workbook.close()

    if len(rows) < HEADER_ROW or tuple(str(c).strip() for c in rows[HEADER_ROW - 1][:3]) != HEADER:
        raise TableError(f"Cabeçalho {HEADER} não está na linha {HEADER_ROW}; o nash.py "
                         "não conseguiria ler a tabela.")
    valid_for = _read_valid_for(rows[:HEADER_SCAN_ROWS])

    factors: dict[YearMonth, float] = {}
    for line_number, row in enumerate(rows[HEADER_ROW:], start=HEADER_ROW + 1):
        year, month, factor = (list(row) + [None, None, None])[:3]
        if year is None and month is None and factor is None:
            continue
        try:
            key = (int(str(year).strip()), _month_number(str(month)))
        except (TypeError, ValueError) as error:
            raise TableError(f"Linha {line_number}: ano/mês inválido ({year}, {month}).") from error
        if isinstance(factor, bool) or not isinstance(factor, (int, float)):
            raise TableError(f"Linha {line_number}: fator não numérico ({factor!r}).")
        if key in factors:
            raise TableError(f"Linha {line_number}: mês {month_name(key)} repetido.")
        factors[key] = float(factor)
    return TjmgTable(valid_for=valid_for, factors=factors)


def _read_valid_for(rows: list[tuple]) -> YearMonth:
    for row in rows:
        for cell in row:
            match = VALID_FOR_PATTERN.search(str(cell or ""))
            if match:
                return int(match.group(2)), _month_number(match.group(1))
    raise TableError("Texto 'Tabela Válida para: <MÊS> DE <ANO>' não encontrado.")


def structural_problems(table: TjmgTable) -> list[str]:
    """Confere a tabela sozinha: meses em sequência, fatores positivos, validade coerente."""
    problems: list[str] = []
    months = table.months
    if len(months) < MIN_MONTHS:
        return [f"Só {len(months)} meses; esperado pelo menos {MIN_MONTHS}."]
    for previous, current in zip(months, months[1:]):
        if current != next_month(previous):
            problems.append(f"Sequência quebrada: depois de {month_name(previous)} vem "
                            f"{month_name(current)}.")
    non_positive = [m for m, f in table.factors.items() if f <= 0]
    if non_positive:
        problems.append(f"Fatores zerados ou negativos em {month_name(non_positive[0])} "
                        f"e mais {len(non_positive) - 1}.")
    if table.valid_for != next_month(months[-1]):
        problems.append(f"Tabela diz valer para {month_name(table.valid_for)}, mas o último mês "
                        f"é {month_name(months[-1])} (esperado o mês anterior à validade).")
    return problems


def update_problems(old: TjmgTable, new: TjmgTable) -> tuple[list[str], list[YearMonth]]:
    """Confere a tabela nova contra a atual. Devolve (problemas, meses acrescentados).

    Regra (ver docstring do módulo): fator_novo ≈ fator_antigo × K, com K = fator do primeiro
    mês acrescentado, para todos os meses que já existiam.
    """
    problems = structural_problems(new)
    if problems:
        return problems, []
    if new.valid_for <= old.valid_for:
        return [f"A tabela nova vale para {month_name(new.valid_for)}, que não é posterior à "
                f"atual ({month_name(old.valid_for)})."], []
    if new.months[:len(old.months)] != old.months:
        return ["Os meses da tabela atual não aparecem, na mesma ordem, no início da nova."], []

    added = new.months[len(old.months):]
    multiplier = new.factors[added[0]]
    divergent = [
        month for month, old_factor in old.factors.items()
        if abs(new.factors[month] - old_factor * multiplier)
        > rounding_tolerance(old_factor, len(added))
    ]
    if divergent:
        listed = ", ".join(
            f"{month_name(m)} (atual {old.factors[m]:.7f} × {multiplier:.7f} = "
            f"{old.factors[m] * multiplier:.7f}; nova {new.factors[m]:.7f})"
            for m in divergent[:MAX_PROBLEMS_LISTED])
        problems.append(f"{len(divergent)} fator(es) histórico(s) não batem com a regra do TJMG: "
                        f"{listed}.")
    return problems, added


def write_atomically(path: Path, content: bytes) -> None:
    """Grava num temporário da mesma pasta e troca de uma vez: nunca fica arquivo pela metade."""
    path.parent.mkdir(parents=True, exist_ok=True)
    descriptor, temp_name = tempfile.mkstemp(dir=path.parent, prefix=f".{path.name}.")
    try:
        with os.fdopen(descriptor, "wb") as handle:
            handle.write(content)
        os.replace(temp_name, path)
    except BaseException:
        Path(temp_name).unlink(missing_ok=True)
        raise


def accept_download(content: bytes, published_sha256: str, local_path: Path) -> str | None:
    """Valida uma tabela baixada e, se estiver tudo certo, substitui a cópia local.

    Devolve None quando a tabela foi aceita, ou o motivo da recusa (a cópia local fica intacta).
    """
    if sha256_bytes(content) != published_sha256.strip().lower():
        return "hash do arquivo baixado difere do publicado (download incompleto ou alterado)"
    try:
        new = read_table(content)
    except TableError as error:
        return f"formato inválido: {error}"
    if local_path.exists():
        try:
            old = read_table(local_path)
        except TableError:
            old = None  # cópia local estragada: vale a validação estrutural da nova
        if old is not None:
            if new.valid_for <= old.valid_for:
                return "sem novidade: a tabela publicada não é mais nova que a local"
            problems, _ = update_problems(old, new)
            if problems:
                return "; ".join(problems)
    problems = structural_problems(new)
    if problems:
        return "; ".join(problems)
    write_atomically(local_path, content)
    return None


def local_valid_for(path: Path) -> YearMonth | None:
    """Mês de validade da cópia local, ou None se ela não existir ou estiver ilegível."""
    if not path.exists():
        return None
    try:
        return read_table(path).valid_for
    except TableError:
        return None
