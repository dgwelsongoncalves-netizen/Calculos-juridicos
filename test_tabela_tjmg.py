"""Testes da validação da tabela do TJMG (tabela_tjmg.py).

As tabelas sintéticas seguem a regra conferida nas versões reais de jul. a nov./2026:
fator_novo = round(fator_antigo × K, 7), com K = fator do mês acrescentado.
"""

import io
from pathlib import Path

import openpyxl
import pytest

import tabela_tjmg as tj

REAL_TABLE = Path(__file__).parent / "Tabelas_Oficiais" / "tabela_tjmg.xlsx"
MONTH_NAMES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto",
               "Setembro", "Outubro", "Novembro", "Dezembro"]


def _xlsx(factors, valid_for, header_row=tj.HEADER_ROW):
    """Monta uma planilha no layout do TJMG e devolve os bytes."""
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Plan1"
    sheet.cell(row=5, column=2, value=f"Tabela Válida para: {MONTH_NAMES[valid_for[1] - 1].upper()} "
                                      f"DE {valid_for[0]}")
    for column, title in enumerate(tj.HEADER, start=1):
        sheet.cell(row=header_row, column=column, value=title)
    for offset, ((year, month), factor) in enumerate(factors.items(), start=1):
        sheet.cell(row=header_row + offset, column=1, value=str(year))
        sheet.cell(row=header_row + offset, column=2, value=MONTH_NAMES[month - 1])
        sheet.cell(row=header_row + offset, column=3, value=factor)
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


def _base_factors():
    """24 meses (2024-01 a 2025-12) com fatores decrescentes, como na tabela real."""
    factors, month, value = {}, (2024, 1), 1.30
    for _ in range(24):
        factors[month] = round(value, 7)
        month, value = tj.next_month(month), value * 0.99
    return factors


def _next_table(factors, k_values):
    """Aplica a regra do TJMG: acrescenta um mês por K, arredondando a cada passo."""
    factors = dict(factors)
    for k in k_values:
        last = list(factors)[-1]
        factors = {m: round(f * k, 7) for m, f in factors.items()}
        factors[tj.next_month(last)] = k
    return factors


OLD = _base_factors()
OLD_TABLE = tj.TjmgTable(valid_for=(2026, 1), factors=OLD)


def test_read_table_roundtrip():
    table = tj.read_table(_xlsx(OLD, (2026, 1)))
    assert table.valid_for == (2026, 1)
    assert table.factors == OLD
    assert tj.structural_problems(table) == []


def test_header_must_stay_on_row_9_because_nash_uses_skiprows_8():
    with pytest.raises(tj.TableError, match="linha 9"):
        tj.read_table(_xlsx(OLD, (2026, 1), header_row=10))


def test_html_error_page_is_not_a_table():
    with pytest.raises(tj.TableError, match="legível"):
        tj.read_table(b"<html>404</html>")


def test_monthly_update_is_accepted():
    new = tj.TjmgTable((2026, 2), _next_table(OLD, [1.0031]))
    problems, added = tj.update_problems(OLD_TABLE, new)
    assert problems == [] and added == [(2026, 1)]


def test_skipping_months_is_accepted():
    new = tj.TjmgTable((2026, 5), _next_table(OLD, [1.0031, 0.9989, 1.0042, 1.0007]))
    problems, added = tj.update_problems(OLD_TABLE, new)
    assert problems == [] and len(added) == 4


def test_tampered_historical_factor_is_rejected():
    factors = _next_table(OLD, [1.0031])
    factors[(2024, 6)] = round(factors[(2024, 6)] * 1.00001, 7)  # +0,001% num mês antigo
    problems, _ = tj.update_problems(OLD_TABLE, tj.TjmgTable((2026, 2), factors))
    assert "junho/2024" in problems[0]


def test_same_or_older_table_is_rejected():
    problems, _ = tj.update_problems(OLD_TABLE, OLD_TABLE)
    assert "não é posterior" in problems[0]


def test_valid_for_must_follow_last_month():
    new = tj.TjmgTable((2026, 3), _next_table(OLD, [1.0031]))  # deveria ser fevereiro
    assert "valer para março/2026" in tj.structural_problems(new)[0]


def test_gap_in_months_is_rejected():
    factors = dict(OLD)
    del factors[(2024, 7)]
    assert "Sequência quebrada" in tj.structural_problems(tj.TjmgTable((2026, 1), factors))[0]


def test_accept_download_checks_hash_then_content(tmp_path):
    local = tmp_path / "tabela_tjmg.xlsx"
    local.write_bytes(_xlsx(OLD, (2026, 1)))
    good = _xlsx(_next_table(OLD, [1.0031]), (2026, 2))

    assert "hash" in tj.accept_download(good, "0" * 64, local)
    assert tj.read_table(local).valid_for == (2026, 1)  # cópia local intacta

    tampered_factors = _next_table(OLD, [1.0031])
    tampered_factors[(2024, 3)] *= 1.001
    tampered = _xlsx(tampered_factors, (2026, 2))
    assert "não batem" in tj.accept_download(tampered, tj.sha256_bytes(tampered), local)
    assert tj.read_table(local).valid_for == (2026, 1)

    assert tj.accept_download(good, tj.sha256_bytes(good), local) is None
    assert tj.read_table(local).valid_for == (2026, 2)
    assert tj.accept_download(good, tj.sha256_bytes(good), local).startswith("sem novidade")


def test_versioned_table_is_structurally_valid_and_matches_published_hash():
    """A tabela do repositório é a que as máquinas baixam: tem de estar íntegra e com hash certo."""
    table = tj.read_table(REAL_TABLE)
    assert tj.structural_problems(table) == []
    assert table.months[0] == (1964, 10)
    hash_file = REAL_TABLE.with_name(REAL_TABLE.name + ".sha256")
    assert hash_file.read_text(encoding="utf-8").split()[0] == tj.sha256_bytes(REAL_TABLE.read_bytes())


def test_nash_sync_only_replaces_local_copy_with_valid_download(tmp_path, monkeypatch):
    """Ponta do programa: nash.sincronizar_tabela_tjmg_github com o GitHub simulado."""
    import nash

    local = tmp_path / "tabela_tjmg.xlsx"
    local.write_bytes(_xlsx(OLD, (2026, 1)))
    monkeypatch.setattr(nash, "ARQUIVO_TJMG", local)
    monkeypatch.setattr(nash, "ARQUIVO_TJMG_ULTIMA_CONSULTA", tmp_path / ".consulta")
    published = {}
    monkeypatch.setattr(nash, "_baixar", lambda url: published[url.endswith(".sha256")])

    def publish(content, digest=None):
        published[False] = content
        published[True] = f"{digest or tj.sha256_bytes(content)}  tabela_tjmg.xlsx\n".encode()

    tampered_factors = _next_table(OLD, [1.0031])
    tampered_factors[(2024, 3)] *= 1.001
    publish(_xlsx(tampered_factors, (2026, 2)))
    assert nash.sincronizar_tabela_tjmg_github(forcar=True) is False
    assert tj.read_table(local).valid_for == (2026, 1)

    good = _xlsx(_next_table(OLD, [1.0031]), (2026, 2))
    publish(good, digest="f" * 64)
    assert nash.sincronizar_tabela_tjmg_github(forcar=True) is False

    publish(good)
    assert nash.sincronizar_tabela_tjmg_github(forcar=True) is True
    assert tj.read_table(local).valid_for == (2026, 2)


def test_nash_sync_skips_when_local_table_is_current(tmp_path, monkeypatch):
    import datetime as dt
    import nash

    today = dt.date.today()
    local = tmp_path / "tabela_tjmg.xlsx"
    local.write_bytes(_xlsx(OLD, (today.year, today.month)))
    monkeypatch.setattr(nash, "ARQUIVO_TJMG", local)
    monkeypatch.setattr(nash, "ARQUIVO_TJMG_ULTIMA_CONSULTA", tmp_path / ".consulta")
    assert nash._tjmg_precisa_consultar(forcar=False) is False

    local.write_bytes(_xlsx(OLD, (2020, 1)))  # desatualizada: consulta, mas no máximo a cada 6 h
    assert nash._tjmg_precisa_consultar(forcar=False) is True
    (tmp_path / ".consulta").touch()
    assert nash._tjmg_precisa_consultar(forcar=False) is False
