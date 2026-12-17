"""Extraction must not build one SQL statement per binding.

A workbook with more bindings than SQLite's per-statement variable limit
(32,766 by default, 999 on older builds) used to fail while writing the
bindings with "too many SQL variables". The test lowers the limit to 999 so a
small workbook crosses it.
"""

import sqlite3
from pathlib import Path

import openpyxl
import pytest

from xl_marinade.core.api import extract


def test_extract_more_bindings_than_sql_variable_limit(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    real_connect = sqlite3.connect

    def limited_connect(*args: object, **kwargs: object) -> sqlite3.Connection:
        conn = real_connect(*args, **kwargs)  # type: ignore[arg-type]
        conn.setlimit(sqlite3.SQLITE_LIMIT_VARIABLE_NUMBER, 999)
        return conn

    monkeypatch.setattr(sqlite3, "connect", limited_connect)

    n = 1200
    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    for i in range(n):
        row, col = 1 + 3 * (i // 40), 1 + 3 * (i % 40)
        ws.cell(row, col, i + 0.5)
        ws.cell(row + 1, col, f"=ROUND({ws.cell(row, col).coordinate}*{i + 2},{i % 7})")
    book = tmp_path / "many_bindings.xlsx"
    wb.save(book)

    db = extract(book, tmp_path / "ir.db")

    with real_connect(db) as conn:
        bindings = conn.execute("SELECT COUNT(*) FROM bindings").fetchone()[0]
    assert bindings > 999
