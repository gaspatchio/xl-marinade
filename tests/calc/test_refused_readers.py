"""A cell that reads a refused cell is put on that cell, not reported as its own root.

The trust run skips a refused cell (a What-If data table, ``TODAY`` without ``--as-of``,
``RAND``). Calc removes a data table's formula before loading, so the engine reads its
cells as blank, and ``TODAY``/``RAND`` give another value than Excel stored: a reader's
wrong value comes from the refused cell. The reader names that cell, its outcomes stay
out of branch and lookup evidence, and ``share`` leaves it out (#98).

Hand values: a one-variable data table over ``Inp!F2:F4`` stores 2e6, 3e6, 4e6 in Excel;
the engine reads the cells as blank (0).
"""

from __future__ import annotations

import csv
import json
import re
from collections.abc import Callable
from pathlib import Path

import pytest

pytest.importorskip("ironcalc")

from tests.calc.conftest import F, patch_book  # noqa: E402
from xl_marinade.calc import CalcRequest, CalcResult, calc  # noqa: E402

Book = Callable[..., Path]


def _data_table(xml: str) -> str:
    """``Inp!F2:F4`` as a one-variable data table on input ``B1``, as Excel saves it."""
    xml = re.sub(
        r'<c r="F2"[^>]*>.*?</c>',
        '<c r="F2"><f t="dataTable" ref="F2:F4" dt2D="0" dtr="0" r1="B1"/><v>2000000</v></c>',
        xml,
        flags=re.S,
    )
    xml = re.sub(r'<c r="F3"[^>]*>.*?</c>', '<c r="F3"><v>3000000</v></c>', xml, flags=re.S)
    return re.sub(r'<c r="F4"[^>]*>.*?</c>', '<c r="F4"><v>4000000</v></c>', xml, flags=re.S)


def _array_and_shared(xml: str) -> str:
    """``Out!A6`` as a one-cell legacy array formula; ``Out!B1:B3`` copied down (shared)."""
    xml = re.sub(r'(<c r="A6"[^>]*>)<f>', r'\1<f t="array" ref="A6">', xml, count=1)
    xml = re.sub(r'(<c r="B1"[^>]*>)<f>', r'\1<f t="shared" ref="B1:B3" si="0">', xml, count=1)
    for a1 in ("B2", "B3"):
        xml = re.sub(rf'(<c r="{a1}"[^>]*>)<f>[^<]*</f>', r'\1<f t="shared" si="0"/>', xml, count=1)
    return xml


def _book(make_book: Book, tmp_path: Path) -> Path:
    base = make_book(
        "dt_readers",
        {
            "Inp": {
                "B1": 1,
                "C1": F("=B1*1000000", 1000000),
                "E2": 2,
                "E3": 3,
                "E4": 4,
                "F1": F("=C1", 1000000),
                "F2": 0,
                "F3": 0,
                "F4": 0,
            },
            "Out": {
                "A1": F("=SUM(Inp!F2:F4)", 9000000),
                "A2": F("=Inp!F3*2", 6000000),
                "A3": F("=INDEX(Inp!F2:F4,2)", 3000000),
                "A4": F("=A2+Inp!C1", 7000000),
                "A5": F("=Inp!C1*3", 3000000),
                "A6": F("=SUM(Inp!F2:F4*Inp!B1)", 9000000),
                # A wrong value of its own: Excel's 3, stored as 999.
                "A7": F("=Inp!B1*3", 999),
                "B1": F("=Inp!F2*2", 4000000),
                "B2": F("=Inp!F3*2", 6000000),
                "B3": F("=Inp!F4*2", 8000000),
            },
        },
    )
    return patch_book(
        base,
        tmp_path / "dt_readers_xml.xlsx",
        edit={
            "xl/worksheets/sheet1.xml": _data_table,
            "xl/worksheets/sheet2.xml": _array_and_shared,
        },
    )


def _run(
    tmp: Path, book: Path, outputs: list[str], policies: str = "id,x\nP1,1\nP2,2\n"
) -> CalcResult:
    (tmp / "p.csv").write_text(policies, encoding="utf-8")
    imap = {"id_field": "id", "fields": {"x": "Inp!B1"}}
    (tmp / "m.json").write_text(json.dumps(imap), encoding="utf-8")
    return calc(
        CalcRequest(
            workbook=book,
            policies=tmp / "p.csv",
            input_map=tmp / "m.json",
            out_dir=tmp / "out",
            outputs=outputs,
        )
    )


def _rows(res: CalcResult) -> dict[tuple[str, str], dict[str, str]]:
    with res.results_csv.open(encoding="utf-8", newline="") as fh:
        return {(r["policy_id"], r["output"]): r for r in csv.DictReader(fh)}


def _report(res: CalcResult) -> dict[str, object]:
    return json.loads(res.trust_report.read_text(encoding="utf-8"))


_READERS = ["Out!A1", "Out!A2", "Out!A3", "Out!A4", "Out!A6", "Out!B1", "Out!B2", "Out!B3"]


def test_data_table_readers_are_put_on_the_data_table(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book, tmp_path)
    outputs = [*_READERS, "Out!A5", "Out!A7"]
    res = _run(tmp_path, book, outputs)
    report = _report(res)
    roots = {
        r["cell"]: (r["kind"], r["detail"], r["inherited_by"]) for r in report["failure_roots"]
    }  # type: ignore[union-attr,index]
    # F2 is read by A1, A3, A6 and B1; F3 by A1, A2 (and A4 through it), A3, A6 and B2;
    # F4 by A1, A3, A6 and B3.
    assert roots == {
        "Inp!F3": ("refused_pattern", "data table", 6),
        "Inp!F2": ("refused_pattern", "data table", 4),
        "Inp!F4": ("refused_pattern", "data table", 4),
        "Out!A7": ("silently_wrong", "stored 999.0, engine 3.0", 0),
    }
    failures = {f["cell"]: f for f in report["failures"]}  # type: ignore[union-attr,index]
    # The readers still fail (their trust-run outcomes are never evidence), but each
    # names the refused cell it reads.
    for cell in _READERS:
        assert failures[cell]["kind"] == "refused_pattern", failures[cell]
        assert failures[cell]["detail"].startswith("reads refused Inp!F"), failures[cell]
    assert failures["Out!A2"]["detail"] == (
        "reads refused Inp!F3 (data table); stored 6000000.0, engine 0.0"
    )
    assert failures["Out!A7"]["kind"] == "silently_wrong"
    # 12 formula cells checked: Inp!C1, Inp!F1 and Out!A5 reproduce, the 8 readers read
    # a refused cell, and A7 is wrong. ``share`` leaves out the readers: 3 of 4.
    assert (report["checked"], report["reproduced"], report["reads_refused"]) == (12, 3, 8)
    assert report["share"] == 0.75

    rows = _rows(res)
    for pid in ("P1", "P2"):
        for cell in _READERS:
            row = rows[(pid, cell)]
            assert row["status"] == "refused", row
            assert "silently_wrong" not in row["reasons"], row
            assert "refused_pattern@Inp!F" in row["reasons"], row
        assert rows[(pid, "Out!A5")]["status"] == "ok"
        assert rows[(pid, "Out!A7")]["reasons"].startswith("silently_wrong@Out!A7:")


def test_today_and_rand_readers_are_put_on_the_refused_cell(
    make_book: Book, tmp_path: Path
) -> None:
    book = make_book(
        "volatile",
        {
            "S": {
                "B1": 1,
                "C1": F("=TODAY()", 45000),
                "C2": F("=C1+B1", 45001),
                "C3": F("=RAND()", 0.5),
                "C4": F("=C3*B1", 0.5),
                "C5": F("=C4+C2", 45001.5),
            }
        },
    )
    (tmp_path / "p.csv").write_text("id,x\nP1,1\n", encoding="utf-8")
    (tmp_path / "m.json").write_text(
        json.dumps({"id_field": "id", "fields": {"x": "S!B1"}}), encoding="utf-8"
    )
    res = calc(
        CalcRequest(
            workbook=book,
            policies=tmp_path / "p.csv",
            input_map=tmp_path / "m.json",
            out_dir=tmp_path / "out",
            outputs=["S!C2", "S!C4", "S!C5"],
        )
    )
    report = _report(res)
    roots = [
        (r["cell"], r["kind"], r["detail"], r["inherited_by"]) for r in report["failure_roots"]
    ]  # type: ignore[union-attr,index]
    # C5 reads both; it is put on the smaller refused cell, C1.
    assert roots == [
        ("S!C1", "refused_pattern", "TODAY", 2),
        ("S!C3", "refused_pattern", "RAND", 2),
    ]
    assert (report["checked"], report["reproduced"], report["reads_refused"]) == (3, 0, 3)
    assert report["share"] == 1.0
    rows = _rows(res)
    assert rows[("P1", "S!C2")]["reasons"] == "refused_pattern@S!C1:TODAY"
    assert rows[("P1", "S!C4")]["reasons"] == "refused_pattern@S!C3:RAND"
    assert rows[("P1", "S!C5")]["reasons"] == (
        "refused_pattern@S!C1:TODAY; refused_pattern@S!C3:RAND"
    )


def test_a_reader_with_as_of_reproduces_and_no_root_is_reported(
    make_book: Book, tmp_path: Path
) -> None:
    # Under --as-of TODAY is not refused: nothing is skipped, nothing is put on it.
    from datetime import date

    book = make_book("asof", {"S": {"B1": 1, "C1": F("=TODAY()", 46023), "C2": F("=C1+B1", 46024)}})
    (tmp_path / "p.csv").write_text("id,x\nP1,1\n", encoding="utf-8")
    (tmp_path / "m.json").write_text(
        json.dumps({"id_field": "id", "fields": {"x": "S!B1"}}), encoding="utf-8"
    )
    res = calc(
        CalcRequest(
            workbook=book,
            policies=tmp_path / "p.csv",
            input_map=tmp_path / "m.json",
            out_dir=tmp_path / "out",
            outputs=["S!C2"],
            as_of=date(2026, 1, 1),
        )
    )
    report = _report(res)
    assert report["failure_roots"] == [] and report["reads_refused"] == 0
    assert _rows(res)[("P1", "S!C2")]["status"] == "ok"
