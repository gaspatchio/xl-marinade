"""A policy value is set the way Excel reads typing into the cell: by its number format.

Excel decides what a typed entry is from the cell's number format, not from the value
the cell held before. A cell formatted Text (``@``) keeps ``200`` as the text ``200``; any
other cell reads ``200`` as the number 200, even one that held the placeholder text
``-``. Deciding by the stored value instead gives wrong numbers with status ``ok``:
SUM and COUNT skip text, so a number kept as text drops out of the total.

Hand values are plain integer arithmetic.
"""

from __future__ import annotations

import csv
import json
from collections.abc import Callable
from pathlib import Path

import pytest

pytest.importorskip("ironcalc")

from tests.calc.conftest import F  # noqa: E402
from xl_marinade.calc import CalcRequest, CalcResult, calc  # noqa: E402
from xl_marinade.calc.formats import text_formatted  # noqa: E402
from xl_marinade.calc.models import CellRef  # noqa: E402

Book = Callable[..., Path]

RATE = 2
HEADER = "id,rate,prem[1],prem[2],prem[3],prem[4],prem[5]"
MAP = {
    "id_field": "id",
    "fields": {"rate": "Inputs!B1", "prem": {"range": "Inputs!B3:B7", "period_start": 1}},
}
PROJ = {
    "D1": F("=SUM(Inputs!B3:B7)*Inputs!B1", 600),
    "D2": F("=COUNT(Inputs!B3:B7)", 3),
}


def _run(
    tmp: Path, book: Path, policies: str, imap: dict[str, object], outputs: list[str]
) -> CalcResult:
    (tmp / "p.csv").write_text(policies, encoding="utf-8")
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


def _results(res: CalcResult) -> dict[tuple[str, str], dict[str, str]]:
    with res.results_csv.open(encoding="utf-8", newline="") as fh:
        return {(r["policy_id"], r["output"]): r for r in csv.DictReader(fh)}


def test_a_number_typed_over_placeholder_text_is_a_number(make_book: Book, tmp_path: Path) -> None:
    # Years 4 and 5 hold the placeholder "-" (General format). Typing 200 there gives the
    # number 200 in Excel, so the total is (200*5)*2 = 2000 and COUNT is 5. Kept as text,
    # SUM and COUNT would skip them: 1200 and 3, with status ok.
    inputs = {"B1": RATE, "B3": 100, "B4": 100, "B5": 100, "B6": "-", "B7": "-"}
    book = make_book("dash", {"Inputs": inputs, "Proj": PROJ})
    res = _run(tmp_path, book, f"{HEADER}\nA,2,200,200,200,200,200\n", MAP, ["Proj!D1", "Proj!D2"])
    got = _results(res)
    assert 200 * 5 * RATE == 2000
    assert (float(got[("A", "Proj!D1")]["value"]), got[("A", "Proj!D1")]["status"]) == (2000, "ok")
    assert (float(got[("A", "Proj!D2")]["value"]), got[("A", "Proj!D2")]["status"]) == (5, "ok")


def test_a_number_typed_into_an_empty_text_formatted_cell_is_text(
    make_book: Book, tmp_path: Path
) -> None:
    # Years 4 and 5 are empty but formatted Text: typing 200 there keeps the text "200",
    # which SUM skips, so the total is (200*3)*2 = 1200, not 2000.
    inputs = {"B1": RATE, "B3": 100, "B4": 100, "B5": 100}
    book = make_book(
        "textfmt",
        {"Inputs": inputs, "Proj": {"D1": PROJ["D1"]}},
        number_formats={"Inputs!B6": "@", "Inputs!B7": "@"},
    )
    res = _run(tmp_path, book, f"{HEADER}\nA,2,200,200,200,200,200\n", MAP, ["Proj!D1"])
    row = _results(res)[("A", "Proj!D1")]
    assert 200 * 3 * RATE == 1200
    assert (float(row["value"]), row["status"]) == (1200, "ok")


def test_a_text_formatted_cell_keeps_the_value_as_written(make_book: Book, tmp_path: Path) -> None:
    # A code "007" into a cell formatted Text stays "007" (LEN 3); into a General cell
    # holding text it is the number 7 (LEN 1), as Excel reads typing.
    sheets = {
        "Inputs": {"B1": "abc", "B2": "abc"},
        "Calc": {"B1": F("=LEN(Inputs!B1)", 3), "B2": F("=LEN(Inputs!B2)", 3)},
    }
    book = make_book("code", sheets, number_formats={"Inputs!B1": "@"})
    imap = {"id_field": "id", "fields": {"t": "Inputs!B1", "g": "Inputs!B2"}}
    res = _run(tmp_path, book, "id,t,g\nA,007,007\nB,'12,x\n", imap, ["Calc!B1", "Calc!B2"])
    got = _results(res)
    assert float(got[("A", "Calc!B1")]["value"]) == len("007")
    assert float(got[("A", "Calc!B2")]["value"]) == len("7")
    # The entry prefix is dropped on a Text cell: '12 is the text 12.
    assert float(got[("B", "Calc!B1")]["value"]) == len("12")


def test_typing_follows_excel_not_the_stored_type(make_book: Book, tmp_path: Path) -> None:
    # A boolean cell takes 5 as the number 5 (5*3 = 15); a number cell takes "abc" as
    # text (ISTEXT is TRUE, so 1).
    sheets = {
        "Inputs": {"B1": True, "B2": 1},
        "Calc": {"B1": F("=Inputs!B1*3", 3), "B2": F("=ISTEXT(Inputs!B2)*1", 0)},
    }
    book = make_book("types", sheets)
    imap = {"id_field": "id", "fields": {"flag": "Inputs!B1", "n": "Inputs!B2"}}
    res = _run(tmp_path, book, "id,flag,n\nA,5,abc\n", imap, ["Calc!B1", "Calc!B2"])
    got = _results(res)
    assert float(got[("A", "Calc!B1")]["value"]) == 5 * 3
    assert float(got[("A", "Calc!B2")]["value"]) == 1


def test_a_column_formatted_text_formats_its_unlisted_cells(
    make_book: Book, tmp_path: Path
) -> None:
    book = make_book(
        "colfmt",
        {"Inputs": {"A1": 1, "C1": 1}, "Calc": {}},
        column_formats={("Inputs", "B"): "@"},
        number_formats={"Inputs!C2": "@", "Inputs!C3": "General"},
    )
    cells = [CellRef("Inputs", 5, 2), CellRef("Inputs", 1, 1), CellRef("Inputs", 2, 3)]
    cells.append(CellRef("Inputs", 3, 3))
    assert text_formatted(book, cells) == {CellRef("Inputs", 5, 2), CellRef("Inputs", 2, 3)}
