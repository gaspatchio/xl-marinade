"""A policy value is converted by its cell's number format, not by the value it held.

The value set is the cell's value, decided by the cell's number format, not by what the
cell held before. A cell formatted Text (``@``) keeps ``200`` as the text ``200``; any
other cell reads ``200`` as the number 200, even one that held the placeholder text
``-``. Deciding by the stored value instead gives wrong numbers with status ``ok``:
SUM and COUNT skip text, so a number kept as text drops out of the total.

Hand values are plain integer arithmetic.
"""

from __future__ import annotations

import csv
import json
import re
from collections.abc import Callable
from pathlib import Path

import pytest

pytest.importorskip("ironcalc")

from tests.calc.conftest import F  # noqa: E402
from xl_marinade.calc import CalcRequest, CalcResult, calc  # noqa: E402
from xl_marinade.calc.formats import text_formatted  # noqa: E402
from xl_marinade.calc.models import CellRef  # noqa: E402
from xl_marinade.calc.run import coerce_input  # noqa: E402
from xl_marinade.errors import CalcInputError  # noqa: E402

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


def test_a_number_set_over_placeholder_text_is_a_number(make_book: Book, tmp_path: Path) -> None:
    # Years 4 and 5 hold the placeholder "-" (General format). Setting 200 there gives
    # the number 200, as in Excel, so the total is (200*5)*2 = 2000 and COUNT is 5.
    # Kept as text, SUM and COUNT would skip them: 1200 and 3, with status ok.
    inputs = {"B1": RATE, "B3": 100, "B4": 100, "B5": 100, "B6": "-", "B7": "-"}
    book = make_book("dash", {"Inputs": inputs, "Proj": PROJ})
    res = _run(tmp_path, book, f"{HEADER}\nA,2,200,200,200,200,200\n", MAP, ["Proj!D1", "Proj!D2"])
    got = _results(res)
    assert 200 * 5 * RATE == 2000
    assert (float(got[("A", "Proj!D1")]["value"]), got[("A", "Proj!D1")]["status"]) == (2000, "ok")
    assert (float(got[("A", "Proj!D2")]["value"]), got[("A", "Proj!D2")]["status"]) == (5, "ok")


def test_a_number_set_into_an_empty_text_formatted_cell_is_text(
    make_book: Book, tmp_path: Path
) -> None:
    # Years 4 and 5 are empty but formatted Text: setting 200 there keeps the text "200",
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
    # holding text it is the number 7 (LEN 1).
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


def test_the_value_follows_the_format_not_the_stored_type(make_book: Book, tmp_path: Path) -> None:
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


def _text_date_book(make_book: Book, text: bool = True) -> Path:
    # Inputs!B1 is formatted Text (or General); DATEDIF and DAY read it as a date. 45000
    # is a serial.
    proj = {
        "D1": F('=DATEDIF(Inputs!B1,Inputs!B2,"d")', "#VALUE!"),
        "D2": F("=DAY(Inputs!B1)", "#VALUE!"),
    }
    sheets = {"Inputs": {"B1": "x", "B2": 45000}, "Proj": proj}
    formats = {"Inputs!B1": "@"} if text else None
    return make_book("textdate" if text else "gendate", sheets, number_formats=formats)


@pytest.mark.parametrize(
    "raw",
    [
        "1900-01-15",
        "1900-02-29",
        # Date shapes other than zero-padded ISO the engine also reads as a date in a
        # Text cell: DATEDIF gave 44984 (Excel 44985), and DAY of 2/29/1900 #VALUE!
        # (Excel 29), with status ok.
        "1900-1-15",
        "1/15/1900",
        "1900/01/15",
        "1/1/1900",
        "2/29/1900",
        "15-Jan-1900",
    ],
)
def test_an_early_date_into_a_text_cell_is_refused_as_in_a_general_cell(
    make_book: Book, tmp_path: Path, raw: str
) -> None:
    # Excel's DATEVALUE reads the text 1900-01-15 as serial 15 and 1900-02-29 as 60,
    # the leap-year region IronCalc counts a day off (or not at all): DATEDIF gave
    # 44984 where Excel gives 44985, and DAY gave #VALUE! where Excel gives 29, with
    # status ok. A Text cell refuses them by name, as a General cell does, with advice
    # that works in a Text cell (a serial there is text, read as a date too).
    imap = {"id_field": "id", "fields": {"t": "Inputs!B1"}}
    with pytest.raises(
        CalcInputError,
        match=rf"policy 'A' field 't' \(Inputs!B1\): '{re.escape(raw)}' is before 1900-03-01: "
        r"Excel's 1900 date system.*a date function reads this text as a date; enter a "
        r"date from 1 March 1900 on",
    ):
        _run(tmp_path, _text_date_book(make_book), f"id,t\nA,{raw}\n", imap, ["Proj!D1"])


@pytest.mark.parametrize("raw", ["1900-03-01", "3/1/1900"])
def test_a_text_date_the_engine_reads_as_march_1900_or_later_stays_text(
    make_book: Book, tmp_path: Path, raw: str
) -> None:
    # 1 March 1900 is serial 61: DATEDIF to 45000 is 45000 - 61 days, and DAY is 1.
    # The engine reads 3/1/1900 month first.
    imap = {"id_field": "id", "fields": {"t": "Inputs!B1"}}
    book = _text_date_book(make_book)
    got = _results(_run(tmp_path, book, f"id,t\nA,{raw}\n", imap, ["Proj!D1", "Proj!D2"]))
    d1, d2 = got[("A", "Proj!D1")], got[("A", "Proj!D2")]
    assert (float(d1["value"]), d1["status"]) == (45000 - 61, "ok")
    assert (float(d2["value"]), d2["status"]) == (1, "ok")


@pytest.mark.parametrize(
    ("raw", "refused"),
    [
        ("1/3/1900", True),  # month first: 3 January 1900
        ("3/1/1900", False),  # month first: 1 March 1900
        ("15/1/1900", True),  # day first, as 15 cannot be a month: 15 January 1900
        ("1900/3/1", False),  # year first, as the first part has four digits
        ("1900/2/28", True),
    ],
)
def test_a_text_date_is_read_in_the_engines_order(raw: str, refused: bool) -> None:
    # The refusal catches what the engine misreads, so it reads a date as the engine
    # does: year first for a four-digit first part, else month first, else day first.
    if refused:
        with pytest.raises(CalcInputError, match=r"before 1900-03-01"):
            coerce_input(raw, True)
    else:
        assert coerce_input(raw, True) == raw


@pytest.mark.parametrize("text", [False, True], ids=["general", "text"])
@pytest.mark.parametrize(
    "raw",
    [
        # Three numbers with a four-digit year: the engine reads a serial (B1+0 gives
        # 1, 0, -359, -328347) where Excel gives #VALUE!.
        "12/31/1899",
        "1899/12/31",
        "1899-1-5",
        "1/5/1001",
        # A dashed day-month-year with a month name: DATEVALUE reads 31-Dec-1899 as 1.
        "31-Dec-1899",
    ],
)
def test_a_date_before_1900_the_engine_reads_is_refused_in_any_cell(
    make_book: Book, tmp_path: Path, raw: str, text: bool
) -> None:
    # The engine reads 12/31/1899 as a date (DATEDIF to 45000 gave 44999 and DAY 31,
    # with status ok) where Excel has no dates before 1900 (DATEVALUE gives #VALUE!).
    # As the padded ISO 1899-12-31 is, these are refused by name, in a General cell
    # with the General advice and in a Text cell with the Text advice.
    advice = (
        r"a date function reads this text as a date; enter a date from 1 March 1900 on"
        if text
        else r"give the serial number instead"
    )
    imap = {"id_field": "id", "fields": {"t": "Inputs!B1"}}
    with pytest.raises(
        CalcInputError,
        match=rf"policy 'A' field 't' \(Inputs!B1\): '{re.escape(raw)}' is before "
        rf"1900-03-01: Excel's 1900 date system.*{advice}",
    ):
        book = _text_date_book(make_book, text)
        _run(tmp_path, book, f"id,t\nA,{raw}\n", imap, ["Proj!D1"])


# A date shape before 1900 the engine does not read as a date (#VALUE!, as in Excel)
# is left as it was: text in a Text cell, and in a General cell text, or refused as a
# date not written YYYY-MM-DD when that recogniser takes it ("locale").
@pytest.mark.parametrize(
    ("raw", "general"),
    [
        # A month and a year: the engine gives #VALUE!.
        ("1001-05", "1001-05"),
        ("1850/3", "1850/3"),
        ("1899-12", "1899-12"),
        ("1899/12", "1899/12"),
        ("12/1899", "12/1899"),
        ("12-1899", "12-1899"),
        # A month name other than a dashed 31-Dec-1899: #VALUE!.
        ("Dec 1899", "locale"),
        ("Dec-1899", "locale"),
        ("1899 Dec", "locale"),
        ("5-Jan-1899", "locale"),
        ("31 Dec 1899", "locale"),
        # Three numbers that are no date: #VALUE!.
        ("2/30/1899", "2/30/1899"),
        ("1899-13-1", "1899-13-1"),
    ],
)
def test_a_date_before_1900_the_engine_does_not_read_is_unchanged(raw: str, general: str) -> None:
    assert coerce_input(raw, True) == raw
    if general == "locale":
        with pytest.raises(CalcInputError, match=r"a date not written YYYY-MM-DD"):
            coerce_input(raw, False)
    else:
        assert coerce_input(raw, False) == general


@pytest.mark.parametrize(
    ("raw", "text", "want"),
    [
        ("1899", False, 1899.0),
        ("1899", True, "1899"),
        ("FY1899", False, "FY1899"),
        ("FY1899", True, "FY1899"),
        ("1234.5", False, 1234.5),  # a plain number is never a date shape
        ("1234.5", True, "1234.5"),
        ("1899.12", True, "1899.12"),
        ("1900.2", True, "1900.2"),
        ("1234-5678", False, "1234-5678"),  # an id, not a date
        ("1234-5678", True, "1234-5678"),
    ],
)
def test_a_year_or_code_that_is_not_a_date_before_1900_is_unchanged(
    raw: str, text: bool, want: object
) -> None:
    got = coerce_input(raw, text)
    assert got == want and type(got) is type(want)
