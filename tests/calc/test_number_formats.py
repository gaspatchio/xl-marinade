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


_TEXT_ADVICE = r"a date function reads this text as a date; enter a date from 1 March 1900 on"
_GENERAL_ADVICE = r"give the serial number instead"


@pytest.mark.parametrize("text", [False, True], ids=["general", "text"])
@pytest.mark.parametrize(
    "raw",
    [
        # Each gave a wrong number with status ok when only regex-matched shapes were
        # refused: DATEVALUE(A1) reads it as a number below 61, or A1+0 as a whole
        # number below 61 (Dec-1-1899 is -29, Jan-1-1001 far below).
        "Dec-31-1899",
        "Dec/31/1899",
        "Dec-1-1899",
        "Jan-1-1001",
        "1899-Dec-31",
        "31/Dec/1899",
        "\xa01/15/1900",
        "1/15/1900\t",
        "1 / 15 / 1900",
        "1/15/1900 0:00",
        "1/15/1900 1:00 PM",
        "1899-12-31T00:00",
        "+1/15/1900",
        # And the shapes refused before: three numbers before 1900, a dashed
        # day-month-year, January and February 1900.
        "12/31/1899",
        "1899-1-5",
        "1/5/1001",
        "31-Dec-1899",
        "1/15/1900",
        "15-Jan-1900",
    ],
)
def test_text_the_engine_reads_before_march_1900_is_refused(raw: str, text: bool) -> None:
    # In a General cell a value refused by another rule (a date not written
    # YYYY-MM-DD, a time) stays refused by that rule; every other is refused as early.
    with pytest.raises(CalcInputError) as caught:
        coerce_input(raw, text)
    message = str(caught.value)
    if text:
        assert re.search(rf"is before 1900-03-01: .*{_TEXT_ADVICE}", message), message
    else:
        assert re.search(
            rf"is before 1900-03-01: .*{_GENERAL_ADVICE}|is a date not written YYYY-MM-DD|"
            r"is a time or date-time",
            message,
        ), message


@pytest.mark.parametrize(
    ("raw", "general"),
    [
        # The engine gives #VALUE! for both reads, as Excel does: kept as before, text
        # in a Text cell, and in a General cell text or refused by the locale rule.
        ("13/12/1899", "13/12/1899"),
        ("15/1/1899", "15/1/1899"),
        ("25/12/1850", "25/12/1850"),
        ("15.01.1899", "15.01.1899"),
        ("15.1.1900", "locale"),
        ("1/1900", "locale"),
        ("1900/2", "locale"),
        ("Jan 1900", "locale"),
        ("Dec 1899", "locale"),
        ("FY1899", "FY1899"),
        ("1001-05", "1001-05"),
        ("2/30/1899", "2/30/1899"),
        ("1234-5678", "1234-5678"),
    ],
)
def test_text_the_engine_does_not_read_as_a_number_is_unchanged(raw: str, general: str) -> None:
    assert coerce_input(raw, True) == raw
    if general == "locale":
        with pytest.raises(CalcInputError, match=r"a date not written YYYY-MM-DD"):
            coerce_input(raw, False)
    else:
        assert coerce_input(raw, False) == general


@pytest.mark.parametrize(
    ("raw", "text", "want"),
    [
        # Plain numbers are never refused as early, though =A1+0 reads 5 as 5.
        ("5", False, 5.0),
        ("5", True, "5"),
        ("1899", False, 1899.0),
        ("1899", True, "1899"),
        ("1234.5", False, 1234.5),
        ("1234.5", True, "1234.5"),
        # Read as 1 March 1900 (serial 61) or later.
        # Number-like, or read by =A1+0 as a fraction (12:00 is 0.5): no date, kept.
        ("5%", True, "5%"),
        ("$5", True, "$5"),
        ("12:00", True, "12:00"),
        ("\t5", True, "\t5"),
        ("\xa05\xa0", True, "\xa05\xa0"),
        ("3/1/1900", True, "3/1/1900"),
        ("1900-03-01", True, "1900-03-01"),
        ("1900-03-01", False, 61.0),
    ],
)
def test_plain_numbers_and_later_dates_are_unchanged(raw: str, text: bool, want: object) -> None:
    got = coerce_input(raw, text)
    assert got == want and type(got) is type(want)


_EARLY = r"is before 1900-03-01"


@pytest.mark.parametrize(
    ("raw", "text"),
    [
        # =A1+0 reads each as a whole number from 0 to 60 (DATEVALUE gives an error):
        # 1.5.1900 is 6, 1900.02.28 60, Jan.01.1900 2, 12.31.1899 1, 12/30/1899 and
        # Dec-30-1899 0. Left as text, they gave wrong numbers with status ok.
        ("1.5.1900", True),
        ("1900.02.28", True),
        ("Jan.01.1900", True),
        ("12.31.1899", True),
        ("12/30/1899", True),
        ("Dec-30-1899", True),
        ("12/30/1899", False),
        ("12-30-1899", False),
        ("12.30.1899", False),
        ("12.31.1899", False),
        ("1899.12.31", False),
        ("1899/12/30", False),
        ("1899.12.30", False),
    ],
)
def test_text_plus_zero_reads_as_a_whole_number_below_61_is_refused(raw: str, text: bool) -> None:
    # A read of 0 (12/30/1899) gets the serial-0 message a midnight time gets.
    with pytest.raises(CalcInputError, match=rf"{_EARLY}|reads as serial 0 \(midnight, or 0 "):
        coerce_input(raw, text)


@pytest.mark.parametrize(
    "raw",
    [
        "-1,000",
        "-1,000.50",
        "-1,234,567",
        "-$1,000.00",
        "-5$",
        "$-5",
        "-€5",
        "-.5%",
        "-5 %",
        "-1e3%",
        "-$5",
        "-5%",
        "5%",
        "$5",
        "(5)",
    ],
)
def test_number_like_text_is_never_refused_as_early(raw: str) -> None:
    # Number-like (a number once currency, %, thousands commas, white space and one
    # sign or parentheses go): =A1+0 reads a number, not a date, so a Text cell keeps
    # it, and a General cell refuses it by the locale rule as before.
    assert coerce_input(raw, True) == raw
    with pytest.raises(CalcInputError) as caught:
        coerce_input(raw, False)
    assert not re.search(_EARLY, str(caught.value))


@pytest.mark.parametrize(
    ("raw", "text"),
    [
        ("0:00", True),
        ("00:00", True),
        ("0:00:00", True),
        ("12:00 AM", True),
        ("12 AM", True),
        ("12 AM", False),
    ],
)
def test_a_midnight_time_is_refused_as_serial_0(raw: str, text: bool) -> None:
    # =A1+0 reads a midnight time as 0 (DATEVALUE gives an error): refused, with a
    # message about serial 0 rather than a date before 1900-03-01.
    with pytest.raises(
        CalcInputError,
        match=rf"^{re.escape(repr(raw))} reads as serial 0 \(midnight, or 0 January 1900\), "
        r"which the engine does not compute as Excel does; give a later time or a date "
        r"from 1 March 1900 on$",
    ):
        coerce_input(raw, text)


def test_a_general_cell_keeps_its_earlier_refusal_for_3_1_1900() -> None:
    # Not early, so the General cell refuses it as before: a date not written YYYY-MM-DD.
    with pytest.raises(CalcInputError, match=r"a date not written YYYY-MM-DD"):
        coerce_input("3/1/1900", False)


@pytest.mark.parametrize("text", [False, True], ids=["general", "text"])
def test_a_value_the_engine_reads_as_early_is_refused_before_datedif_runs(
    make_book: Book, tmp_path: Path, text: bool
) -> None:
    # +1/15/1900 stayed text in both cells, and DATEDIF to 45000 gave 44984 (Excel
    # 44985) with status ok. The engine reads it as 16, below 61: refused by name.
    raw = "+1/15/1900"
    advice = _TEXT_ADVICE if text else _GENERAL_ADVICE
    imap = {"id_field": "id", "fields": {"t": "Inputs!B1"}}
    with pytest.raises(
        CalcInputError,
        match=rf"policy 'A' field 't' \(Inputs!B1\): '{re.escape(raw)}' is before "
        rf"1900-03-01: Excel's 1900 date system.*{advice}",
    ):
        book = _text_date_book(make_book, text)
        _run(tmp_path, book, f"id,t\nA,{raw}\n", imap, ["Proj!D1"])
