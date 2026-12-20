"""Reads a policy can change that the graph's edges miss.

A cell calc proves the same for every policy needs no probes and may supply date
text (:class:`xl_marinade.calc.fixed.FixedCells`). Each case here reads an input in a
way the graph's edges miss: an empty input below a sheet's used rows read through a
range or a whole column, a name over a range or holding a ``LAMBDA``, a ``CELL``
argument, a spill that grows, the clock. Each gave a wrong number with status ``ok``
when the proof followed edges.

Numbers turned into text: Excel writes 7/12 with 15 digits ("0.583333333333333",
LEN 17), IronCalc with 16 (LEN 18).
"""

from __future__ import annotations

import re
from collections.abc import Callable
from pathlib import Path

import pytest

ironcalc = pytest.importorskip("ironcalc")

from datetime import date  # noqa: E402

from tests.calc.conftest import F, patch_book  # noqa: E402
from tests.calc.test_array_cells import _arrays  # noqa: E402
from tests.calc.test_run import _req, _results  # noqa: E402
from xl_marinade.calc import calc  # noqa: E402

Book = Callable[..., Path]


def _cse(book: Path, part: str, cells: list[str]) -> Path:
    def edit(xml: str) -> str:
        for a1 in cells:
            new = re.sub(rf'(<c r="{a1}"[^>]*>)<f>', rf'\1<f t="array" ref="{a1}">', xml, count=1)
            assert new != xml, a1
            xml = new
        return xml

    return patch_book(book, book.with_name(book.stem + "_cse.xlsx"), edit={part: edit})


def _run(
    tmp_path: Path, book: Path, output: str, policies: str, fields: dict[str, str]
) -> dict[str, str]:
    imap = {"id_field": "id", "fields": fields}
    got = _results(calc(_req(tmp_path, book, policies, outputs=[output], imap=imap)))
    return got[("1", output)]


def _not_wrong_ok(row: dict[str, str], right: float) -> None:
    assert row["status"] != "ok" or float(row["value"]) == right, row


@pytest.mark.parametrize(
    ("formula", "stored", "field", "right"),
    [
        # Stored: LEN(6/12) = 3 + 799 blanks of LEN 1. Excel with B700 = 7: 802 - 1 + 17.
        ("=SUM(LEN(Inputs!B1:B800/12))", 802, "Inputs!B700", 818),
        # 1,048,576 cells of C, two holding 6 (LEN 3) and one 7 (LEN 17), the rest LEN 1.
        ("=SUM(LEN(Inputs!C:C/12))-1048575", 5, "Inputs!C700", 19),
    ],
    ids=["range-below-used-rows", "whole-column"],
)
def test_an_array_formula_reading_an_input_past_the_used_rows(
    make_book: Book, tmp_path: Path, formula: str, stored: int, field: str, right: int
) -> None:
    book = make_book("below", {"Inputs": {"B1": 6, "C1": 6}, "Calc": {"A1": F(formula, stored)}})
    book = _cse(book, "xl/worksheets/sheet2.xml", ["A1"])
    _not_wrong_ok(_run(tmp_path, book, "Calc!A1", "id,x\n1,7\n", {"x": field}), right)


def test_date_text_built_over_an_input_past_the_used_rows(make_book: Book, tmp_path: Path) -> None:
    """The label joins Inputs!C1:C800, and the input y is the empty C700: for y = 5 the
    label is "5 December 2023", DAY 5, + x 9 = 14 (never the stored day 1 + 9)."""
    book = make_book(
        "label",
        {
            "Inputs": {"A1": "x", "B1": 4},
            "Labels": {"C4": F('=_xlfn.CONCAT(Inputs!C1:C800)&" December 2023"', " December 2023")},
            "Calc": {"H5": F("=DAY(Labels!$C$4)+Inputs!B1", 5)},
        },
    )
    row = _run(tmp_path, book, "Calc!H5", "id,x,y\n1,9,5\n", {"x": "Inputs!B1", "y": "Inputs!C700"})
    _not_wrong_ok(row, 14)


@pytest.mark.parametrize("label", ["=MyFn()", "=_xlfn.MyFn()", "=MyFn(0)"])
def test_date_text_built_by_a_lambda_name(make_book: Book, tmp_path: Path, label: str) -> None:
    """A name holding a LAMBDA reads Inputs!C1 with no edge in the graph. z = 5 makes
    the label "5 December 2023": DAY 5 + x 9 = 14."""
    body = 'Inputs!$C$1&" December 2023"'
    lam = f"_xlfn.LAMBDA(_xlpm.a,{body})" if label == "=MyFn(0)" else f"_xlfn.LAMBDA({body})"
    book = make_book(
        "lam",
        {
            "Inputs": {"A1": "x", "B1": 4, "C1": 1},
            "Labels": {"C4": F(label, "1 December 2023")},
            "Calc": {"H5": F("=DAY(Labels!$C$4)+Inputs!B1", 5), "Z1": F("=Inputs!C1", 1)},
        },
        names={"MyFn": lam},
    )
    row = _run(tmp_path, book, "Calc!H5", "id,x,z\n1,9,5\n", {"x": "Inputs!B1", "z": "Inputs!C1"})
    _not_wrong_ok(row, 14)


def test_an_array_formula_calling_a_lambda_name_over_an_input(
    make_book: Book, tmp_path: Path
) -> None:
    book = make_book(
        "lam2",
        {"Inputs": {"B1": 6}, "Calc": {"A1": F("=LEN(MyFn())", 3), "Z1": F("=Inputs!B1", 6)}},
        names={"MyFn": "_xlfn.LAMBDA(Inputs!$B$1/12)"},
    )
    book = _cse(book, "xl/worksheets/sheet2.xml", ["A1"])
    _not_wrong_ok(_run(tmp_path, book, "Calc!A1", "id,x\n1,7\n", {"x": "Inputs!B1"}), 17)


def test_date_text_read_from_where_a_spill_grows(make_book: Book, tmp_path: Path) -> None:
    """SEQUENCE(n) spills to B5 only when n >= 5. n = 5: the label is
    "5 December 2023", DAY 5 + n 5 = 10."""
    book = make_book(
        "sp",
        {
            "Inputs": {"B1": 3},
            "Labels": {"C4": F('=Calc!B5&" December 2023"', " December 2023")},
            "Calc": {
                "B1": F("=_xlfn.SEQUENCE(Inputs!B1)", 1),
                "B2": 0,
                "B3": 0,
                "H5": F("=DAY(Labels!$C$4)+Inputs!B1", 4),
            },
        },
    )
    book = _arrays(
        book,
        "xl/worksheets/sheet3.xml",
        [("B1", "B1:B3", "_xlfn.SEQUENCE(Inputs!B1)", {"B2": 2.0, "B3": 3.0}, True)],
    )
    row = _run(tmp_path, book, "Calc!H5", "id,n\n1,5\n", {"n": "Inputs!B1"})
    _not_wrong_ok(row, 10)
    assert row["status"] == "refused", row


def test_an_array_formula_reading_where_a_spill_grows(make_book: Book, tmp_path: Path) -> None:
    """n = 7: B5 = 5/12, B6 = 0.5, B7 = 7/12, so Excel's LEN sum is 17 + 3 + 17 = 37."""
    book = make_book(
        "sp2",
        {
            "Inputs": {"B1": 3},
            "Calc": {
                "B1": F("=_xlfn.SEQUENCE(Inputs!B1)/12", 1 / 12),
                "B2": 0,
                "B3": 0,
                "K1": F("=SUM(LEN(Calc!B5:B7))", 0),
            },
        },
    )
    book = _arrays(
        book,
        "xl/worksheets/sheet2.xml",
        [
            ("B1", "B1:B3", "_xlfn.SEQUENCE(Inputs!B1)/12", {"B2": 2 / 12, "B3": 3 / 12}, True),
            ("K1", "K1", "SUM(LEN(Calc!B5:B7))", {}, False),
        ],
    )
    row = _run(tmp_path, book, "Calc!K1", "id,n\n1,7\n", {"n": "Inputs!B1"})
    _not_wrong_ok(row, 37)
    assert row["status"] == "refused", row


@pytest.mark.parametrize(
    "label",
    ['=_xlfn.CONCAT(Start:Fin)&" December 2023"', '=SUM(Start:Fin)&" December 2023"'],
)
def test_date_text_built_over_a_range_between_two_names(
    make_book: Book, tmp_path: Path, label: str
) -> None:
    """Start:Fin is Inputs!B1:B3, which holds the input B2: x = 5 makes the label
    "5 December 2023", DAY 5 (the stored label gives 1)."""
    book = make_book(
        "names",
        {
            "Inputs": {"B2": 1, "Z9": F("=B2", 1)},
            "Labels": {"C4": F(label, "1 December 2023")},
            "Out": {"H5": F("=DAY(Labels!$C$4)", 1)},
        },
        names={"Start": "Inputs!$B$1", "Fin": "Inputs!$B$3"},
    )
    _not_wrong_ok(_run(tmp_path, book, "Out!H5", "id,x\n1,5\n", {"x": "Inputs!B2"}), 5)


@pytest.mark.parametrize(
    "formula",
    [
        "SUMPRODUCT(LEN(SUM(Start:Fin)/12))",
        "SUMPRODUCT(LEN(SUM(Start:Inputs!$B$3)/12))",
        'SUMPRODUCT(LEN(CELL("contents",Calc!X1)/12))',
        '_xlfn.LET(_xlpm.v,CELL("contents",Calc!X1),LEN(_xlpm.v/12))',
    ],
)
def test_an_unprobed_cell_reading_an_input_without_an_edge(
    make_book: Book, tmp_path: Path, formula: str
) -> None:
    """Calc!X1 and Inputs!B1:B3 follow the input B2 = 7: Excel's LEN(7/12) is 17."""
    book = make_book(
        "noedge",
        {
            "Inputs": {"B1": 0, "B2": 6, "B3": 0, "Z9": F("=B2", 6)},
            "Calc": {"X1": F("=Inputs!B2", 6)},
            "Out": {"A1": F("=" + formula, 3)},
        },
        names={"Start": "Inputs!$B$1", "Fin": "Inputs!$B$3"},
    )
    _not_wrong_ok(_run(tmp_path, book, "Out!A1", "id,x\n1,7\n", {"x": "Inputs!B2"}), 17)


def test_an_array_formula_reading_an_input_through_cell(make_book: Book, tmp_path: Path) -> None:
    book = make_book(
        "cell",
        {
            "Inputs": {"B1": 6},
            "Calc": {"X1": F("=Inputs!B1", 6), "A1": F('=LEN(CELL("contents",X1)/12)', 3)},
        },
    )
    book = _cse(book, "xl/worksheets/sheet2.xml", ["A1"])
    _not_wrong_ok(_run(tmp_path, book, "Calc!A1", "id,x\n1,7\n", {"x": "Inputs!B1"}), 17)


@pytest.mark.parametrize("cse", [True, False])
@pytest.mark.parametrize("wrap", ["{}", "SUMPRODUCT({})"])
def test_an_unprobed_cell_reading_the_clock(
    make_book: Book, tmp_path: Path, cse: bool, wrap: str
) -> None:
    """Saved on 2026-01-02, (TODAY()-DATE(2026,1,1))/12 is 1/12, which Excel writes with
    16 digits (LEN 18), as the engine does. At --as-of 2026-01-08 it is 7/12: Excel's
    LEN is 17, the engine's 18. The cell reads no input, but it is not the same for
    every run."""
    if not cse and wrap == "{}":
        pytest.skip("a plain LEN is probed per policy; the clock is not the point there")
    formula = "=" + wrap.format("LEN((TODAY()-DATE(2026,1,1))/12)")
    book = make_book(
        "clock", {"Inputs": {"B1": 6}, "Calc": {"Z1": F("=Inputs!B1", 6), "A1": F(formula, 18)}}
    )
    if cse:
        book = _cse(book, "xl/worksheets/sheet2.xml", ["A1"])
    imap = {"id_field": "id", "fields": {"x": "Inputs!B1"}}
    got = _results(
        calc(
            _req(
                tmp_path,
                book,
                "id,x\n1,7\n",
                outputs=["Calc!A1"],
                imap=imap,
                as_of=date(2026, 1, 8),
            )
        )
    )
    _not_wrong_ok(got[("1", "Calc!A1")], 17)


@pytest.mark.parametrize("name", ["XFE1", "YTD2024", "A0", "B2000000"])
def test_a_name_spelled_like_a_cell_off_the_grid(
    make_book: Book, tmp_path: Path, name: str
) -> None:
    """The name points at the input Inputs!B1: x = 7, Excel's LEN(7/12) is 17."""
    book = make_book(
        "offgrid",
        {"Inputs": {"B1": 6}, "Calc": {"A1": F(f"=LEN({name}/12)", 3), "Z1": F("=Inputs!B1", 6)}},
        names={name: "Inputs!$B$1"},
    )
    book = _cse(book, "xl/worksheets/sheet2.xml", ["A1"])
    _not_wrong_ok(_run(tmp_path, book, "Calc!A1", "id,x\n1,7\n", {"x": "Inputs!B1"}), 17)


def test_date_text_from_a_name_spelled_like_a_cell(make_book: Book, tmp_path: Path) -> None:
    """XFE1 is the input y: "5 December 2023" gives DAY 5, + x 9 = 14. C1 is formatted
    Text, so the policy value stays text (a General cell refuses that spelling)."""
    book = make_book(
        "offgrid2",
        {
            "Inputs": {"A1": "x", "B1": 4, "C1": "1 December 2023"},
            "Labels": {"C4": F("=XFE1", "1 December 2023")},
            "Calc": {"H5": F("=DAY(Labels!$C$4)+Inputs!B1", 5)},
        },
        names={"XFE1": "Inputs!$C$1"},
        number_formats={"Inputs!C1": "@"},
    )
    row = _run(
        tmp_path,
        book,
        "Calc!H5",
        "id,x,y\n1,9,5 December 2023\n",
        {"x": "Inputs!B1", "y": "Inputs!C1"},
    )
    _not_wrong_ok(row, 14)


@pytest.mark.parametrize(
    ("array", "stored", "out", "x", "right"),
    [
        # Excel's VALUE reads its own 15-digit text back as the literal's double: 0.
        ('=VALUE(""&7/12)', 0.583333333333333, "=(Calc!A1-0.583333333333333)*Inputs!B1", 1e15, 0),
        # Excel 17E-12, the engine 18E-12: within the trust run's tolerance. x = 1: 17.
        ("=LEN(7/12)/1000000000000", 17e-12, "=Calc!A1*1000000000000*Inputs!B1", 1, 17),
    ],
    ids=["cancellation", "scaled"],
)
def test_an_unprobed_cell_the_engine_matches_only_within_tolerance(
    make_book: Book,
    tmp_path: Path,
    array: str,
    stored: float,
    out: str,
    x: float,
    right: float,
) -> None:
    """The array formula reads only constants, but its value differs from Excel's by
    less than --tolerance; a formula downstream magnifies the difference."""
    book = make_book(
        "tol",
        {"Inputs": {"B1": 0}, "Calc": {"A1": F(array, stored)}, "Out": {"A1": F(out, 0)}},
    )
    book = _cse(book, "xl/worksheets/sheet2.xml", ["A1"])
    _not_wrong_ok(_run(tmp_path, book, "Out!A1", f"id,x\n1,{x!r}\n", {"x": "Inputs!B1"}), right)


@pytest.mark.parametrize("fn", ["SUMIFS", "_xlfn.MAXIFS", "_xlfn.AVERAGEIFS"])
def test_an_ifs_function_with_a_short_criteria_range(
    make_book: Book, tmp_path: Path, fn: str
) -> None:
    """Excel gives #VALUE! when the ranges differ in size, so IFERROR gives 0 for every
    policy; IronCalc reads on into the input Inputs!B3."""
    book = make_book(
        "ifs",
        {
            "Inputs": {"B1": 0, "B2": 0, "B3": 0},
            "Data": {"A1": 1, "A2": 2, "A3": 3},
            "Calc": {
                "A1": F(f'=IFERROR({fn}(Data!A1:A3,Inputs!B1:B2,">0"),0)', 0),
                "Z1": F("=Inputs!B3", 0),
            },
        },
    )
    book = _cse(book, "xl/worksheets/sheet3.xml", ["A1"])
    _not_wrong_ok(_run(tmp_path, book, "Calc!A1", "id,x\n1,5\n", {"x": "Inputs!B3"}), 0)


@pytest.mark.parametrize("dynamic", [False, True])
def test_an_array_member_the_engine_matches_only_within_tolerance(
    make_book: Book, tmp_path: Path, dynamic: bool
) -> None:
    """Calc!A1:A2 = LEN(Data!B1:B2/12)/1E12: the anchor (6/12, "0.5") is exact in both,
    the member (7/12) is 17E-12 in Excel and 18E-12 in the engine. Out = A2*1E12*x."""
    book = make_book(
        "member",
        {
            "Inputs": {"B1": 0},
            "Data": {"B1": 6, "B2": 7},
            "Calc": {"A1": F("=LEN(Data!B1:B2/12)/1000000000000", 3e-12), "A2": 0},
            "Out": {"A1": F("=Calc!A2*1000000000000*Inputs!B1", 0)},
        },
    )
    book = _arrays(
        book,
        "xl/worksheets/sheet3.xml",
        [("A1", "A1:A2", "LEN(Data!B1:B2/12)/1000000000000", {"A2": 17e-12}, dynamic)],
    )
    _not_wrong_ok(_run(tmp_path, book, "Out!A1", "id,x\n1,3\n", {"x": "Inputs!B1"}), 51)


def test_an_engine_error_is_not_excel_text_spelled_like_it(make_book: Book, tmp_path: Path) -> None:
    """Excel reads DAY("December 2023") as 1, so A1 is the text "#DIV/0!" and ISERROR
    of it is FALSE: Out is 0. The engine takes the other branch, the error #DIV/0!."""
    book = make_book(
        "errtext",
        {
            "Inputs": {"B1": 0},
            "Calc": {"A1": F('=IF(ISERROR(DAY("December 2023")),1/0,"#DIV/0!")', "#DIV/0!")},
            "Out": {"A1": F("=ISERROR(Calc!A1)*Inputs!B1", 0)},
        },
    )
    book = _cse(book, "xl/worksheets/sheet2.xml", ["A1"])
    _not_wrong_ok(_run(tmp_path, book, "Out!A1", "id,x\n1,5\n", {"x": "Inputs!B1"}), 0)


def test_a_negative_zero_is_not_excels_zero(make_book: Book, tmp_path: Path) -> None:
    """The engine's ROUND(-0.4,0) is -0, Excel's 0; ATAN2(-1,0) is pi in Excel, and
    -pi from the engine's -0."""
    book = make_book(
        "negzero",
        {
            "Inputs": {"B1": 0},
            "Data": {"B1": 1, "B2": -0.4},
            "Calc": {"A1": F("=IF(Data!B1>0,ROUND(Data!B2,0),1)", 0)},
            "Out": {"A1": F("=ATAN2(-1,Calc!A1)*Inputs!B1", 0)},
        },
    )
    book = _cse(book, "xl/worksheets/sheet3.xml", ["A1"])
    row = _run(tmp_path, book, "Out!A1", "id,x\n1,1\n", {"x": "Inputs!B1"})
    assert row["status"] != "ok" or float(row["value"]) > 0, row
