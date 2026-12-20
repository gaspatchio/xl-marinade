"""Date text read as a date where a date function takes it (``calc/date_text.py``)."""

from __future__ import annotations

import json
from collections.abc import Callable
from datetime import date
from pathlib import Path

import openpyxl
import pytest

ironcalc = pytest.importorskip("ironcalc")

import re  # noqa: E402

from tests.calc.conftest import F, patch_book  # noqa: E402
from tests.calc.test_run import _req, _results  # noqa: E402
from xl_marinade.calc import calc  # noqa: E402
from xl_marinade.calc.date_text import (  # noqa: E402
    DATE_ARGS,
    read_date_text,
    replace_date_args,
)

Book = Callable[..., Path]


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("December 2023", date(2023, 12, 1)),
        ("Dec 2023", date(2023, 12, 1)),
        ("dec-2023", date(2023, 12, 1)),
        ("Sept. 2023", date(2023, 9, 1)),
        ("1 December 2023", date(2023, 12, 1)),
        ("1-Dec-2023", date(2023, 12, 1)),
        ("15.mrt.2024", date(2024, 3, 15)),
        ("1 mei 2023", date(2023, 5, 1)),
        ("oktober 2023", date(2023, 10, 1)),
        ("December 5, 2023", date(2023, 12, 5)),
        (" December 2023 ", date(2023, 12, 1)),
        ("31-12-2023", date(2023, 12, 31)),
        ("12/31/2023", date(2023, 12, 31)),
        ("05.05.2023", date(2023, 5, 5)),
        ("2023-12-31", date(2023, 12, 31)),
        ("2024/2/29", date(2024, 2, 29)),
        # More than one reading, no four-digit year, or no date at all.
        ("01-02-2023", None),
        ("Dec-23", None),
        ("December 5", None),
        ("December", None),
        ("31 February 2023", None),
        ("2023-02-30", None),
        ("Smarch 2023", None),
        ("13-13-2023", None),
        ("1 December 1899", None),
        ("P202312", None),
        ("123-45-6789", None),
    ],
)
def test_read_date_text(text: str, expected: date | None) -> None:
    assert read_date_text(text) == expected


ISO = '"2023-12-01"'


@pytest.mark.parametrize(
    ("formula", "swaps", "expected"),
    [
        ("YEAR(A1)+LEN(A1)", {"A1": ISO}, f"YEAR({ISO})+LEN(A1)"),
        (
            'IF(A1="x",DATEDIF(B1,A1,"d"),0)',
            {"A1": ISO},
            f'IF(A1="x",DATEDIF(B1,{ISO},"d"),0)',
        ),
        ('"YEAR(A1)"&YEAR( a1 )', {"A1": ISO}, f'"YEAR(A1)"&YEAR({ISO})'),
        ("_xlfn.DAYS(A1,'My (S)'!B2)", {"'My (S)'!B2": ISO}, f"_xlfn.DAYS(A1,{ISO})"),
        ("EDATE(B1,A1)", {"A1": ISO}, "EDATE(B1,A1)"),
        ("MYYEAR(A1)+X.YEAR(A1)", {"A1": ISO}, "MYYEAR(A1)+X.YEAR(A1)"),
        ("YEAR(MONTH(A1))", {"A1": ISO}, f"YEAR(MONTH({ISO}))"),
        ("SUM(YEAR(A1),{1,2})+YEAR(A1)", {"A1": ISO}, f"SUM(YEAR({ISO}),{{1,2}})+YEAR({ISO})"),
    ],
)
def test_replace_date_args(formula: str, swaps: dict[str, str], expected: str) -> None:
    assert replace_date_args(formula, swaps) == expected


# One call per date argument of every DATE_ARGS function: ``#`` takes the date.
_CALLS: dict[tuple[str, int], str] = {
    ("YEAR", 0): "YEAR(#)",
    ("MONTH", 0): "MONTH(#)",
    ("DAY", 0): "DAY(#)",
    ("WEEKDAY", 0): "WEEKDAY(#,2)",
    ("WEEKNUM", 0): "WEEKNUM(#)",
    ("ISOWEEKNUM", 0): "ISOWEEKNUM(#)",
    ("EDATE", 0): "EDATE(#,1)",
    ("EOMONTH", 0): "EOMONTH(#,0)",
    ("DATEVALUE", 0): "DATEVALUE(#)",
    ("WORKDAY", 0): "WORKDAY(#,5)",
    ("WORKDAY.INTL", 0): "WORKDAY.INTL(#,5)",
    ("DATEDIF", 0): 'DATEDIF(#,DATE(2025,3,1),"d")',
    ("DATEDIF", 1): 'DATEDIF(DATE(2020,3,1),#,"m")',
    ("YEARFRAC", 0): "YEARFRAC(#,DATE(2025,3,1))",
    ("YEARFRAC", 1): "YEARFRAC(DATE(2020,3,1),#)",
    ("DAYS", 0): "DAYS(#,DATE(2020,3,1))",
    ("DAYS", 1): "DAYS(DATE(2025,3,1),#)",
    ("DAYS360", 0): "DAYS360(#,DATE(2025,3,1))",
    ("DAYS360", 1): "DAYS360(DATE(2020,3,1),#)",
    ("NETWORKDAYS", 0): "NETWORKDAYS(#,DATE(2025,3,1))",
    ("NETWORKDAYS", 1): "NETWORKDAYS(DATE(2020,3,1),#)",
    ("NETWORKDAYS.INTL", 0): "NETWORKDAYS.INTL(#,DATE(2025,3,1))",
    ("NETWORKDAYS.INTL", 1): "NETWORKDAYS.INTL(DATE(2020,3,1),#)",
}


def test_every_date_argument_has_an_engine_check() -> None:
    assert set(_CALLS) == {(name, i) for name, positions in DATE_ARGS.items() for i in positions}


def test_the_engine_reads_iso_text_as_the_date_in_every_date_argument(tmp_path: Path) -> None:
    """The rewrite is only right if the engine reads ISO text like the date itself."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for row, call in enumerate(_CALLS.values(), start=1):
        ws.cell(row, 1).value = "=" + call.replace("#", '"2023-12-31"')
        # DATEVALUE takes only text: its reference is the date itself.
        ref = "DATE(2023,12,31)" if call.startswith("DATEVALUE") else call
        ws.cell(row, 2).value = "=" + ref.replace("#", "DATE(2023,12,31)")
    path = tmp_path / "iso.xlsx"
    wb.save(path)
    model = ironcalc.load_from_xlsx(str(path), "en", "UTC")
    model.evaluate()
    for row, key in enumerate(_CALLS, start=1):
        iso = model.get_formatted_cell_value(0, row, 1)
        ref = model.get_formatted_cell_value(0, row, 2)
        assert not ref.startswith("#"), (key, ref)
        assert iso == ref, (key, iso, ref)


def _date_book(make_book: Book) -> Path:
    return make_book(
        "dates",
        {
            "Inputs": {"A1": "x", "B1": 4},
            "Calc": {
                "A1": "December 2023",
                "A2": "1 mei 2023",
                "A3": "31-12-2023",
                "A4": "01-02-2023",
                "B1": F("=YEAR(A1)+Inputs!B1", 2027),
                "B2": F("=MONTH(A2)+Inputs!B1", 9),
                "B3": F('=DATEDIF(DATE(2023,1,1),Calc!A3,"d")+Inputs!B1', 368),
                "B4": F("=MONTH(A4)+Inputs!B1", 6),
                "B5": F("=A1+Inputs!B1", 45265),
                "B6": F("=LEN(A1)+Inputs!B1", 17),
                "B7": F("=YEAR(Start)+Inputs!B1", 2027),
            },
        },
        names={"Start": "Calc!$A$1"},
    )


def test_date_text_in_a_date_function_is_read_as_the_date(make_book: Book, tmp_path: Path) -> None:
    book = _date_book(make_book)
    imap = {"id_field": "id", "fields": {"x": "Inputs!B1"}}
    outputs = [f"Calc!B{i}" for i in (1, 2, 3, 6, 7)]
    got = _results(calc(_req(tmp_path, book, "id,x\n1,9\n", outputs=outputs, imap=imap)))
    # Hand values with x=9: YEAR 2023, MONTH 5 (mei), 364 days from 1 Jan to 31 Dec,
    # LEN("December 2023") = 13.
    expected = {"B1": 2032.0, "B2": 14.0, "B3": 373.0, "B6": 22.0, "B7": 2032.0}
    for cell, value in expected.items():
        row = got[("1", f"Calc!{cell}")]
        assert (row["status"], float(row["value"])) == ("ok", value), (cell, row)


def test_date_text_the_engine_cannot_read_is_refused_by_name(
    make_book: Book, tmp_path: Path
) -> None:
    book = _date_book(make_book)
    imap = {"id_field": "id", "fields": {"x": "Inputs!B1"}}
    res = calc(_req(tmp_path, book, "id,x\n1,9\n", outputs=["Calc!B4", "Calc!B5"], imap=imap))
    got = _results(res)
    # Two readings: Excel here read 1 February; the engine reads 2 January. Arithmetic
    # is not a date function, so B5 is not rewritten and the engine gives #VALUE!.
    cases = (
        ("B4", "silently_wrong", "'01-02-2023' in Calc!A4"),
        ("B5", "engine_error", "'December 2023' in Calc!A1"),
    )
    for cell, kind, text in cases:
        row = got[("1", f"Calc!{cell}")]
        assert row["status"] == "refused", row
        assert kind in row["reasons"], row
        assert (
            f"reads date text the engine may read differently from Excel ({text})"
            in (row["reasons"])
        ), row
    report = json.loads(res.trust_report.read_text(encoding="utf-8"))
    assert "date text" in json.dumps(report)


def test_date_text_in_an_input_cell_is_not_rewritten(make_book: Book, tmp_path: Path) -> None:
    """An input changes per policy, so its stored text says nothing about the policy's."""
    book = make_book(
        "input",
        {
            "Inputs": {"A1": "start", "B1": "December 2023"},
            "Calc": {"B1": F("=YEAR(Inputs!B1)", 2023)},
        },
    )
    imap = {"id_field": "id", "fields": {"start": "Inputs!B1"}}
    got = _results(
        calc(_req(tmp_path, book, "id,start\n1,2024-06-30\n", outputs=["Calc!B1"], imap=imap))
    )
    row = got[("1", "Calc!B1")]
    assert row["status"] == "refused", row
    assert "reads date text the engine may read differently" in row["reasons"], row


def test_a_rewrite_in_a_branch_the_trust_run_did_not_take_is_not_ok(
    make_book: Book, tmp_path: Path
) -> None:
    """The trust run checks a rewrite only where it runs. In a branch the stored inputs
    do not take, a locale that does not read the text as Excel's did would go unseen,
    so the result stays unverified."""
    book = make_book(
        "branch",
        {
            "Inputs": {"A1": "x", "B1": 4},
            "Calc": {"A1": "31-12-2023", "B1": F("=IF(Inputs!B1>5,YEAR(A1),0)", 0)},
        },
    )
    imap = {"id_field": "id", "fields": {"x": "Inputs!B1"}}
    got = _results(calc(_req(tmp_path, book, "id,x\n1,9\n", outputs=["Calc!B1"], imap=imap)))
    row = got[("1", "Calc!B1")]
    assert (row["status"], float(row["value"])) == ("unverified_path", 2023.0), row
    assert "unexercised_branch" in row["reasons"], row


def test_structured_reference_brackets_are_not_rewritten() -> None:
    # ``YEAR(A1)`` is a legal table column name.
    assert replace_date_args("T1[YEAR(A1)]+YEAR(A1)", {"A1": ISO}) == f"T1[YEAR(A1)]+YEAR({ISO})"


def _run(
    make_book: Book, tmp_path: Path, calc_cells: dict[str, object], policies: str, **kw: object
) -> dict[str, dict[str, str]]:
    book = make_book("case", {"Inputs": {"A1": "x", "B1": 4}, "Calc": calc_cells})
    imap = {"id_field": "id", "fields": {"x": "Inputs!B1"}}
    outputs = [f"Calc!{c}" for c, v in calc_cells.items() if isinstance(v, F)]
    got = _results(calc(_req(tmp_path, book, policies, outputs=outputs, imap=imap, **kw)))
    return {out.split("!")[1]: row for (_, out), row in got.items()}


def test_a_rewrite_keeps_the_as_of_date(make_book: Book, tmp_path: Path) -> None:
    """The date text is swapped in the engine copy before TODAY() becomes --as-of."""
    got = _run(
        make_book,
        tmp_path,
        {
            "A1": "1 December 2023",
            "B1": F('=Inputs!B1*DATEDIF(A1,TODAY(),"y")', 4),
        },
        "id,x\n1,9\n",
        as_of=date(2025, 6, 30),
    )
    # 1 Dec 2023 to 30 Jun 2025 is one whole year: 9 * 1.
    assert (got["B1"]["status"], float(got["B1"]["value"])) == ("ok", 9.0), got["B1"]


def test_branches_reading_date_text_are_probed(make_book: Book, tmp_path: Path) -> None:
    """Probes are planned from the rewritten text, so a branch condition that reads
    date text still tells which arm the trust run took."""
    got = _run(
        make_book,
        tmp_path,
        {
            "A1": "31-12-2023",
            # YEAR - 2018 = 5: the trust run (x=4) takes the TRUE arm, the policy
            # (x=9) the FALSE arm, which the trust run never ran.
            "B1": F("=IF(YEAR(A1)-2018>Inputs!B1,0,YEAR(A1))", 0),
            "B2": F("=IF(YEAR(A1)-2018>Inputs!B1,0,Inputs!B1*2)", 0),
        },
        "id,x\n1,9\n",
    )
    assert (got["B1"]["status"], float(got["B1"]["value"])) == ("unverified_path", 2023.0)
    assert (got["B2"]["status"], float(got["B2"]["value"])) == ("unverified_path", 18.0)
    assert "unexercised_branch" in got["B1"]["reasons"]


def test_rounding_near_a_flip_is_seen_through_a_rewrite(make_book: Book, tmp_path: Path) -> None:
    # YEARFRAC(1 Dec 2023, 1 Mar 2024) is 0.25 on the 30/360 basis: 0.25 * 2 = 0.5,
    # exactly where ROUND flips.
    got = _run(
        make_book,
        tmp_path,
        {"A1": "December 2023", "B1": F("=ROUND(YEARFRAC(A1,DATE(2024,3,1))*Inputs!B1,0)", 1)},
        "id,x\n1,2\n",
    )
    assert got["B1"]["status"] == "uncertain", got["B1"]
    assert "near_rounding_flip" in got["B1"]["reasons"], got["B1"]


def test_a_call_under_an_error_catcher_is_not_rewritten(make_book: Book, tmp_path: Path) -> None:
    """Excel in a locale that does not read "mei" gives #VALUE!, which IFERROR would
    hide from the stored value; so calc leaves the call to the engine, and the trust
    run sees the engine's fallback differ from the stored 2023 + 4."""
    got = _run(
        make_book,
        tmp_path,
        {"A1": "1 mei 2023", "B1": F("=IFERROR(YEAR(A1),0)+Inputs!B1", 2027)},
        "id,x\n1,9\n",
    )
    assert got["B1"]["status"] == "refused", got["B1"]
    assert "silently_wrong" in got["B1"]["reasons"], got["B1"]
    assert "reads date text the engine may read differently" in got["B1"]["reasons"]


def test_a_cell_of_an_array_range_is_not_date_text(make_book: Book, tmp_path: Path) -> None:
    """Calc!C2 holds text in the file, but Excel computes it from the array formula in
    C1 (``{=Inputs!C1:C2}``), and Inputs!C2 is an input: its date follows the policy."""
    book = make_book(
        "arr",
        {
            "Inputs": {"A1": "x", "B1": 4, "C1": "label", "C2": "December 2023"},
            "Calc": {
                "C1": F("=Inputs!C1:C2", "label"),
                "C2": "December 2023",
                "B1": F("=YEAR(C2)+Inputs!B1", 2027),
            },
        },
    )

    def arrayize(xml: str) -> str:
        anchored = xml.replace(
            "<f>Inputs!C1:C2</f>", '<f t="array" ref="C1:C2">Inputs!C1:C2</f>', 1
        )
        cell = re.compile(r'<c r="C2"[^>]*>.*?</c>', re.S)
        assert anchored != xml and cell.search(anchored), xml
        return cell.sub('<c r="C2" t="str"><v>December 2023</v></c>', anchored, count=1)

    book = patch_book(
        book, book.with_name("arr2.xlsx"), edit={"xl/worksheets/sheet2.xml": arrayize}
    )
    imap = {"id_field": "id", "fields": {"x": "Inputs!B1", "start": "Inputs!C2"}}
    got = _results(
        calc(_req(tmp_path, book, "id,x,start\n1,4,2030-12-01\n", outputs=["Calc!B1"], imap=imap))
    )
    # Never 2023 + 4 marked ok: the policy's date is 1 Dec 2030.
    row = got[("1", "Calc!B1")]
    assert not (row["status"] == "ok" and float(row["value"]) == 2027.0), row


def test_a_sibling_reading_a_real_date_does_not_vouch_for_a_rewrite(
    make_book: Book, tmp_path: Path
) -> None:
    """B1 and B2 are one copied-down formula. B2 reads a real date and took the TRUE arm
    in the trust run; B1 reads rewritten text and did not, so it stays unverified."""
    got = _run(
        make_book,
        tmp_path,
        {
            "A1": "31-12-2023",
            "A2": 45291,
            "C1": F("=Inputs!B1", 4),
            "C2": 9,
            "B1": F("=IF(C1>5,YEAR(A1),0)", 0),
            "B2": F("=IF(C2>5,YEAR(A2),0)", 2023),
        },
        "id,x\n1,9\n",
    )
    assert (got["B1"]["status"], float(got["B1"]["value"])) == ("unverified_path", 2023.0)
    assert got["B2"]["status"] == "ok", got["B2"]


@pytest.mark.parametrize(
    "formula",
    ["COUNTIF(D1:D2,YEAR(A1))", "SUMIF(D1:D2,YEAR(A1))", "ISNUMBER(YEAR(A1))*1"],
)
def test_a_call_whose_error_could_be_hidden_is_not_rewritten(
    make_book: Book, tmp_path: Path, formula: str
) -> None:
    """Excel in a locale that does not read "mei" gives #VALUE! for YEAR; as a COUNTIF
    criterion that matches nothing (0), so the stored 0 settles nothing. The call is
    left to the engine, which gives the same error, and the result is never 2023-based."""
    got = _run(
        make_book,
        tmp_path,
        {"A1": "1 mei 2023", "D1": F("=Inputs!B1", 4), "D2": 7, "B1": F(f"={formula}", 0)},
        "id,x\n1,2023\n",
    )
    assert got["B1"]["value"] in ("0.0", "0", "FALSE"), got["B1"]


# -- Shapes: array formulas, text built by a formula, copied-down formulas -------------

# A label built from a month name and a year, and a row of period headings: the sum
# picks the amount under the label's year (20). No input reaches it; I5 adds the
# input downstream, so with the stored x = 4, I5 is 24.
_PICK = "SUM(IF(IFERROR(INT(LEFT($B$1:$D$1,4)),0)=YEAR(Labels!$C$4),$B3:$D3,0))"
_PICKED = {"H5": F("=" + _PICK, 20), "I5": F("=H5+Inputs!B1", 24)}


def _shape_book(
    make_book: Book,
    calc_cells: dict[str, object],
    *,
    b12: object = None,
    review: dict[str, object] | None = None,
    names: dict[str, str] | None = None,
    inputs: dict[str, object] | None = None,
) -> Path:
    return make_book(
        "shape",
        {
            "Inputs": {"A1": "x", "B1": 4, **(inputs or {})},
            "Labels": {
                "C2": "December",
                "C3": 2023,
                "C4": F('=$C$2&" "&$C$3', "December 2023") if b12 is None else b12,
                **(review or {}),
            },
            "Calc": {
                "B1": "2022 total",
                "C1": "2023 total",
                "D1": "2024 total",
                "B3": 10,
                "C3": 20,
                "D3": 30,
                **calc_cells,
            },
        },
        names=names,
    )


def _as_array(book: Path, cells: list[str]) -> Path:
    """Make each listed Calc cell a one-cell array (CSE) formula."""

    def edit(xml: str) -> str:
        for a1 in cells:
            new = re.sub(rf'(<c r="{a1}"[^>]*>)<f>', rf'\1<f t="array" ref="{a1}">', xml, count=1)
            assert new != xml, a1
            xml = new
        return xml

    return patch_book(book, book.with_name("array.xlsx"), edit={"xl/worksheets/sheet3.xml": edit})


def _as_shared(book: Path, master: str, children: list[str]) -> Path:
    """Store the Calc cells as one shared (copied-down) formula, as Excel writes it."""
    span = f"{master}:{children[-1]}"

    def edit(xml: str) -> str:
        new = re.sub(
            rf'(<c r="{master}"[^>]*>)<f>', rf'\1<f t="shared" ref="{span}" si="0">', xml, count=1
        )
        assert new != xml, master
        for a1 in children:
            nxt = re.sub(
                rf'(<c r="{a1}"[^>]*>)<f>[^<]*</f>', r'\1<f t="shared" si="0"/>', new, count=1
            )
            assert nxt != new, a1
            new = nxt
        return new

    return patch_book(book, book.with_name("shared.xlsx"), edit={"xl/worksheets/sheet3.xml": edit})


def _shape_run(
    tmp_path: Path, book: Path, outputs: list[str], policies: str = "id,x\n1,9\n", **kw: object
) -> dict[str, dict[str, str]]:
    imap: dict[str, object] = {"id_field": "id", "fields": {"x": "Inputs!B1", **kw}}
    got = _results(calc(_req(tmp_path, book, policies, outputs=outputs, imap=imap)))
    return {out.split("!")[1]: row for (_, out), row in got.items()}


def test_an_array_formula_reads_date_text_built_by_a_formula(
    make_book: Book, tmp_path: Path
) -> None:
    book = _as_array(_shape_book(make_book, _PICKED), ["H5"])
    got = _shape_run(tmp_path, book, ["Calc!H5", "Calc!I5"])
    # x = 9: the 2023 amount, 20, + 9.
    assert (got["H5"]["status"], float(got["H5"]["value"])) == ("ok", 20.0), got["H5"]
    assert (got["I5"]["status"], float(got["I5"]["value"])) == ("ok", 29.0), got["I5"]


def test_an_array_formula_reads_typed_date_text(make_book: Book, tmp_path: Path) -> None:
    book = _as_array(_shape_book(make_book, _PICKED, b12="December 2023"), ["H5"])
    got = _shape_run(tmp_path, book, ["Calc!H5", "Calc!I5"])
    assert (got["I5"]["status"], float(got["I5"]["value"])) == ("ok", 29.0), got["I5"]


def test_copied_down_formulas_read_date_text_built_by_a_formula(
    make_book: Book, tmp_path: Path
) -> None:
    cells = {
        "H5": F("=YEAR(Labels!$C$4)+Inputs!$B$1", 2027),
        "H6": F("=YEAR(Labels!$C$4)+Inputs!$B$1", 2027),
        "H7": F("=YEAR(Labels!$C$4)+Inputs!$B$1", 2027),
    }
    book = _as_shared(_shape_book(make_book, cells), "H5", ["H6", "H7"])
    got = _shape_run(tmp_path, book, ["Calc!H5", "Calc!H6", "Calc!H7"])
    for a1 in ("H5", "H6", "H7"):
        assert (got[a1]["status"], float(got[a1]["value"])) == ("ok", 2032.0), (a1, got[a1])


def test_copied_down_formulas_with_a_relative_date_reference_are_not_rewritten(
    make_book: Book, tmp_path: Path
) -> None:
    """Each cell reads its own row's text; the master's text shifts for the others."""
    cells = {
        "G5": "December 2023",
        "G6": "December 2023",
        "H5": F("=YEAR(G5)+Inputs!B1", 2027),
        "H6": F("=YEAR(G6)+Inputs!B1", 2027),
    }
    book = _as_shared(_shape_book(make_book, cells), "H5", ["H6"])
    got = _shape_run(tmp_path, book, ["Calc!H5", "Calc!H6"])
    for a1 in ("H5", "H6"):
        assert got[a1]["status"] == "refused", (a1, got[a1])


def test_date_text_built_from_an_input_is_not_read_as_the_stored_date(
    make_book: Book, tmp_path: Path
) -> None:
    """The label's year is a policy input: the stored "December 2023" is not this
    policy's label, so the call must not be fixed to 2023."""
    book = _shape_book(
        make_book,
        {"H5": F("=YEAR(Labels!$C$4)+Inputs!B1", 2027)},
        b12=F('=$C$2&" "&Inputs!C1', "December 2023"),
        inputs={"C1": 2023},
    )
    got = _shape_run(tmp_path, book, ["Calc!H5"], "id,x,y\n1,9,2030\n", y="Inputs!C1")
    row = got["H5"]
    # Correct: 2030 + 9. Never 2023 + 9 = 2032 marked ok.
    assert not (row["status"] == "ok" and float(row["value"]) != 2039.0), row
    assert not (row["status"] == "ok" and float(row["value"]) == 2032.0), row


@pytest.mark.parametrize(
    "label",
    [
        F('=TEXT(TODAY(),"mmmm yyyy")', "December 2023"),
        F('=INDIRECT("Labels!C5")', "December 2023"),
        F("=Label", "December 2023"),
    ],
    ids=["volatile", "dynamic", "formula-name"],
)
def test_date_text_built_by_a_formula_that_may_change_is_not_read(
    make_book: Book, tmp_path: Path, label: F
) -> None:
    """TODAY moves with --as-of, INDIRECT hides what it reads, and a name holding a
    formula is not a cell edge: none is known to give the stored text every run."""
    book = _shape_book(
        make_book,
        {"H5": F("=YEAR(Labels!$C$4)+Inputs!B1", 2027)},
        b12=label,
        review={"C5": "December 2023"},
        names={"Label": '"December "&2023'},
    )
    got = _shape_run(tmp_path, book, ["Calc!H5"])
    assert got["H5"]["status"] == "refused", got["H5"]
