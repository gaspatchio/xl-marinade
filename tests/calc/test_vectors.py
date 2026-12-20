"""Range fields in ``map.json`` and range outputs in ``check.json`` (issue #79).

A range field ``{"range": "Inputs!B3:B7", "period_start": 1}`` takes one
``policies.csv`` column per period (``prem[1]`` .. ``prem[5]``) and becomes one input per
cell, so each cell gets every check a one-cell field gets.

The failure this exists to prevent: setting only the first cell of a premium schedule
leaves the other years at their stored values. With 100 stored for each of 5 years and
a policy paying 200 each year, the total ``SUM(B3:B7)*11/10`` would come back 660 with
status ``ok``; the right answer is 1,100.

Hand values are plain integer / Fraction arithmetic, never the engine.
"""

from __future__ import annotations

import csv
import json
from collections.abc import Callable
from fractions import Fraction
from pathlib import Path

import pytest

pytest.importorskip("ironcalc")

from tests.calc.conftest import F  # noqa: E402
from tests.calc.test_array_cells import _arrays  # noqa: E402
from xl_marinade.calc import CalcRequest, CalcResult, calc  # noqa: E402
from xl_marinade.calc.config import load_input_map, load_policy_file  # noqa: E402
from xl_marinade.calc.graph import open_graph  # noqa: E402
from xl_marinade.calc.models import CellRef  # noqa: E402
from xl_marinade.calc.run import _moving_cells  # noqa: E402
from xl_marinade.errors import CalcInputError  # noqa: E402

Book = Callable[..., Path]

STORED = 100  # each year's premium as the workbook stores it
RATE = 2
YEARS = (3, 4, 5, 6, 7)  # Inputs!B3:B7, periods 1..5


def _sheets(**extra: dict[str, object]) -> dict[str, dict[str, object]]:
    inputs: dict[str, object] = {"A1": "rate", "B1": RATE}
    proj: dict[str, object] = {}
    for period, row in enumerate(YEARS, start=1):
        inputs[f"A{row}"] = f"year {period}"
        inputs[f"B{row}"] = STORED
        proj[f"C{row}"] = F(f"=Inputs!B{row}*Inputs!$B$1", STORED * RATE)
    proj["C9"] = F("=SUM(Inputs!B3:B7)*11/10", STORED * 5 * 11 // 10)
    sheets = {"Inputs": inputs, "Proj": proj}
    for name, cells in extra.items():
        sheets[name] = {**sheets.get(name, {}), **cells}
    return sheets


def _book(make_book: Book, name: str = "vec", **kw: object) -> Path:
    extra = kw.pop("extra", {})
    assert isinstance(extra, dict)
    return make_book(name, _sheets(**extra), **kw)


PREM: dict[str, object] = {"range": "Inputs!B3:B7", "period_start": 1}
MAP: dict[str, object] = {"id_field": "id", "fields": {"rate": "Inputs!B1", "prem": PREM}}
HEADER = "id,rate,prem[1],prem[2],prem[3],prem[4],prem[5]"
OUTPUTS = ["Proj!C3:C7", "Proj!C9"]


def _write(tmp: Path, name: str, text: str) -> Path:
    path = tmp / name
    path.write_text(text, encoding="utf-8")
    return path


def _req(
    tmp: Path,
    book: Path,
    policies: str,
    *,
    imap: dict[str, object] | None = None,
    outputs: list[str] | None = None,
    check: dict[str, object] | None = None,
) -> CalcRequest:
    return CalcRequest(
        workbook=book,
        policies=_write(tmp, "policies.csv", policies),
        input_map=_write(tmp, "map.json", json.dumps(imap or MAP)),
        out_dir=tmp / "out",
        outputs=outputs if outputs is not None else OUTPUTS,
        check_against=_write(tmp, "check.json", json.dumps(check)) if check else None,
    )


def _results(res: CalcResult) -> dict[tuple[str, str], dict[str, str]]:
    with res.results_csv.open(encoding="utf-8", newline="") as fh:
        return {(r["policy_id"], r["output"]): r for r in csv.DictReader(fh)}


def _total(premiums: list[int]) -> Fraction:
    """``SUM(Inputs!B3:B7)*11/10`` by hand."""
    return Fraction(sum(premiums)) * Fraction(11, 10)


def _map(**prem: object) -> dict[str, object]:
    return {"id_field": "id", "fields": {"rate": "Inputs!B1", "prem": {**PREM, **prem}}}


# -- the property this exists for ----------------------------------------------------


def test_a_premium_schedule_sets_every_year_not_just_the_first(
    make_book: Book, tmp_path: Path
) -> None:
    book = _book(make_book)
    res = calc(
        _req(tmp_path, book, f"{HEADER}\nA,2,200,200,200,200,200\nB,2,200,210,220,230,240\n")
    )
    got = _results(res)

    a = got[("A", "Proj!C9")]
    first_cell_only = _total([200, STORED, STORED, STORED, STORED])
    assert first_cell_only == 660  # the wrong answer, by hand
    assert _total([200] * 5) == 1100
    assert float(a["value"]) == 1100
    assert a["status"] == "ok"
    assert float(a["value"]) != float(first_cell_only)

    b = got[("B", "Proj!C9")]
    assert float(b["value"]) == _total([200, 210, 220, 230, 240]) == 1210
    assert b["status"] == "ok"
    for premium, row in zip([200, 210, 220, 230, 240], YEARS, strict=True):
        cell = got[("B", f"Proj!C{row}")]
        assert float(cell["value"]) == premium * RATE
        assert cell["status"] == "ok"


def test_run_json_records_each_cell_and_the_range(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book)
    res = calc(_req(tmp_path, book, f"{HEADER}\nA,2,200,200,200,200,200\n"))
    run = json.loads(res.run_json.read_text(encoding="utf-8"))
    for period, row in enumerate(YEARS, start=1):
        entry = run["inputs"][f"prem[{period}]"]
        assert entry == {
            "target": f"Inputs!B{row}",
            "read_by_requested_outputs": True,
            "vector": "prem",
            "period": period,
        }
    assert run["inputs"]["rate"]["target"] == "Inputs!B1"
    assert "vector" not in run["inputs"]["rate"]
    assert run["vectors"] == {
        "prem": {
            "range": "Inputs!B3:B7",
            "period_start": 1,
            "periods": 5,
            "cells": [f"Inputs!B{r}" for r in YEARS],
            "blank": None,
        }
    }


def test_period_start_numbers_the_columns(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book)
    header = "id,rate,prem[0],prem[1],prem[2],prem[3],prem[4]"
    res = calc(_req(tmp_path, book, f"{header}\nA,2,1,2,3,4,5\n", imap=_map(period_start=0)))
    got = _results(res)
    assert float(got[("A", "Proj!C9")]["value"]) == _total([1, 2, 3, 4, 5])
    assert float(got[("A", "Proj!C3")]["value"]) == 1 * RATE


def test_a_row_range_runs_left_to_right(make_book: Book, tmp_path: Path) -> None:
    sheets = {
        "Inputs": {"B1": 10, "C1": 20, "D1": 30},
        "Proj": {"B1": F("=Inputs!B1*1+Inputs!C1*10+Inputs!D1*100", 3210)},
    }
    book = make_book("row", sheets)
    imap = {"id_field": "id", "fields": {"v": {"range": "Inputs!B1:D1", "period_start": 1}}}
    res = calc(_req(tmp_path, book, "id,v[1],v[2],v[3]\nA,1,2,3\n", imap=imap, outputs=["Proj!B1"]))
    row = _results(res)[("A", "Proj!B1")]
    assert (float(row["value"]), row["status"]) == (1 + 2 * 10 + 3 * 100, "ok")


# -- per-input machinery, cell by cell -------------------------------------------------


def test_each_cell_is_reset_between_policies(make_book: Book, tmp_path: Path) -> None:
    # B sets only years 1-2 and keeps the stored 100 for 3-5 ("blank": "stored"). Without
    # a reset it would keep A's 200 for those years: (300+300+200*3)*11/10 = 1320.
    book = _book(make_book)
    res = calc(
        _req(
            tmp_path,
            book,
            f"{HEADER}\nA,2,200,200,200,200,200\nB,2,300,300,,,\n",
            imap=_map(blank="stored"),
        )
    )
    got = _results(res)
    assert float(got[("A", "Proj!C9")]["value"]) == _total([200] * 5)
    assert float(got[("B", "Proj!C9")]["value"]) == _total([300, 300, STORED, STORED, STORED])
    assert _total([300, 300, STORED, STORED, STORED]) == 990
    assert got[("B", "Proj!C9")]["status"] == "ok"
    assert float(got[("B", "Proj!C7")]["value"]) == STORED * RATE
    run = json.loads(res.run_json.read_text(encoding="utf-8"))
    assert run["vectors"]["prem"]["blank"] == "stored"


def test_blank_clear_clears_the_cell(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book)
    res = calc(
        _req(
            tmp_path,
            book,
            f"{HEADER}\nA,2,200,200,200,200,200\nB,2,300,300,,,\n",
            imap=_map(blank="clear"),
        )
    )
    got = _results(res)
    assert float(got[("A", "Proj!C9")]["value"]) == _total([200] * 5)
    assert float(got[("B", "Proj!C9")]["value"]) == _total([300, 300, 0, 0, 0])
    assert float(got[("B", "Proj!C7")]["value"]) == 0
    run = json.loads(res.run_json.read_text(encoding="utf-8"))
    assert run["vectors"]["prem"]["blank"] == "clear"


def test_a_value_outside_one_cells_dropdown_refuses_the_policy(
    make_book: Book, tmp_path: Path
) -> None:
    book = _book(make_book, validations=[("Inputs!B5", ["100", "200"])])
    res = calc(_req(tmp_path, book, f"{HEADER}\nA,2,200,200,250,200,200\nB,2,1,2,200,4,5\n"))
    got = _results(res)
    a = got[("A", "Proj!C9")]
    assert a["status"] == "refused"
    assert "input_outside_allowed_values@Inputs!B5" in a["reasons"]
    assert "prem[3]='250'" in a["reasons"]
    b = got[("B", "Proj!C9")]
    assert _total([1, 2, 200, 4, 5]) == Fraction(1166, 5)
    assert float(b["value"]) == pytest.approx(float(Fraction(1166, 5)), rel=1e-12)
    assert b["status"] == "ok"


def test_a_lookup_keyed_on_the_last_cell_is_input_dependent(
    make_book: Book, tmp_path: Path
) -> None:
    # The approximate lookup's keys move with Inputs!B7, the vector's last cell: only an
    # input set holding every cell of the vector sees that.
    calc_sheet = {"E1": 0, "E2": F("=Inputs!B7", STORED), "F1": 1, "F2": 2}
    proj = {"C10": F("=VLOOKUP(50,Calc!E1:F2,2,TRUE)", 1)}
    book = _book(make_book, extra={"Calc": calc_sheet, "Proj": proj})
    res = calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,1,1,1,1\n", outputs=["Proj!C10", "Proj!C9"]))
    row = _results(res)[("A", "Proj!C10")]
    assert row["status"] == "refused"
    assert "refused_pattern@Proj!C10" in row["reasons"]
    # A one-cell map onto the first year does not reach it.
    one = {"id_field": "id", "fields": {"rate": "Inputs!B1", "p1": "Inputs!B3"}}
    res = calc(_req(tmp_path, book, "id,rate,p1\nA,2,1\n", imap=one, outputs=["Proj!C10"]))
    assert "refused_pattern@Proj!C10" not in _results(res)[("A", "Proj!C10")]["reasons"]


def test_every_cell_moves_for_the_probes(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book)
    imap = load_input_map(_write(tmp_path, "map.json", json.dumps(MAP)))
    graph = open_graph(book, None, tmp_path / "ir")
    moving = _moving_cells(graph, imap, None)
    assert moving == {CellRef("Inputs", 1, 2)} | {CellRef("Inputs", r, 2) for r in YEARS}


# -- refusals: shape --------------------------------------------------------------------


def test_a_2d_range_is_refused(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book)
    with pytest.raises(CalcInputError, match=r"map field 'prem': 2-D range 'Inputs!A3:B7'"):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,1,1,1,1\n", imap=_map(range="Inputs!A3:B7")))


def test_a_name_spanning_sheets_is_refused(make_book: Book, tmp_path: Path) -> None:
    book = _book(
        make_book,
        extra={"Other": {"B1": 1, "B2": 1}},
        names={"Sched": "Inputs!$B$3:$B$5,Other!$B$1:$B$2"},
    )
    with pytest.raises(
        CalcInputError,
        match=r"map field 'prem': range 'Sched' spans more than one sheet \(Inputs, Other\)",
    ):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,1,1,1,1\n", imap=_map(range="Sched")))


def test_a_missing_period_column_is_refused(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book)
    header = "id,rate,prem[1],prem[2],prem[3],prem[4]"
    with pytest.raises(
        CalcInputError,
        match=r"missing mapped field\(s\) of range field 'prem': prem\[5\] \(Inputs!B7\)",
    ):
        calc(_req(tmp_path, book, f"{header}\nA,2,1,1,1,1\n"))


def test_an_extra_period_column_is_refused(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book)
    header = f"{HEADER},prem[6]"
    with pytest.raises(CalcInputError) as exc:
        calc(_req(tmp_path, book, f"{header}\nA,2,1,1,1,1,1,1\n"))
    msg = str(exc.value)
    assert "column(s) prem[6] outside range field 'prem'" in msg
    assert "'Inputs!B3:B7' covers periods 1 to 5 (Inputs!B3 to Inputs!B7)" in msg


def test_a_column_before_period_start_is_refused(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book)
    header = f"id,rate,prem[0],{HEADER.split(',', 2)[2]}"
    with pytest.raises(CalcInputError, match=r"column\(s\) prem\[0\] outside range field 'prem'"):
        calc(_req(tmp_path, book, f"{header}\nA,2,0,1,1,1,1,1\n"))


def test_a_bare_or_malformed_period_column_is_refused(tmp_path: Path) -> None:
    imap = load_input_map(_write(tmp_path, "map.json", json.dumps(MAP)))
    bare = _write(tmp_path, "bare.csv", "id,rate,prem\nA,2,200\n")
    with pytest.raises(CalcInputError, match=r"column 'prem' is range field 'prem'.*prem\[1\]"):
        load_policy_file(bare, imap)
    padded = _write(tmp_path, "padded.csv", "id,rate,prem[01]\nA,2,200\n")
    with pytest.raises(CalcInputError, match=r"column 'prem\[01\]': the period of range field"):
        load_policy_file(padded, imap)


def _check_book(
    make_book: Book, name: str, results_f: int = 300, *, blank_year_5: bool = False
) -> Path:
    # One stored input set, S1: rate 2 and 150 a year, so each year's cash flow is 300
    # and the total (150*5)*11/10 = 825. Results keeps C..G per year and H for the total.
    results: dict[str, object] = {"A1": "id", "A2": "S1"}
    table: dict[str, object] = {"A1": "id", "B1": "rate", "A2": "S1", "B2": RATE}
    for col in "CDEFG":
        results[f"{col}2"] = 150 * RATE
        table[f"{col}2"] = 150
    results["F2"] = results_f
    results["H2"] = int(_total([150] * 5))
    if blank_year_5:
        # Table!G2 left empty; Results!G2 holds year 5 on the stored premium (100*2).
        del table["G2"]
        results["G2"] = STORED * RATE
    return _book(make_book, name, extra={"Results": results, "Table": table})


def _check(outputs: dict[str, str], fields: dict[str, str] | None = None) -> dict[str, object]:
    return {
        "results": {"sheet": "Results", "id_column": "A", "first_row": 2, "outputs": outputs},
        "inputs": {
            "table": {
                "sheet": "Table",
                "id_column": "A",
                "first_row": 2,
                "fields": fields or {"rate": "B", "prem": "C:G"},
            }
        },
    }


def test_a_range_output_checks_against_a_run_of_columns(make_book: Book, tmp_path: Path) -> None:
    assert _total([150] * 5) == 825
    book = _check_book(make_book, "chk")
    check = _check({"Proj!C3:C7": "C:G", "Proj!C9": "H"})
    res = calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,2,3,4,5\n", check=check))
    report = json.loads(res.trust_report.read_text(encoding="utf-8"))
    assert report["check_against"] == {"input_sets": 1, "mismatches": []}
    assert _results(res)[("A", "Proj!C6")]["status"] == "ok"


def test_a_range_output_mismatch_names_its_cell(make_book: Book, tmp_path: Path) -> None:
    # Results!F2 holds 301 for year 4 (Proj!C6); the engine computes 150*2 = 300.
    book = _check_book(make_book, "chkbad", results_f=301)
    check = _check({"Proj!C3:C7": "C:G"})
    res = calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,2,3,4,5\n", check=check))
    report = json.loads(res.trust_report.read_text(encoding="utf-8"))
    [mismatch] = report["check_against"]["mismatches"]
    assert (mismatch["cell"], mismatch["stored"], mismatch["computed"]) == ("Proj!C6", 301, 300)
    got = _results(res)
    assert got[("A", "Proj!C6")]["status"] == "refused"
    assert "check_against_mismatch@Proj!C6" in got[("A", "Proj!C6")]["reasons"]
    assert got[("A", "Proj!C5")]["status"] == "ok"


@pytest.mark.parametrize(
    ("outputs", "fields", "message"),
    [
        (
            {"Proj!C3:C7": "C:F"},
            None,
            r"check output 'Proj!C3:C7' covers 5 cell\(s\) \(Proj!C3 to Proj!C7\) but "
            r"results columns 'C:F' are 4",
        ),
        (
            {"Proj!C3:C7": "G:C"},
            None,
            r"check output 'Proj!C3:C7': results columns 'G:C' run right to left; write "
            r"them left to right \('C:G'\), in the order of the cells \(Proj!C3 to Proj!C7\)",
        ),
        (
            {"Proj!C3:C7": "C"},
            None,
            r"check output 'Proj!C3:C7' covers 5 cells \(Proj!C3 to Proj!C7\) but results "
            r"column 'C' is one column: give a run of 5 columns, such as 'C:G'",
        ),
        (
            {"Proj!C9": "H:I"},
            None,
            r"check output 'Proj!C9' covers 1 cell\(s\) \(Proj!C9\) but results columns "
            r"'H:I' are 2",
        ),
        (
            {"Proj!C9": "H"},
            {"rate": "B", "prem": "C:F"},
            r"check table field 'prem' covers 5 cell\(s\) \(Inputs!B3 to Inputs!B7\) but "
            r"results columns 'C:F' are 4",
        ),
        (
            {"Proj!C9": "H"},
            {"rate": "B:C", "prem": "C:G"},
            r"check table field 'rate' covers 1 cell\(s\) \(Inputs!B1\)",
        ),
        (
            {"Proj!C3:D7": "C:G"},
            None,
            r"check output 'Proj!C3:D7': 2-D range 'Proj!C3:D7'",
        ),
    ],
)
def test_a_check_column_run_that_does_not_match_is_refused(
    make_book: Book,
    tmp_path: Path,
    outputs: dict[str, str],
    fields: dict[str, str] | None,
    message: str,
) -> None:
    book = _check_book(make_book, "chkrun")
    with pytest.raises(CalcInputError, match=message):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,2,3,4,5\n", check=_check(outputs, fields)))


def test_a_range_output_overlapping_another_is_refused(make_book: Book, tmp_path: Path) -> None:
    book = _check_book(make_book, "chkdup")
    check = _check({"Proj!C3:C7": "C:G", "Proj!C5": "H"})
    with pytest.raises(
        CalcInputError,
        match=r"check outputs 'Proj!C3:C7 \(Proj!C5\)' and 'Proj!C5' both resolve to Proj!C5",
    ):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,2,3,4,5\n", check=check))


# -- refusals: cells --------------------------------------------------------------------


def test_a_formula_cell_in_the_range_is_refused(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book, extra={"Inputs": {"B6": F("=Inputs!B5", STORED)}})
    with pytest.raises(
        CalcInputError,
        match=r"map field 'prem\[4\]' \(period 4 of 'Inputs!B3:B7'\) maps onto formula cell "
        r"Inputs!B6",
    ):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,1,1,1,1\n"))


def test_an_array_formula_cell_in_the_range_is_refused(make_book: Book, tmp_path: Path) -> None:
    book = _book(
        make_book,
        extra={
            "Inputs": {"B6": F("=TRANSPOSE(Data!A1:B1)", STORED), "B7": STORED},
            "Data": {"A1": STORED, "B1": STORED},
        },
    )
    spec = ("B6", "B6:B7", "TRANSPOSE(Data!A1:B1)", {"B7": float(STORED)}, False)
    book = _arrays(book, "xl/worksheets/sheet1.xml", [spec])
    with pytest.raises(CalcInputError) as exc:
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,1,1,1,1\n"))
    msg = str(exc.value)
    assert (
        "map field 'prem[4]' (period 4 of 'Inputs!B3:B7') maps onto formula cell Inputs!B6" in msg
    )
    assert (
        "map field 'prem[5]' (period 5 of 'Inputs!B3:B7') maps onto formula cell Inputs!B7 "
        "(in the array formula at Inputs!B6)"
    ) in msg


def test_a_range_shifted_by_a_row_is_refused(make_book: Book, tmp_path: Path) -> None:
    # B4:B8 would put each value one period late; B8 is read by no formula.
    book = _book(make_book)
    with pytest.raises(
        CalcInputError,
        match=r"map field 'prem\[5\]' sets Inputs!B8, which no formula reads",
    ):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,1,1,1,1\n", imap=_map(range="Inputs!B4:B8")))


def test_two_fields_on_one_cell_are_refused_per_cell(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book)
    imap = {"id_field": "id", "fields": {"rate": "Inputs!B1", "y3": "Inputs!B5", "prem": PREM}}
    with pytest.raises(
        CalcInputError, match=r"map fields 'prem\[3\]' and 'y3' both resolve to Inputs!B5"
    ):
        calc(_req(tmp_path, book, f"{HEADER},y3\nA,2,1,1,1,1,1,1\n", imap=imap))
    two = {
        "id_field": "id",
        "fields": {
            "rate": "Inputs!B1",
            "prem": PREM,
            "late": {"range": "Inputs!B6:B7", "period_start": 1},
        },
    }
    with pytest.raises(CalcInputError) as exc:
        calc(_req(tmp_path, book, f"{HEADER},late[1],late[2]\nA,2,1,1,1,1,1,1,1\n", imap=two))
    msg = str(exc.value)
    assert "map fields 'late[1]' and 'prem[4]' both resolve to Inputs!B6" in msg
    assert "map fields 'late[2]' and 'prem[5]' both resolve to Inputs!B7" in msg


def test_a_cell_inside_a_merge_is_refused(make_book: Book, tmp_path: Path) -> None:
    # Excel keeps a merged cell's value in its top-left cell only (here B4).
    book = _book(make_book, merges=[("Inputs", "B4:B5")])
    with pytest.raises(
        CalcInputError,
        match=r"map field 'prem\[3\]' \(period 3 of 'Inputs!B3:B7'\) maps onto Inputs!B5, "
        r"inside the merged cell Inputs!B4:B5; Excel keeps a merged cell's value only in "
        r"its top-left cell Inputs!B4",
    ):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,1,1,1,1\n"))
    one = {"id_field": "id", "fields": {"rate": "Inputs!B1", "y": "Inputs!B5"}}
    with pytest.raises(CalcInputError, match=r"map field 'y' 'Inputs!B5' maps onto Inputs!B5"):
        calc(_req(tmp_path, book, "id,rate,y\nA,2,1\n", imap=one))
    top = {"id_field": "id", "fields": {"rate": "Inputs!B1", "y": "Inputs!B4"}}
    res = calc(_req(tmp_path, book, "id,rate,y\nA,2,1\n", imap=top, outputs=["Proj!C4"]))
    assert float(_results(res)[("A", "Proj!C4")]["value"]) == 1 * RATE


# -- refusals: blanks -------------------------------------------------------------------


def test_a_blank_is_refused_without_an_opt_in(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book)
    with pytest.raises(
        CalcInputError,
        match=r"policy 'A': blank value for field 'prem\[3\]' \(Inputs!B5\); give a value, or "
        r"set \"blank\": \"stored\" or \"clear\" on map field 'prem'",
    ):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,1, ,1,1\n"))


def test_a_blank_table_cell_follows_the_opt_in(make_book: Book, tmp_path: Path) -> None:
    # The check set S1 leaves year 5 blank in its table row. With "blank": "stored" the
    # cell keeps 100, so year 5's cash flow is 200, as Results!G2 says; with "clear" it
    # is 0, a mismatch on Proj!C7; with no opt-in the blank is an error.
    book = _check_book(make_book, "chkblank", blank_year_5=True)
    check = _check({"Proj!C3:C7": "C:G"})
    policies = f"{HEADER}\nA,2,1,2,3,4,5\n"
    res = calc(_req(tmp_path, book, policies, imap=_map(blank="stored"), check=check))
    report = json.loads(res.trust_report.read_text(encoding="utf-8"))
    assert report["check_against"] == {"input_sets": 1, "mismatches": []}
    res = calc(_req(tmp_path, book, policies, imap=_map(blank="clear"), check=check))
    report = json.loads(res.trust_report.read_text(encoding="utf-8"))
    [mismatch] = report["check_against"]["mismatches"]
    assert (mismatch["cell"], mismatch["stored"], mismatch["computed"]) == (
        "Proj!C7",
        STORED * RATE,
        0,
    )
    with pytest.raises(CalcInputError, match=r"input set 'S1': no value in Table!G2"):
        calc(_req(tmp_path, book, policies, check=check))


# -- map.json shape ---------------------------------------------------------------------


@pytest.mark.parametrize(
    ("fields", "message"),
    [
        ({"prem": {"range": "Inputs!B3:B7"}}, r"map field 'prem': range entry needs period_start"),
        (
            {"prem": {"range": "Inputs!B3:B7", "period_start": 1, "blanks": "clear"}},
            r"map field 'prem' has unknown key\(s\) \['blanks'\]",
        ),
        (
            {"prem": {"range": "Inputs!B3:B7", "period_start": 1, "blank": "zero"}},
            r"map field 'prem': 'blank' must be one of \['stored', 'clear'\]",
        ),
        (
            {"prem": {"range": "", "period_start": 1}},
            r"map field 'prem': 'range' must be a non-empty string",
        ),
        (
            {"p[1]": {"range": "Inputs!B3:B7", "period_start": 1}},
            r"map field 'p\[1\]': a range field's name must not hold",
        ),
        (
            {"prem": PREM, "prem[2]": "Inputs!B1"},
            r"map field 'prem\[2\]' has the name of a column of range field 'prem'",
        ),
        ({"id": PREM}, r"map field 'id' is the id field; it takes one cell, not a range"),
    ],
)
def test_a_bad_range_field_is_refused(
    tmp_path: Path, fields: dict[str, object], message: str
) -> None:
    path = _write(tmp_path, "map.json", json.dumps({"fields": fields}))
    with pytest.raises(CalcInputError, match=message):
        load_input_map(path)


def test_a_one_cell_field_over_a_range_says_how_to_map_a_vector(
    make_book: Book, tmp_path: Path
) -> None:
    book = _book(make_book)
    imap = {"id_field": "id", "fields": {"prem": "Inputs!B3:B7"}}
    with pytest.raises(
        CalcInputError,
        match=r"map field 'prem' 'Inputs!B3:B7' covers 5 cells; it must be a single cell\. "
        r"to set one value per cell, write the field as \{\"range\"",
    ):
        calc(_req(tmp_path, book, "id,prem\nA,1\n", imap=imap))


# -- review round 1 (R1, R2, N1-N4) ------------------------------------------------------


@pytest.mark.parametrize("opt_in", [None, "stored", "clear"])
def test_a_short_row_is_refused_by_name(
    make_book: Book, tmp_path: Path, opt_in: str | None
) -> None:
    # A row that stops after prem[3] would leave prem[4] and prem[5] blank without a
    # word (with an opt-in, the stored or a cleared value), whatever the file meant.
    book = _book(make_book)
    imap = _map(blank=opt_in) if opt_in else MAP
    with pytest.raises(
        CalcInputError,
        match=r"policy 'A' \(.*policies\.csv line 2\) has 5 fields but the header names 7",
    ):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,2,3\n", imap=imap))


def test_a_range_over_merged_cells_says_how_to_map_it(make_book: Book, tmp_path: Path) -> None:
    # Premiums across a row, each in a merge of two columns: B3:C3, D3:E3, F3:G3.
    sheets = {
        "Inputs": {"B3": 10, "D3": 20, "F3": 30},
        "Proj": {"B1": F("=Inputs!B3*1+Inputs!D3*10+Inputs!F3*100", 3210)},
    }
    merges = [("Inputs", "B3:C3"), ("Inputs", "D3:E3"), ("Inputs", "F3:G3")]
    names = {"Prem": "Inputs!$B$3,Inputs!$D$3,Inputs!$F$3"}
    book = make_book("mergerow", sheets, merges=merges, names=names)
    imap = {"id_field": "id", "fields": {"p": {"range": "Inputs!B3:G3", "period_start": 1}}}
    with pytest.raises(
        CalcInputError,
        match=r"range field 'p' \('Inputs!B3:G3'\) covers merged cells: define a name over "
        r"each merge's top-left cell, such as Inputs!\$B\$3,Inputs!\$D\$3,Inputs!\$F\$3, "
        r"and give that name as its range",
    ):
        calc(
            _req(
                tmp_path,
                book,
                "id,p[1],p[2],p[3],p[4],p[5],p[6]\nA,1,1,1,1,1,1\n",
                imap=imap,
                outputs=["Proj!B1"],
            )
        )
    # The advice works: 1 + 2*10 + 3*100 by hand.
    imap = {"id_field": "id", "fields": {"p": {"range": "Prem", "period_start": 1}}}
    res = calc(_req(tmp_path, book, "id,p[1],p[2],p[3]\nA,1,2,3\n", imap=imap, outputs=["Proj!B1"]))
    row = _results(res)[("A", "Proj!B1")]
    assert (float(row["value"]), row["status"]) == (1 + 2 * 10 + 3 * 100, "ok")


def test_a_period_column_differing_only_in_case_is_refused(tmp_path: Path) -> None:
    imap = load_input_map(_write(tmp_path, "map.json", json.dumps(MAP)))
    path = _write(tmp_path, "case.csv", f"{HEADER},Prem[6]\nA,2,1,1,1,1,1,1\n")
    with pytest.raises(
        CalcInputError,
        match=r"column 'Prem\[6\]' differs from range field 'prem' only in case",
    ):
        load_policy_file(path, imap)


@pytest.mark.parametrize("target", ["Inputs!B:B", "Inputs!3:3", "WholeB"])
def test_a_whole_column_or_row_range_field_is_refused(
    make_book: Book, tmp_path: Path, target: str
) -> None:
    book = _book(make_book, names={"WholeB": "Inputs!$B:$B"})
    with pytest.raises(
        CalcInputError,
        match=r"map field 'prem': range '.*' is a whole column or row, which starts at row "
        r"1 or column A",
    ):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,1,1,1,1\n", imap=_map(range=target)))


def test_unread_cells_of_a_range_field_say_it_may_be_shifted(
    make_book: Book, tmp_path: Path
) -> None:
    book = _book(make_book)
    with pytest.raises(CalcInputError) as exc:
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,1,1,1,1\n", imap=_map(range="Inputs!B4:B8")))
    msg = str(exc.value)
    assert "map field 'prem[5]' sets Inputs!B8, which no formula reads" in msg
    assert (
        "range field 'prem' ('Inputs!B4:B8') may be shifted: Inputs!B3, just before it, is read"
    ) in msg
    assert "map the field onto the input cell" not in msg


@pytest.mark.parametrize(
    ("outputs", "fields", "message"),
    [
        (
            {"Proj!C3:C7": "C:G", "Proj!C9": "E"},
            None,
            r"check outputs 'Proj!C3:C7 \(Proj!C5\)' and 'Proj!C9' both read results column E",
        ),
        (
            {"Proj!C9": "H"},
            {"rate": "C", "prem": "C:G"},
            r"check table fields 'prem' \(prem\[1\]\) and 'rate' both read table column C",
        ),
        (
            {"Proj!C9": "H"},
            {"rate": "B", "prem": "C:G", "prem[3]": "E"},
            r"check table fields 'prem' \(prem\[3\]\) and 'prem\[3\]' both set Inputs!B5",
        ),
    ],
)
def test_overlapping_check_columns_are_refused(
    make_book: Book,
    tmp_path: Path,
    outputs: dict[str, str],
    fields: dict[str, str] | None,
    message: str,
) -> None:
    book = _check_book(make_book, "chkoverlap")
    with pytest.raises(CalcInputError, match=message):
        calc(_req(tmp_path, book, f"{HEADER}\nA,2,1,2,3,4,5\n", check=_check(outputs, fields)))
