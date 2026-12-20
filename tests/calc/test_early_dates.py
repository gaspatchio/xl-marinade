"""A date before 1900-03-01 set into a cell a date function reads is refused per policy.

Excel's 1900 date system counts a 29 February 1900 that never was, so serials 1-60 sit a
day off the calendar, and serial 0 is the "0 January 1900" Excel computes with. IronCalc
does not follow either: DATEDIF and EDATE on serial 0 give #NUM! where Excel computes.
So a policy that sets a value below 61 (a cleared blank reads as 0) into a cell a formula
passes directly as a date argument is refused for the outputs that read it.

Hand values: 45000 and 45100 are serials 100 days apart.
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

Book = Callable[..., Path]

START, END = 45000, 45100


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


def _book(make_book: Book) -> Path:
    proj = {
        "D1": F('=DATEDIF(Inputs!B1,Inputs!B2,"d")', END - START),
        "D2": F("=Inputs!B1+1", START + 1),  # reads B1, not as a date argument
        "D3": F("=EDATE(Inputs!B1,0)-Inputs!B1", 0),
    }
    return make_book("early", {"Inputs": {"B1": START, "B2": END}, "Proj": proj})


MAP = {"id_field": "id", "fields": {"s": "Inputs!B1", "e": "Inputs!B2"}}
OUTPUTS = ["Proj!D1", "Proj!D2", "Proj!D3"]


def test_a_date_before_march_1900_is_refused_for_the_date_reads(
    make_book: Book, tmp_path: Path
) -> None:
    res = _run(
        tmp_path,
        _book(make_book),
        f"id,s,e\nZERO,0,{END}\nSIXTY,60,{END}\nOK,61,{END}\n",
        MAP,
        OUTPUTS,
    )
    got = _results(res)
    for pid, value in (("ZERO", 0), ("SIXTY", 60)):
        for out in ("Proj!D1", "Proj!D3"):
            row = got[(pid, out)]
            assert row["status"] == "refused", (pid, out, row)
            assert "input_date_unsupported@Inputs!B1" in row["reasons"]
            assert f"s={str(value)!r}" in row["reasons"]
            assert "before 1 March 1900" in row["reasons"]
        # A read that is not a date argument is not refused: value + 1 by hand.
        d2 = got[(pid, "Proj!D2")]
        assert (float(d2["value"]), d2["status"]) == (value + 1, "ok")
    ok = got[("OK", "Proj!D1")]
    assert (float(ok["value"]), ok["status"]) == (END - 61, "ok")


def test_a_cleared_blank_in_a_date_vector_is_refused(make_book: Book, tmp_path: Path) -> None:
    # A cleared cell reads as 0: EDATE(0, ...) is the case IronCalc gets wrong.
    proj = {"D1": F("=YEAR(Inputs!B1)+YEAR(Inputs!B2)", 2023 + 2023)}
    book = make_book("earlyvec", {"Inputs": {"B1": START, "B2": START}, "Proj": proj})
    imap = {
        "id_field": "id",
        "fields": {"d": {"range": "Inputs!B1:B2", "period_start": 1, "blank": "clear"}},
    }
    res = _run(tmp_path, book, f"id,d[1],d[2]\nA,{START},\nB,{START},{START}\n", imap, ["Proj!D1"])
    got = _results(res)
    a = got[("A", "Proj!D1")]
    assert a["status"] == "refused"
    assert "input_date_unsupported@Inputs!B2" in a["reasons"]
    b = got[("B", "Proj!D1")]
    assert (float(b["value"]), b["status"]) == (2023 + 2023, "ok")
