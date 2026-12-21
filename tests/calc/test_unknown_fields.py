"""A map field only a read calc cannot place may reach is no longer silently ok (#99).

One ``INDIRECT`` with a sheet name from a cell, an ``OFFSET`` on a sheet, or a name
holding ``OFFSET`` makes every cell it may reach ``"unknown"``, so a field mapped onto a
row nothing reads (a range one row off) is accepted. Calc now says so: a warning on
stderr and in ``run.json``, ``unknown_via`` per cell, and, where the only such reads are
``OFFSET``/``INDIRECT`` calls whose landing calc reads per policy, ``input_not_read`` on
every output of a policy none of them lands on.

Hand values: ``Proj!B1:F1 = Inp!B3:F3 * (1 + rate)`` and ``Proj!A2 = SUM(B1:F1)``; with
rate 0.05 and premiums 100..104, A2 = 510 * 1.05 = 535.5.
"""

from __future__ import annotations

import csv
import json
import re
from collections.abc import Callable
from pathlib import Path

import pytest
from typer.testing import CliRunner

pytest.importorskip("ironcalc")

from tests.calc.conftest import F, patch_book  # noqa: E402
from xl_marinade.calc import CalcRequest, CalcResult, calc  # noqa: E402
from xl_marinade.cli.main import app  # noqa: E402
from xl_marinade.errors import CalcInputError  # noqa: E402

Book = Callable[..., Path]
COLS = "BCDEF"
PREMS = [100.0 + i for i in range(5)]


def _book(make_book: Book, name: str, hidden: dict[str, object], **kw: object) -> Path:
    inp: dict[str, object] = {"A1": "rate", "B1": 0.05, "A7": "Inp"}
    for c, v in zip(COLS, PREMS, strict=True):
        inp[f"{c}3"] = v
    proj: dict[str, object] = {}
    for c, v in zip(COLS, PREMS, strict=True):
        proj[f"{c}1"] = F(f"=Inp!{c}3*(1+Inp!$B$1)", v * 1.05)
    proj["A2"] = F("=SUM(B1:F1)", sum(PREMS) * 1.05)
    proj.update(hidden)
    return make_book(name, {"Inp": inp, "Proj": proj}, **kw)


# A read whose sheet comes from a cell: it may land anywhere. Not upstream of A2.
INDIRECT = {"A3": F('=INDIRECT(Inp!A7&"!B1")', 0.05)}


def _run(
    tmp: Path,
    book: Path,
    fields: dict[str, object],
    policies: str,
    outputs: list[str] | None = None,
) -> CalcResult:
    (tmp / "p.csv").write_text(policies, encoding="utf-8")
    imap = {"id_field": "id", "fields": fields}
    (tmp / "m.json").write_text(json.dumps(imap), encoding="utf-8")
    return calc(
        CalcRequest(
            workbook=book,
            policies=tmp / "p.csv",
            input_map=tmp / "m.json",
            out_dir=tmp / "out",
            outputs=outputs or ["Proj!A2"],
        )
    )


def _results(res: CalcResult) -> dict[tuple[str, str], dict[str, str]]:
    with res.results_csv.open(encoding="utf-8", newline="") as fh:
        return {(r["policy_id"], r["output"]): r for r in csv.DictReader(fh)}


def _run_json(res: CalcResult) -> dict[str, object]:
    return json.loads(res.run_json.read_text(encoding="utf-8"))


def _range_policies() -> str:
    header = "id,rate," + ",".join(f"prem[{k}]" for k in range(1, 6))
    return f"{header}\nS1,0.05,100,101,102,103,104\nS2,0.1,200,200,200,200,200\n"


def test_a_range_field_on_an_unread_row_is_not_ok(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book, "row5", INDIRECT)
    fields = {"rate": "Inp!B1", "prem": {"range": "Inp!B5:F5", "period_start": 1}}
    res = _run(tmp_path, book, fields, _range_policies())
    run = _run_json(res)
    [warning] = run["warnings"]  # type: ignore[misc]
    assert warning.startswith(
        "range field 'prem' (Inp!B5:F5): no formula provably reads it and no dynamic "
        "reference reached it for any policy in this run"
    )
    assert "Proj!A3: INDIRECT with a reference built by a formula" in warning
    inputs = run["inputs"]
    for k in range(1, 6):
        entry = inputs[f"prem[{k}]"]  # type: ignore[index]
        assert entry["read_by_requested_outputs"] == "unknown"
        assert entry["unknown_via"] == "Proj!A3: INDIRECT with a reference built by a formula"
    assert "unknown_via" not in inputs["rate"]  # type: ignore[operator,index]
    got = _results(res)
    # Row 5 changes nothing: A2 moves only with the rate (510 * 1.1 for S2).
    assert float(got[("S1", "Proj!A2")]["value"]) == pytest.approx(535.5)
    assert float(got[("S2", "Proj!A2")]["value"]) == pytest.approx(561.0)
    for pid in ("S1", "S2"):
        row = got[(pid, "Proj!A2")]
        assert row["status"] == "unverified_path", row
        assert row["reasons"].startswith(
            "input_not_read@Inp!B5:range field 'prem' (Inp!B5:F5) is not read: no formula "
            "provably reads it and no dynamic reference reached it for any policy in this run"
        ), row


def test_one_cell_fields_on_an_unread_row_are_not_ok(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book, "row5one", {"A3": F("=SUM(OFFSET(Inp!B3,0,0,1,Inp!B1*20))", 100.0)})
    fields = {"rate": "Inp!B1", "p1": "Inp!B5", "p2": "Inp!C5"}
    res = _run(tmp_path, book, fields, "id,rate,p1,p2\nS1,0.05,7,8\nS2,0.1,1,2\n")
    run = _run_json(res)
    assert len(run["warnings"]) == 2  # type: ignore[arg-type]
    assert run["inputs"]["p1"]["unknown_via"] == "Proj!A3: OFFSET into Inp"  # type: ignore[index]
    for pid in ("S1", "S2"):
        row = _results(res)[(pid, "Proj!A2")]
        assert row["status"] == "unverified_path"
        assert "input_not_read@Inp!B5:map field 'p1' (Inp!B5) is not read" in row["reasons"]
        assert "input_not_read@Inp!C5:map field 'p2' (Inp!C5) is not read" in row["reasons"]


def test_the_cli_prints_the_warning(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book, "cli", INDIRECT)
    (tmp_path / "p.csv").write_text("id,rate,p1\nS1,0.05,7\n", encoding="utf-8")
    imap = {"id_field": "id", "fields": {"rate": "Inp!B1", "p1": "Inp!B5"}}
    (tmp_path / "m.json").write_text(json.dumps(imap), encoding="utf-8")
    args = ["calc", str(book), "--policies", str(tmp_path / "p.csv")]
    args += ["--map", str(tmp_path / "m.json"), "--outputs", "Proj!A2", "-o", str(tmp_path / "o")]
    result = CliRunner().invoke(app, args)
    assert result.exit_code == 0, result.output
    text = " ".join(result.stderr.split())
    assert "warning: map field 'p1' (Inp!B5): no formula provably reads it" in text


def _offset_book(make_book: Book, name: str) -> Path:
    # Out!A1 = SUM(OFFSET(Inp!B3,0,0,1,n)): the first n premiums. Stored n = 1, so only
    # B3 has an edge; C3:F3 are read only where the OFFSET lands for a policy.
    sheets = {
        "Inp": {"B1": 1, **{f"{c}3": v for c, v in zip(COLS, PREMS, strict=True)}},
        "Out": {"A1": F("=SUM(OFFSET(Inp!B3,0,0,1,Inp!B1))", 100.0)},
    }
    return make_book(name, sheets)


def _per_period(policies: str) -> tuple[dict[str, object], str]:
    # One-cell fields per period, p1..p5 on B3..F3. p1 has an edge (the OFFSET's base);
    # p2..p5 are read only where the OFFSET lands.
    fields: dict[str, object] = {"n": "Inp!B1"}
    fields.update({f"p{k}": f"Inp!{c}3" for k, c in enumerate(COLS, 1)})
    return fields, "id,n,p1,p2,p3,p4,p5\n" + policies


def test_an_offset_schedule_with_short_and_long_terms_stays_ok(
    make_book: Book, tmp_path: Path
) -> None:
    # A long-term policy reaches every period, so the fields are read in this run: the
    # short-term policy, which never reaches periods 3-5, loses nothing either.
    book = _offset_book(make_book, "offset_ok")
    fields, policies = _per_period("L5,5,1,2,3,4,50\nS2,2,1,2,3,4,50\n")
    res = _run(tmp_path, book, fields, policies, ["Out!A1"])
    run = _run_json(res)
    assert run["warnings"] == []
    assert run["inputs"]["p5"]["read_by_requested_outputs"] == "unknown"  # type: ignore[index]
    assert run["inputs"]["p5"]["unknown_via"] == "Out!A1: OFFSET into Inp"  # type: ignore[index]
    got = _results(res)
    assert (got[("L5", "Out!A1")]["value"], got[("L5", "Out!A1")]["status"]) == ("60.0", "ok")
    assert (got[("S2", "Out!A1")]["value"], got[("S2", "Out!A1")]["status"]) == ("3.0", "ok")
    assert got[("S2", "Out!A1")]["reasons"] == ""


def test_a_short_term_run_alone_flags_the_periods_it_never_reaches(
    make_book: Book, tmp_path: Path
) -> None:
    # Intended (coordinator's ruling on #99): judged on the run alone, periods 3-5 are
    # read by no policy, which is what a field on the wrong cells looks like. The value
    # is right; the status says calc could not show the fields are mapped right.
    book = _offset_book(make_book, "offset_short")
    fields, policies = _per_period("S2,2,1,2,3,4,50\n")
    res = _run(tmp_path, book, fields, policies, ["Out!A1"])
    warnings = _run_json(res)["warnings"]
    assert [w.split(":")[0] for w in warnings] == [  # type: ignore[union-attr]
        "map field 'p3' (Inp!D3)",
        "map field 'p4' (Inp!E3)",
        "map field 'p5' (Inp!F3)",
    ]
    row = _results(res)[("S2", "Out!A1")]
    assert (row["value"], row["status"]) == ("3.0", "unverified_path")
    for k, c in ((3, "D"), (4, "E"), (5, "F")):
        assert f"input_not_read@Inp!{c}3:map field 'p{k}' (Inp!{c}3) is not read" in row["reasons"]
    assert "p2" not in row["reasons"]


def test_a_range_field_with_a_provably_read_cell_is_not_watched(
    make_book: Book, tmp_path: Path
) -> None:
    book = _offset_book(make_book, "offset_range")
    # B3 has an edge (the OFFSET's base): the range is where the formulas read.
    fields = {"n": "Inp!B1", "prem": {"range": "Inp!B3:F3", "period_start": 1}}
    policies = "id,n,prem[1],prem[2],prem[3],prem[4],prem[5]\nP2,2,1,2,3,4,5\n"
    res = _run(tmp_path, book, fields, policies, ["Out!A1"])
    assert _run_json(res)["warnings"] == []
    row = _results(res)[("P2", "Out!A1")]
    assert (row["value"], row["status"], row["reasons"]) == ("3.0", "ok", "")


def test_a_name_holding_offset_says_nothing_new(make_book: Book, tmp_path: Path) -> None:
    # A name holding OFFSET may read any sheet, and calc cannot read where it lands:
    # the field is "unknown" with a warning, but no policy is marked input_not_read.
    book = _book(
        make_book,
        "named",
        {"A4": F("=SUM(Sched)", 100.0)},
        names={"Sched": "OFFSET(Inp!$B$3,0,0,1,1)"},
    )
    fields = {"rate": "Inp!B1", "p1": "Inp!B5"}
    res = _run(tmp_path, book, fields, "id,rate,p1\nS1,0.05,7\n")
    run = _run_json(res)
    via = run["inputs"]["p1"]["unknown_via"]  # type: ignore[index]
    assert via.startswith("Proj!A4: name Sched holding a formula calc cannot place")
    assert len(run["warnings"]) == 1  # type: ignore[arg-type]
    row = _results(res)[("S1", "Proj!A2")]
    assert "input_not_read" not in row["reasons"]
    assert row["status"] == "ok"


def test_an_unplaced_dynamic_probe_says_nothing_new(make_book: Book, tmp_path: Path) -> None:
    # The INDIRECT is in an array formula upstream of the output: its probe cannot be
    # placed, so where it lands is not known for any policy.
    base = _book(make_book, "arr", {"A3": F('=SUM(INDIRECT(Inp!A7&"!B1"))+A2', 535.55)})

    def edit(xml: str) -> str:
        new = re.sub(r'(<c r="A3"[^>]*>)<f>', r'\1<f t="array" ref="A3">', xml, count=1)
        assert new != xml
        return new

    book = patch_book(base, base.with_name("arr_x.xlsx"), edit={"xl/worksheets/sheet2.xml": edit})
    fields = {"rate": "Inp!B1", "p1": "Inp!B5"}
    res = _run(tmp_path, book, fields, "id,rate,p1\nS1,0.05,7\n", ["Proj!A3"])
    assert len(_run_json(res)["warnings"]) == 1  # type: ignore[arg-type]
    row = _results(res)[("S1", "Proj!A3")]
    assert "input_not_read" not in row["reasons"]
    assert "dynamic reference not checked" in row["reasons"]


def test_the_id_field_is_exempt(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book, "idcell", INDIRECT)
    fields = {"id": "Inp!H9", "rate": "Inp!B1"}
    res = _run(tmp_path, book, fields, "id,rate\nS1,0.05\n")
    assert _run_json(res)["warnings"] == []
    assert _results(res)[("S1", "Proj!A2")]["status"] == "ok"


def test_a_range_one_row_off_names_the_row_above(make_book: Book, tmp_path: Path) -> None:
    book = _book(make_book, "row4", {})
    fields = {"rate": "Inp!B1", "prem": {"range": "Inp!B4:F4", "period_start": 1}}
    with pytest.raises(CalcInputError, match=r"Inp!B3:F3, the row above, is read"):
        _run(tmp_path, book, fields, _range_policies())


def test_a_column_range_one_column_off_names_the_column(make_book: Book, tmp_path: Path) -> None:
    sheets = {
        "Inp": {"B1": 1, "B2": 2, "B3": 3},
        "Proj": {"A1": F("=SUM(Inp!B1:B3)", 6)},
    }
    book = make_book("col", sheets)
    fields = {"v": {"range": "Inp!C1:C3", "period_start": 1}}
    with pytest.raises(CalcInputError, match=r"Inp!B1:B3, the column to the left, is read"):
        _run(tmp_path, book, fields, "id,v[1],v[2],v[3]\nS,1,2,3\n", ["Proj!A1"])
