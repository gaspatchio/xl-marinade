"""The engine's negative zero is written as 0.0, where Excel shows 0 (#100).

IronCalc 0.9.1 gives ``-0.0`` for ``=-A1`` with ``A1`` = 0. Excel never shows a negative
zero. The value in the engine is left alone: text built from it (``"-0"``) and
``ATAN2(-1, -0.0)`` (−π, where Excel gives π) are still caught by the trust run.
"""

from __future__ import annotations

import csv
import json
import math
from collections.abc import Callable
from pathlib import Path

import pytest

pytest.importorskip("ironcalc")

from tests.calc.conftest import F  # noqa: E402
from xl_marinade.calc import CalcRequest, CalcResult, calc  # noqa: E402
from xl_marinade.calc.engine import Engine  # noqa: E402
from xl_marinade.calc.models import CellRef  # noqa: E402
from xl_marinade.calc.output import format_value  # noqa: E402
from xl_marinade.calc.prepare import prepare_engine_copy  # noqa: E402

Book = Callable[..., Path]


def test_format_value_writes_negative_zero_as_zero() -> None:
    assert format_value(-0.0) == "0.0"
    assert format_value(0.0) == "0.0"
    assert format_value(-1.5) == "-1.5"
    assert format_value(-1e-300) == "-1e-300"


def _book(make_book: Book) -> Path:
    return make_book(
        "negzero",
        {
            "Inputs": {"B1": 0},
            "Calc": {
                "B1": F("=-Inputs!B1", 0),
                "B2": F("=Inputs!B1*-1", 0),
                "B3": F("=ROUND(-0.0001*(Inputs!B1+1),2)", 0),
                "C1": F("=ATAN2(-1,Calc!B1)", math.pi),
            },
            "Results": {"A1": "id", "B1": "b1", "A2": 7, "B2": 1},
            "Table": {"A1": "id", "B1": "x", "A2": 7, "B2": 0},
        },
    )


def _run(tmp: Path, book: Path) -> CalcResult:
    (tmp / "p.csv").write_text("id,x\nP,0\n", encoding="utf-8")
    (tmp / "m.json").write_text(
        json.dumps({"id_field": "id", "fields": {"x": "Inputs!B1"}}), encoding="utf-8"
    )
    (tmp / "v.json").write_text(
        json.dumps({"v": {"range": "Calc!B1:B3", "period_start": 1}}), encoding="utf-8"
    )
    check = {
        "results": {
            "sheet": "Results",
            "id_column": "A",
            "first_row": 2,
            "outputs": {"Calc!B1": "B"},
        },
        "inputs": {
            "table": {"sheet": "Table", "id_column": "A", "first_row": 2, "fields": {"x": "B"}}
        },
    }
    (tmp / "c.json").write_text(json.dumps(check), encoding="utf-8")
    return calc(
        CalcRequest(
            workbook=book,
            policies=tmp / "p.csv",
            input_map=tmp / "m.json",
            out_dir=tmp / "out",
            outputs=["Calc!B1:B3", "Calc!C1"],
            variables=tmp / "v.json",
            check_against=tmp / "c.json",
        )
    )


def test_engine_still_gives_negative_zero(make_book: Book, tmp_path: Path) -> None:
    # The value calc reads is not changed: the ATAN2 check below rests on it.
    copy = prepare_engine_copy(_book(make_book), tmp_path / "e.xlsx", as_of=None)
    eng = Engine.load(copy.path)
    eng.evaluate()
    value = eng.value(CellRef("Calc", 1, 2))
    assert value == 0.0 and math.copysign(1.0, value) == -1.0  # type: ignore[arg-type]


def test_negative_zero_is_written_as_zero(make_book: Book, tmp_path: Path) -> None:
    res = _run(tmp_path, _book(make_book))
    with res.results_csv.open(encoding="utf-8", newline="") as fh:
        rows = {r["output"]: r for r in csv.DictReader(fh)}
    # The value column; a reason's detail still names the engine's value as it was.
    for cell in ("Calc!B1", "Calc!B2", "Calc!B3"):
        assert rows[cell]["value"] == "0.0", rows[cell]
    assert res.rows_csv is not None
    with res.rows_csv.open(encoding="utf-8", newline="") as fh:
        assert [r["value"] for r in csv.DictReader(fh)] == ["0.0", "0.0", "0.0"]
    # The check set's stored 1 against the engine's -0.0: computed is written as 0.0.
    report = json.loads(res.trust_report.read_text(encoding="utf-8"))
    [mismatch] = report["check_against"]["mismatches"]
    assert mismatch["cell"] == "Calc!B1" and mismatch["stored"] == 1
    assert mismatch["computed"] == 0.0
    assert '"computed": -0.0' not in res.trust_report.read_text(encoding="utf-8")
    # ATAN2 over the engine's -0.0 is -pi where Excel stored pi: still a trust failure.
    failures = {f["cell"]: f["kind"] for f in report["failures"]}
    assert failures["Calc!C1"] == "silently_wrong"
    assert rows["Calc!C1"]["status"] == "refused"
