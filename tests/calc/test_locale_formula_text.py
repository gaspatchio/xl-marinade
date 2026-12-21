"""FORMULATEXT stored by a non-English Excel is not a failure (#101).

Excel's ``FORMULATEXT`` gives the formula in Excel's display language: a Dutch Excel
stores ``=SOM(B1:B3)`` and ``=ALS(B1>0;1;2)`` where the file's formula, and the
engine's text, is ``=SUM(B1:B3)`` and ``=IF(B1>0,1,2)``. For a legacy (Ctrl+Shift+Enter)
array formula Excel adds braces: ``{=SUM(B1:B3*2)}``. When the engine's text is the
referenced cell's formula as the file stores it, the cell gets ``locale_formula_text``
(status ``uncertain``), not a failure; cells reading it are checked as usual.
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
from xl_marinade.calc.graph import WorkbookGraph  # noqa: E402
from xl_marinade.calc.models import CellRef, Reason, ReasonKind  # noqa: E402
from xl_marinade.calc.trust import TrustFailure, TrustResult, locale_formula_texts  # noqa: E402

Book = Callable[..., Path]


def _book(make_book: Book, tmp_path: Path) -> Path:
    cells = {
        "B1": 1,
        "B2": 2,
        "B3": 3,
        "A2": F("=SUM(B1:B3)", 6),
        "A3": F("=IF(B1>0,1,2)", 1),
        "E1": F("=SUM(B1:B3*2)", 12),
        # Dutch Excel's stored text.
        "C1": F("=FORMULATEXT(A2)", "=SOM(B1:B3)"),
        "C2": F("=FORMULATEXT(A3)", "=ALS(B1>0;1;2)"),
        # A legacy array formula: Excel adds braces.
        "C5": F("=FORMULATEXT(E1)", "{=SUM(B1:B3*2)}"),
        # Readers, checked as usual: =SOM(B1:B3) and =SUM(B1:B3) are both 11 long;
        # =ALS(B1>0;1;2) is 14, the engine's =IF(B1>0,1,2) 13.
        "D1": F("=LEN(C1)", 11),
        "D2": F("=LEN(C2)", 14),
        # Not a bare FORMULATEXT: the rule does not apply.
        "C8": F('=FORMULATEXT(A2)&""', "=SOM(B1:B3)"),
        # FORMULATEXT of a constant is #N/A in Excel and the engine.
        "C7": F("=FORMULATEXT(B1)", "#N/A"),
        # ... and Excel text there stays a failure: no formula to compare with.
        "C9": F("=FORMULATEXT(B2)", "=SOM(1)"),
    }
    base = make_book("locale", {"S": cells})

    def edit(xml: str) -> str:
        new = re.sub(r'(<c r="E1"[^>]*>)<f>', r'\1<f t="array" ref="E1">', xml, count=1)
        assert new != xml
        return new

    return patch_book(base, tmp_path / "locale_arr.xlsx", edit={"xl/worksheets/sheet1.xml": edit})


def _run(tmp: Path, book: Path, outputs: list[str]) -> CalcResult:
    (tmp / "p.csv").write_text("id,x\nP1,1\nP2,5\n", encoding="utf-8")
    (tmp / "m.json").write_text(
        json.dumps({"id_field": "id", "fields": {"x": "S!B1"}}), encoding="utf-8"
    )
    return calc(
        CalcRequest(
            workbook=book,
            policies=tmp / "p.csv",
            input_map=tmp / "m.json",
            out_dir=tmp / "out",
            outputs=outputs,
        )
    )


def test_localised_formulatext_is_uncertain_not_a_failure(make_book: Book, tmp_path: Path) -> None:
    outputs = ["S!C1", "S!C2", "S!C5", "S!D1", "S!D2", "S!C8", "S!C7", "S!C9"]
    res = _run(tmp_path, _book(make_book, tmp_path), outputs)
    report = json.loads(res.trust_report.read_text(encoding="utf-8"))
    locale = {r["cell"]: r["detail"] for r in report["locale_formula_text"]}
    assert locale == {
        "S!C1": "FORMULATEXT of S!A2: Excel shows the formula in its own language "
        "('=SOM(B1:B3)'); the engine gives the file's formula ('=SUM(B1:B3)')",
        "S!C2": "FORMULATEXT of S!A3: Excel shows the formula in its own language "
        "('=ALS(B1>0;1;2)'); the engine gives the file's formula ('=IF(B1>0,1,2)')",
        "S!C5": "FORMULATEXT of S!E1: Excel wraps a legacy array formula in braces "
        "('{=SUM(B1:B3*2)}'); the engine gives the file's formula ('=SUM(B1:B3*2)')",
    }
    failures = {f["cell"]: f["kind"] for f in report["failures"]}
    # Not failures, not roots; the reader D2 and the controls C8, C9 fail as before.
    assert failures == {
        "S!D2": "silently_wrong",
        "S!C8": "silently_wrong",
        "S!C9": "engine_error",  # the engine's #N/A where Excel holds text
    }
    assert {r["cell"] for r in report["failure_roots"]} == {"S!D2", "S!C8", "S!C9"}

    with res.results_csv.open(encoding="utf-8", newline="") as fh:
        rows = {(r["policy_id"], r["output"]): r for r in csv.DictReader(fh)}
    for pid in ("P1", "P2"):
        for cell in ("S!C1", "S!C2", "S!C5"):
            row = rows[(pid, cell)]
            assert row["status"] == "uncertain", row
            assert row["reasons"].startswith(f"locale_formula_text@{cell}:"), row
        # D1 reads C1 and reproduces: it carries C1's reason, nothing worse.
        d1 = rows[(pid, "S!D1")]
        assert (d1["value"], d1["status"]) == ("11.0", "uncertain")
        assert d1["reasons"].startswith("locale_formula_text@S!C1:"), d1
        # D2 reads C2 and does not reproduce: checked as usual, refused.
        d2 = rows[(pid, "S!D2")]
        assert d2["status"] == "refused", d2
        assert "silently_wrong@S!D2:stored 14.0, engine 13.0" in d2["reasons"], d2
        assert rows[(pid, "S!C8")]["status"] == "refused"
        assert rows[(pid, "S!C7")]["status"] == "ok"
        assert rows[(pid, "S!C9")]["status"] == "refused"
        assert "locale_formula_text" not in rows[(pid, "S!C9")]["reasons"]


def test_cells_reading_a_refused_cell_stay_counted(make_book: Book, tmp_path: Path) -> None:
    """A localised FORMULATEXT next to a cell that reads a refused one (#98): both are
    left out of ``share``."""
    cells = {
        "B1": 1,
        "A2": F("=SUM(B1,2)", 3),
        "C1": F("=FORMULATEXT(A2)", "=SOM(B1;2)"),
        "R1": F("=RAND()", 0.5),
        "R2": F("=R1+7", 7.5),
    }
    res = _run(tmp_path, make_book("both", {"S": cells}), ["S!C1", "S!R2"])
    report = json.loads(res.trust_report.read_text(encoding="utf-8"))
    assert [r["cell"] for r in report["locale_formula_text"]] == ["S!C1"]
    # Checked: A2 (reproduced) and R2 (reads the refused R1).
    counts = {k: report[k] for k in ("checked", "reproduced", "reads_refused", "share")}
    assert counts == {"checked": 2, "reproduced": 1, "reads_refused": 1, "share": 1.0}


class _Engine:
    """A stand-in engine: the value for each cell."""

    def __init__(self, values: dict[CellRef, object]) -> None:
        self._values = values

    def value(self, cell: CellRef) -> object:
        return self._values[cell]


def test_an_engine_text_other_than_the_file_formula_stays_a_failure(
    make_book: Book, ir_for: Callable[[Path], Path], tmp_path: Path
) -> None:
    graph = WorkbookGraph.from_ir(ir_for(_book(make_book, tmp_path)))
    c1 = CellRef("S", 1, 3)
    failure = TrustFailure(c1, Reason(ReasonKind.silently_wrong, c1, "stored, engine"))
    trust = TrustResult(1, 0, [failure])
    # The file's formula is SUM(B1:B3); an engine text of anything else is not the
    # display-language case.
    for text in ("=SUM(B1:B4)", "=SOM(B1:B3)", 6.0):
        got, locale = locale_formula_texts(_Engine({c1: text}), graph, trust)  # type: ignore[arg-type]
        assert locale == {} and got.failures == [failure], text
    # Spacing and case are not differences.
    got, locale = locale_formula_texts(_Engine({c1: "= sum(B1:B3)"}), graph, trust)  # type: ignore[arg-type]
    assert list(locale) == [c1] and got.failures == [] and got.checked == 0
