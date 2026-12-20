"""A probe calc cannot place (inside an array formula) refuses a cell only where an
input reaches it: any other cell is the same for every policy, and the trust run
compares it with the value Excel stored."""

from __future__ import annotations

import re
from collections.abc import Callable
from pathlib import Path

import pytest

ironcalc = pytest.importorskip("ironcalc")

from tests.calc.conftest import F, patch_book  # noqa: E402
from tests.calc.test_run import _req, _results  # noqa: E402
from xl_marinade.calc import calc  # noqa: E402

Book = Callable[..., Path]

# Sums the amount under the heading for the year in F1 (20 when F1 = 2023).
_PICK = "SUM(IF(IFERROR(INT(LEFT($B$1:$D$1,4)),0)={year},$B$2:$D$2,0))"


def _book(make_book: Book, cells: dict[str, object], arrays: list[str]) -> Path:
    book = make_book(
        "arr",
        {
            "Inputs": {"A1": "x", "B1": 4},
            "Calc": {
                "B1": "2022 total",
                "C1": "2023 total",
                "D1": "2024 total",
                "B2": 10,
                "C2": 20,
                "D2": 30,
                "F1": 2023,
                **cells,
            },
        },
    )

    def edit(xml: str) -> str:
        for a1 in arrays:
            new = re.sub(rf'(<c r="{a1}"[^>]*>)<f>', rf'\1<f t="array" ref="{a1}">', xml, count=1)
            assert new != xml, a1
            xml = new
        return xml

    return patch_book(book, book.with_name("arr2.xlsx"), edit={"xl/worksheets/sheet2.xml": edit})


def _rows(
    tmp_path: Path, book: Path, outputs: list[str], policies: str
) -> dict[str, dict[str, str]]:
    imap = {"id_field": "id", "fields": {"x": "Inputs!B1"}}
    got = _results(calc(_req(tmp_path, book, policies, outputs=outputs, imap=imap)))
    return {out.split("!")[1]: row for (_, out), row in got.items()}


def test_an_array_formula_no_input_reaches_is_ok(make_book: Book, tmp_path: Path) -> None:
    book = _book(
        make_book,
        {"K1": F("=" + _PICK.format(year="$F$1"), 20), "L1": F("=K1+Inputs!B1", 24)},
        ["K1"],
    )
    got = _rows(tmp_path, book, ["Calc!K1", "Calc!L1"], "id,x\n1,5\n")
    assert (got["K1"]["status"], float(got["K1"]["value"])) == ("ok", 20.0), got["K1"]
    assert (got["L1"]["status"], float(got["L1"]["value"])) == ("ok", 25.0), got["L1"]


def test_an_array_formula_an_input_reaches_is_not_ok(make_book: Book, tmp_path: Path) -> None:
    """x = 5 looks for 2024 (30): the comparison went the other way from the stored
    run, and calc could not check it."""
    year = "($F$1+Inputs!$B$1-4)"
    book = _book(make_book, {"K1": F("=" + _PICK.format(year=year), 20)}, ["K1"])
    got = _rows(tmp_path, book, ["Calc!K1"], "id,x\n1,5\n")
    assert got["K1"]["status"] != "ok", got["K1"]
    assert "comparison not checked" in got["K1"]["reasons"], got["K1"]


def test_an_unreached_array_formula_the_engine_gets_wrong_is_refused(
    make_book: Book, tmp_path: Path
) -> None:
    """No probe vouches for it, but the trust run still compares it: stored 99 is not
    the 20 the engine computes, so it is refused for every policy."""
    book = _book(
        make_book,
        {"K1": F("=" + _PICK.format(year="$F$1"), 99), "L1": F("=K1+Inputs!B1", 103)},
        ["K1"],
    )
    got = _rows(tmp_path, book, ["Calc!L1"], "id,x\n1,5\n")
    assert got["L1"]["status"] == "refused", got["L1"]
    assert "silently_wrong@Calc!K1" in got["L1"]["reasons"], got["L1"]
