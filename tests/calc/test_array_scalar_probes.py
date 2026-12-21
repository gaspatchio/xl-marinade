"""Probes inside an array formula over parts that are provably one value (#102).

Every probe inside an array formula used to go unplaced, so a one-cell array formula
that reads an input was never ``ok``. A probe is now placed when every part it lifts is
one value that computes the same in an array formula as at the top level: constants,
one-cell references, operators and the functions of ``ARRAY_SCALAR_FUNCTIONS`` (a plain
range only where the function reads it whole). Element-wise parts (``C1:C3>=x``) stay
unplaced.

The admitted set is pinned two ways: every function has a sample here, and for every
sample the engine gives the same value in a plain cell, a legacy (Ctrl+Shift+Enter)
array cell and a dynamic array cell, for several inputs. Excel computes a function of
one-value arguments the same in both contexts by definition; the test pins that the
engine does too.
"""

from __future__ import annotations

import csv
import json
import math
import re
from collections.abc import Callable
from pathlib import Path

import pytest

pytest.importorskip("ironcalc")

from tests.calc.conftest import F, patch_book  # noqa: E402
from xl_marinade.calc import CalcRequest, CalcResult, calc  # noqa: E402
from xl_marinade.calc.engine import Engine  # noqa: E402
from xl_marinade.calc.formula_ast import parse_formula  # noqa: E402
from xl_marinade.calc.graph import WorkbookGraph  # noqa: E402
from xl_marinade.calc.models import CellRef  # noqa: E402
from xl_marinade.calc.prepare import prepare_engine_copy  # noqa: E402
from xl_marinade.calc.probes import ARRAY_SCALAR_FUNCTIONS, _Planner  # noqa: E402

Book = Callable[..., Path]

# One sample per admitted function, over Inp!B1 (the input), text in B2, a date in B3,
# an empty B4, a sorted column D1:D3 with values E1:E3, and a sorted row G1:I1 over
# G2:I2.
SAMPLES: dict[str, str] = {
    "SUM": "SUM(Inp!D1:D3,Inp!B1)",
    "AVERAGE": "AVERAGE(Inp!D1:D3)+Inp!B1",
    "MIN": "MIN(Inp!D1:D3,Inp!B1)",
    "MAX": "MAX(Inp!D1:D3,Inp!B1)",
    "COUNT": "COUNT(Inp!D1:D3)+Inp!B1",
    "COUNTA": "COUNTA(Inp!D1:D3)+Inp!B1",
    "PRODUCT": "PRODUCT(Inp!D1:D3)*Inp!B1",
    "AND": "AND(Inp!D1:D3,Inp!B1>2)",
    "OR": "OR(Inp!B1>5,Inp!B4)",
    "ABS": "ABS(Inp!B1-10)",
    "ROUND": "ROUND(Inp!B1/3,2)",
    "ROUNDUP": "ROUNDUP(Inp!B1/3,1)",
    "ROUNDDOWN": "ROUNDDOWN(Inp!B1/3,1)",
    "INT": "INT(Inp!B1/3)",
    "TRUNC": "TRUNC(Inp!B1/3,1)",
    "MOD": "MOD(Inp!B1,3)",
    "POWER": "POWER(Inp!B1,2)",
    "SQRT": "SQRT(Inp!B1)",
    "EXP": "EXP(Inp!B1/10)",
    "LN": "LN(Inp!B1)",
    "LOG10": "LOG10(Inp!B1)",
    "SIGN": "SIGN(Inp!B1-5)",
    "IF": "IF(Inp!B1>5,Inp!B1*2,Inp!B1*3)",
    "IFERROR": "IFERROR(1/(Inp!B1-7),-1)",
    "IFNA": "IFNA(MATCH(Inp!B1,Inp!D1:D3,0),0)",
    "NOT": "NOT(Inp!B1>5)",
    "CHOOSE": "CHOOSE(MOD(Inp!B1,3)+1,10,20,30)",
    "ISNUMBER": "ISNUMBER(Inp!B1)",
    "ISBLANK": "ISBLANK(Inp!B4)",
    "ISERROR": "ISERROR(1/(Inp!B1-7))",
    "ISNA": "ISNA(MATCH(Inp!B1,Inp!D1:D3,0))",
    "ISTEXT": "ISTEXT(Inp!B2)",
    "LEN": "LEN(Inp!B2)+Inp!B1",
    "LEFT": "LEFT(Inp!B2,Inp!B1)",
    "RIGHT": "RIGHT(Inp!B2,2)",
    "MID": "MID(Inp!B2,2,Inp!B1)",
    "UPPER": "UPPER(Inp!B2)",
    "LOWER": "LOWER(Inp!B2)",
    "TRIM": "TRIM(Inp!B2)",
    "VALUE": "VALUE(Inp!B1)+1",
    "TEXT": 'TEXT(Inp!B1,"0.00")',
    "CONCATENATE": 'CONCATENATE(Inp!B2,"-",Inp!B1)',
    "DATE": "DATE(2020,1,Inp!B1)",
    "YEAR": "YEAR(Inp!B3+Inp!B1*100)",
    "MONTH": "MONTH(Inp!B3+Inp!B1*10)",
    "DAY": "DAY(Inp!B3+Inp!B1)",
    "EDATE": "EDATE(Inp!B3,Inp!B1)",
    "EOMONTH": "EOMONTH(Inp!B3,Inp!B1)",
    "VLOOKUP": "VLOOKUP(Inp!B1,Inp!D1:E3,2,TRUE)",
    "HLOOKUP": "HLOOKUP(Inp!B1,Inp!G1:I2,2,TRUE)",
    "MATCH": "MATCH(Inp!B1,Inp!D1:D3,1)",
    "COUNTIF": 'COUNTIF(Inp!D1:D3,">"&Inp!B1)',
    "SUMIF": 'SUMIF(Inp!D1:D3,">"&Inp!B1,Inp!E1:E3)',
    "AVERAGEIF": 'AVERAGEIF(Inp!D1:D3,">"&Inp!B1,Inp!E1:E3)',
}

INP: dict[str, object] = {
    "B1": 7,
    "B2": " abc ",
    "B3": 45000,
    "D1": 2,
    "D2": 5,
    "D3": 9,
    "E1": 10,
    "E2": 20,
    "E3": 30,
    "G1": 2,
    "H1": 5,
    "I1": 9,
    "G2": 10,
    "H2": 20,
    "I2": 30,
}


def test_every_admitted_function_has_a_sample() -> None:
    assert set(SAMPLES) == set(ARRAY_SCALAR_FUNCTIONS)


# Not one value: the engine gives #VALUE! in a plain cell and 1 in an array cell. The
# control shows the array cells really are computed in array context.
_CONTROL = "LEN(Inp!D1:D3)"


def _context_book(make_book: Book, tmp_path: Path) -> tuple[Path, list[str]]:
    # Row i: A = plain, B = legacy array, C = dynamic array, each the same sample.
    names = sorted(SAMPLES)
    calc_cells: dict[str, object] = {}
    for i, name in enumerate([*names, _CONTROL], 1):
        for col in "ABC":
            calc_cells[f"{col}{i}"] = F("=" + SAMPLES.get(name, name), 0)
    base = make_book("context", {"Inp": INP, "Calc": calc_cells})

    def edit(xml: str) -> str:
        for i in range(1, len(names) + 2):
            for col, cm in (("B", ""), ("C", ' cm="1"')):
                a1 = f"{col}{i}"
                pat = re.compile(rf'(<c r="{a1}")([^>]*>)<f>')
                assert pat.search(xml), a1
                xml = pat.sub(
                    lambda m, a1=a1, cm=cm: f'{m.group(1)}{cm}{m.group(2)}<f t="array" ref="{a1}">',
                    xml,
                    count=1,
                )
        return xml

    book = patch_book(base, tmp_path / "context_arr.xlsx", edit={"xl/worksheets/sheet2.xml": edit})
    return book, names


def _same(a: object, b: object) -> bool:
    if isinstance(a, float) and isinstance(b, float):
        return a == b or (math.isnan(a) and math.isnan(b))
    return type(a) is type(b) and a == b


@pytest.mark.parametrize("x", [7, 3, 9, 1, 12])
def test_the_engine_gives_the_same_value_in_array_context(
    make_book: Book, tmp_path: Path, x: int
) -> None:
    book, names = _context_book(make_book, tmp_path)
    copy = prepare_engine_copy(book, tmp_path / "e.xlsx", as_of=None)
    eng = Engine.load(copy.path)
    eng.set_value(CellRef("Inp", 1, 2), float(x))
    eng.evaluate()
    for i, name in enumerate(names, 1):
        plain, cse, dyn = (eng.value(CellRef("Calc", i, c)) for c in (1, 2, 3))
        assert plain is not None and plain != "", (name, plain)
        assert _same(plain, cse), (name, x, plain, cse)
        assert _same(plain, dyn), (name, x, plain, dyn)
    row = len(names) + 1
    plain, cse, dyn = (eng.value(CellRef("Calc", row, c)) for c in (1, 2, 3))
    assert not _same(plain, cse) and not _same(plain, dyn), (plain, cse, dyn)


def test_every_sample_passes_the_scalar_test(
    make_book: Book, ir_for: Callable[[Path], Path], tmp_path: Path
) -> None:
    book, _names = _context_book(make_book, tmp_path)
    planner = _Planner(WorkbookGraph.from_ir(ir_for(book)), cap=10)
    planner.cell = CellRef("Calc", 1, 2)
    for name, text in SAMPLES.items():
        root = parse_formula("=" + text)
        assert root is not None and planner._scalar(root), name


@pytest.mark.parametrize(
    "text",
    [
        "Inp!D1:D3>=Inp!B1",  # element-wise comparison
        "SUM(Inp!D1:D3*Inp!B1)",  # an aggregate over an array expression
        "INDEX(Inp!D1:D3,1)",  # can return a reference or an array
        "ROW(Inp!D1:D3)",
        "ROW()",
        "TRANSPOSE(Inp!D1:D3)",
        "OFFSET(Inp!D1,0,0,2,1)",
        "SUMPRODUCT(Inp!D1:D3)",
        "Inp!D1:D3",
        "Rng*2",  # a name over a range
        "RAND()",
        "TODAY()",
        "LEFT(Inp!D1:D3,1)",
        "VLOOKUP(Inp!D1:D3,Inp!D1:E3,2,TRUE)",  # a lookup value that is a range
        'DAY("December 2023")',  # date text the engine may read differently
        'YEAR("1-"&Inp!B2)',
        "A0*2",  # a name spelled like a cell off the grid
    ],
)
def test_parts_that_are_not_one_value_are_refused(
    make_book: Book, ir_for: Callable[[Path], Path], tmp_path: Path, text: str
) -> None:
    book = make_book("neg", {"Inp": INP, "Calc": {"A1": 1}}, names={"Rng": "Inp!$D$1:$D$3"})
    planner = _Planner(WorkbookGraph.from_ir(ir_for(book)), cap=10)
    planner.cell = CellRef("Calc", 1, 1)
    root = parse_formula("=" + text)
    assert root is not None and not planner._scalar(root), text


# -- end to end: an array formula is checked like the same formula without braces ----


DATA = {"A1": "x", "B1": 7, "C1": 1, "C2": 2, "C3": 3, "D1": 10, "D2": 20, "D3": 30}


def _run(
    tmp: Path, book: Path, policies: str, outputs: list[str]
) -> dict[tuple[str, str], dict[str, str]]:
    (tmp / "p.csv").write_text(policies, encoding="utf-8")
    imap = {"id_field": "id", "fields": {"x": "S!B1"}}
    (tmp / "m.json").write_text(json.dumps(imap), encoding="utf-8")
    res: CalcResult = calc(
        CalcRequest(
            workbook=book,
            policies=tmp / "p.csv",
            input_map=tmp / "m.json",
            out_dir=tmp / "out",
            outputs=outputs,
            probe_cap=1_000_000,
        )
    )
    with res.results_csv.open(encoding="utf-8", newline="") as fh:
        return {(r["policy_id"], r["output"]): r for r in csv.DictReader(fh)}


def _as_array(book: Path, cells: dict[str, str], dynamic: bool) -> Path:
    """Each anchor -> its range, as a legacy or dynamic array formula."""

    def edit(xml: str) -> str:
        cm = ' cm="1"' if dynamic else ""
        for a1, rng in cells.items():
            pat = re.compile(rf'(<c r="{a1}")([^>]*>)<f>')
            assert pat.search(xml), a1
            xml = pat.sub(
                lambda m, rng=rng: f'{m.group(1)}{cm}{m.group(2)}<f t="array" ref="{rng}">',
                xml,
                count=1,
            )
        return xml

    name = book.with_name(f"{book.stem}_{'dyn' if dynamic else 'cse'}.xlsx")
    return patch_book(book, name, edit={"xl/worksheets/sheet1.xml": edit})


# Stored x = 7. P1 is the stored input, P2 takes another branch or lookup row.
SCALAR_SHAPES = [
    ("IF(B1>5,B1*2,B1*3)", 14.0),
    ("ROUND(B1/3,2)", 2.33),
    ("INDEX(D1:D3,MATCH(B1/7,C1:C3,0))", 10.0),
    ("SUM(OFFSET(D1,0,0,B1/7+1,1))", 30.0),
    ('B1&"-"&SUM(D1:D3)', "7-60"),
    ("IF(ISNUMBER(MATCH(B1,C1:C3,0)),1,2)*B1", 14.0),
]


@pytest.mark.parametrize(("formula", "stored"), SCALAR_SHAPES)
@pytest.mark.parametrize("dynamic", [False, True], ids=["legacy", "dynamic"])
def test_an_array_formula_over_one_value_is_checked_like_a_plain_one(
    make_book: Book, tmp_path: Path, formula: str, stored: object, dynamic: bool
) -> None:
    cells = {**DATA, "E1": F("=" + formula, stored), "F1": F("=E1", stored)}
    plain = make_book("plain", {"S": cells})
    array = _as_array(plain, {"E1": "E1"}, dynamic)
    policies = "id,x\nP1,7\nP2,14\nP3,2\n"
    (tmp_path / "p").mkdir()
    (tmp_path / "a").mkdir()
    want = _run(tmp_path / "p", plain, policies, ["S!E1", "S!F1"])
    got = _run(tmp_path / "a", array, policies, ["S!E1", "S!F1"])
    for key, row in want.items():
        assert (got[key]["value"], got[key]["status"], got[key]["reasons"]) == (
            row["value"],
            row["status"],
            row["reasons"],
        ), (key, row, got[key])
    assert got[("P1", "S!E1")]["status"] == "ok"


def test_a_copied_array_formula_over_one_value_is_probed(make_book: Book, tmp_path: Path) -> None:
    # E1:E3 = {IF(B1>5,D1:D3*2,D1:D3)}: the condition is one value for every element.
    # Stored x = 7: 20, 40, 60. x = 7 again is ok; x = 2 takes the FALSE arm, which the
    # trust run never took: 10, 20, 30, unverified_path, not unplaced.
    cells = {**DATA, "E1": F("=IF(B1>5,D1:D3*2,D1:D3)", 20.0), "E2": 0, "E3": 0}
    base = make_book("copied", {"S": cells})

    def edit(xml: str) -> str:
        xml = re.sub(r'(<c r="E1"[^>]*>)<f>', r'\1<f t="array" ref="E1:E3">', xml, count=1)
        for a1, v in (("E2", 40.0), ("E3", 60.0)):
            xml = re.sub(
                rf'<c r="{a1}"[^>]*>.*?</c>', f'<c r="{a1}"><v>{v!r}</v></c>', xml, flags=re.S
            )
        return xml

    book = patch_book(base, tmp_path / "copied_arr.xlsx", edit={"xl/worksheets/sheet1.xml": edit})
    rows = _run(tmp_path, book, "id,x\nP1,7\nP2,2\n", ["S!E1:E3"])
    assert [rows[("P1", f"S!E{i}")]["status"] for i in (1, 2, 3)] == ["ok"] * 3
    assert [rows[("P2", f"S!E{i}")]["value"] for i in (1, 2, 3)] == ["10.0", "20.0", "30.0"]
    for i in (1, 2, 3):
        row = rows[("P2", f"S!E{i}")]
        assert row["status"] == "unverified_path", row
        assert row["reasons"].startswith("unexercised_branch@S!E1:IF #0 took 'FALSE'"), row


ELEMENT_WISE = [
    # (formula, stored, status, a reason it keeps)
    (
        "SUM(IF(C1:C3>=B1/7,D1:D3*B1,0))",
        420.0,
        "uncertain",
        "not_checked_path@S!E1:branch not checked",
    ),
    ("ROUND(SUM(D1:D3*B1)/9,2)", 46.67, "uncertain", "not_checked_value@S!E1:rounding not checked"),
    (
        'SUM(IF(LEFT(C1:C3&"",1)="1",D1:D3))*B1',
        70.0,
        "refused",
        "refused_pattern@S!E1:number-to-text not checked",
    ),
]


@pytest.mark.parametrize(("formula", "stored", "status", "reason"), ELEMENT_WISE)
@pytest.mark.parametrize("dynamic", [False, True], ids=["legacy", "dynamic"])
def test_element_wise_parts_stay_unplaced(
    make_book: Book,
    tmp_path: Path,
    formula: str,
    stored: object,
    status: str,
    reason: str,
    dynamic: bool,
) -> None:
    cells = {**DATA, "E1": F("=" + formula, stored)}
    book = _as_array(make_book("ew", {"S": cells}), {"E1": "E1"}, dynamic)
    rows = _run(tmp_path, book, "id,x\nP1,7\nP2,14\n", ["S!E1"])
    for pid in ("P1", "P2"):
        row = rows[(pid, "S!E1")]
        assert row["status"] == status, row
        assert reason in row["reasons"], row
