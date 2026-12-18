"""What IronCalc does with a function given several cells in an array context.

Excel computes a one-value function once per element when its argument is an array:
inside ``SUMPRODUCT`` (and the other always-array functions) and anywhere in an array
formula. The pattern scan (``patterns.py``) trusts the engine to do the same only for
the functions in ``ARRAY_SAFE``, and trusts a range handed to a function only when the
function is in ``TAKES_RANGE``. These tests hold both lists to the installed engine,
with the engine's own one-cell answers as the reference, so an engine change that
breaks one fails here instead of becoming a wrong number.
"""

from __future__ import annotations

from pathlib import Path

import openpyxl
import pytest
from openpyxl.worksheet.formula import ArrayFormula

ironcalc = pytest.importorskip("ironcalc")

from xl_marinade.calc.patterns import ARRAY_SAFE, TAKES_RANGE  # noqa: E402

_NUMS = [45291.25, 45000.5, 44000.75]
_TEXTS = ["P202312", "ab cd", "X1"]
_WEIGHTS = [10, 20, 30]

# One call per ARRAY_SAFE function: ``#`` is the argument that receives the array.
_SAFE_CALLS: dict[str, str] = {
    "ABS": "ABS(#)",
    "ATAN": "ATAN(#)",
    "COS": "COS(#)",
    "DATE": "DATE(2000,1,#)",
    "DAY": "DAY(#)",
    "DEGREES": "DEGREES(#)",
    "EVEN": "EVEN(#)",
    "EXACT": 'EXACT(#,"X1")*1',
    "EXP": "EXP(#/45291)",
    "FIND": 'FIND("1",#&"1")',
    "IF": "IF(#>45100,1,0)",
    "IFERROR": "IFERROR(#,0)",
    "IFNA": "IFNA(#,0)",
    "INT": "INT(#)",
    "ISBLANK": "ISBLANK(#)*1",
    "ISERROR": "ISERROR(#)*1",
    "LEFT": 'LEFT(#,2)="P2"',
    "LEN": "LEN(#)",
    "LN": "LN(#)",
    "LOG10": "LOG10(#)",
    "LOWER": 'LOWER(#)="x1"',
    "MID": 'MID(#,2,1)="b"',
    "MONTH": "MONTH(#)",
    "ODD": "ODD(#)",
    "POWER": "POWER(#/45000,2)",
    "RADIANS": "RADIANS(#)",
    "REPT": 'REPT(#,2)="X1X1"',
    "RIGHT": 'RIGHT(#,2)="12"',
    "SEARCH": 'SEARCH("1",#&"1")',
    "SIGN": "SIGN(#-45100)",
    "SIN": "SIN(#)",
    "SQRT": "SQRT(#)",
    "SUBSTITUTE": 'SUBSTITUTE(#,"P","")="202312"',
    "TAN": "TAN(#)",
    "TEXT": 'TEXT(#,"0")*1',
    "TRIM": 'TRIM(#)="X1"',
    "UPPER": 'UPPER(#)="X1"',
    "WEEKDAY": "WEEKDAY(#)",
    "YEAR": "YEAR(#)",
}
_TEXT_ARGS = {"EXACT", "LEFT", "LOWER", "MID", "REPT", "RIGHT", "SUBSTITUTE", "TRIM", "UPPER"}
_TEXT_ARGS |= {"FIND", "SEARCH", "LEN"}

# Functions that take a range as such: the answer must not depend on where the formula
# sits. ``#`` is the range.
_RANGE_CALLS: dict[str, str] = {
    "AVEDEV": "AVEDEV(#)",
    "CORREL": "CORREL(#,B1:B3)",
    "DEVSQ": "DEVSQ(#)",
    "GEOMEAN": "GEOMEAN(#)",
    "INDEX": "INDEX(#,2)",
    "LARGE": "LARGE(#,2)",
    "MODE": "MODE(#,#)",
    "OFFSET": "SUM(OFFSET(#,1,0,2,1))",
    "PERCENTILE": "PERCENTILE(#,0.5)",
    "QUARTILE": "QUARTILE(#,1)",
    "RANK": "RANK(45000.5,#)",
    "SMALL": "SMALL(#,2)",
    "SUMSQ": "SUMSQ(#)",
    "SUMX2MY2": "SUMX2MY2(#,B1:B3)",
    "TRANSPOSE": "SUM(TRANSPOSE(#))",
    "XLOOKUP": "XLOOKUP(45000.5,#,#)",
    "FORECAST": "FORECAST(45000,B1:B3,#)",
    "INTERCEPT": "INTERCEPT(B1:B3,#)",
    "MODE.SNGL": "_xlfn.MODE.SNGL(#,#)",
    "NETWORKDAYS": "NETWORKDAYS(44000,45300,#)",
    "PERCENTILE.EXC": "_xlfn.PERCENTILE.EXC(#,0.5)",
    "PERCENTILE.INC": "_xlfn.PERCENTILE.INC(#,0.5)",
    "QUARTILE.EXC": "_xlfn.QUARTILE.EXC(#,1)",
    "QUARTILE.INC": "_xlfn.QUARTILE.INC(#,1)",
    "RANK.AVG": "_xlfn.RANK.AVG(45000.5,#)",
    "RANK.EQ": "_xlfn.RANK.EQ(45000.5,#)",
    "SLOPE": "SLOPE(B1:B3,#)",
    "SUBTOTAL": "SUBTOTAL(9,#)",
}


def _float(text: str) -> float | str:
    if text in ("TRUE", "FALSE"):
        return 1.0 if text == "TRUE" else 0.0
    try:
        return float(text)
    except ValueError:
        return text


def _close(got: float | str, want: float) -> bool:
    return isinstance(got, float) and abs(got - want) <= 1e-9 * max(1.0, abs(want))


def _evaluate(path: Path, build: object) -> object:
    wb = openpyxl.Workbook()
    ws = wb.active
    for i in range(3):
        ws.cell(i + 1, 1, _NUMS[i])
        ws.cell(i + 1, 2, _WEIGHTS[i])
        ws.cell(i + 1, 3, _TEXTS[i])
    build(ws)  # type: ignore[operator]
    wb.save(path)
    model = ironcalc.load_from_xlsx(str(path), "en", "UTC")
    model.evaluate()
    return model


def test_array_safe_is_covered() -> None:
    assert set(_SAFE_CALLS) == set(ARRAY_SAFE)


@pytest.mark.parametrize("name", sorted(_SAFE_CALLS))
def test_array_safe_functions_compute_each_element(name: str, tmp_path: Path) -> None:
    call = _SAFE_CALLS[name]
    col = "C" if name in _TEXT_ARGS else "A"
    expr = f'({col}1:{col}3&"")' if col == "C" else f"({col}1:{col}3*1)"
    one = [call.replace("#", f"{col}{r}") for r in (1, 2, 3)]
    placements = {
        # A range in an array formula, an expression in SUMPRODUCT, and in an array formula.
        "array formula, range": ("array", call.replace("#", f"{col}1:{col}3")),
        "SUMPRODUCT, expression": ("plain", call.replace("#", expr)),
        "array formula, expression": ("array", call.replace("#", expr)),
        # The result handed on to another function stays an array.
        "SUMPRODUCT, inside IFERROR": ("plain", f"IFERROR({call.replace('#', expr)},-1)"),
    }

    def build(ws: object) -> None:
        for r, f in enumerate(one, start=11):
            ws.cell(r, 5, f"={f}")  # type: ignore[attr-defined]
        for r, (kind, inner) in enumerate(placements.values(), start=21):
            text = f"=SUMPRODUCT(({inner})*B1:B3)"
            ref = f"E{r}"
            ws[ref] = ArrayFormula(ref, text) if kind == "array" else text  # type: ignore[index]

    model = _evaluate(tmp_path / "safe.xlsx", build)
    refs = [_float(model.get_formatted_cell_value(0, r, 5)) for r in (11, 12, 13)]  # type: ignore[attr-defined]
    assert all(isinstance(v, float) for v in refs), refs
    want = sum(v * w for v, w in zip(refs, _WEIGHTS, strict=True))  # type: ignore[operator]
    for r, label in enumerate(placements, start=21):
        got = _float(model.get_formatted_cell_value(0, r, 5))  # type: ignore[attr-defined]
        assert _close(got, want), f"{name}, {label}: engine {got}, element by element {want}"


@pytest.mark.parametrize("name", sorted(_RANGE_CALLS))
def test_range_takers_read_the_whole_range_inside_sumproduct(name: str, tmp_path: Path) -> None:
    assert name in TAKES_RANGE
    call = _RANGE_CALLS[name].replace("#", "A1:A3")

    def build(ws: object) -> None:
        ws["E2"] = f"=SUMPRODUCT(({call})*B1:B3)"  # type: ignore[index]  # in line with A2
        ws["E21"] = f"=SUMPRODUCT(({call})*B1:B3)"  # type: ignore[index]
        ws["E31"] = f"=({call})*SUM(B1:B3)"  # type: ignore[index]

    model = _evaluate(tmp_path / "takes.xlsx", build)
    want = _float(model.get_formatted_cell_value(0, 31, 5))  # type: ignore[attr-defined]
    assert isinstance(want, float), want
    for row in (2, 21):
        got = _float(model.get_formatted_cell_value(0, row, 5))  # type: ignore[attr-defined]
        assert _close(got, want), f"{name} at row {row}: engine {got}, whole range {want}"


@pytest.mark.parametrize("call", ["SQRT(#)", "INT(#)", "YEAR(#)", "IFERROR(#,0)", "LEN(#)"])
def test_a_range_handed_to_a_one_value_function_in_sumproduct_is_intersected(
    call: str, tmp_path: Path
) -> None:
    # Why the scan refuses this shape outside an array formula: in line with the range
    # the engine reads one cell; Excel reads all three.
    inner = call.replace("#", "A1:A3")

    def build(ws: object) -> None:
        ws["E2"] = f"=SUMPRODUCT(({inner})*B1:B3)"  # type: ignore[index]
        for r in (1, 2, 3):
            ws[f"F{r}"] = f"={call.replace('#', f'A{r}')}"  # type: ignore[index]

    model = _evaluate(tmp_path / "plain.xlsx", build)
    refs = [_float(model.get_formatted_cell_value(0, r, 6)) for r in (1, 2, 3)]  # type: ignore[attr-defined]
    excel = sum(v * w for v, w in zip(refs, _WEIGHTS, strict=True))  # type: ignore[operator]
    intersected = refs[1] * sum(_WEIGHTS)  # type: ignore[operator]
    got = _float(model.get_formatted_cell_value(0, 2, 5))  # type: ignore[attr-defined]
    assert _close(got, intersected) and not _close(got, excel)  # type: ignore[arg-type]


@pytest.mark.parametrize(
    ("inner", "excel"),
    [
        # A1:A3 = 45291.25, 45000.5, 44000.75 and B1:B3 = 10, 20, 30.
        ("ROW(A1:A3)", 1 * 10 + 2 * 20 + 3 * 30),
        ("ROW(A1:A3)-ROW(A1)+1", 1 * 10 + 2 * 20 + 3 * 30),
        ("COLUMN(A1:A3)", 60),
        ("CHOOSE(1,A1:A3)", 45291.25 * 10 + 45000.5 * 20 + 44000.75 * 30),
        ("INDEX(A1:B3,0,1)", 45291.25 * 10 + 45000.5 * 20 + 44000.75 * 30),
        ("TRANSPOSE(TRANSPOSE(A1:A3))", 45291.25 * 10 + 45000.5 * 20 + 44000.75 * 30),
        # One criterion per element: SUMIF picks each row's own weight.
        ("SUMIF(A1:A3,A1:A3,B1:B3)/B1:B3", 60),
    ],
)
def test_range_arguments_directly_in_sumproduct(inner: str, excel: float, tmp_path: Path) -> None:
    def build(ws: object) -> None:
        ws["E2"] = f"=SUMPRODUCT(({inner})*B1:B3)"  # type: ignore[index]
        ws["E21"] = f"=SUMPRODUCT(({inner})*B1:B3)"  # type: ignore[index]

    model = _evaluate(tmp_path / "direct.xlsx", build)
    for row in (2, 21):
        got = _float(model.get_formatted_cell_value(0, row, 5))  # type: ignore[attr-defined]
        assert _close(got, excel), f"{inner} at row {row}: engine {got}, Excel {excel}"


@pytest.mark.parametrize(
    "inner",
    ["SQRT(INDEX(A1:B3,0,1))", "SQRT(TRANSPOSE(TRANSPOSE(A1:A3))*1)", "SQRT(CHOOSE(1,A1:A3*1))"],
)
def test_a_reference_function_inside_a_one_value_function_loses_the_array(
    inner: str, tmp_path: Path
) -> None:
    # Why the scan refuses these outside an array formula. Excel: sum of SQRT(A)*B.
    excel = sum(v**0.5 * w for v, w in zip(_NUMS, _WEIGHTS, strict=True))

    def build(ws: object) -> None:
        ws["E2"] = f"=SUMPRODUCT(({inner})*B1:B3)"  # type: ignore[index]
        ws["E21"] = f"=SUMPRODUCT(({inner})*B1:B3)"  # type: ignore[index]

    model = _evaluate(tmp_path / "lost.xlsx", build)
    got = [_float(model.get_formatted_cell_value(0, r, 5)) for r in (2, 21)]  # type: ignore[attr-defined]
    assert not any(_close(g, excel) for g in got), got
