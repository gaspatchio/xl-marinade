"""Date text read as a date where a date function takes it.

Excel reads text such as ``"December 2023"`` or ``"31-12-2023"`` as a date when a date
function takes it (``YEAR``, ``EDATE``, ``DATEDIF``...). IronCalc reads only ISO
(``2023-12-31``) and US (``12/31/2023``) text, and gives ``#VALUE!`` for the rest. When
a date function's argument is a reference to a constant cell holding date text with
one reading, the engine copy (``prepare.py``) and the graph the probes are planned from
both get that argument as ISO text instead.

Every reading accepted here has one date, so a locale that reads the text differently
does not read it at all: Excel gives ``#VALUE!``. That error reaches the cell's stored
value only when every function around the call passes errors on, so only such calls
are swapped, and the trust run checks every rewritten cell against the value Excel stored.
A rewrite in a branch the stored inputs do not take is probed like any other branch.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Collection, Iterator
from datetime import date
from typing import TYPE_CHECKING

from xl_marinade.calc.formula_ast import function_name, parse_formula
from xl_marinade.calc.models import CellRef
from xl_marinade.core.parser import ASTNode, BinaryNode, FunctionNode, RefNode, UnaryNode

if TYPE_CHECKING:  # graph imports prepare, which imports this module
    from xl_marinade.calc.graph import WorkbookGraph

# Date functions and the argument positions that take a date.
DATE_ARGS: dict[str, frozenset[int]] = {
    "YEAR": frozenset({0}),
    "MONTH": frozenset({0}),
    "DAY": frozenset({0}),
    "WEEKDAY": frozenset({0}),
    "WEEKNUM": frozenset({0}),
    "ISOWEEKNUM": frozenset({0}),
    "EDATE": frozenset({0}),
    "EOMONTH": frozenset({0}),
    "DATEVALUE": frozenset({0}),
    "WORKDAY": frozenset({0}),
    "WORKDAY.INTL": frozenset({0}),
    "DATEDIF": frozenset({0, 1}),
    "YEARFRAC": frozenset({0, 1}),
    "DAYS": frozenset({0, 1}),
    "DAYS360": frozenset({0, 1}),
    "NETWORKDAYS": frozenset({0, 1}),
    "NETWORKDAYS.INTL": frozenset({0, 1}),
}

# English and Dutch month names and abbreviations.
_MONTH_NAMES: dict[str, int] = {
    name: i
    for i, names in enumerate(
        [
            ("january", "jan", "januari"),
            ("february", "feb", "februari"),
            ("march", "mar", "maart", "mrt"),
            ("april", "apr"),
            ("may", "mei"),
            ("june", "jun", "juni"),
            ("july", "jul", "juli"),
            ("august", "aug", "augustus"),
            ("september", "sep", "sept"),
            ("october", "oct", "oktober", "okt"),
            ("november", "nov"),
            ("december", "dec"),
        ],
        start=1,
    )
    for name in names
}
_MON = r"(?P<mon>[A-Za-z]+)\.?"
_YEAR = r"(?P<year>[0-9]{4})"
_DAY = r"(?P<day>[0-9]{1,2})"
# "December 2023", "Dec-2023"; "1 December 2023", "1-Dec-2023"; "December 1, 2023".
_NAMED = [
    re.compile(rf"{_MON}[ ./-]+{_YEAR}"),
    re.compile(rf"{_DAY}[ ./-]+{_MON}[ ./-]+{_YEAR}"),
    re.compile(rf"{_MON} +{_DAY}, *{_YEAR}"),
]
# Three numbers joined by one separator, with a four-digit year first or last.
_NUMERIC = re.compile(r"([0-9]{1,4})([/.-])([0-9]{1,2})\2([0-9]{1,4})")
_CALL = re.compile(r"(?<![\w.])(?:_xlfn\.)?(?P<name>[A-Za-z][\w.]*)\(", re.IGNORECASE)


def _date(year: int, month: int, day: int) -> date | None:
    if year < 1900:
        return None
    try:
        return date(year, month, day)
    except ValueError:
        return None


def read_date_text(text: str) -> date | None:
    """The one date ``text`` can mean; None when it is not date text, has no
    four-digit year, or could be more than one date.

    A month name (English or Dutch) with a four-digit year reads the same in every
    locale; without a day it is the first of the month. Numbers need a four-digit
    year, and a day over 12 or equal day and month to settle day-month order.
    """
    text = text.strip()
    for pattern in _NAMED:
        m = pattern.fullmatch(text)
        if m is None:
            continue
        month = _MONTH_NAMES.get(m.group("mon").lower())
        if month is None:
            return None
        day = int(m.groupdict().get("day") or 1)
        return _date(int(m.group("year")), month, day)
    m = _NUMERIC.fullmatch(text)
    if m is None:
        return None
    a, b, c = m.group(1), m.group(3), m.group(4)
    if len(a) == 4 and len(c) <= 2:
        return _date(int(a), int(b), int(c))
    if len(c) != 4 or len(a) > 2:
        return None
    readings = {d for d in (_date(int(c), int(b), int(a)), _date(int(c), int(a), int(b))) if d}
    return readings.pop() if len(readings) == 1 else None


def _arg_spans(formula: str, open_paren: int) -> list[tuple[int, int]] | None:
    """Start and end of each argument of the call whose ``(`` is at ``open_paren``;
    None when the call does not close."""
    spans: list[tuple[int, int]] = []
    depth = 0
    start = open_paren + 1
    i = start
    while i < len(formula):
        ch = formula[i]
        if ch in "\"'":
            close = formula.find(ch, i + 1)
            while close != -1 and formula[close + 1 : close + 2] == ch:
                close = formula.find(ch, close + 2)
            if close == -1:
                return None
            i = close + 1
            continue
        if ch in "({[":
            depth += 1
        elif ch in ")}]":
            if depth == 0:
                spans.append((start, i))
                return spans
            depth -= 1
        elif ch == "," and depth == 0:
            spans.append((start, i))
            start = i + 1
        i += 1
    return None


def _calls(formula: str) -> Iterator[re.Match[str]]:
    """Function-call openings outside string literals, quoted sheet names and the
    brackets of structured references (``T[YEAR(A1)]`` names a column)."""
    i = 0
    while i < len(formula):
        ch = formula[i]
        if ch == "[":
            depth = 0
            while i < len(formula):
                depth += {"[": 1, "]": -1}.get(formula[i], 0)
                i += 1
                if depth == 0:
                    break
            continue
        if ch in "\"'":
            close = formula.find(ch, i + 1)
            while close != -1 and formula[close + 1 : close + 2] == ch:
                close = formula.find(ch, close + 2)
            if close == -1:
                return
            i = close + 1
            continue
        m = _CALL.match(formula, i)
        if m is not None:
            yield m
            i = m.end()
            continue
        i += 1


def replace_date_args(formula: str, swaps: dict[str, str]) -> str:
    """``formula`` with every date argument of a :data:`DATE_ARGS` function that is
    exactly one of ``swaps``' references (case-insensitive) replaced by its text."""
    folded = {ref.casefold(): new for ref, new in swaps.items()}
    edits: list[tuple[int, int, str]] = []
    for m in _calls(formula):
        positions = DATE_ARGS.get(function_name(m.group("name")))
        if positions is None:
            continue
        spans = _arg_spans(formula, m.end() - 1)
        for i, (start, end) in enumerate(spans or []):
            new = folded.get(formula[start:end].strip().casefold())
            if i in positions and new is not None:
                edits.append((start, end, new))
    for start, end, new in sorted(edits, reverse=True):
        formula = formula[:start] + new + formula[end:]
    return formula


# Functions that pass an error in any argument they evaluate on to their result. Excel
# in a locale that does not read the date text gives #VALUE!; a swap is made only when
# every function around the date call is one of these (or a date function), so that
# error would reach the cell's stored value and the trust run would see the difference.
# Anything else may turn it into a value (IFERROR, ISNUMBER, COUNTIF criteria...).
_PASS_ERRORS = frozenset(
    {
        "IF",
        "CHOOSE",
        "AND",
        "OR",
        "NOT",
        "SUM",
        "PRODUCT",
        "MAX",
        "MIN",
        "AVERAGE",
        "ROUND",
        "ROUNDUP",
        "ROUNDDOWN",
        "INT",
        "TRUNC",
        "ABS",
        "MOD",
        "DATE",
        "TEXT",
        *DATE_ARGS,
    }
)


def _ref_cell(graph: WorkbookGraph, cell: CellRef, ref: str) -> CellRef | None:
    rects = graph.ref_rects(cell, ref)
    if len(rects) != 1:
        return None
    sheet, r1, c1, r2, c2 = rects[0]
    return CellRef(sheet, r1, c1) if (r1, c1) == (r2, c2) else None


def _date_refs(node: ASTNode, guarded: bool = False) -> Iterator[tuple[str, bool]]:
    """Each reference that is a date argument of a :data:`DATE_ARGS` call, and whether
    a function that may turn an error into a value (not in :data:`_PASS_ERRORS`)
    encloses the call."""
    if isinstance(node, FunctionNode):
        name = function_name(node.name)
        positions = DATE_ARGS.get(name, frozenset())
        inner = guarded or name not in _PASS_ERRORS
        for i, arg in enumerate(node.args):
            if i in positions and isinstance(arg, RefNode):
                yield arg.ref, guarded
            yield from _date_refs(arg, inner)
    elif isinstance(node, BinaryNode):
        yield from _date_refs(node.left, guarded)
        yield from _date_refs(node.right, guarded)
    elif isinstance(node, UnaryNode):
        yield from _date_refs(node.operand, guarded)


def date_text_swaps(
    graph: WorkbookGraph, *, inputs: Collection[CellRef], fixed: Callable[[CellRef], bool]
) -> dict[CellRef, dict[str, str]]:
    """Per formula cell, the references to replace in date arguments, with the ISO
    text (quoted, as a formula literal) to put in their place.

    A reference qualifies when it points at one cell that holds text
    :func:`read_date_text` reads, and every use of it as a date argument sits only under
    functions that pass errors on (:data:`_PASS_ERRORS`). The cell is a constant that
    is not an input (an input changes per policy), or a formula ``fixed`` proves gives
    the same value for every policy (:class:`~xl_marinade.calc.fixed.FixedCells`; a
    label built as ``=B10&" "&B9``). It is never a cell of an array formula's range
    (the graph must hold the arrays already).
    """
    out: dict[CellRef, dict[str, str]] = {}
    moving = set(inputs)
    for cell in graph.formula_cells():
        text = graph.formula(cell)
        if text is None or not any(f"{name}(" in text.upper() for name in DATE_ARGS):
            continue
        root = parse_formula(text)
        if root is None:
            continue
        uses = list(_date_refs(root))
        guarded = {ref.casefold() for ref, under_guard in uses if under_guard}
        swaps: dict[str, str] = {}
        for ref, _ in uses:
            if ref.casefold() in guarded:
                continue
            source = _ref_cell(graph, cell, ref)
            if source is None or source in moving or graph.array_anchor(source) is not None:
                continue
            stored = graph.stored(source)
            when = read_date_text(stored) if isinstance(stored, str) else None
            if when is None:
                continue
            if graph.formula(source) is not None and not fixed(source):
                continue
            swaps[ref] = f'"{when.isoformat()}"'
        if swaps:
            out[cell] = swaps
    return out
