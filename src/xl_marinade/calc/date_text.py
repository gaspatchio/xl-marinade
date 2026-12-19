"""Date text read as a date where a date function takes it.

Excel reads text such as ``"December 2023"`` or ``"31-12-2023"`` as a date when a date
function takes it (``YEAR``, ``EDATE``, ``DATEDIF``...). IronCalc reads only ISO
(``2023-12-31``) and US (``12/31/2023``) text, and gives ``#VALUE!`` for the rest. When
a date function's argument is a reference to a constant cell holding date text with
one reading, the engine copy gets that argument as ISO text instead. The trust run
still checks every rewritten cell against the value Excel stored, so a reading Excel
did not make (a locale that reads the text differently, or not at all) fails there.
"""

from __future__ import annotations

import re
from collections.abc import Collection, Iterator
from datetime import date

from xl_marinade.calc.formula_ast import function_name, iter_nodes, parse_formula
from xl_marinade.calc.graph import WorkbookGraph
from xl_marinade.calc.models import CellRef
from xl_marinade.core.parser import FunctionNode, RefNode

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
    """Function-call openings outside string literals and quoted sheet names."""
    i = 0
    while i < len(formula):
        ch = formula[i]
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


def _ref_cell(graph: WorkbookGraph, cell: CellRef, ref: str) -> CellRef | None:
    rects = graph.ref_rects(cell, ref)
    if len(rects) != 1:
        return None
    sheet, r1, c1, r2, c2 = rects[0]
    return CellRef(sheet, r1, c1) if (r1, c1) == (r2, c2) else None


def date_text_rewrites(graph: WorkbookGraph, *, inputs: Collection[CellRef]) -> dict[CellRef, str]:
    """Formula cells to set in the engine, with the formula (without ``=``) that reads
    their date text as ISO text.

    Only a reference to a constant text cell that is not an input (inputs change per
    policy) and that :func:`read_date_text` reads is replaced. Array formulas are left
    alone: setting one cell would break the array.
    """
    out: dict[CellRef, str] = {}
    moving = set(inputs)
    for cell in graph.formula_cells():
        text = graph.formula(cell)
        if text is None or graph.array_anchor(cell) is not None or graph.is_array_formula(cell):
            continue
        if not any(f"{name}(" in text.upper() for name in DATE_ARGS):
            continue
        root = parse_formula(text)
        if root is None:
            continue
        swaps: dict[str, str] = {}
        for node in iter_nodes(root):
            if not isinstance(node, FunctionNode):
                continue
            positions = DATE_ARGS.get(function_name(node.name), frozenset())
            for i, arg in enumerate(node.args):
                if i not in positions or not isinstance(arg, RefNode):
                    continue
                source = _ref_cell(graph, cell, arg.ref)
                if source is None or source in moving or graph.formula(source) is not None:
                    continue
                stored = graph.stored(source)
                if not isinstance(stored, str) or stored.startswith("#"):
                    continue
                when = read_date_text(stored)
                if when is not None:
                    swaps[arg.ref] = f'"{when.isoformat()}"'
        if swaps:
            new = replace_date_args(text, swaps)
            if new != text:
                out[cell] = new
    return out
