"""Static scan for formulas that match Excel on the stored inputs only by luck.

A formula found here is refused even when the engine reproduces its stored value:
an approximate lookup over unsorted keys, an implicit intersection, a random or
clock function, a circular reference or a data table can agree with Excel on one
set of inputs and silently disagree on the next. When in doubt the scan refuses.
"""

from __future__ import annotations

import re
from collections import defaultdict
from collections.abc import Callable, Collection, Iterator
from dataclasses import dataclass, field
from datetime import date
from typing import Literal

from loguru import logger

from xl_marinade.calc.formula_ast import (
    ALWAYS_ARRAY,
    ENGINE_LACKS,
    ERROR_CODES,
    SHEET,
    STRUCTURED,
    UNKNOWN,
    function_name,
    literal,
    parse_formula,
    sign,
)
from xl_marinade.calc.graph import NameDef, StoredValue, WorkbookGraph
from xl_marinade.calc.models import CellRef, Reason, ReasonKind, _col_to_number
from xl_marinade.core.levels_cycles import detect_cycles
from xl_marinade.core.parser import (
    ASTNode,
    BinaryNode,
    FunctionNode,
    RefNode,
    UnaryNode,
)
from xl_marinade.errors import CalcInputError

UNSORTED = "approximate lookup on unsorted column"
MIXED = "approximate lookup on mixed text and numbers"
NON_RANGE = "approximate lookup on a non-range table"
WHOLE_LINE = "approximate lookup on whole column"
IMPLICIT = "implicit intersection on multi-cell name"
IMPLICIT_RANGE = "implicit intersection on multi-cell range"
NAME_FORMULA = "name holds a formula"
CIRCULAR = "circular reference"
DATA_TABLE = "data table"
UNPARSEABLE = "unparseable formula"
NOT_HELD = "external reference not held"
INPUT_KEYS = "approximate lookup on input-dependent keys"
RELATIVE_NAME = "name with a relative reference"
ENGINE_LACKS_PREFIX = "function IronCalc does not implement: "

_MAX_ROW = 1_048_576
_MAX_COL = 16_384
_RANDOM = frozenset({"RAND", "RANDBETWEEN", "RANDARRAY"})
_CLOCK = frozenset({"TODAY", "NOW"})
# Text keys made only of these characters sort the same in Python and in Excel's
# collation (which ignores hyphens/apostrophes, puts ``_`` before digits and files
# accented letters beside their base letter).
_SAFE_TEXT = re.compile(r"^[a-z0-9 ]*$")

_CELL_RANGE = re.compile(
    rf"^(?:(?P<s1>{SHEET})!)?\$?(?P<c1>[A-Za-z]{{1,3}})\$?(?P<r1>[0-9]+)"
    rf"(?::(?:(?P<s2>{SHEET})!)?\$?(?P<c2>[A-Za-z]{{1,3}})\$?(?P<r2>[0-9]+))?$"
)
_COL_RANGE = re.compile(
    rf"^(?:(?P<s1>{SHEET})!)?\$?(?P<c1>[A-Za-z]{{1,3}}):"
    rf"(?:(?P<s2>{SHEET})!)?\$?(?P<c2>[A-Za-z]{{1,3}})$"
)
_ROW_RANGE = re.compile(
    rf"^(?:(?P<s1>{SHEET})!)?\$?(?P<r1>[0-9]+):(?:(?P<s2>{SHEET})!)?\$?(?P<r2>[0-9]+)$"
)

Order = Literal["asc", "desc"]
Axis = Literal["col", "row", "auto"]

# (sheet, r1, c1, r2, c2)
_Rect = tuple[str, int, int, int, int]


def _unquote(sheet: str) -> str:
    if len(sheet) >= 2 and sheet.startswith("'") and sheet.endswith("'"):
        return sheet[1:-1].replace("''", "'")
    return sheet


def _walk(root: ASTNode) -> Iterator[tuple[ASTNode, bool]]:
    """Every node with a flag: True when no implicit intersection can apply to it.

    That is a node directly a function argument, or anywhere inside the arguments
    of a function that array-evaluates in every Excel version (``SUMPRODUCT``...).
    """
    stack: list[tuple[ASTNode, bool, bool]] = [(root, False, False)]
    while stack:
        node, direct, in_array = stack.pop()
        yield node, direct or in_array
        if isinstance(node, FunctionNode):
            inner = in_array or function_name(node.name) in ALWAYS_ARRAY
            stack.extend((arg, True, inner) for arg in reversed(node.args))
        elif isinstance(node, BinaryNode):
            stack.extend([(node.right, False, in_array), (node.left, False, in_array)])
        elif isinstance(node, UnaryNode):
            stack.append((node.operand, False, in_array))


def _lookup_spec(name: str, args: list[ASTNode]) -> tuple[ASTNode, Axis, set[Order]] | None:
    """For an approximate lookup: its key table, key axis and required orders."""
    if name in {"VLOOKUP", "HLOOKUP"} and len(args) >= 2:
        if len(args) >= 4 and sign(literal(args[3])) == 0:
            return None
        return args[1], ("col" if name == "VLOOKUP" else "row"), {"asc"}
    if name == "MATCH" and len(args) >= 2:
        direction = 1 if len(args) < 3 else sign(literal(args[2]))
        if direction == 0:
            return None
        orders: set[Order] = (
            {"asc", "desc"} if direction is None else {"asc" if direction > 0 else "desc"}
        )
        return args[1], "auto", orders
    if name == "LOOKUP" and len(args) >= 2:
        return args[1], "auto", {"asc"}
    search_at = {"XLOOKUP": 5, "XMATCH": 3}.get(name)
    if search_at is not None and len(args) >= 2:
        if len(args) <= search_at:
            return None
        mode = literal(args[search_at])
        if mode in (2, 2.0):
            return args[1], "auto", {"asc"}
        if mode in (-2, -2.0):
            return args[1], "auto", {"desc"}
        if mode is UNKNOWN or isinstance(mode, str):
            return args[1], "auto", {"asc", "desc"}
    return None


def _same_sheet(m: re.Match[str], default: str) -> str | None:
    sheet = _unquote(m.group("s1")) if m.group("s1") else default
    second = m.group("s2")
    if second is not None and _unquote(second) != sheet:
        return None
    return sheet


@dataclass(slots=True)
class _Scan:
    """Per-scan state: the graph plus caches, so copied-down formulas stay cheap."""

    graph: WorkbookGraph
    as_of: date | None
    names: dict[tuple[str, str], NameDef | None] = field(default_factory=dict)
    lookups: dict[tuple[str, str, Axis, frozenset[Order]], str | None] = field(default_factory=dict)
    calls: dict[str, set[CellRef]] = field(default_factory=dict)
    """Function names as written, each with the cells that call it, for the engine to be
    asked about."""


def _multi_cell(ref: str, default_sheet: str) -> bool:
    parsed = _ref_rect(ref, default_sheet)
    if parsed is None:
        return False
    _sheet, r1, c1, r2, c2 = parsed[0]
    return (r1, c1) != (r2, c2)


def _name_def(scan: _Scan, cell: CellRef, ref: str) -> NameDef | None:
    """The definition ``ref`` (``name`` or ``Sheet!name``) reads in ``cell``'s formula,
    resolved from ``cell``'s sheet as Excel does; None if it is not a name."""
    key = (cell.sheet, ref)
    if key not in scan.names:
        scan.names[key] = scan.graph.lookup_name(ref, cell.sheet)
    return scan.names[key]


def _multi_cell_name(found: NameDef) -> bool:
    """True for a name over more than one cell (a whole column or row always is)."""
    if found.whole or len(found.rects) > 1:
        return True
    return any((r1, c1) != (r2, c2) for _s, r1, c1, r2, c2 in found.rects)


def _ref_rect(ref: str, default_sheet: str) -> tuple[_Rect, bool] | None:
    """A cell, range, whole-column or whole-row reference as a rectangle.

    The flag is True for whole columns/rows. None for anything else (names,
    structured references, references spanning two sheets).
    """
    if (m := _CELL_RANGE.match(ref)) is not None:
        sheet = _same_sheet(m, default_sheet)
        if sheet is None:
            return None
        r1, c1 = int(m.group("r1")), _col_to_number(m.group("c1"))
        r2 = int(m.group("r2")) if m.group("r2") else r1
        c2 = _col_to_number(m.group("c2")) if m.group("c2") else c1
        return (sheet, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)), False
    if (m := _COL_RANGE.match(ref)) is not None:
        sheet = _same_sheet(m, default_sheet)
        if sheet is None:
            return None
        a, b = sorted((_col_to_number(m.group("c1")), _col_to_number(m.group("c2"))))
        return (sheet, 1, a, _MAX_ROW, b), True
    if (m := _ROW_RANGE.match(ref)) is not None:
        sheet = _same_sheet(m, default_sheet)
        if sheet is None:
            return None
        a, b = sorted((int(m.group("r1")), int(m.group("r2"))))
        return (sheet, a, 1, b, _MAX_COL), True
    return None


def _contains(rect: _Rect, cell: CellRef) -> bool:
    sheet, r1, c1, r2, c2 = rect
    return cell.sheet == sheet and r1 <= cell.row <= r2 and c1 <= cell.col <= c2


def _refers_to_self(scan: _Scan, cell: CellRef, ref: str) -> bool:
    """True when the reference covers the formula's own cell (the IR drops self-edges)."""
    found = _name_def(scan, cell, ref)
    if found is not None:
        return found.kind == "cells" and any(_contains(r, cell) for r in found.rects)
    parsed = _ref_rect(ref, cell.sheet)
    return parsed is not None and _contains(parsed[0], cell)


def _table_cells(scan: _Scan, cell: CellRef, ref: str) -> tuple[_Rect, list[CellRef]] | None:
    """The table's bounding rectangle and the cells to read; None if not a plain range."""
    graph = scan.graph
    found = _name_def(scan, cell, ref)
    if found is not None:
        if found.kind != "cells" or not found.rects:
            return None
        if found.whole:
            if len(found.rects) != 1:
                return None
            # A whole column/row name: the IR's range edges list every stored cell read.
            inside = [p for p in graph.precedents(cell) if _contains(found.rects[0], p)]
            return found.rects[0], sorted(inside)
        named = graph.name_cells(ref, cell.sheet)
        rows = [c.row for c in named]
        cols = [c.col for c in named]
        rect = (named[0].sheet, min(rows), min(cols), max(rows), max(cols))
        area = (rect[3] - rect[1] + 1) * (rect[4] - rect[2] + 1)
        if len({c.sheet for c in named}) != 1 or len(named) != area:
            return None
        return rect, named

    parsed = _ref_rect(ref, cell.sheet)
    if parsed is None:
        return None
    rect, whole = parsed
    if whole:
        # Whole columns/rows: the IR's range edges already list every stored cell read.
        inside = [p for p in graph.precedents(cell) if _contains(rect, p)]
        return rect, sorted(inside)
    sheet, r1, c1, r2, c2 = rect
    corner = CellRef(sheet, r2, c2).a1().rpartition("!")[2]
    try:
        return rect, graph.resolve_target(f"{CellRef(sheet, r1, c1).a1()}:{corner}")
    except CalcInputError:
        return None


def _key_cells(rect: _Rect, cells: list[CellRef], axis: Axis) -> list[CellRef]:
    _sheet, r1, c1, r2, c2 = rect
    if axis == "auto":
        # LOOKUP/MATCH on a 2-D table search the first row when it is wider than tall.
        axis = "row" if (c2 - c1) > (r2 - r1) else "col"
    if axis == "col":
        return sorted((c for c in cells if c.col == c1), key=lambda c: c.row)
    return sorted((c for c in cells if c.row == r1), key=lambda c: c.col)


def _kind(value: StoredValue) -> str:
    if isinstance(value, bool):
        return "bool"
    if isinstance(value, float):
        return "number"
    if isinstance(value, str) and value in ERROR_CODES:
        return "error"
    return "text"


def _ordered(values: list[float | str | bool], order: Order) -> bool:
    pairs = zip(values, values[1:], strict=False)
    if order == "asc":
        return all(a <= b for a, b in pairs)  # type: ignore[operator]
    return all(a >= b for a, b in pairs)  # type: ignore[operator]


def _key_problem(graph: WorkbookGraph, keys: list[CellRef], orders: set[Order]) -> str | None:
    values = [v for c in keys if (v := graph.stored(c)) is not None and v != ""]
    kinds = {_kind(v) for v in values}
    if "error" in kinds:
        return UNSORTED
    if len(kinds) > 1:
        return MIXED
    norm: list[float | str | bool] = [v.casefold() if isinstance(v, str) else v for v in values]
    if any(isinstance(v, str) and not _SAFE_TEXT.match(v) for v in norm):
        return UNSORTED
    if all(_ordered(norm, order) for order in orders):
        return None
    return UNSORTED


def _lookup_problem(
    scan: _Scan, cell: CellRef, table: ASTNode, axis: Axis, orders: set[Order]
) -> str | None:
    """Why an approximate lookup over ``table`` is unsafe; None when its keys are sorted."""
    if not isinstance(table, RefNode):
        return NON_RANGE
    # Whole-column tables read the same IR cells from any formula on the sheet.
    key = (cell.sheet, table.ref, axis, frozenset(orders))
    if key in scan.lookups:
        return scan.lookups[key]
    parsed = _ref_rect(table.ref, cell.sheet)
    found = _name_def(scan, cell, table.ref)
    if (parsed is not None and parsed[1]) or (found is not None and found.whole):
        # IronCalc 0.9.1's approximate MATCH over a whole column/row returns the last
        # row (1048576) where Excel returns the last key at or below the value.
        scan.lookups[key] = WHOLE_LINE
        return WHOLE_LINE
    resolved = _table_cells(scan, cell, table.ref)
    problem = (
        NON_RANGE
        if resolved is None
        else _key_problem(scan.graph, _key_cells(resolved[0], resolved[1], axis), orders)
    )
    scan.lookups[key] = problem
    return problem


_PER_CELL = frozenset({"DATEDIF", "DATEVALUE", "FORMULATEXT", "N", "UNICODE"})
"""Functions IronCalc answers ``#N/IMPL!`` for when an argument covers several cells,
where Excel computes each cell (in an array context) or the one in line with the
formula."""
_RANK = frozenset({"RANK", "RANK.EQ", "RANK.AVG"})


_ONE_VALUE = frozenset(
    {
        "AND",
        "AREAS",
        "AVERAGE",
        "AVERAGEA",
        "AVERAGEIF",
        "AVERAGEIFS",
        "COLUMNS",
        "CONCAT",
        "CONCATENATE",
        "COUNT",
        "COUNTA",
        "COUNTBLANK",
        "COUNTIF",
        "COUNTIFS",
        "IRR",
        "MAX",
        "MAXA",
        "MAXIFS",
        "MEDIAN",
        "MIN",
        "MINA",
        "MINIFS",
        "NPV",
        "OR",
        "PRODUCT",
        "ROWS",
        "STDEV",
        "STDEV.P",
        "STDEV.S",
        "SUM",
        "SUMIF",
        "SUMIFS",
        "SUMPRODUCT",
        "TEXTJOIN",
        "VAR",
        "VAR.P",
        "VAR.S",
        "XOR",
    }
)
"""Functions that reduce the ranges they are given to one value, so a range inside them
does not reach the call around them."""
_LOOKUPS = frozenset({"HLOOKUP", "LOOKUP", "MATCH", "VLOOKUP", "XMATCH"})
_LET_PARAMETER = "_XLPM."

ARRAY_SAFE = frozenset(
    {
        "ABS",
        "ATAN",
        "COS",
        "DATE",
        "DAY",
        "DEGREES",
        "EVEN",
        "EXACT",
        "EXP",
        "FIND",
        "IF",
        "IFERROR",
        "IFNA",
        "INT",
        "ISBLANK",
        "ISERROR",
        "LEFT",
        "LEN",
        "LN",
        "LOG10",
        "LOWER",
        "MID",
        "MONTH",
        "ODD",
        "POWER",
        "RADIANS",
        "REPT",
        "RIGHT",
        "SEARCH",
        "SIGN",
        "SIN",
        "SQRT",
        "SUBSTITUTE",
        "TAN",
        "TEXT",
        "TRIM",
        "UPPER",
        "WEEKDAY",
        "YEAR",
    }
)
"""One-value functions IronCalc computes once per element of an array argument, as
Excel does. Any other one-value function given an array answers ``#VALUE!``,
``#N/IMPL!`` or a single value (``ISNUMBER`` answers FALSE), and an error handler
around it turns that into a plausible number. Held to the engine by
``tests/calc/test_array_context.py``."""


def _every(i: int) -> bool:
    return True


def _first(i: int) -> bool:
    return i == 0


def _criteria_ranges(i: int) -> bool:
    # SUMIFS(sum, range1, criterion1, range2, criterion2...) and MAXIFS, MINIFS, AVERAGEIFS
    return i == 0 or i % 2 == 1


_RANGE_ARGS: dict[str, Callable[[int], bool]] = {
    "AVEDEV": _every,
    "AVERAGEIF": lambda i: i in (0, 2),
    "AVERAGEIFS": _criteria_ranges,
    "CHOOSE": lambda i: i >= 1,
    "COLUMN": _first,
    "COLUMNS": _first,
    "CORREL": lambda i: i in (0, 1),
    "COUNTBLANK": _first,
    "COUNTIF": _first,
    "COUNTIFS": lambda i: i % 2 == 0,
    "DEVSQ": _every,
    "GEOMEAN": _every,
    "HLOOKUP": lambda i: i == 1,
    "INDEX": _first,
    "IRR": _first,
    "LARGE": _first,
    "LET": _every,
    "LOOKUP": lambda i: i in (1, 2),
    "MATCH": lambda i: i == 1,
    "MAXIFS": _criteria_ranges,
    "MINIFS": _criteria_ranges,
    "FORECAST": lambda i: i in (1, 2),
    "INTERCEPT": lambda i: i in (0, 1),
    "MODE": _every,
    "MODE.SNGL": _every,
    "NETWORKDAYS": lambda i: i == 2,
    "NPV": lambda i: i >= 1,
    "OFFSET": _first,
    "PERCENTILE": _first,
    "PERCENTILE.EXC": _first,
    "PERCENTILE.INC": _first,
    "QUARTILE": _first,
    "QUARTILE.EXC": _first,
    "QUARTILE.INC": _first,
    "RANK": lambda i: i == 1,
    "RANK.AVG": lambda i: i == 1,
    "RANK.EQ": lambda i: i == 1,
    "ROW": _first,
    "ROWS": _first,
    "SLOPE": lambda i: i in (0, 1),
    "SMALL": _first,
    "SUBTOTAL": lambda i: i >= 1,
    # The criterion too: IronCalc computes SUMIF once per criterion, as Excel does.
    "SUMIF": lambda i: i in (0, 1, 2),
    "SUMIFS": _criteria_ranges,
    "SUMSQ": _every,
    "SUMX2MY2": lambda i: i in (0, 1),
    "TEXTJOIN": lambda i: i >= 2,
    "VLOOKUP": lambda i: i == 1,
    "XLOOKUP": lambda i: i in (1, 2),
    "XMATCH": lambda i: i == 1,
}
"""For a function that takes a range, the arguments that take it. Another argument
given an array is computed per element by Excel and is checked like the argument of a
one-value function."""

TAKES_RANGE = frozenset(_RANGE_ARGS) | _ONE_VALUE | _LOOKUPS | ALWAYS_ARRAY
"""Functions that read a range given to them as a whole, wherever the formula sits."""


def _takes_range_at(name: str, i: int) -> bool:
    rule = _RANGE_ARGS.get(name)
    if rule is not None:
        return rule(i)
    # A function that reduces its arguments to one value folds an array in any of them.
    return name in ALWAYS_ARRAY or name in _ONE_VALUE


def _covers_cells(scan: _Scan, cell: CellRef, arg: ASTNode) -> bool:
    """True when ``arg`` may hand the function around it more than one cell: a
    reference or name over several cells, a table column, or a LET/LAMBDA parameter
    (which can be bound to one), reached through operators and functions that keep
    their shape."""
    stack = [arg]
    while stack:
        node = stack.pop()
        if isinstance(node, RefNode):
            if node.ref.upper().startswith(_LET_PARAMETER) or _table_columns(node.ref):
                return True
            definition = _name_def(scan, cell, node.ref)
            if definition is not None:
                if definition.kind == "cells" and _multi_cell_name(definition):
                    return True
            elif _multi_cell(node.ref, cell.sheet):
                return True
        elif isinstance(node, FunctionNode):
            stack.extend(_shape_args(node))
        elif isinstance(node, BinaryNode):
            stack.extend([node.left, node.right])
        elif isinstance(node, UnaryNode):
            stack.append(node.operand)
    return False


def _shape_args(node: FunctionNode) -> list[ASTNode]:
    """The arguments whose shape can become the shape of ``node``'s result.

    A reducing function (``SUM``, ``COUNT``...) returns one value whatever it is given.
    ``INDEX`` returns one cell only when its row and column are literal non-zero
    numbers; row or column 0, or one computed at run time, can return a whole column or
    row. A lookup returns one value per lookup value, so its first argument passes its
    shape through. Any other function may keep the shape of all its arguments.
    """
    name = function_name(node.name)
    if name == "INDEX":
        picks = node.args[1:]
        fixed = all(
            isinstance(v, int | float) and not isinstance(v, bool) and v != 0
            for v in (literal(a) for a in picks)
        )
        return [] if picks and fixed else node.args
    if name in _LOOKUPS:
        return node.args[:1]
    return [] if name in _ONE_VALUE else node.args


def _range_ref(scan: _Scan, cell: CellRef, arg: ASTNode) -> bool:
    """True when ``arg`` is written as a reference to more than one cell."""
    if not isinstance(arg, RefNode) or arg.ref.upper().startswith(_LET_PARAMETER):
        return False
    definition = _name_def(scan, cell, arg.ref)
    if definition is not None:
        return definition.kind == "cells" and _multi_cell_name(definition)
    return _multi_cell(arg.ref, cell.sheet)


def _shape_gap(scan: _Scan, cell: CellRef, name: str, args: list[ASTNode]) -> str | None:
    """A call the engine knows but answers ``#N/IMPL!`` for with these arguments, where
    Excel computes a value; None when the shape is not one of those."""
    if name == "SHEETS" and args:
        return "SHEETS with a reference"
    if name in _RANK and len(args) >= 2 and not _range_ref(scan, cell, args[1]):
        # IronCalc ranks only within a range written as such.
        written = isinstance(args[1], RefNode) and not args[1].ref.upper().startswith(
            _LET_PARAMETER
        )
        return f"{name} over a single cell" if written else f"{name} over a computed reference"
    if name in _PER_CELL and any(_covers_cells(scan, cell, a) for a in args):
        return f"{name} over a range"
    return None


def _call_reasons(scan: _Scan, cell: CellRef, node: FunctionNode, seen: frozenset[str]) -> set[str]:
    """Why a call in ``cell``'s formula cannot be computed as Excel would: a function
    the engine lacks, a shape it answers ``#N/IMPL!`` for, a random or clock function.

    A defined name called like a function (one holding a LAMBDA) is the workbook's
    own: its body gets every check a formula in this cell gets (:func:`_tree_reasons`),
    instead of asking the engine (a scratch model has none of the workbook's names).
    ``seen`` stops a name that calls itself.
    """
    found: set[str] = set()
    definition = _name_def(scan, cell, node.name)
    if definition is None:
        scan.calls.setdefault(node.name, set()).add(cell)
    elif definition.kind == "formula" and definition.name.upper() not in seen:
        body = parse_formula(definition.text) if definition.text else None
        if body is None:
            found.add(UNPARSEABLE)
        else:
            found |= _tree_reasons(scan, cell, body, seen | {definition.name.upper()})
    name = function_name(node.name)
    gap = _shape_gap(scan, cell, name, node.args)
    if gap is not None:
        found.add(f"{ENGINE_LACKS_PREFIX}{gap}")
    if name in ENGINE_LACKS:
        # The engine's #NAME? is an Excel error code: an error handler around the
        # call turns it into a plausible value no trust run can tell from Excel's.
        found.add(f"{ENGINE_LACKS_PREFIX}{name}")
    if name in _RANDOM:
        found.add(name)
    if name in _CLOCK and scan.as_of is None:
        found.add(name)
    return found


def _array_calls(root: ASTNode, array_cell: bool) -> Iterator[FunctionNode]:
    """The calls Excel evaluates in an array context: every call in an array formula,
    and every call inside the arguments of an always-array function (``SUMPRODUCT``...)."""
    stack: list[tuple[ASTNode, bool]] = [(root, array_cell)]
    while stack:
        node, in_array = stack.pop()
        if isinstance(node, FunctionNode):
            if in_array:
                yield node
            inner = in_array or function_name(node.name) in ALWAYS_ARRAY
            stack.extend((arg, inner) for arg in node.args)
        elif isinstance(node, BinaryNode):
            stack.extend([(node.left, in_array), (node.right, in_array)])
        elif isinstance(node, UnaryNode):
            stack.append((node.operand, in_array))


def _array_call_reasons(
    scan: _Scan, cell: CellRef, node: FunctionNode, array_cell: bool
) -> set[str]:
    """Why a call Excel evaluates in an array context cannot be trusted to the engine.

    An argument Excel computes per element (any argument of a one-value function, or a
    non-range argument of a function that takes a range) is checked when it covers
    several cells. Outside an array formula IronCalc reads it by implicit intersection
    unless it is an array the engine computed (:func:`_intersected`). A one-value
    function outside ``ARRAY_SAFE`` given an array answers an error or a single value
    in either kind of cell.
    """
    name = function_name(node.name)
    if name in _PER_CELL:
        return set()  # refused already, as "NAME over a range"
    found: set[str] = set()
    for i, arg in enumerate(node.args):
        if _takes_range_at(name, i):
            continue
        if not _covers_cells(scan, cell, arg):
            continue
        problem = None if array_cell else _intersected(scan, cell, arg)
        if problem is not None:
            found.add(problem)
        elif name not in ARRAY_SAFE:
            found.add(f"{ENGINE_LACKS_PREFIX}{name} over an array")
    return found


def _table_columns(ref: str) -> bool:
    """True for a structured reference that can cover several cells (``T[x]``,
    ``T[[#Data],[x]:[y]]``); False for one row of the table (``T[@x]``)."""
    if not STRUCTURED.match(ref) or ref.count("[") != ref.count("]"):
        return False
    inner = ref[ref.index("[") :].lower()
    return "@" not in inner and "#this row" not in inner


def _intersected(scan: _Scan, cell: CellRef, arg: ASTNode) -> str | None:
    """The implicit-intersection reason when IronCalc, outside an array formula, reads
    ``arg`` as one cell where Excel computes each element; None when it does not.

    The engine computes arithmetic and comparisons over ranges, and the functions in
    ``ARRAY_SAFE``, element by element. A range written as the argument (also behind a
    sign or a percent), and a reference or array returned by another function
    (``INDEX(r,0,1)``, ``CHOOSE``, ``TRANSPOSE``) anywhere in it, it reads in line with
    the formula.
    """
    top = arg
    while isinstance(top, UnaryNode):
        top = top.operand
    if isinstance(top, RefNode):
        if _table_columns(top.ref):
            return IMPLICIT_RANGE
        if not _range_ref(scan, cell, top):
            return None
        return IMPLICIT if _name_def(scan, cell, top.ref) is not None else IMPLICIT_RANGE
    stack: list[ASTNode] = [top]
    while stack:
        node = stack.pop()
        if isinstance(node, BinaryNode):
            stack.extend([node.left, node.right])
        elif isinstance(node, UnaryNode):
            stack.append(node.operand)
        elif isinstance(node, FunctionNode):
            name = function_name(node.name)
            if name not in ARRAY_SAFE and _covers_cells(scan, cell, node):
                return IMPLICIT_RANGE
    return None


def _formula_reasons(scan: _Scan, cell: CellRef, text: str) -> set[str]:
    root = parse_formula(text)
    if root is None:
        return {UNPARSEABLE}
    return _tree_reasons(scan, cell, root, frozenset())


def _tree_reasons(scan: _Scan, cell: CellRef, root: ASTNode, seen: frozenset[str]) -> set[str]:
    """The refused patterns in a parsed formula of ``cell``, or in the body of a
    LAMBDA name it calls (``seen`` holds the names being scanned)."""
    found: set[str] = set()
    array_cell = scan.graph.is_array_formula(cell)
    array_calls = {id(call) for call in _array_calls(root, array_cell)}
    for node, exempt in _walk(root):
        if isinstance(node, RefNode):
            if _refers_to_self(scan, cell, node.ref):
                found.add(CIRCULAR)
            definition = _name_def(scan, cell, node.ref)
            kind = definition.kind if definition is not None else None
            if kind == "external":
                # A name over another workbook's cells: the engine copy holds no cached
                # value for it, so off the stored inputs it can only be wrong.
                found.add(NOT_HELD)
            elif kind == "formula":
                found.add(NAME_FORMULA)
            if definition is not None and definition.relative:
                # Excel reads it relative to this cell; the engine reads the stored text.
                found.add(f"{RELATIVE_NAME}: {definition.name}")
            if exempt or array_cell:
                continue
            if definition is not None:
                if kind == "cells" and _multi_cell_name(definition):
                    found.add(IMPLICIT)
            elif _multi_cell(node.ref, cell.sheet):
                found.add(IMPLICIT_RANGE)
            continue
        if not isinstance(node, FunctionNode):
            continue
        found |= _call_reasons(scan, cell, node, seen)
        if id(node) in array_calls:
            found |= _array_call_reasons(scan, cell, node, array_cell)
        name = function_name(node.name)
        spec = _lookup_spec(name, node.args)
        if spec is None:
            continue
        problem = _lookup_problem(scan, cell, *spec)
        if problem is not None:
            found.add(problem)
    return found


def _cycle_cells(graph: WorkbookGraph) -> set[CellRef]:
    """Formula cells on a circular reference (self-references included)."""
    formulas = set(graph.formula_cells())
    succ: dict[CellRef, set[CellRef]] = {
        c: {p for p in graph.precedents(c) if p in formulas} for c in formulas
    }
    pred: dict[CellRef, set[CellRef]] = defaultdict(set)
    for c, ps in succ.items():
        for p in ps:
            pred[p].add(c)
    # Trim cells with no in- or out-edge left: they cannot be on a cycle. This keeps
    # the (recursive) Tarjan input small on long acyclic projection chains.
    alive = set(formulas)
    queue = [c for c in alive if not succ[c] or not pred[c]]
    while queue:
        c = queue.pop()
        if c not in alive:
            continue
        alive.discard(c)
        for n in succ[c] | pred[c]:
            succ[n].discard(c)
            pred[n].discard(c)
            if n in alive and (not succ[n] or not pred[n]):
                queue.append(n)
    if not alive:
        return set()
    ids = {c.a1(): c for c in alive}
    edges = sorted((c.a1(), p.a1()) for c in alive for p in succ[c])
    try:
        cycles = detect_cycles(sorted(ids), edges)
    except RecursionError:
        logger.warning("cycle scan too deep; refusing all {} cells left after trimming", len(ids))
        return alive
    return {ids[b] for cyc in cycles for b in cyc.bindings}


def input_dependent_lookups(
    graph: WorkbookGraph, inputs: set[CellRef]
) -> dict[CellRef, list[Reason]]:
    """Approximate lookups whose key cells change with the mapped inputs.

    The scan checks key order on the stored values only; keys computed from an input
    can be sorted for one policy and not the next, so such a lookup is refused.
    Returns ``refused_pattern`` reasons like :func:`scan_patterns`.
    """
    moving = set(graph.downstream(inputs))
    scan = _Scan(graph, None)
    found: dict[CellRef, list[Reason]] = {}
    # A lookup over moving keys reads them, so it is downstream of the inputs too.
    for cell in sorted(c for c in moving if graph.formula(c) is not None):
        root = parse_formula(graph.formula(cell) or "")
        if root is None:
            continue
        for node, _exempt in _walk(root):
            if not isinstance(node, FunctionNode):
                continue
            spec = _lookup_spec(function_name(node.name), node.args)
            if spec is None or not isinstance(spec[0], RefNode):
                continue
            resolved = _table_cells(scan, cell, spec[0].ref)
            if resolved is None:
                continue
            if any(k in moving for k in _key_cells(resolved[0], resolved[1], spec[1])):
                found[cell] = [Reason(ReasonKind.refused_pattern, cell, INPUT_KEYS)]
                break
    return found


def scan_patterns(
    graph: WorkbookGraph,
    *,
    as_of: date | None,
    data_table_cells: list[CellRef],
    engine_lacks: Callable[[Collection[str]], frozenset[str]] | None = None,
) -> dict[CellRef, list[Reason]]:
    """Find cells whose formulas must be refused even when they reproduce.

    ``engine_lacks`` is asked once about every function name the formulas call and
    returns those the installed engine cannot compute (``engine.functions_engine_lacks``);
    each call to one is refused by name, as :data:`ENGINE_LACKS` is. Without it only
    that fixed list is used.

    Returns a map from cell to its ``refused_pattern`` reasons (root = the cell),
    sorted and without duplicates; cells with no reason are absent.
    """
    scan = _Scan(graph, as_of)
    details: dict[CellRef, set[str]] = defaultdict(set)
    for cell in graph.formula_cells():
        text = graph.formula(cell)
        if text is None:
            continue
        found = _formula_reasons(scan, cell, text)
        if found:
            details[cell].update(found)
    if engine_lacks is not None and scan.calls:
        # The engine's #NAME? or #N/IMPL! is an error value: an error handler around
        # the call turns it into a plausible value on every input.
        lacking = engine_lacks(set(scan.calls))
        for raw, cells in scan.calls.items():
            name = function_name(raw)
            if name in lacking:
                for cell in cells:
                    details[cell].add(f"{ENGINE_LACKS_PREFIX}{name}")
    for cell in _cycle_cells(graph):
        details[cell].add(CIRCULAR)
    for cell in data_table_cells:
        details[cell].add(DATA_TABLE)
    return {
        cell: sorted(
            (Reason(ReasonKind.refused_pattern, cell, d) for d in details[cell]),
            key=lambda r: (r.kind, r.root or CellRef("", 0, 0), r.detail),
        )
        for cell in sorted(details)
    }
