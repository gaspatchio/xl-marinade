"""Cells calc can prove give the same value for every policy.

A cell is fixed when no policy can change it or anything it reads. calc does not
trust the graph's edges for this: they miss reads with no edge (names, ``OFFSET``,
``INDIRECT``, ``CELL``, ``LAMBDA``), reads of empty cells past a sheet's used rows, and
cells a dynamic array spills into for some policies only. Instead each formula on the
way is read from its text, and a cell is fixed only when every formula upstream of it
uses plain A1 references (a cell, a range, a whole column or row on a known sheet) and
functions on :data:`PURE` (no clock, no randomness, no reference built from a value,
nothing read outside the ranges written), no range holds an input, and no range meets
the cells a dynamic array may spill into. Anything else is not fixed, which is always
the safe answer.

A fixed cell's branches and comparisons go the way they went in the trust run, for
every policy. Its value is the one the trust run computed, which matches Excel's only
within ``--tolerance``: a caller that drops a check on the strength of it must also
see the engine give Excel's value exactly.
"""

from __future__ import annotations

import re
from collections.abc import Collection

from xl_marinade.calc.formula_ast import function_name, iter_nodes, parse_formula
from xl_marinade.calc.graph import WorkbookGraph, _parse_rect, _parse_whole
from xl_marinade.calc.models import CellRef
from xl_marinade.core.parser import BinaryNode, ConstNode, FunctionNode, RefNode, UnaryNode

_Rect = tuple[str, int, int, int, int]
_LAST_ROW = 1_048_576
_LAST_COL = 16_384

# Functions whose result depends only on their arguments, and that read only the
# ranges written as arguments. Left out on purpose: the clock and randomness (TODAY,
# NOW, RAND...), references built from values (OFFSET, INDIRECT, and INDEX used as a
# range end, which parses as another function), CELL, INFO and GETPIVOTDATA (no
# edges), LET and LAMBDA (names), SUMIF, AVERAGEIF and LOOKUP (they widen a short
# range to the size of another), the *IFS functions (IronCalc widens a short criteria
# range where Excel gives #VALUE!), TABLE, and dynamic arrays (they spill).
PURE = frozenset(
    {
        *"SUM SUMPRODUCT PRODUCT SUMSQ IF IFERROR IFNA IFS AND OR NOT XOR".split(),
        *"INT ROUND ROUNDUP ROUNDDOWN TRUNC ABS SIGN MOD QUOTIENT POWER SQRT EXP LN".split(),
        *"LOG LOG10 PI MIN MAX MINA MAXA AVERAGE AVERAGEA MEDIAN LARGE SMALL".split(),
        *"COUNT COUNTA COUNTBLANK COUNTIF".split(),
        *"LEN LEFT RIGHT MID TEXT VALUE TRIM UPPER LOWER PROPER CONCATENATE CONCAT".split(),
        *"TEXTJOIN FIND SEARCH SUBSTITUTE REPLACE REPT EXACT T N CHAR CODE".split(),
        *"YEAR MONTH DAY DATE EDATE EOMONTH DATEDIF WEEKDAY YEARFRAC DAYS".split(),
        *"INDEX MATCH VLOOKUP HLOOKUP XLOOKUP XMATCH CHOOSE ROW COLUMN ROWS COLUMNS".split(),
        *"ISNUMBER ISTEXT ISBLANK ISERROR ISERR ISNA ISLOGICAL NA TRUE FALSE".split(),
    }
)
_OPERATORS = frozenset({"+", "-", "*", "/", "^", "&", "=", "<>", "<", ">", "<=", ">=", "%"})
# A cell, range, whole column or whole row, on this sheet or a named one: no names,
# no external workbook, no 3-D span, no table, no spill reference.
_SHEET = r"(?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!"
_A1 = r"\$?[A-Za-z]{1,3}\$?[0-9]+"
_PLAIN = re.compile(
    rf"^(?:{_SHEET})?(?:{_A1}(?::{_A1})?|\$?[A-Za-z]{{1,3}}:\$?[A-Za-z]{{1,3}}|\$?[0-9]+:\$?[0-9]+)$"
)


def _meets(a: _Rect, b: _Rect) -> bool:
    return a[0] == b[0] and a[1] <= b[3] and b[1] <= a[3] and a[2] <= b[4] and b[2] <= a[4]


class FixedCells:
    """``fixed(cell)``: True when calc can prove ``cell`` is the same for every policy
    (see the module docstring). ``moving`` are the cells policies set (inputs and the
    selector). Results are kept, so asking about many cells walks each one once."""

    def __init__(self, graph: WorkbookGraph, moving: Collection[CellRef]) -> None:
        self._graph = graph
        self._moving = frozenset(moving)
        self._memo: dict[CellRef, bool] = {}
        # Where a dynamic array may spill beyond the range Excel stored: below or right
        # of its anchor, to the sheet's end.
        self._spill: list[tuple[_Rect, _Rect]] = [
            (
                (a.anchor.sheet, a.anchor.row, a.anchor.col, _LAST_ROW, _LAST_COL),
                (a.anchor.sheet, a.anchor.row, a.anchor.col, a.last_row, a.last_col),
            )
            for a in graph.arrays()
            if a.dynamic
        ]

    def __call__(self, cell: CellRef) -> bool:
        memo = self._memo
        if cell in memo:
            return memo[cell]
        visiting: set[CellRef] = set()
        # Frames: (cell, the cells it reads still to check). Depth-first without
        # recursion: chains in a large model run thousands of cells deep.
        stack: list[tuple[CellRef, list[CellRef]]] = []

        def enter(c: CellRef) -> None:
            reads = self._reads(c)
            if reads is None:
                memo[c] = False
                return
            visiting.add(c)
            stack.append((c, reads))

        enter(cell)
        while stack:
            cur, todo = stack[-1]
            verdict: bool | None = None
            while todo:
                nxt = todo[-1]
                if nxt in memo:
                    todo.pop()
                    if not memo[nxt]:
                        verdict = False
                        break
                    continue
                if nxt in visiting:  # a cycle: calc cannot prove where it settles
                    verdict = False
                    break
                enter(nxt)
                break
            else:
                verdict = True
            if verdict is None:
                continue  # a child frame was pushed (or decided at once): look again
            memo[cur] = verdict
            visiting.discard(cur)
            stack.pop()
        return memo[cell]

    def _reads(self, cell: CellRef) -> list[CellRef] | None:
        """The formula cells ``cell`` reads, or None when it cannot be proved fixed by
        itself (an input, or a formula off the allowlist)."""
        if cell in self._moving:
            return None
        graph = self._graph
        anchor = graph.array_anchor(cell)
        if anchor is not None:
            return [anchor]
        text = graph.formula(cell)
        if text is None:
            return []  # a constant that is not an input
        root = parse_formula(text)
        if root is None:
            return None
        reads: list[CellRef] = []
        for node in iter_nodes(root):
            if isinstance(node, FunctionNode):
                if function_name(node.name) not in PURE:
                    return None
            elif isinstance(node, (BinaryNode, UnaryNode)):
                if node.operator not in _OPERATORS:
                    return None
            elif isinstance(node, RefNode):
                rect = self._rect(cell, node.ref)
                if rect is None:
                    return None
                reads.extend(c for c in graph.formula_cells_in(rect) if c != cell)
            elif not isinstance(node, ConstNode):
                return None
        return reads

    def _rect(self, cell: CellRef, ref: str) -> _Rect | None:
        """The full rectangle a plain reference covers (not cut to the used range), or
        None for anything else, a range holding an input, or one a spill may reach."""
        if _PLAIN.match(ref.strip()) is None:
            return None
        if self._graph.lookup_name(ref, cell.sheet) is not None:
            return None  # a defined name spelled like a cell past the grid (XFE1, A0)
        found = _parse_rect(ref, cell.sheet) or _parse_whole(ref, cell.sheet)
        if found is None:
            return None
        _, r1, c1, r2, c2 = found
        if not (1 <= r1 <= r2 <= _LAST_ROW and 1 <= c1 <= c2 <= _LAST_COL):
            return None
        sheet = self._graph.sheet(found[0])
        if sheet is None:
            return None
        rect: _Rect = (sheet, *found[1:])
        if any(_meets(rect, (m.sheet, m.row, m.col, m.row, m.col)) for m in self._moving):
            return None
        for region, stored in self._spill:
            inside = (
                rect[0] == stored[0]
                and stored[1] <= rect[1]
                and rect[3] <= stored[3]
                and stored[2] <= rect[2]
                and rect[4] <= stored[4]
            )
            if _meets(rect, region) and not inside:
                return None
        return rect
