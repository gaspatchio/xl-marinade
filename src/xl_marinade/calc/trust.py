"""The trust run: does the engine reproduce what Excel stored, by really recalculating?

The engine must have loaded the cache-free engine copy and been evaluated. A cell is
reproduced only when its stored value exists and matches; everything else is a failure
with exactly one reason.
"""

from __future__ import annotations

import math
from collections import deque
from collections.abc import Mapping
from dataclasses import dataclass

from xl_marinade.calc.date_text import _ref_cell
from xl_marinade.calc.engine import Engine, EngineValue
from xl_marinade.calc.formula_ast import function_name, parse_formula
from xl_marinade.calc.graph import StoredValue, WorkbookGraph
from xl_marinade.calc.models import CellRef, Reason, ReasonKind
from xl_marinade.core.parser import FunctionNode, RefNode

_NAME_ERROR = "#NAME?"


@dataclass(slots=True, frozen=True)
class TrustFailure:
    """A formula cell the engine did not reproduce."""

    cell: CellRef
    reason: Reason


@dataclass(slots=True)
class TrustResult:
    """Counts and failures of one trust run."""

    checked: int
    reproduced: int
    failures: list[TrustFailure]
    reads_refused: int = 0

    @property
    def share(self) -> float:
        """Share of checked cells reproduced, leaving out the ``reads_refused`` failures
        (a wrong value that reads a refused cell says nothing about the engine); 1.0
        when nothing is left."""
        judged = self.checked - self.reads_refused
        return self.reproduced / judged if judged else 1.0


@dataclass(slots=True, frozen=True)
class RootFailure:
    """A failure that no failing precedent explains, and how many failures it explains."""

    failure: TrustFailure
    inherited_by: int


# The failures a refused cell can cause in a cell that reads it: the trust run never
# checks the refused cell, and calc may have removed its formula (a data table) or the
# engine gives another value (TODAY without --as-of, RAND), so a reader's wrong value or
# error comes from it.
_FROM_REFUSED = frozenset({ReasonKind.silently_wrong, ReasonKind.engine_error})


def root_failures(
    graph: WorkbookGraph,
    failures: list[TrustFailure],
    refused: Mapping[CellRef, Reason] | None = None,
) -> list[RootFailure]:
    """The failures where a chain of failures starts, most inherited first.

    A failing cell inherits its failure when a cell it reads fails too: an error or a
    wrong value flows on to everything downstream, so only the cell where the chain
    starts names the cause. ``inherited_by`` counts the failing cells reachable from the
    root through failing cells (the root excluded); chains from several roots can
    overlap. A chain that only loops through failing cells (a circular reference) has no
    such start: its smallest cell stands in as the root. Every failing cell is the root
    or reachable from one.

    ``refused`` maps the cells the trust run skipped as refused to their reason. A
    failure :func:`attribute_refused` put on one of them (kind ``refused_pattern``) is
    inherited from it: the refused cell is the root, with its own reason, and only when
    some failure inherits from it.
    """
    by_cell = {f.cell: f for f in failures}
    failing = set(by_cell)
    sources = {
        cell: reason
        for cell, reason in (refused or {}).items()
        if cell not in failing
        and any(
            d in failing and by_cell[d].reason.kind is ReasonKind.refused_pattern
            for d in graph.dependents(cell)
        )
    }
    nodes = failing | set(sources)

    def follows(src: CellRef, dst: CellRef) -> bool:
        if dst == src or dst not in nodes:
            return False
        if src in sources:
            return dst in failing and by_cell[dst].reason.kind is ReasonKind.refused_pattern
        return True

    succ = {cell: [d for d in graph.dependents(cell) if follows(cell, d)] for cell in nodes}

    def reach(root: CellRef) -> set[CellRef]:
        seen: set[CellRef] = set()
        queue = deque(succ[root])
        while queue:
            cur = queue.popleft()
            if cur in seen or cur == root:
                continue
            seen.add(cur)
            queue.extend(succ[cur])
        return seen

    starts = [
        cell
        for cell in sorted(nodes)
        if not any(p in nodes and follows(p, cell) for p in graph.precedents(cell))
    ]
    covered: set[CellRef] = set()
    out: list[RootFailure] = []
    for cell in [*starts, *sorted(failing)]:
        if cell in covered:
            continue
        seen = reach(cell)
        covered |= seen
        covered.add(cell)
        failure = by_cell[cell] if cell in by_cell else TrustFailure(cell, sources[cell])
        out.append(RootFailure(failure, len(seen & failing)))
    out.sort(key=lambda r: (-r.inherited_by, r.failure.cell))
    return out


def attribute_refused(
    graph: WorkbookGraph, trust: TrustResult, refused: Mapping[CellRef, Reason]
) -> TrustResult:
    """``trust`` with each wrong value or engine error that reads a refused cell put on
    that cell, and counted in ``reads_refused``.

    ``refused`` maps the cells the trust run skipped as refused (a refused pattern, a
    cell of a refused array formula's range, a data table) to their reason. A failure
    reads one when the refused cell is a precedent, or a precedent of a failing cell
    that reads one. Its reason becomes ``refused_pattern`` rooted at the refused cell
    (the smallest, when several reach it), keeping the stored and engine values in the
    detail: the trust run compared it with a value calc never checked. Other failures
    (no stored value, ``#NAME?``) keep their reason. The cell stays a failure, so its
    outcomes are still never used as branch or lookup evidence.
    """
    by_cell = {f.cell: f for f in trust.failures}
    owner: dict[CellRef, CellRef] = {}
    for src in sorted(refused):
        queue = deque(graph.dependents(src))
        while queue:
            cur = queue.popleft()
            failure = by_cell.get(cur)
            if failure is None or cur in owner or failure.reason.kind not in _FROM_REFUSED:
                continue
            owner[cur] = src
            queue.extend(graph.dependents(cur))
    if not owner:
        return trust
    failures: list[TrustFailure] = []
    for failure in trust.failures:
        read = owner.get(failure.cell)
        if read is None:
            failures.append(failure)
            continue
        detail = f"reads refused {read.a1()} ({refused[read].detail}); {failure.reason.detail}"
        failures.append(
            TrustFailure(failure.cell, Reason(ReasonKind.refused_pattern, read, detail))
        )
    return TrustResult(trust.checked, trust.reproduced, failures, len(owner))


def _is_error(value: object) -> bool:
    return isinstance(value, str) and value.startswith("#")


def _is_number(value: object) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def same(stored: StoredValue, got: EngineValue, tol: float) -> bool:
    """True when the engine value matches the stored one.

    Numbers match within ``tol``, relative or absolute; NaN never matches. Booleans
    match only booleans, text (and ``#CODE`` errors) only identical text. Empty text and
    an empty cell match each other; an empty cell does not match ``0``.
    """
    if stored in (None, "") or got in (None, ""):
        return stored in (None, "") and got in (None, "")
    if isinstance(stored, bool) or isinstance(got, bool):
        return isinstance(stored, bool) and isinstance(got, bool) and stored == got
    if _is_number(stored) and _is_number(got):
        e, g = float(stored), float(got)  # type: ignore[arg-type]
        if math.isnan(e) or math.isnan(g):
            return False
        return abs(e - g) <= tol * max(1.0, abs(e), abs(g))
    if isinstance(stored, str) and isinstance(got, str):
        return stored == got
    return False


def _short(value: object) -> str:
    text = repr(value)
    return text if len(text) <= 40 else text[:37] + "..."


class _UdfOwners:
    """The UDF cell to blame for a ``#NAME?``: the cell itself when it calls a UDF, else
    the smallest UDF cell upstream of it. Built on first use; most workbooks have none."""

    def __init__(self, graph: WorkbookGraph) -> None:
        self._graph = graph
        self._owner: dict[CellRef, CellRef] | None = None

    def get(self, cell: CellRef) -> CellRef | None:
        if cell in self._graph.udf_cells:
            return cell
        if self._owner is None:
            self._owner = self._graph.downstream(self._graph.udf_cells)
        return self._owner.get(cell)


def _reason(
    cell: CellRef,
    graph: WorkbookGraph,
    stored: StoredValue,
    got: EngineValue,
    udf: _UdfOwners,
) -> Reason:
    detail = f"stored {_short(stored)}, engine {_short(got)}"
    if not graph.has_stored(cell):
        return Reason(ReasonKind.no_stored_value, cell, f"no stored value, engine {_short(got)}")
    owner = udf.get(cell) if got == _NAME_ERROR else None
    if owner is not None:
        # The engine cannot run VBA: the macro, not this cell, is the root.
        return Reason(ReasonKind.macro_function, owner, detail)
    if got == _NAME_ERROR:
        return Reason(ReasonKind.unsupported_function, cell, detail)
    if _is_error(got) and not _is_error(stored):
        return Reason(ReasonKind.engine_error, cell, detail)
    return Reason(ReasonKind.silently_wrong, cell, detail)


def run_trust(
    engine: Engine, graph: WorkbookGraph, *, tolerance: float, skip: set[CellRef]
) -> TrustResult:
    """Compare every formula cell not in ``skip`` with its stored value.

    ``skip`` holds refused-pattern cells: they are neither checked nor counted. A cell
    with no stored value always fails (``no_stored_value``): it cannot be checked. A
    ``#NAME?`` is ``macro_function`` (rooted at the smallest UDF cell) when the cell or
    any cell upstream of it calls a UDF, ``unsupported_function`` otherwise.
    """
    udf = _UdfOwners(graph)
    checked = 0
    reproduced = 0
    failures: list[TrustFailure] = []
    for cell in graph.formula_cells():
        if cell in skip:
            continue
        checked += 1
        stored = graph.stored(cell)
        got = engine.value(cell)
        if graph.has_stored(cell) and same(stored, got, tolerance):
            reproduced += 1
            continue
        failures.append(TrustFailure(cell, _reason(cell, graph, stored, got, udf)))
    return TrustResult(checked, reproduced, failures)


def _formula_key(text: str) -> str:
    """Formula text compared as calc compares formulas: no leading ``=``, and outside
    string literals no whitespace and one case."""
    text = text.strip()
    text = text[1:] if text.startswith("=") else text
    out: list[str] = []
    in_string = False
    for ch in text:
        if ch == '"':
            in_string = not in_string
            out.append(ch)
        elif in_string:
            out.append(ch)
        elif not ch.isspace():
            out.append(ch.upper())
    return "".join(out)


def _formulatext_target(graph: WorkbookGraph, cell: CellRef) -> CellRef | None:
    """The cell ``cell`` reads when its whole formula is ``FORMULATEXT(<one cell>)``."""
    root = parse_formula(graph.formula(cell) or "")
    if not isinstance(root, FunctionNode) or function_name(root.name) != "FORMULATEXT":
        return None
    if len(root.args) != 1 or not isinstance(root.args[0], RefNode):
        return None
    return _ref_cell(graph, cell, root.args[0].ref)


def locale_formula_texts(
    engine: Engine, graph: WorkbookGraph, trust: TrustResult
) -> tuple[TrustResult, dict[CellRef, Reason]]:
    """``trust`` without the ``FORMULATEXT`` cells that differ from Excel only by how
    Excel shows a formula, and a ``locale_formula_text`` reason for each.

    Excel's ``FORMULATEXT`` gives the formula in Excel's display language (a Dutch
    Excel stores ``=SOM(B1:B3)`` or ``=ALS(B1>0;1;2)``), and wraps a legacy array
    formula in braces (``{=SUM(B1:B3*2)}``); the file holds the en-US formula, which
    is what the engine gives. A cell whose whole formula is ``FORMULATEXT`` of one cell
    counts here when the engine's text is that cell's formula as the file stores it
    and Excel's stored text differs. It is neither checked nor a failure: its value is
    the file's formula, not what the user's Excel shows, so its readers get the reason
    (status ``uncertain``) and are compared with Excel's values as usual. Any other
    mismatch stays a failure.
    """
    legacy = {a.anchor for a in graph.arrays() if not a.dynamic}
    kept: list[TrustFailure] = []
    found: dict[CellRef, Reason] = {}
    for failure in trust.failures:
        cell = failure.cell
        target = (
            _formulatext_target(graph, cell)
            if failure.reason.kind is ReasonKind.silently_wrong
            else None
        )
        formula = graph.formula(target) if target is not None else None
        got, stored = engine.value(cell), graph.stored(cell)
        if (
            target is None
            or formula is None
            or not isinstance(got, str)
            or not isinstance(stored, str)
            or _formula_key(got) != _formula_key(formula)
        ):
            kept.append(failure)
            continue
        if target in legacy and stored.strip() == "{" + got.strip() + "}":
            how = "Excel wraps a legacy array formula in braces"
        else:
            how = "Excel shows the formula in its own language"
        detail = (
            f"FORMULATEXT of {target.a1()}: {how} ({_short(stored)}); the engine gives "
            f"the file's formula ({_short(got)})"
        )
        found[cell] = Reason(ReasonKind.locale_formula_text, cell, detail)
    if not found:
        return trust, {}
    checked = trust.checked - len(found)
    return TrustResult(checked, trust.reproduced, kept, trust.reads_refused), found
