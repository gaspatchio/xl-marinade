import pytest

pytest.importorskip("ironcalc")

from tests.calc.conftest import F, patch_book  # noqa: E402
from xl_marinade.calc.engine import Engine  # noqa: E402
from xl_marinade.calc.graph import WorkbookGraph  # noqa: E402
from xl_marinade.calc.models import CellRef, Reason, ReasonKind  # noqa: E402
from xl_marinade.calc.prepare import prepare_engine_copy  # noqa: E402
from xl_marinade.calc.trust import (  # noqa: E402
    TrustFailure,
    TrustResult,
    attribute_refused,
    root_failures,
    run_trust,
    same,
)


def test_same():
    assert same(1.0, 1.0 + 1e-12, 1e-9) and not same(1.0, 1.001, 1e-9)
    assert same("#N/A", "#N/A", 1e-9) and not same(True, 1.0, 1e-9) and same("", None, 1e-9)
    assert same(1e12, 1e12 + 1.0, 1e-9) and not same(0.0, 1e-8, 1e-9)
    assert not same(1.0, True, 1e-9) and same(False, False, 1e-9) and not same(True, False, 1e-9)
    assert not same("#N/A", "#VALUE!", 1e-9) and not same("a", "A", 1e-9)
    assert not same(0.0, None, 1e-9) and not same(None, 0.0, 1e-9)
    assert not same(float("nan"), float("nan"), 1e-9) and not same(1.0, "1", 1e-9)


def _run(book, ir_for, tmp_path, skip=frozenset()):
    copy = prepare_engine_copy(book, tmp_path / f"{book.stem}.engine.xlsx", as_of=None)
    eng = Engine.load(copy.path)
    eng.evaluate()
    return run_trust(eng, WorkbookGraph.from_ir(ir_for(book)), tolerance=1e-9, skip=set(skip))


def _only(res, cell):
    [failure] = res.failures
    assert failure.cell == cell and failure.reason.root == cell
    return failure.reason.kind


def test_trust_reproduces_simple_book(make_book, ir_for, tmp_path):
    book = make_book(
        "b",
        {
            "S": {
                "A1": 2,
                "B1": F("=A1*3", 6),
                "C1": F('=IF(A1>1,"hi","lo")', "hi"),
                "D1": F("=NA()", "#N/A"),
                "E1": F("=A1>1", True),
                "F1": F("=SUM(A1:B1)/7", 8 / 7),
            }
        },
    )
    res = _run(book, ir_for, tmp_path)
    assert (res.checked, res.reproduced, res.failures, res.share) == (5, 5, [], 1.0)


def test_trust_flags_silently_wrong(make_book, ir_for, tmp_path):
    cells: dict[str, object] = {"A1": " "}
    for i in range(1, 6):
        cells[f"B{i}"] = i
        cells[f"C{i}"] = i * 10
    cells["D1"] = F("=VLOOKUP(A1,B1:C5,2)", "#N/A")
    res = _run(make_book("b", {"S": cells}), ir_for, tmp_path)
    assert _only(res, CellRef("S", 1, 4)) is ReasonKind.silently_wrong
    assert (res.checked, res.reproduced, res.share) == (1, 0, 0.0)


def test_trust_flags_wrong_number_as_silently_wrong(make_book, ir_for, tmp_path):
    res = _run(make_book("b", {"S": {"A1": 2, "B1": F("=A1*3", 7)}}), ir_for, tmp_path)
    kind = _only(res, CellRef("S", 1, 2))
    assert kind is ReasonKind.silently_wrong
    assert "7" in res.failures[0].reason.detail and "6" in res.failures[0].reason.detail


def test_trust_flags_engine_error_sheet_qualified_range(make_book, ir_for, tmp_path):
    book = make_book("b", {"S": {"A1": 1, "A2": 2, "A3": 3, "B1": F("=SUM(S!$A$1:S!$A3)", 6)}})
    res = _run(book, ir_for, tmp_path)
    assert _only(res, CellRef("S", 1, 2)) is ReasonKind.engine_error


def test_trust_different_error_code_is_silently_wrong(make_book, ir_for, tmp_path):
    res = _run(make_book("b", {"S": {"A1": F("=1/0", "#N/A")}}), ir_for, tmp_path)
    assert _only(res, CellRef("S", 1, 1)) is ReasonKind.silently_wrong


def test_trust_unsupported_function(make_book, ir_for, tmp_path):
    res = _run(make_book("b", {"S": {"A1": F("=NOSUCHFN(1)", 3)}}), ir_for, tmp_path)
    assert _only(res, CellRef("S", 1, 1)) is ReasonKind.unsupported_function


def test_trust_macro_function(make_book, ir_for, tmp_path):
    book = make_book("b", {"S": {"A1": F("=MyUdf(1)", 3)}})
    copy = prepare_engine_copy(book, tmp_path / "e.xlsx", as_of=None)
    eng = Engine.load(copy.path)
    eng.evaluate()
    graph = WorkbookGraph.from_ir(ir_for(book))
    graph.udf_cells = frozenset({CellRef("S", 1, 1)})
    res = run_trust(eng, graph, tolerance=1e-9, skip=set())
    assert _only(res, CellRef("S", 1, 1)) is ReasonKind.macro_function


def test_stored_missing_is_no_stored_value(make_book, ir_for, tmp_path):
    base = make_book("base", {"S": {"A1": 2, "B1": F("=A1*3", 6), "C1": F("=A1", 2)}})

    def drop_v(xml: str) -> str:
        return xml.replace("<v>6</v>", "", 1)

    book = patch_book(base, tmp_path / "nov.xlsx", edit={"xl/worksheets/sheet1.xml": drop_v})
    res = _run(book, ir_for, tmp_path)
    assert _only(res, CellRef("S", 1, 2)) is ReasonKind.no_stored_value
    assert (res.checked, res.reproduced) == (2, 1)


def test_trust_skip_cells_not_compared(make_book, ir_for, tmp_path):
    book = make_book("b", {"S": {"A1": 2, "B1": F("=A1*3", 7), "C1": F("=A1", 2)}})
    res = _run(book, ir_for, tmp_path, skip={CellRef("S", 1, 2)})
    assert (res.checked, res.reproduced, res.failures) == (1, 1, [])


def test_share_of_empty_run():
    assert TrustResult(checked=0, reproduced=0, failures=[]).share == 1.0


def _udf_run(make_book, ir_for, tmp_path, sheet, udf):
    book = make_book("udf", {"S": sheet})
    copy = prepare_engine_copy(book, tmp_path / "e.xlsx", as_of=None)
    eng = Engine.load(copy.path)
    eng.evaluate()
    graph = WorkbookGraph.from_ir(ir_for(book))
    graph.udf_cells = frozenset(udf)
    return run_trust(eng, graph, tolerance=1e-9, skip=set())


def test_name_error_downstream_of_a_udf_is_macro_function(make_book, ir_for, tmp_path):
    a1, b1 = CellRef("S", 1, 1), CellRef("S", 1, 2)
    sheet = {"A1": F("=MyUdf(1)", 3), "B1": F("=ROUND(A1,2)", 3)}
    res = _udf_run(make_book, ir_for, tmp_path, sheet, {a1})
    got = {f.cell: (f.reason.kind, f.reason.root) for f in res.failures}
    assert got == {
        a1: (ReasonKind.macro_function, a1),
        b1: (ReasonKind.macro_function, a1),
    }


def test_macro_function_root_is_the_smallest_udf_ancestor(make_book, ir_for, tmp_path):
    a1, b1, c1 = CellRef("S", 1, 1), CellRef("S", 1, 2), CellRef("S", 1, 3)
    sheet = {"A1": F("=MyUdf(1)", 3), "B1": F("=MyUdf(2)", 4), "C1": F("=A1+B1", 7)}
    res = _udf_run(make_book, ir_for, tmp_path, sheet, {b1, a1})
    got = {f.cell: (f.reason.kind, f.reason.root) for f in res.failures}
    assert got[c1] == (ReasonKind.macro_function, a1)
    assert got[b1] == (ReasonKind.macro_function, b1)


def test_name_error_with_no_udf_upstream_stays_unsupported(make_book, ir_for, tmp_path):
    a1, b1 = CellRef("S", 1, 1), CellRef("S", 1, 2)
    sheet = {"A1": F("=NOSUCHFN(1)", 3), "B1": F("=ROUND(A1,2)", 3), "C1": F("=MyUdf(1)", 1)}
    res = _udf_run(make_book, ir_for, tmp_path, sheet, {CellRef("S", 1, 3)})
    got = {f.cell: (f.reason.kind, f.reason.root) for f in res.failures}
    assert got[a1] == (ReasonKind.unsupported_function, a1)
    assert got[b1] == (ReasonKind.unsupported_function, b1)


class _Chain:
    """A stand-in graph: ``edges`` maps a cell to the cells that read it."""

    def __init__(self, edges: dict[CellRef, list[CellRef]]) -> None:
        self._succ = edges
        self._pred: dict[CellRef, set[CellRef]] = {}
        for src, dsts in edges.items():
            for dst in dsts:
                self._pred.setdefault(dst, set()).add(src)

    def dependents(self, cell: CellRef) -> frozenset[CellRef]:
        return frozenset(self._succ.get(cell, ()))

    def precedents(self, cell: CellRef) -> frozenset[CellRef]:
        return frozenset(self._pred.get(cell, ()))


def _failure(cell: CellRef) -> TrustFailure:
    return TrustFailure(cell, Reason(ReasonKind.engine_error, cell, "stored 1, engine '#VALUE!'"))


def test_root_failures_two_roots_overlap_and_a_failing_loop() -> None:
    a, b, c, d, x, y, ok = (CellRef("S", r, 1) for r in range(1, 8))
    # a -> c, b -> c, c -> d; x <-> y loop with no failing entry; ok reads a but passes.
    graph = _Chain({a: [c, ok], b: [c], c: [d], x: [y], y: [x]})
    roots = root_failures(graph, [_failure(cell) for cell in (a, b, c, d, x, y)])  # type: ignore[arg-type]
    assert [(r.failure.cell, r.inherited_by) for r in roots] == [(a, 2), (b, 2), (x, 1)]


def test_root_failures_none() -> None:
    assert root_failures(_Chain({}), []) == []  # type: ignore[arg-type]


def _wrong(cell: CellRef, kind: ReasonKind = ReasonKind.silently_wrong) -> TrustFailure:
    return TrustFailure(cell, Reason(kind, cell, "stored 6, engine 0"))


def test_readers_of_a_refused_cell_are_put_on_it() -> None:
    r, a, b, c, n, w, ok = (CellRef("S", row, 1) for row in range(1, 8))
    # r (refused) -> a -> b; r -> n (no stored value) -> c; w wrong on its own; ok passes.
    graph = _Chain({r: [a, n, ok], a: [b], n: [c]})
    why = {r: Reason(ReasonKind.refused_pattern, r, "data table")}
    raw = [_wrong(a), _wrong(b), _wrong(n, ReasonKind.no_stored_value), _wrong(c), _wrong(w)]
    trust = attribute_refused(graph, TrustResult(6, 1, raw), why)  # type: ignore[arg-type]
    got = {f.cell: (f.reason.kind, f.reason.root) for f in trust.failures}
    assert got == {
        a: (ReasonKind.refused_pattern, r),
        b: (ReasonKind.refused_pattern, r),
        # A missing stored value is not caused by the refused cell, nor what reads it.
        n: (ReasonKind.no_stored_value, n),
        c: (ReasonKind.silently_wrong, c),
        w: (ReasonKind.silently_wrong, w),
    }
    assert trust.failures[0].reason.detail == "reads refused S!A1 (data table); stored 6, engine 0"
    # 6 checked, 1 reproduced, 2 read the refused cell: 1 of the other 4.
    assert (trust.reads_refused, trust.share) == (2, 0.25)
    roots = root_failures(graph, trust.failures, why)  # type: ignore[arg-type]
    assert [(x.failure.cell, x.failure.reason.kind, x.inherited_by) for x in roots] == [
        (r, ReasonKind.refused_pattern, 2),
        (n, ReasonKind.no_stored_value, 1),
        (w, ReasonKind.silently_wrong, 0),
    ]


def test_a_refused_cell_no_failure_reads_is_not_a_root() -> None:
    r, a = CellRef("S", 1, 1), CellRef("S", 2, 1)
    graph = _Chain({r: [a]})
    why = {r: Reason(ReasonKind.refused_pattern, r, "RAND")}
    trust = attribute_refused(graph, TrustResult(1, 1, []), why)  # type: ignore[arg-type]
    assert (trust.reads_refused, trust.share) == (0, 1.0)
    assert root_failures(graph, [], why) == []  # type: ignore[arg-type]


def test_a_refused_cell_downstream_of_a_failure_is_inherited_from_it() -> None:
    f, r, a = (CellRef("S", row, 1) for row in range(1, 4))
    # f fails on its own, r (refused) reads f, a reads r: f's chain covers r and a.
    graph = _Chain({f: [r], r: [a]})
    why = {r: Reason(ReasonKind.refused_pattern, r, "TODAY")}
    trust = attribute_refused(graph, TrustResult(2, 0, [_wrong(f), _wrong(a)]), why)  # type: ignore[arg-type]
    roots = root_failures(graph, trust.failures, why)  # type: ignore[arg-type]
    assert [(x.failure.cell, x.inherited_by) for x in roots] == [(f, 1)]


def test_share_leaves_out_every_reader() -> None:
    assert TrustResult(checked=2, reproduced=0, failures=[], reads_refused=2).share == 1.0
