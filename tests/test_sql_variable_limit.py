"""Lookups over many bindings must stay under SQLite's per-statement variable limit.

One placeholder per binding fails with "too many SQL variables" past the limit (32,766
by default, 999 on older builds). These tests lower the limit to 999 and pass 1,200
bindings. #76 fixed the lookup that broke extraction; these are the confidence scores
in `marinade document`, which fell back to a neutral score when the lookup failed.
"""

import sqlite3

from xl_marinade.docs.confidence_scorer import (
    child_context_fit,
    parent_context_fit,
    role_coherence,
)

N = 1200


def _limited() -> sqlite3.Connection:
    conn = sqlite3.connect(":memory:")
    conn.setlimit(sqlite3.SQLITE_LIMIT_VARIABLE_NUMBER, 999)
    return conn


def _scored() -> tuple[sqlite3.Connection, sqlite3.Connection]:
    """``hub`` uses N bindings and is used by N bindings, each labelled and classed."""
    ir = _limited()
    ir.execute("CREATE TABLE binding_edges (from_binding_id TEXT, to_binding_id TEXT)")
    ir.executemany(
        "INSERT INTO binding_edges VALUES (?, ?)",
        [("hub", f"in{i}") for i in range(N)] + [(f"out{i}", "hub") for i in range(N)],
    )
    overlay = _limited()
    overlay.execute(
        "CREATE TABLE semantic_variables (binding_id TEXT, label TEXT, actuarial_class TEXT)"
    )
    overlay.executemany(
        "INSERT INTO semantic_variables VALUES (?, ?, ?)",
        [(f"in{i}", "premium rate", "Assumption") for i in range(N)]
        + [(f"out{i}", "premium total", "Result") for i in range(N)],
    )
    return ir, overlay


def test_context_fit_over_many_parents_and_children() -> None:
    ir, overlay = _scored()
    # Jaccard of {premium, rate} with {premium, rate} is 1.0, and with {premium, total}
    # is 1/3: a strong and a moderate fit. A failed lookup scores a neutral 0.5.
    assert child_context_fit("hub", "premium rate", ir, overlay) == 0.9
    assert parent_context_fit("hub", "premium rate", ir, overlay) == 0.7


def test_role_coherence_over_many_parents_and_children() -> None:
    ir, overlay = _scored()
    # Assumptions in, Results out: a Calculation in between has no violation, the
    # top score. A failed lookup scores a neutral 0.5.
    assert role_coherence("hub", "Calculation", ir, overlay) == 0.9
