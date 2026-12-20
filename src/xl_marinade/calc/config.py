"""Loaders for the ``marinade calc`` input files.

Targets stay raw strings; a later step resolves them against the workbook graph.
Only file shape is validated here.

``check.json`` shape::

    {
      "results": {"sheet": "Results", "id_column": "A", "first_row": 2,
                  "outputs": {"Summary!B13": "C"}},
      "inputs": {"table": {"sheet": "Inputs", "id_column": "A", "first_row": 2,
                           "fields": {"age": "B"}}}
    }

or ``"inputs": {"selector": "Control!C4"}`` (exactly one of ``table``/``selector``).
``outputs`` maps an output cell target to the results-sheet column holding its
stored value per policy.
"""

from __future__ import annotations

import csv
import json
import re
from pathlib import Path
from typing import Any

from xl_marinade.calc.models import (
    BLANK_MODES,
    CheckAgainst,
    InputMap,
    InputTable,
    Policy,
    PolicyFile,
    VariableSpec,
    VectorField,
)
from xl_marinade.errors import CalcInputError


class _DuplicateKey(ValueError):
    """A JSON object holds the same key twice; ``json`` would keep only the last."""

    def __init__(self, key: str) -> None:
        super().__init__(key)
        self.key: str = key


def _unique_keys(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for key, value in pairs:
        if key in out:
            raise _DuplicateKey(key)
        out[key] = value
    return out


def _read_json(path: Path) -> Any:
    """Parse a JSON file, refusing an object that repeats a key (at any depth)."""
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"), object_pairs_hook=_unique_keys)
    except _DuplicateKey as exc:
        raise CalcInputError(
            f"{path} has a duplicate key {exc.key!r}: JSON would keep only the last value"
        ) from exc
    except OSError as exc:
        raise CalcInputError(f"cannot read {path}: {exc}") from exc
    except UnicodeDecodeError as exc:
        raise CalcInputError(f"{path} is not UTF-8 text: {exc}") from exc
    except json.JSONDecodeError as exc:
        raise CalcInputError(f"{path} is not valid JSON: {exc}") from exc


def _str_map(value: Any, what: str) -> dict[str, str]:
    if not isinstance(value, dict) or not value:
        raise CalcInputError(f"{what} must be a non-empty object")
    for k, v in value.items():
        if not isinstance(v, str) or not v.strip():
            raise CalcInputError(f"{what}[{k!r}] must be a non-empty string")
    return dict(value)


def _period_start(entry: dict[str, Any], what: str) -> int:
    """A range entry's required ``period_start`` (``vars.json`` and ``map.json`` alike)."""
    ps = entry.get("period_start")
    if not isinstance(ps, int) or isinstance(ps, bool) or ps < 0:
        raise CalcInputError(f"{what}: range entry needs period_start (int >= 0)")
    return ps


_VECTOR_KEYS = frozenset({"range", "period_start", "blank"})


def _vector_field(name: str, entry: dict[str, Any]) -> VectorField:
    """A ``map.json`` field written ``{"range": ..., "period_start": N}``."""
    what = f"map field {name!r}"
    unknown = sorted(set(entry) - _VECTOR_KEYS)
    if unknown:
        # A misspelt "blank" ignored would refuse nothing it was meant to allow, and a
        # misspelt key of any other kind would be dropped without a word.
        raise CalcInputError(
            f"{what} has unknown key(s) {unknown}; a range field takes 'range', "
            "'period_start' and optionally 'blank'"
        )
    target = entry.get("range")
    if not isinstance(target, str) or not target.strip():
        raise CalcInputError(f"{what}: 'range' must be a non-empty string")
    if "[" in name or "]" in name:
        raise CalcInputError(
            f"{what}: a range field's name must not hold '[' or ']'; its policies.csv "
            f"columns add the period in brackets ({name}[1], ...)"
        )
    blank = entry.get("blank")
    if blank == "clear":
        raise CalcInputError(
            f'{what}: "blank": "clear" is not supported; only "blank": "stored" is. Blank '
            "cells cannot be cleared yet because the engine reads an empty date cell "
            "differently from Excel"
        )
    if blank is not None and blank not in BLANK_MODES:
        raise CalcInputError(f"{what}: 'blank' must be \"stored\", got {blank!r}")
    return VectorField(name, target, _period_start(entry, what), blank)


def load_input_map(path: Path) -> InputMap:
    """Load ``map.json``: ``{"id_field": ..., "fields": {name: target}}``.

    A target is a cell or name (a string), or a range written
    ``{"range": ..., "period_start": N}`` with an optional ``"blank"`` opt-in.
    """
    data = _read_json(path)
    if not isinstance(data, dict):
        raise CalcInputError(f"{path} must contain a JSON object")
    raw = data.get("fields")
    if not isinstance(raw, dict) or not raw:
        raise CalcInputError("fields must be a non-empty object")
    fields: dict[str, str] = {}
    vectors: dict[str, VectorField] = {}
    for name, target in raw.items():
        if isinstance(target, dict):
            vectors[name] = _vector_field(name, target)
        elif not isinstance(target, str) or not target.strip():
            raise CalcInputError(
                f"fields[{name!r}] must be a non-empty string, or an object "
                '{"range": ..., "period_start": N}'
            )
        else:
            fields[name] = target
    id_field = data.get("id_field")
    if id_field is not None:
        if not isinstance(id_field, str) or not id_field:
            raise CalcInputError("id_field must be a non-empty string")
    if (id_field or "id") in vectors:
        raise CalcInputError(
            f"map field {id_field or 'id'!r} is the id field; it takes one cell, not a range"
        )
    for name in fields:
        vector = _vector_column(name, vectors)
        if vector is not None:
            raise CalcInputError(
                f"map field {name!r} has the name of a column of range field "
                f"{vector!r}; rename one of them"
            )
    return InputMap(fields=fields, id_field=id_field, vectors=vectors)


_PERIOD_COLUMN = re.compile(r"^(?P<name>.*)\[(?P<period>[^\[\]]*)\]$")
_PERIOD = re.compile(r"^(?:0|[1-9][0-9]*)$")


def _vector_column(header: str, vectors: dict[str, VectorField]) -> str | None:
    """The vector field a column such as ``prem[3]`` belongs to; None for any other."""
    m = _PERIOD_COLUMN.match(header)
    if m is None or m.group("name") not in vectors:
        return None
    return m.group("name")


def _no_dropped_fields(
    fields: list[str], header: list[str], pid: str, path: Path, line: int
) -> None:
    """Refuse a row with a value nothing reads: past the header's last column, or under
    a column with no name.

    ``P1,40,250,000`` under ``id,age,sa`` (or under ``id,age,sa,`` with the unnamed
    column some exports add) would set sa to 250 and drop the rest. Empty fields there
    (trailing commas) drop nothing and are accepted.
    """
    extra = fields[len(header) :]
    if any(v.strip() for v in extra):
        raise CalcInputError(
            f"policy {pid!r} ({path} line {line}) has {len(fields)} fields but the "
            f"header names {len(header)}: quote a value that holds a comma"
        )
    named = [i for i, name in enumerate(header) if name.strip()]
    if named and len(fields) <= named[-1]:
        # A row that stops early leaves every later column blank: refused even where a
        # blank is allowed, since nothing says the file meant it.
        raise CalcInputError(
            f"policy {pid!r} ({path} line {line}) has {len(fields)} fields but the header "
            f"names {named[-1] + 1}: it stops before column {header[len(fields)]!r}; give "
            "every column, empty where the value is blank"
        )
    for i, name in enumerate(header[: len(fields)]):
        if not name.strip() and fields[i].strip():
            raise CalcInputError(
                f"policy {pid!r} ({path} line {line}) has a value in column {i + 1}, which "
                "has no name in the header, so nothing reads it: quote a value that holds "
                "a comma, or name the column"
            )


def _field(fields: list[str], at: int) -> str:
    """The field as the file holds it; ``""`` past the end of a short row."""
    return fields[at] if at < len(fields) else ""


def load_policies(path: Path, input_map: InputMap) -> list[Policy]:
    """The rows of :func:`load_policy_file`."""
    return load_policy_file(path, input_map).policies


def _vector_periods(path: Path, header: list[str], input_map: InputMap) -> dict[str, list[int]]:
    """Per vector field, the periods the header has a column for.

    Raises:
        CalcInputError: on a column that names a vector field but no period (``prem``,
            ``prem[x]``, ``prem[01]``): it would be read by nothing.
    """
    periods: dict[str, list[int]] = {name: [] for name in input_map.vectors}
    folded = {name.casefold(): name for name in input_map.vectors}
    for h in header:
        m = _PERIOD_COLUMN.match(h)
        stem = m.group("name") if m is not None else h
        near = folded.get(stem.casefold())
        if near is not None and stem != near and stem not in input_map.fields:
            # Field names are case-sensitive, so Prem[6] would be ignored as unmapped
            # next to prem[1]..prem[5]: a value nothing sets.
            raise CalcInputError(
                f"{path} column {h!r} differs from range field {near!r} only in case; "
                f"field names are case-sensitive: write {near!r}"
            )
        if h in input_map.vectors:
            vf = input_map.vectors[h]
            raise CalcInputError(
                f"{path} column {h!r} is range field {h!r}, which takes one column per "
                f"period: {vf.column(vf.period_start)}, {vf.column(vf.period_start + 1)}, ..."
            )
        name = _vector_column(h, input_map.vectors)
        if name is None:
            continue
        m = _PERIOD_COLUMN.match(h)
        period = m.group("period") if m is not None else ""
        if not _PERIOD.match(period):
            raise CalcInputError(
                f"{path} column {h!r}: the period of range field {name!r} must be a whole "
                f"number written without leading zeros, as in "
                f"{input_map.vectors[name].column(input_map.vectors[name].period_start)!r}"
            )
        periods[name].append(int(period))
    return {name: sorted(ps) for name, ps in periods.items()}


def load_policy_file(path: Path, input_map: InputMap) -> PolicyFile:
    """Load ``policies.csv``; ids stay text, and every one-cell field must be filled.

    Values are kept exactly as written (spaces included); ids are trimmed. A vector
    field's columns (``prem[1]``, ...) are kept as they are, blanks included: which
    periods it needs and whether a blank is allowed are checked once the range is
    resolved, so the error can name each cell.
    """
    id_col = input_map.id_field or "id"
    try:
        with path.open(encoding="utf-8-sig", newline="") as fh:
            reader = csv.reader(fh)
            header = next(reader, [])
            # Unnamed columns (spreadsheet exports often end lines with ",,") are never
            # mapped, so only named columns can clash.
            named = [h for h in header if h.strip()]
            dupes = sorted({h for h in named if named.count(h) > 1})
            if dupes:
                raise CalcInputError(f"{path} has duplicate column(s): {dupes}")
            if id_col not in header:
                raise CalcInputError(f"{path} has no id column {id_col!r}")
            missing = [f for f in input_map.fields if f not in header]
            if missing:
                raise CalcInputError(f"{path} is missing mapped field(s): {missing}")
            periods = _vector_periods(path, header, input_map)
            columns = [
                input_map.vectors[name].column(p) for name, ps in periods.items() for p in ps
            ]
            at = {name: header.index(name) for name in named}
            policies: list[Policy] = []
            seen: set[str] = set()
            for fields in reader:
                if not fields:
                    continue  # a blank line
                pid = _field(fields, at[id_col]).strip()  # an id is a label
                if not pid:
                    raise CalcInputError(f"{path} has a row with a blank {id_col!r}")
                _no_dropped_fields(fields, header, pid, path, reader.line_num)
                if pid in seen:
                    raise CalcInputError(f"duplicate policy id {pid!r} in {path}")
                seen.add(pid)
                values: dict[str, str] = {}
                for name in input_map.fields:
                    # Kept as written: spaces are part of a text value, and a number
                    # cell reads through them as Excel's entry does (coerce_input).
                    val = pid if name == id_col else _field(fields, at[name])
                    if not val.strip():
                        raise CalcInputError(f"policy {pid!r}: blank value for field {name!r}")
                    values[name] = val
                for column in columns:
                    values[column] = _field(fields, at[column])
                policies.append(Policy(id=pid, values=values))
    except OSError as exc:
        raise CalcInputError(f"cannot read {path}: {exc}") from exc
    except UnicodeDecodeError as exc:
        raise CalcInputError(f"{path} is not UTF-8 text (save it as CSV UTF-8): {exc}") from exc
    except csv.Error as exc:
        raise CalcInputError(f"{path} is not a readable CSV file: {exc}") from exc
    return PolicyFile(path, policies, periods)


def load_variables(path: Path) -> list[VariableSpec]:
    """Load ``vars.json`` in file order."""
    data = _read_json(path)
    if not isinstance(data, dict) or not data:
        raise CalcInputError(f"{path} must contain a non-empty JSON object")
    specs: list[VariableSpec] = []
    for name, entry in data.items():
        if not isinstance(entry, dict):
            raise CalcInputError(f"variable {name!r} must be an object")
        has_range, has_cell = "range" in entry, "cell" in entry
        if has_range == has_cell:
            raise CalcInputError(f"variable {name!r} needs exactly one of 'range' or 'cell'")
        target = entry["range"] if has_range else entry["cell"]
        if not isinstance(target, str) or not target.strip():
            raise CalcInputError(f"variable {name!r} target must be a non-empty string")
        if has_cell:
            if "period_start" in entry:
                raise CalcInputError(f"variable {name!r}: a cell entry must not have period_start")
            specs.append(VariableSpec(name=name, target=target, period_start=None))
            continue
        ps = _period_start(entry, f"variable {name!r}")
        specs.append(VariableSpec(name=name, target=target, period_start=ps))
    return specs


def _sheet_block(data: Any, what: str) -> tuple[str, str, int]:
    if not isinstance(data, dict):
        raise CalcInputError(f"{what} must be an object")
    sheet, id_col, first = data.get("sheet"), data.get("id_column"), data.get("first_row")
    if not isinstance(sheet, str) or not sheet:
        raise CalcInputError(f"{what}.sheet must be a non-empty string")
    if not isinstance(id_col, str) or not id_col:
        raise CalcInputError(f"{what}.id_column must be a non-empty string")
    if not isinstance(first, int) or isinstance(first, bool) or first < 1:
        raise CalcInputError(f"{what}.first_row must be an int >= 1")
    return sheet, id_col, first


def load_check_against(path: Path) -> CheckAgainst:
    """Load ``check.json`` (shape documented in the module docstring)."""
    data = _read_json(path)
    if not isinstance(data, dict):
        raise CalcInputError(f"{path} must contain a JSON object")
    results: Any = data.get("results")
    sheet, id_col, first = _sheet_block(results, "results")
    outputs = _str_map(results["outputs"] if "outputs" in results else None, "results.outputs")
    inputs = data.get("inputs")
    if not isinstance(inputs, dict):
        raise CalcInputError("inputs must be an object")
    has_table, has_selector = "table" in inputs, "selector" in inputs
    if has_table == has_selector:
        raise CalcInputError("inputs needs exactly one of 'table' or 'selector'")
    if has_selector:
        selector = inputs["selector"]
        if not isinstance(selector, str) or not selector.strip():
            raise CalcInputError("inputs.selector must be a non-empty string")
        return CheckAgainst(sheet, id_col, first, outputs, None, selector)
    t_sheet, t_id, t_first = _sheet_block(inputs["table"], "inputs.table")
    fields = _str_map(inputs["table"].get("fields"), "inputs.table.fields")
    table = InputTable(t_sheet, t_id, t_first, fields)
    return CheckAgainst(sheet, id_col, first, outputs, table, None)


def parse_outputs(values: list[str]) -> list[str]:
    """Keep order and drop exact duplicates."""
    return list(dict.fromkeys(values))
