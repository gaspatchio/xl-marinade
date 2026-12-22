"""``marinade calc``: recalculate a workbook per policy and say how far to trust each value.

A run reads the workbook settings (refusing the whole workbook when a setting changes
what a recalculation means), loads the formula graph, scans for refused patterns, loads
a cache-free engine copy with probe cells, runs the trust run on the stored inputs and
any ``--check-against`` input sets, then recalculates every policy and assigns each
output a status from its root causes. Temporary files live in a temporary directory
that is always deleted; only ``out_dir`` is written.
"""

from __future__ import annotations

import hashlib
import math
import re
import tempfile
from collections.abc import Callable, Container, Iterable
from dataclasses import asdict, dataclass, field
from datetime import date
from pathlib import Path
from typing import Any, NoReturn

from xl_marinade.calc.config import (
    load_check_against,
    load_input_map,
    load_policy_file,
    load_variables,
    parse_outputs,
)
from xl_marinade.calc.date_text import (
    DATE_ARGS,
    _date_refs,
    _ref_cell,
    date_text_swaps,
    read_date_text,
    replace_date_args,
)
from xl_marinade.calc.engine import (
    Engine,
    EngineValue,
    engine_version,
    functions_engine_lacks,
    quiet_native_output,
    text_number_reads,
)
from xl_marinade.calc.fixed import FixedCells
from xl_marinade.calc.formats import text_formatted
from xl_marinade.calc.formula_ast import ERROR_CODES, parse_formula
from xl_marinade.calc.graph import ListItems, StoredValue, WorkbookGraph, open_graph
from xl_marinade.calc.merges import merged_ranges
from xl_marinade.calc.models import (
    ArrayRange,
    CellRef,
    CheckAgainst,
    InputMap,
    Policy,
    PolicyFile,
    Reason,
    ReasonKind,
    Status,
    VariableSpec,
    VectorField,
    WorkbookSettings,
    _col_to_number,
    _number_to_col,
)
from xl_marinade.calc.output import (
    CALC_OUTPUTS,
    OutputValue,
    PathRecord,
    PolicyWriter,
    clear_outputs,
    guard_out_dir,
    write_run,
    write_trust_report,
)
from xl_marinade.calc.patterns import (
    NOT_HELD,
    RELATIVE_NAME,
    input_dependent_lookups,
    scan_patterns,
)
from xl_marinade.calc.prepare import (
    PreparedCopy,
    array_ranges,
    count_external_refs,
    prepare_engine_copy,
)
from xl_marinade.calc.probes import (
    ProbeKind,
    ProbePlan,
    ProbeReadings,
    engine_error_code,
    place_probes,
    plan_probes,
    probe_kinds,
    reach_sheets,
    read_probes,
)
from xl_marinade.calc.reads import (
    UNKNOWN,
    HiddenReads,
    HiddenSource,
    field_read,
    hidden_reads,
    only_hidden,
)
from xl_marinade.calc.rows import (
    VariableCells,
    expand_variables,
    line_cells,
    rows_for,
    variables_record,
)
from xl_marinade.calc.settings import read_settings, refusal_reasons
from xl_marinade.calc.status import (
    MAX_REASONS_PER_KIND,
    NAME_OFF_PATH,
    Exercised,
    ExercisedBuilder,
    LandingCheck,
    PathKey,
    PathSignature,
    StaticLabels,
    assign,
    engine_error_detail,
    path_keys,
    path_signature,
    policy_roots,
    propagate_static,
    reason_key,
    same_path,
    unplaced_roots,
)
from xl_marinade.calc.trust import (
    RootFailure,
    TrustFailure,
    TrustResult,
    attribute_refused,
    locale_formula_texts,
    root_failures,
    run_trust,
    same,
)
from xl_marinade.errors import CalcError, CalcInputError, WorkbookRefused

_ISO_DATE = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}")
# Excel's number entry, in ASCII: optional sign, digits with an optional fraction (or a
# bare fraction), optional exponent. No "_" separators, no inf/nan, no other scripts.
_PLAIN_NUMBER = re.compile(r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?")
_UNSIGNED_NUMBER = re.compile(r"(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[eE][+-]?[0-9]+)?")
_NUMBER_DECORATION = frozenset("$€£¥%,")
_EXCEL_MAX = 9.99999999999999e307  # the largest number Excel accepts typed into a cell
_EXCEL_MIN = 2.2251e-308  # the smallest positive number Excel holds
_TIME = re.compile(r"[0-9]{1,2}:[0-9]{1,2}(?::[0-9]{1,2}(?:\.[0-9]+)?)?(?:\s*[AaPp][Mm])?")
_DATE_TIME = re.compile(
    r"[0-9]{4}-[0-9]{1,2}-[0-9]{1,2}[Tt ]+[0-9]{1,2}:[0-9]{2}(?::[0-9]{2}(?:\.[0-9]+)?)?Z?"
)
# Day, month and year in any order or with two parts (``30/06/2024``, ``1/2``, ``2024-6``).
_OTHER_DATE = re.compile(r"([0-9]{1,4})[/.-]([0-9]{1,4})(?:[/.-]([0-9]{1,4}))?")
_MONTHS = (
    "jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec|january|february|march|april"
    "|june|july|august|september|october|november|december"
)
# A month name with day and/or year numbers around it: 30-Jun-2024, June 30, 2024,
# Jun 2024, Jun-24. The month alone, or with other words, is text.
_MONTH_DATE = re.compile(
    rf"(?:[0-9]{{1,4}}[ ./,-]+)?(?:{_MONTHS})\.?(?:[ ./,-]+[0-9]{{1,4}}){{0,2}}",
    re.IGNORECASE,
)
_FRACTION = re.compile(r"[+-]?(?:[0-9]+ +)?[0-9]+/[0-9]+")  # 1 1/2 is 1.5 in Excel
_DOT_THOUSANDS = re.compile(r"[+-]?[0-9]{1,3}(?:\.[0-9]{3}){2,}(?:,[0-9]+)?")  # 1.234.567
_CURRENCY = "$€£¥"
_DECORATION = "%,()'" + _CURRENCY
_ERROR_VALUES = frozenset(
    {
        "#NULL!",
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#N/A",
        "#GETTING_DATA",
        "#SPILL!",
        "#CALC!",
        "#FIELD!",
        "#BLOCKED!",
        "#CONNECT!",
        "#BUSY!",
        "#UNKNOWN!",
    }
)
_COLUMN = re.compile(r"^[A-Za-z]{1,3}$")
_COLUMN_RUN = re.compile(r"^([A-Za-z]{1,3}):([A-Za-z]{1,3})$")
_EXCEL_EPOCH = date(1899, 12, 30)
_MARCH_1900 = 61  # 1 March 1900's Excel serial
_TRUE, _FALSE = "TRUE", "FALSE"
_NAME_ERROR = "#NAME?"
_MAX_ROW = 1_048_576
_MAX_COL = 16_384


@dataclass(slots=True)
class CalcRequest:
    """Inputs for :func:`calc`."""

    workbook: Path
    policies: Path
    input_map: Path
    out_dir: Path
    outputs: list[str] = field(default_factory=list)
    variables: Path | None = None
    check_against: Path | None = None
    ir: Path | None = None
    as_of: date | None = None
    tolerance: float = 1e-9
    probe_cap: int = 50_000


@dataclass(slots=True, frozen=True)
class CalcResult:
    """The files a run wrote; ``rows_csv`` only with ``variables``."""

    results_csv: Path
    rows_csv: Path | None
    trust_report: Path
    paths_csv: Path
    run_json: Path


# -- input values --------------------------------------------------------------


def coerce_input(raw: str, text_format: bool) -> float | str | bool:
    """Convert a policy value into the value set into its cell.

    The cell's number format decides, not the value it holds:

    - a cell formatted Text (``@``) keeps the value as text, as written, less one
      leading apostrophe;
    - any other cell reads an ISO ``YYYY-MM-DD`` date as its Excel 1900 serial,
      ``TRUE``/``FALSE`` (any case) as a boolean, a plain ASCII decimal (optional
      sign, digits, optional fraction and exponent) as that number, and anything else
      as text. So ``200`` set over a placeholder ``-`` is the number 200, and ``5``
      set into a boolean cell is the number 5.

    A value set as text that is not a plain number is refused, in any cell, when the
    engine reads it as a date before 1 March 1900: ``=DATEVALUE(A1)`` below 61, or,
    for text that is not number-like, ``=A1+0`` a whole number below 61
    (:func:`_engine_reads_early`). The engine is asked, not a list of date shapes.

    The result is the cell's value, not what someone would type: Excel's typing rules
    for other formats are not applied (a percentage cell takes ``0.05`` for 5%), and a
    number keeps Python float precision (no 15-digit truncation).

    Raises:
        CalcInputError: on a cell not formatted Text, for a spelling whose meaning
            depends on the locale (``5%``, ``1,000``, ``$100``, ``(100)``, digits other
            than 0-9, a date not written ``YYYY-MM-DD``, a time), a leading apostrophe,
            an error value, a number outside Excel's range; on any cell, an ISO
            date before 1900-03-01 or text the engine reads as a date before then.
    """
    if text_format:
        # Excel's entry prefix: '123 typed into a cell holds the text 123.
        kept = raw[1:] if raw.startswith("'") else raw
        # A date function reads an ISO date held as text as that date (DATEVALUE), so
        # one in the 1900 leap-year region is refused as in any other cell.
        text = kept.strip(" ")
        if _ISO_DATE.fullmatch(text) and _before_march_1900(text):
            raise _early_date(raw, text_cell=True)
        if not _PLAIN_NUMBER.fullmatch(text) and _engine_reads_early(kept):
            raise _early_text(raw, kept, text_cell=True)
        return kept
    # Excel's entry ignores ordinary spaces around a number, date or boolean, not other
    # white space (a non-breaking space makes the entry text).
    text = raw.strip(" ")
    if _ISO_DATE.fullmatch(text):
        return _iso_serial(raw, text)
    if text.upper() in (_TRUE, _FALSE):
        return text.upper() == _TRUE
    if _PLAIN_NUMBER.fullmatch(text):
        return _excel_number(raw, text)
    spelling = _locale_spelling(text)
    if spelling is not None:
        raise CalcInputError(f"{raw!r} is {spelling}")
    if _engine_reads_early(raw):
        raise _early_text(raw, raw, text_cell=False)
    return raw


def _early_text(raw: str, text: str, text_cell: bool) -> CalcInputError:
    """The refusal of text the engine reads as a date before 1 March 1900; when it
    reads as serial 0 and not as a date (a midnight time such as ``0:00``), a
    message that fits a time."""
    if text_number_reads(text) == (0.0, None):
        return CalcInputError(
            f"{raw!r} reads as serial 0 (midnight, or 0 January 1900), which the engine "
            "does not compute as Excel does; give a later time or a date from 1 March "
            "1900 on"
        )
    return _early_date(raw, text_cell=text_cell)


def _engine_reads_early(text: str) -> bool:
    """True when the engine reads the text ``text`` held in a cell as a date before
    1 March 1900: ``=DATEVALUE(A1)`` gives a number below 61; or ``text`` is not
    number-like (:func:`_number_like`) and ``=A1+0`` gives a whole number below 61
    (``Dec-1-1899`` is -29 and ``1.5.1900`` is 6 there; a date read is whole, so
    ``12:00``, 0.5, is kept). Excel's serials before March 1900 count a 29 February
    1900 the engine does not, and Excel has no dates before 1900 where the engine
    reads some, so such text is refused (D4). The engine is asked, not a list of date
    shapes."""
    plus_zero, datevalue = text_number_reads(text)
    if datevalue is not None and datevalue < _MARCH_1900:
        return True
    return (
        plus_zero is not None
        and plus_zero < _MARCH_1900
        and plus_zero.is_integer()
        and not _number_like(text)
    )


def _number_like(text: str) -> bool:
    """True when ``text`` is a number once currency symbols, ``%``, thousands commas,
    white space and one sign or one pair of surrounding parentheses are removed
    (``-$1,000.00``, ``(5)``, ``-.5%``): text the engine reads as a number, not a
    date."""
    bare = "".join(ch for ch in text if ch not in _NUMBER_DECORATION and not ch.isspace())
    if bare[:1] in "+-" and bare:
        bare = bare[1:]
    elif bare.startswith("(") and bare.endswith(")"):
        bare = bare[1:-1]
    return _UNSIGNED_NUMBER.fullmatch(bare) is not None


def _before_march_1900(text: str) -> bool:
    """True when the ISO date ``text`` falls before 1900-03-01 (Excel serial 61)."""
    year, month, day = (int(part) for part in text.split("-"))
    return (year, month, day) < (1900, 3, 1)


def _early_date(raw: str, text_cell: bool = False) -> CalcInputError:
    """The refusal of a date before 1900-03-01 (D4). In a Text cell a serial is text a
    date function reads as a date too, so the advice there is a later date."""
    advice = (
        "a date function reads this text as a date; enter a date from 1 March 1900 on"
        if text_cell
        else "give the serial number instead"
    )
    return CalcInputError(
        f"{raw!r} is before 1900-03-01: Excel's 1900 date system counts a "
        "29 February 1900 (the 1900 leap-year error), so its serials before March "
        f"1900 are a day off the calendar, and it has no dates before 1900; {advice}"
    )


def _iso_serial(raw: str, text: str) -> float:
    """An ISO date's Excel 1900 serial; dates before 1900-03-01 are refused (D4)."""
    if _before_march_1900(text):
        raise _early_date(raw)
    year, month, day = (int(part) for part in text.split("-"))
    try:
        return float((date(year, month, day) - _EXCEL_EPOCH).days)
    except ValueError as exc:
        raise CalcInputError(f"{raw!r} is not a valid date") from exc


def _excel_number(raw: str, text: str) -> float:
    """A plain decimal as Excel holds it; refused outside the range Excel accepts."""
    value = float(text) + 0.0  # Excel has no negative zero
    if not math.isfinite(value) or abs(value) > _EXCEL_MAX:
        raise CalcInputError(f"{raw!r} is beyond Excel's largest number (9.99999999999999E+307)")
    mantissa = re.split(r"[eE]", text)[0]
    if (value == 0.0 and any(ch in "123456789" for ch in mantissa)) or (
        0.0 < abs(value) < _EXCEL_MIN
    ):
        raise CalcInputError(f"{raw!r} is below Excel's smallest number (2.2251E-308)")
    return value


def _locale_spelling(text: str) -> str | None:
    """Why Excel would type ``text`` into a number, date, time or error by rules calc
    does not apply (most of them the locale's); None when Excel keeps it as text."""
    if text.upper() in _ERROR_VALUES:
        return "an error value; calc cannot set one as an input"
    if text.startswith("'"):
        return (
            "text with a leading apostrophe, which Excel drops (it keeps the rest as "
            "text); give the value without it"
        )
    if any(ch.isspace() and ch != " " for ch in text) and _PLAIN_NUMBER.fullmatch(
        "".join(text.split())
    ):
        return (
            "a number with a non-breaking space or other white space, which Excel does "
            "not ignore (it keeps the entry as text); remove it"
        )
    kind = _locale_kind(text)
    if kind is None:
        return None
    return (
        f"{kind}, which Excel reads by the locale's rules; give a plain decimal "
        "(0.05, 1000, -100) or an ISO date (YYYY-MM-DD)"
    )


def _locale_kind(text: str) -> str | None:
    if _TIME.fullmatch(text) or _DATE_TIME.fullmatch(text):
        return "a time or date-time"
    if _FRACTION.fullmatch(text) and " " in text.strip("+-"):
        return "a fraction"
    if _is_locale_date(text):
        return "a date not written YYYY-MM-DD"
    if _DOT_THOUSANDS.fullmatch(text):
        return "a number with dots between thousands"
    if any(ch.isdecimal() and not ("0" <= ch <= "9") for ch in text):
        if _PLAIN_NUMBER.fullmatch(_ascii_digits(text)):
            return "a number written with digits other than 0-9"
        return None
    bare = "".join(ch for ch in text if ch not in _DECORATION and not ch.isspace())
    if bare == text or not _PLAIN_NUMBER.fullmatch(bare):
        return None
    kinds = [
        ("%", "a percent"),
        (",", "a number with a comma (thousands or decimal)"),
        ("(", "a number in parentheses"),
    ]
    for mark, kind in kinds:
        if mark in text:
            return kind
    if any(ch in _CURRENCY for ch in text):
        return "a currency amount"
    return "a number with spaces or separators"


def _is_locale_date(text: str) -> bool:
    """True when some locale reads ``text`` as a date: digits joined by / - . whose
    parts can be a day (1-31), a month (1-12) and a year (1-2 digits, or 4 digits from
    1900) in day-month-year, month-day-year or year-month-day order, or two of them;
    or a month name with day and/or year numbers. ``123-45-6789`` is text everywhere."""
    if _MONTH_DATE.fullmatch(text):
        return any(ch.isdigit() for ch in text)
    m = _OTHER_DATE.fullmatch(text)
    if m is None:
        return False
    parts = [p for p in m.groups() if p is not None]

    def day(p: str) -> bool:
        return len(p) <= 2 and 1 <= int(p) <= 31

    def month(p: str) -> bool:
        return len(p) <= 2 and 1 <= int(p) <= 12

    def year(p: str) -> bool:
        return len(p) <= 2 or (len(p) == 4 and 1900 <= int(p) <= 9999)

    def long_year(p: str) -> bool:
        return len(p) == 4 and 1900 <= int(p) <= 9999

    if len(parts) == 3:
        a, b, c = parts
        return (
            (day(a) and month(b) and year(c))
            or (month(a) and day(b) and year(c))
            or (long_year(a) and month(b) and day(c))
        )
    a, b = parts
    return (
        (month(a) and day(b))
        or (day(a) and month(b))
        or (month(a) and long_year(b))
        or (long_year(a) and month(b))
    )


def _ascii_digits(text: str) -> str:
    return "".join(str(int(ch)) if ch.isdecimal() else ch for ch in text)


def _as_text(value: StoredValue) -> str:
    """Stored value as the text a policy file would hold (lossless for numbers)."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return _TRUE if value else _FALSE
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else repr(value)
    return str(value)


_NUMBER_TEXT = re.compile(r"^[+-]?(?:[0-9]+\.?[0-9]*|\.[0-9]+)(?:[eE][+-]?[0-9]+)?$")


def _allowed(raw: str, value: float | str | bool | None, allowed: ListItems) -> bool:
    """Excel's list check on the value entered (``value`` is ``raw`` converted for its
    cell, None when it does not convert).

    A literal item is the list's text: it matches the entry as text ignoring case, or,
    when the entry is a number (an ISO date set into a date cell is its serial), an
    item that reads as that number. An item read from a cell keeps the cell's type: a
    number matches number items only, text or a boolean non-number items ignoring case.
    """
    if allowed.literal:
        # A converted entry is checked as entered: without the spaces conversion drops.
        folded = (raw.strip(" ") if isinstance(value, (bool, float)) else raw).lower()
        for item in allowed.items:
            text = _as_text(item)
            if text.lower() == folded:
                return True
            if isinstance(value, float) and _NUMBER_TEXT.match(text) and float(text) == value:
                return True
        return False
    if isinstance(value, float):
        return any(isinstance(item, float) and item == value for item in allowed.items)
    text = (_as_text(value) if value is not None else raw).lower()
    return any(
        not isinstance(item, float) and _as_text(item).lower() == text for item in allowed.items
    )


# -- resolving targets ---------------------------------------------------------


_RANGE_FIELD_HINT = (
    'to set one value per cell, write the field as {"range": ..., "period_start": N} '
    "with a policies.csv column per period"
)


def _single(graph: WorkbookGraph, target: str, what: str, hint: str) -> CellRef:
    cells = graph.resolve_target(target)
    if len(cells) > 1:
        # Reading only the first cell would leave the others at their stored values:
        # a vector input set in one cell gives a wrong number the trust run cannot see.
        raise CalcInputError(
            f"{what} {target!r} covers {len(cells)} cells; it must be a single cell. {hint}"
        )
    if len(cells) != 1:
        raise CalcInputError(f"{what} {target!r} must be a single cell")
    return cells[0]


def _constant_cell(graph: WorkbookGraph, cell: CellRef, what: str) -> CellRef:
    """``cell`` when a policy value can be set into it, as Excel's entry would.

    Raises:
        CalcInputError: naming ``what`` and the cell when it holds a formula, lies in an
            array formula's range, or lies inside a merged cell other than at its
            top-left cell.
    """
    if graph.formula(cell) is not None:
        raise CalcInputError(f"{what} maps onto formula cell {cell.a1()}")
    anchor = graph.array_anchor(cell)
    if anchor is not None:
        # Excel computes every cell of an array formula's range; none takes a constant.
        raise CalcInputError(
            f"{what} maps onto formula cell {cell.a1()} (in the array formula at {anchor.a1()})"
        )
    merge = graph.merge_of(cell)
    if merge is not None:
        top_left, bottom_right = merge
        span = f"{top_left.a1()}:{bottom_right.a1().rpartition('!')[2]}"
        # Excel holds a merge's value in its top-left cell only; the engine would hold
        # a value here that formulas reading the merge's range then see.
        raise CalcInputError(
            f"{what} maps onto {cell.a1()}, inside the merged cell {span}; Excel keeps a "
            f"merged cell's value only in its top-left cell {top_left.a1()}"
        )
    return cell


def _input_cell(graph: WorkbookGraph, target: str, what: str, hint: str = "") -> CellRef:
    cell = _single(graph, target, what, hint or "Give each cell its own entry")
    return _constant_cell(graph, cell, f"{what} {target!r}")


@dataclass(slots=True, frozen=True)
class _Vector:
    """A ``map.json`` range field resolved: its cells in period order."""

    field: VectorField
    cells: list[CellRef]

    def columns(self) -> list[str]:
        """The ``policies.csv`` column of each cell, in period order."""
        return [self.field.column(self.field.period_start + i) for i in range(len(self.cells))]

    def periods(self) -> list[int]:
        return [self.field.period_start + i for i in range(len(self.cells))]


def _vector_inputs(graph: WorkbookGraph, vf: VectorField) -> tuple[_Vector, dict[str, CellRef]]:
    """A range field expanded into one-cell inputs, ``prem[1]`` -> its first cell.

    Raises:
        CalcInputError: naming the field (and each cell) for a target that does not
            resolve, a 2-D range or one over several sheets, and every cell that cannot
            take a value (:func:`_constant_cell`).
    """
    what = f"map field {vf.name!r}"
    if graph.whole_target(vf.target):
        # A whole column starts at row 1 (a whole row at column A), usually a header,
        # and ends where the sheet's used range ends, so the periods would move with it.
        raise CalcInputError(
            f"{what}: range {vf.target!r} is a whole column or row, which starts at row 1 "
            "or column A and ends where the sheet's used range does; give the range's "
            "first and last cell (Inputs!B3:B7)"
        )
    cells = line_cells(graph.resolve_target(vf.target), vf.target, what)
    if not cells:
        raise CalcInputError(f"{what}: range {vf.target!r} holds no cells")
    vector = _Vector(vf, cells)
    inputs: dict[str, CellRef] = {}
    problems: list[str] = []
    for column, period, cell in zip(vector.columns(), vector.periods(), cells, strict=True):
        try:
            inputs[column] = _constant_cell(
                graph, cell, f"map field {column!r} (period {period} of {vf.target!r})"
            )
        except CalcInputError as exc:
            problems.append(str(exc))
    merged = [graph.merge_of(c) for c in cells]
    if any(m is not None for m in merged):
        tops = list(
            dict.fromkeys(m[0] if m is not None else c for c, m in zip(cells, merged, strict=True))
        )
        example = ",".join(_absolute(c) for c in tops[:4]) + (",..." if len(tops) > 4 else "")
        problems.append(
            f"range field {vf.name!r} ({vf.target!r}) covers merged cells: define a name "
            f"over each merge's top-left cell, such as {example}, and give that name as "
            "its range"
        )
    if problems:
        raise CalcInputError("; ".join(problems))
    return vector, inputs


def _absolute(cell: CellRef) -> str:
    """``Sheet!$B$3``, as a defined name's reference is written."""
    sheet, _, ref = cell.a1().rpartition("!")
    m = re.match(r"([A-Z]+)([0-9]+)$", ref)
    return f"{sheet}!${m.group(1)}${m.group(2)}" if m is not None else cell.a1()


def _sheet(graph: WorkbookGraph, name: str, what: str) -> str:
    """The workbook's spelling of a sheet named in any case (Excel ignores case)."""
    sheet = graph.sheet(name)
    if sheet is None:
        raise CalcInputError(f"unknown sheet {name!r} in {what}")
    return sheet


def _column(letters: str, what: str) -> int:
    if not _COLUMN.match(letters):
        raise CalcInputError(f"{what} {letters!r} is not a column letter")
    return _col_to_number(letters)


def _columns(letters: str, cells: list[CellRef], what: str) -> list[int]:
    """The results-sheet column of each of ``cells`` (in period order): one letter for
    one cell, or a left-to-right run such as ``C:G`` of exactly as many columns.

    Raises:
        CalcInputError: naming ``what`` and the cells when the run's length or
            direction does not match them.
    """
    span = cells[0].a1() if len(cells) == 1 else f"{cells[0].a1()} to {cells[-1].a1()}"
    run = _COLUMN_RUN.match(letters)
    if run is None:
        col = _column(letters, f"{what}: results column")
        if len(cells) == 1:
            return [col]
        first = _number_to_col(col)
        raise CalcInputError(
            f"{what} covers {len(cells)} cells ({span}) but results column {letters!r} is "
            f"one column: give a run of {len(cells)} columns, such as "
            f"'{first}:{_number_to_col(col + len(cells) - 1)}'"
        )
    lo, hi = _col_to_number(run.group(1)), _col_to_number(run.group(2))
    if hi < lo:
        # Cell i is compared with the i-th column from the left; a run written right to
        # left would pair each cell with another period's column.
        raise CalcInputError(
            f"{what}: results columns {letters!r} run right to left; write them left to "
            f"right ('{run.group(2)}:{run.group(1)}'), in the order of the cells ({span})"
        )
    if hi - lo + 1 != len(cells):
        raise CalcInputError(
            f"{what} covers {len(cells)} cell(s) ({span}) but results columns {letters!r} "
            f"are {hi - lo + 1}: give a run of {len(cells)} columns"
        )
    return list(range(lo, hi + 1))


def _output_cells(
    graph: WorkbookGraph, outputs: list[str], variables: list[VariableCells]
) -> list[CellRef]:
    """The cells to report.

    Raises:
        CalcInputError: naming every output target that does not resolve, or when
            nothing is asked for.
    """
    cells: dict[CellRef, None] = {}
    problems: list[str] = []
    for target in outputs:
        try:
            cells.update(dict.fromkeys(graph.resolve_target(target)))
        except CalcInputError as exc:
            problems.append(str(exc))
    if problems:
        raise CalcInputError("; ".join(problems))
    for var in variables:
        cells.update(dict.fromkeys(var.cells))
    if not cells:
        raise CalcInputError("nothing to calculate: give --outputs or --variables")
    return list(cells)


def _resolve_targets(
    graph: WorkbookGraph,
    specs: list[VariableSpec],
    outputs: list[str],
    input_map: InputMap,
) -> tuple[list[VariableCells], list[CellRef], dict[str, CellRef], dict[str, _Vector]]:
    """Variables, output cells and mapped inputs, resolved together. A range field
    becomes one input per cell (``prem[1]``, ``prem[2]``, ...), so every check a
    one-cell field gets applies to each of its cells.

    Raises:
        CalcInputError: naming every bad target at once.
    """
    problems: list[str] = []
    variables: list[VariableCells] = []
    cells: list[CellRef] = []
    inputs: dict[str, CellRef] = {}
    vectors: dict[str, _Vector] = {}
    try:
        variables = expand_variables(specs, graph)
    except CalcInputError as exc:
        problems.append(str(exc))
    try:
        cells = _output_cells(graph, outputs, variables)
    except CalcInputError as exc:
        # With no --outputs, "nothing to calculate" only echoes the variables' errors.
        if outputs or not problems:
            problems.append(str(exc))
    for name, target in input_map.fields.items():
        try:
            inputs[name] = _input_cell(graph, target, f"map field {name!r}", _RANGE_FIELD_HINT)
        except CalcInputError as exc:
            problems.append(str(exc))
    for name, vf in input_map.vectors.items():
        try:
            vectors[name], expanded = _vector_inputs(graph, vf)
        except CalcInputError as exc:
            problems.append(str(exc))
            continue
        inputs.update(expanded)
    problems.extend(_shared_cells(inputs, "map fields"))
    if problems:
        raise CalcInputError("; ".join(problems))
    return variables, cells, inputs, vectors


def _policy_columns(file: PolicyFile, vectors: dict[str, _Vector]) -> None:
    """Check each range field's ``policies.csv`` columns against its resolved cells.

    Raises:
        CalcInputError: naming the field, column and cell for a period column that is
            missing, one past the range (refused, not ignored: its value would set
            nothing), and a blank value in a field with no ``"blank"`` opt-in.
    """
    problems: list[str] = []
    for name, vector in vectors.items():
        vf = vector.field
        have = set(file.periods.get(name, []))
        cell_of = dict(zip(vector.periods(), vector.cells, strict=True))
        missing = [f"{vf.column(p)} ({cell_of[p].a1()})" for p in vector.periods() if p not in have]
        if missing:
            problems.append(
                f"{file.path} is missing mapped field(s) of range field {name!r}: "
                f"{', '.join(missing)}"
            )
        first, last = vector.periods()[0], vector.periods()[-1]
        extra = [vf.column(p) for p in sorted(have) if p not in cell_of]
        if extra:
            problems.append(
                f"{file.path} has column(s) {', '.join(extra)} outside range field "
                f"{name!r}: {vf.target!r} covers periods {first} to {last} "
                f"({vector.cells[0].a1()} to {vector.cells[-1].a1()}); remove them or "
                "widen the range"
            )
    if problems:
        raise CalcInputError("; ".join(problems))
    for policy in file.policies:
        for name, vector in vectors.items():
            if vector.field.blank is not None:
                continue
            for column, cell in zip(vector.columns(), vector.cells, strict=True):
                if not policy.values[column].strip():
                    problems.append(
                        f"policy {policy.id!r}: blank value for field {column!r} "
                        f'({cell.a1()}); give a value, or set "blank": "stored" on map '
                        f"field {name!r}"
                    )
        if problems:
            raise CalcInputError("; ".join(problems))


def _shared_cells(entries: dict[str, CellRef], what: str) -> list[str]:
    """One problem per cell that two entries resolve to: a cell holds one value, so
    one entry would be dropped without a word."""
    by_cell: dict[CellRef, list[str]] = {}
    for name, cell in entries.items():
        by_cell.setdefault(cell, []).append(name)
    return [
        f"{what} {' and '.join(repr(n) for n in sorted(names))} both resolve to {cell.a1()}"
        for cell, names in sorted(by_cell.items())
        if len(names) > 1
    ]


def _vector_record(
    vectors: dict[str, _Vector], use: dict[str, dict[str, object]]
) -> dict[str, dict[str, object]]:
    """``run.json``'s ``vectors``: per range field its range, periods, cells and
    ``blank`` opt-in. Each cell's entry in ``use`` (``prem[3]``) gains the field and the
    period it sets, so ``inputs`` stays one entry per cell set."""
    record: dict[str, dict[str, object]] = {}
    for name, vector in vectors.items():
        vf = vector.field
        for column, period in zip(vector.columns(), vector.periods(), strict=True):
            use[column]["vector"] = name
            use[column]["period"] = period
        record[name] = {
            "range": vf.target,
            "period_start": vf.period_start,
            "periods": len(vector.cells),
            "cells": [c.a1() for c in vector.cells],
            "blank": vf.blank,
        }
    return record


def _input_use(
    graph: WorkbookGraph,
    inputs: dict[str, CellRef],
    reach: frozenset[CellRef],
    id_field: str,
    vectors: dict[str, _Vector] | None = None,
    *,
    hidden: HiddenReads | None = None,
    warnings: dict[str, str] | None = None,
) -> dict[str, dict[str, object]]:
    """Per map field, the cell it sets and whether a requested output reads it, for
    ``run.json``: True, False, or ``"unknown"`` when only a read the graph cannot place
    (through a dynamic reference, a name holding a formula, a 3-D reference) may reach
    it. An ``"unknown"`` entry also gets ``unknown_via``, naming those reads.

    A field none of whose cells any formula provably reads is accepted, with a line in
    ``warnings`` under its name: one such read anywhere may be all that keeps a
    mis-mapped field (a range one row off) from being refused. The id field is exempt.
    The run keeps the line only for a field its policies cannot settle
    (:func:`_unread_in_run`).

    Raises:
        CalcInputError: naming every field no formula can read: its value would
            change nothing, so each policy would get the stored inputs' answer as
            ``ok``. The id field is exempt (writing the id into a display cell is a
            documented use).
    """
    use: dict[str, dict[str, object]] = {}
    problems: list[str] = []
    vector_of = {
        column: vector for vector in (vectors or {}).values() for column in vector.columns()
    }
    unread_vectors: list[_Vector] = []
    for name, cell in inputs.items():
        if hidden is None:
            hidden = hidden_reads(graph)  # one workbook scan per run
        read = field_read(graph, cell, reach, hidden)
        vector = vector_of.get(name)
        if read is None and vector is not None:
            problems.append(
                f"map field {name!r} sets {cell.a1()}, which no formula reads, so its "
                "value would change nothing"
            )
            if vector not in unread_vectors:
                unread_vectors.append(vector)
        elif read is None and name != id_field:
            problems.append(
                f"map field {name!r} sets {cell.a1()}, which no formula reads, so its "
                "value would change nothing; map the field onto the input cell the "
                "formulas read"
            )
        use[name] = {
            "target": cell.a1(),
            "read_by_requested_outputs": False if read is None else read,
        }
        if read == UNKNOWN:
            use[name]["unknown_via"] = _via_text(hidden.sources_of(cell))
    if warnings is not None and hidden is not None and not problems:
        warnings.update(_unknown_field_warnings(graph, hidden, inputs, use, id_field, vector_of))
    for vector in unread_vectors:
        target = f"range field {vector.field.name!r} ({vector.field.target!r})"
        assert hidden is not None
        read_nearby = [
            f"{cell.a1()}, just {where} it, is read"
            for cell, where in _neighbours(vector.cells)
            if field_read(graph, cell, reach, hidden) is not None
        ] + [
            f"{_span(moved)}, {where}, is read"
            for moved, where in _beside(vector.cells)
            if any(field_read(graph, cell, reach, hidden) is not None for cell in moved)
        ]
        if read_nearby:
            problems.append(f"{target} may be shifted: {'; '.join(read_nearby)}")
        else:
            problems.append(
                f"{target} may be shifted or too long: give the range the cells the formulas read"
            )
    if problems:
        raise CalcInputError("; ".join(problems))
    return use


def _via_text(sources: list[HiddenSource]) -> str:
    """The reads that cannot be placed and may reach a cell: the first by cell, and how
    many more."""
    if not sources:
        return ""
    more = len(sources) - 1
    first = sources[0].describe()
    return f"{first} (and {more} more)" if more else first


def _unknown_field_warnings(
    graph: WorkbookGraph,
    hidden: HiddenReads,
    inputs: dict[str, CellRef],
    use: dict[str, dict[str, object]],
    id_field: str,
    vector_of: dict[str, _Vector],
) -> dict[str, str]:
    """Per field (a range field counted once) none of whose cells any formula provably
    reads, one line: only a read that cannot be placed keeps it from being refused."""
    fields: dict[str, list[str]] = {}
    for name in inputs:
        vector = vector_of.get(name)
        fields.setdefault(vector.field.name if vector is not None else name, []).append(name)
    out: dict[str, str] = {}
    for field_name, names in fields.items():
        if field_name == id_field:
            continue
        if not all(only_hidden(graph, inputs[n], hidden) for n in names):
            continue
        vector = vector_of.get(names[0])
        target = vector.field.target if vector is not None else use[names[0]]["target"]
        via = use[names[0]]["unknown_via"]
        out[field_name] = (
            f"map field {field_name!r} ({target}): no formula provably reads it; only a "
            f"read calc cannot place may ({via}), so a field mapped onto the wrong cells "
            "is not refused; check that it sets the cells the formulas read"
        )
    return out


def _beside(cells: list[CellRef]) -> list[tuple[list[CellRef], str]]:
    """A range moved one step across it: the rows above and below a range along a row,
    the columns to the left and right of one down a column, where they are on the
    sheet."""
    first, last = cells[0], cells[-1]
    across = len(cells) > 1 and first.row == last.row
    if across:
        steps = [((-1, 0), "the row above"), ((1, 0), "the row below")]
    else:
        steps = [((0, -1), "the column to the left"), ((0, 1), "the column to the right")]
    out: list[tuple[list[CellRef], str]] = []
    for (dr, dc), where in steps:
        moved = [CellRef(c.sheet, c.row + dr, c.col + dc) for c in cells]
        if all(m.row >= 1 and m.col >= 1 for m in moved):
            out.append((moved, where))
    return out


def _span(cells: list[CellRef]) -> str:
    """``Sheet!B4:P4`` for a run of cells (``Sheet!B4`` for one)."""
    if len(cells) == 1:
        return cells[0].a1()
    return f"{cells[0].a1()}:{cells[-1].a1().rpartition('!')[2]}"


def _neighbours(cells: list[CellRef]) -> list[tuple[CellRef, str]]:
    """The cell one step before a range's first cell and one after its last, along the
    range (down a column; across a row), where they are on the sheet."""
    first, last = cells[0], cells[-1]
    across = len(cells) > 1 and first.row == last.row
    step = (0, 1) if across else (1, 0)
    out: list[tuple[CellRef, str]] = []
    before = CellRef(first.sheet, first.row - step[0], first.col - step[1])
    if before.row >= 1 and before.col >= 1:
        out.append((before, "before"))
    out.append((CellRef(last.sheet, last.row + step[0], last.col + step[1]), "after"))
    return out


# -- reports -------------------------------------------------------------------


def _settings_record(settings: WorkbookSettings, refused: list[str]) -> dict[str, Any]:
    record: dict[str, Any] = asdict(settings)
    record["refused"] = refused
    return record


def _trust_report(
    *,
    graph: WorkbookGraph | None,
    trust: TrustResult | None,
    patterns: dict[CellRef, list[Reason]],
    settings: WorkbookSettings,
    refused: list[str],
    held: dict[CellRef, list[str]],
    check: dict[str, Any] | None,
    plan: ProbePlan | None = None,
    roots: list[RootFailure] | None = None,
    locale: dict[CellRef, Reason] | None = None,
) -> dict[str, Any]:
    failures = (
        sorted(
            trust.failures,
            key=lambda f: (f.reason.kind is not ReasonKind.silently_wrong, f.cell),
        )
        if trust is not None
        else []
    )
    return {
        "formula_cells": len(graph.formula_cells()) if graph is not None else None,
        "checked": trust.checked if trust is not None else None,
        "reproduced": trust.reproduced if trust is not None else None,
        "share": trust.share if trust is not None else None,
        "reads_refused": trust.reads_refused if trust is not None else None,
        "failures": [
            {"cell": f.cell.a1(), "kind": f.reason.kind.value, "detail": f.reason.detail}
            for f in failures
        ],
        "failure_roots": [
            {
                "cell": r.failure.cell.a1(),
                "kind": r.failure.reason.kind.value,
                "detail": r.failure.reason.detail,
                "inherited_by": r.inherited_by,
            }
            for r in (roots or [])
        ],
        "refused_patterns": [
            {"cell": cell.a1(), "detail": r.detail} for cell, rs in patterns.items() for r in rs
        ],
        "settings": _settings_record(settings, refused),
        "held_external_links": [{"cell": cell.a1(), "refs": refs} for cell, refs in held.items()],
        "locale_formula_text": [
            {"cell": cell.a1(), "detail": r.detail} for cell, r in sorted((locale or {}).items())
        ],
        "check_against": check,
        "probes_unplaced": _unplaced_count(plan),
        "probes_over_cap": plan.over_cap if plan is not None else 0,
    }


def _unplaced_count(plan: ProbePlan | None) -> int:
    return sum(len(k) for k in plan.unplaced.values()) if plan is not None else 0


def _run_record(
    req: CalcRequest,
    sha: str,
    *,
    ironcalc: str | None,
    plan: ProbePlan | None,
    variables: dict[str, dict[str, object]],
    inputs: dict[str, dict[str, object]] | None = None,
    vectors: dict[str, dict[str, object]] | None = None,
    warnings: list[str] | None = None,
) -> dict[str, Any]:
    from xl_marinade import __version__

    return {
        "ironcalc_version": ironcalc,
        "marinade_version": __version__,
        "workbook_sha256": sha,
        "tolerance": req.tolerance,
        "as_of": req.as_of.isoformat() if req.as_of else None,
        "probe_cap": req.probe_cap,
        "probes_unplaced": _unplaced_count(plan),
        "variables": variables,
        "inputs": inputs or {},
        "vectors": vectors or {},
        "warnings": warnings or [],
    }


# -- the run -------------------------------------------------------------------


@dataclass(slots=True)
class _Session:
    """Everything one run holds once the engine is loaded."""

    req: CalcRequest
    graph: WorkbookGraph
    engine: Engine
    plan: ProbePlan
    inputs: dict[str, CellRef]
    resets: list[CellRef]
    stored_name_errors: frozenset[CellRef] = frozenset()
    """Outputs that are ``#NAME?`` in the trust run (on the stored inputs)."""
    spills: list[ArrayRange] = field(default_factory=list)
    """Dynamic arrays, whose spill can grow past the range the workbook stored."""
    landing: LandingCheck | None = None
    """Roots for landed cells the plan did not probe."""
    static_up: frozenset[CellRef] = frozenset()
    """The outputs' upstream in the static graph."""
    vectors: dict[str, _Vector] = field(default_factory=dict)
    """The range fields, by name; their cells are in ``inputs`` as ``prem[1]``, ..."""
    blank: dict[str, str] = field(default_factory=dict)
    """Per input (``prem[3]``) of a range field with a ``"blank"`` opt-in, the opt-in."""
    text_cells: frozenset[CellRef] = frozenset()
    """The inputs formatted as Text: they take a policy value as text, as written."""
    date_reads: dict[CellRef, list[CellRef]] = field(default_factory=dict)
    """Per input cell, the formula cells that pass it directly as a date argument."""
    not_read: list[Reason] = field(default_factory=list)
    """``input_not_read`` for every output of every policy: the fields no policy in the
    run reaches (:func:`_unread_in_run`)."""

    def reset(self) -> None:
        """Put every mapped input (and the selector) back to its stored value."""
        for cell in self.resets:
            if not self.graph.has_stored(cell):
                self.engine.clear(cell)
                continue
            value = self.graph.stored(cell)
            if value is not None:
                self.engine.set_value(cell, value)

    def converted(self, cell: CellRef, raw: str) -> float | str | bool | None:
        """``raw`` as it would be set into ``cell``; None when it does not convert."""
        try:
            return coerce_input(raw, cell in self.text_cells)
        except CalcInputError:
            return None

    def set_blank(self, name: str, cell: CellRef, what: str) -> None:
        """Apply a range field's ``"blank"`` opt-in to ``cell``: after :meth:`reset` it
        already holds its stored value, so ``stored`` leaves it.

        Raises:
            CalcInputError: when the field has no opt-in (the run checks this first).
        """
        mode = self.blank.get(name)
        if mode is None:
            raise CalcInputError(f"{what} ({cell.a1()}): blank value")

    def set_input(self, cell: CellRef, raw: str, what: str) -> None:
        try:
            value = coerce_input(raw, cell in self.text_cells)
        except CalcInputError as exc:
            raise CalcInputError(f"{what} ({cell.a1()}): {exc}") from exc
        self.engine.set_value(cell, value)

    def recalc(self) -> ProbeReadings:
        self.engine.evaluate()
        return read_probes(self.engine, self.plan)


def _id_rows(graph: WorkbookGraph, sheet: str, column: int, first_row: int) -> dict[str, int]:
    """Id text -> row, from ``first_row`` down to the first id cell with no stored value.

    A formula id cell whose result is ``""`` has a stored value (it is not blank in
    Excel), so the walk goes on past it; ``""`` itself is not an id.
    """
    rows: dict[str, int] = {}
    row = first_row
    while graph.has_stored(CellRef(sheet, row, column)):
        pid = _as_text(graph.stored(CellRef(sheet, row, column))).strip()
        if pid:
            rows.setdefault(pid, row)
        row += 1
    return rows


@dataclass(slots=True)
class _Mismatches:
    """The input sets that did not reproduce one ``--check-against`` output.

    ``keys`` are the branch and lookup probes upstream of the output (``unplaced`` when
    one of them could not be placed). ``sets`` groups the mismatching sets by their path
    through those probes; per path it keeps the smallest reasons only, as many as a
    label can carry, so a policy compares once per distinct path and memory stays
    bounded however many sets mismatch.
    """

    keys: frozenset[PathKey]
    unplaced: bool
    sets: dict[PathSignature, list[Reason]] = field(default_factory=dict)

    def add(self, signature: PathSignature, reason: Reason) -> None:
        kept = self.sets.setdefault(signature, [])
        if reason in kept:
            return
        kept.append(reason)
        kept.sort(key=reason_key)
        del kept[MAX_REASONS_PER_KIND:]


def _json_value(value: EngineValue) -> float | str | bool | None:
    """A value as JSON can hold it: non-finite numbers become their ``repr``, and the
    engine's ``-0.0`` is ``0.0``, as Excel shows it."""
    if isinstance(value, float) and not math.isfinite(value):
        return repr(value)
    if isinstance(value, float):
        return value + 0.0
    return value


def _difference(stored: StoredValue, got: EngineValue) -> float | None:
    """``|stored - got|`` scaled as the tolerance is (relative, absolute below 1)."""
    numbers = [v for v in (stored, got) if isinstance(v, int | float) and not isinstance(v, bool)]
    if len(numbers) != 2:
        return None
    e, g = (float(v) for v in numbers)
    if not (math.isfinite(e) and math.isfinite(g)):
        return None
    return abs(e - g) / max(1.0, abs(e), abs(g))


def _check_against(
    s: _Session, check: CheckAgainst, evidence: ExercisedBuilder
) -> tuple[dict[CellRef, _Mismatches], dict[str, Any]]:
    """Recalculate every stored input set. A set that matched adds the paths it took to
    ``evidence``; per output, return the sets that did not with the path each took.

    Each set's readings are dropped once folded in, so memory does not grow with the
    number of sets (a mismatching set keeps only its path signature)."""
    graph = s.graph
    results_sheet = _sheet(graph, check.results_sheet, "results.sheet")
    results = _id_rows(
        graph, results_sheet, _column(check.id_column, "results.id_column"), check.first_row
    )
    outputs = _check_outputs(graph, check.outputs)
    table_rows: dict[str, int] = {}
    table_cols: dict[CellRef, int] = {}
    table_names: dict[CellRef, str] = {}
    table_sheet = ""
    if check.table is not None:
        t = check.table
        table_sheet = _sheet(graph, t.sheet, "inputs.table.sheet")
        table_rows = _id_rows(
            graph, table_sheet, _column(t.id_column, "table.id_column"), t.first_row
        )
        entries: list[tuple[str, str, CellRef, int]] = []  # (label, input name, cell, col)
        for name, letters in t.fields.items():
            vector = s.vectors.get(name)
            if vector is not None:
                cols = _columns(letters, vector.cells, f"check table field {name!r}")
                for column, cell, col in zip(vector.columns(), vector.cells, cols, strict=True):
                    entries.append((f"'{name}' ({column})", column, cell, col))
                continue
            if name not in s.inputs:
                raise CalcInputError(f"check table field {name!r} is not in the input map")
            cell = s.inputs[name]
            col = _columns(letters, [cell], f"check table field {name!r}")[0]
            entries.append((repr(name), name, cell, col))
        problems: list[str] = []
        cell_label: dict[CellRef, str] = {}
        col_label: dict[int, str] = {}
        for label, name, cell, col in entries:
            if cell in cell_label:
                problems.append(
                    f"check table fields {cell_label[cell]} and {label} both set {cell.a1()}"
                )
            if col in col_label:
                first, second = sorted((col_label[col], label))
                problems.append(
                    f"check table fields {first} and {second} both read table column "
                    f"{_number_to_col(col)}"
                )
            cell_label.setdefault(cell, label)
            col_label.setdefault(col, label)
            table_cols[cell] = col
            table_names[cell] = name
        if problems:
            raise CalcInputError("; ".join(problems))
    selector = _input_cell(graph, check.selector, "selector") if check.selector else None

    # A set vouches only for the paths that fed the outputs it was compared on: through
    # the cells its own dynamic references landed on, not where the stored inputs did.
    compared = graph.upstream(outputs)
    scoped: dict[CellRef, _Mismatches] = {}
    mismatches: list[dict[str, Any]] = []
    for pid, row in results.items():
        s.reset()
        if selector is not None:
            s.set_input(selector, pid, f"selector for input set {pid!r}")
        else:
            trow = table_rows.get(pid)
            if trow is None:
                raise CalcInputError(f"input set {pid!r} has no row in the check input table")
            for cell, col in table_cols.items():
                src = CellRef(table_sheet, trow, col)
                if not graph.has_stored(src):
                    if table_names[cell] in s.blank:
                        # A range field's opt-in covers its table cells too.
                        s.set_blank(table_names[cell], cell, f"input set {pid!r}")
                        continue
                    raise CalcInputError(f"input set {pid!r}: no value in {src.a1()}")
                # The table's value as stored (a TRUE stays a boolean): it is what
                # was in the cell when Excel computed that input set's results.
                stored_input = graph.stored(src)
                if stored_input is not None:
                    s.engine.set_value(cell, stored_input)
        try:
            reading = s.recalc()
        except CalcError as exc:
            raise CalcError(f"input set {pid!r}: {exc}") from exc
        matched = True
        for cell, col in outputs.items():
            stored = graph.stored(CellRef(results_sheet, row, col))
            got = s.engine.value(cell)
            if same(stored, got, s.req.tolerance):
                continue
            detail = f"input set {pid!r}: stored {stored!r}, engine {got!r}"
            entry = scoped.get(cell)
            if entry is None:
                entry = _Mismatches(*path_keys(s.plan, graph.upstream([cell])))
                scoped[cell] = entry
            entry.add(
                path_signature(reading, entry.keys, entry.unplaced),
                Reason(ReasonKind.check_against_mismatch, cell, detail),
            )
            mismatches.append(
                {
                    "input_set": pid,
                    "cell": cell.a1(),
                    "detail": detail,
                    "stored": _json_value(stored),
                    "computed": _json_value(got),
                    "relative_difference": _difference(stored, got),
                }
            )
            matched = False
        if matched:
            # Only an input set the engine reproduced vouches for the paths it took,
            # through the cells its dynamic references landed on too.
            evidence.add(reading, only=_fed(graph, outputs, compared, reading.dynamic_refs))
    return scoped, {"input_sets": len(results), "mismatches": mismatches}


def _check_outputs(graph: WorkbookGraph, targets: dict[str, str]) -> dict[CellRef, int]:
    """``check.json``'s ``results.outputs``, cell by cell: a one-cell output with its
    column, a range output with a run of as many columns (``"Proj!C3:C7": "C:G"``).

    Raises:
        CalcInputError: naming every output that does not resolve, is 2-D or spans
            sheets, whose columns do not match its cells, or that shares a cell with
            another.
    """
    problems: list[str] = []
    labelled: dict[str, CellRef] = {}
    outputs: dict[CellRef, int] = {}
    by_column: dict[int, str] = {}
    for target, letters in targets.items():
        what = f"check output {target!r}"
        try:
            cells = line_cells(graph.resolve_target(target), target, what)
            if not cells:
                raise CalcInputError(f"{what} must be a single cell")
            cols = _columns(letters, cells, what)
        except CalcInputError as exc:
            problems.append(str(exc))
            continue
        for cell, col in zip(cells, cols, strict=True):
            label = target if len(cells) == 1 else f"{target} ({cell.a1()})"
            labelled[label] = cell
            outputs[cell] = col
            other = by_column.get(col)
            if other is not None:
                # One results column holds one output's values: one of the two would be
                # compared against another output's numbers.
                problems.append(
                    f"check outputs {other!r} and {label!r} both read results column "
                    f"{_number_to_col(col)}"
                )
            by_column.setdefault(col, label)
    problems.extend(_shared_cells(labelled, "check outputs"))
    if problems:
        raise CalcInputError("; ".join(problems))
    return outputs


def _mismatch_roots(
    roots: dict[CellRef, list[Reason]],
    readings: ProbeReadings,
    mismatches: dict[CellRef, _Mismatches],
) -> None:
    """Add a ``check_against_mismatch`` on each output a mismatching input set reached by
    the path this policy took (or may have taken) too."""
    for cell, entry in mismatches.items():
        mine = path_signature(readings, entry.keys, entry.unplaced)
        for theirs, reasons in entry.sets.items():
            if not same_path(theirs, mine):
                continue
            bucket = roots.setdefault(cell, [])
            seen = set(bucket)
            bucket.extend(r for r in reasons if r not in seen)


def _fed(
    graph: WorkbookGraph,
    roots: Iterable[CellRef],
    static: frozenset[CellRef] | set[CellRef],
    dynamic: dict[CellRef, list[CellRef]],
) -> frozenset[CellRef] | set[CellRef]:
    """The cells that fed ``roots`` in one recalculation: their upstream, where a cell
    with a dynamic reference contributes what it read apart from where its references
    land, plus the cells they landed on this time (``dynamic``). Not the reference an
    ``OFFSET`` starts from, nor where it landed with the stored inputs, unless this
    recalculation landed there. ``static`` is the roots' static upstream, returned as
    it is when nothing in it is dynamic."""
    if not any(graph.is_dynamic(c) for c in static) and not any(c in static for c in dynamic):
        return static
    seen: set[CellRef] = set()
    stack = list(roots)
    while stack:
        cur = stack.pop()
        if cur in seen:
            continue
        seen.add(cur)
        stack.extend(graph.read_precedents(cur))
        stack.extend(dynamic.get(cur, ()))
    return seen


def _paths(
    pid: str,
    plan: ProbePlan,
    readings: ProbeReadings,
    exercised: Exercised,
    reached: Container[CellRef],
) -> list[PathRecord]:
    """The branch and lookup edges this policy took in cells that fed its outputs."""
    records: list[PathRecord] = []
    for probe in plan.probes:
        if probe.cell not in reached:
            continue
        key = (probe.cell, probe.ordinal)
        if probe.kind is ProbeKind.branch:
            outcome = readings.branch.get(key)
            seen = exercised.branches
        elif probe.kind is ProbeKind.lookup:
            outcome = readings.lookup_edge.get(key)
            seen = exercised.lookup_edges
        else:
            continue
        if outcome is None:
            continue
        hit = (probe.family, probe.ordinal, outcome) in seen
        records.append(
            PathRecord(pid, probe.cell, probe.family, probe.kind.value, outcome, hit, probe.ordinal)
        )
    return records


def _spill_growth(s: _Session) -> dict[CellRef, list[CellRef]]:
    """Cells a dynamic array spilled into, for this policy, beyond the range the workbook
    stored, each mapped to its anchor: they read the anchor as its stored cells do.

    A spill grows right and down from its anchor, so a larger one fills the cell below
    the stored range in the anchor's column, or right of it in the anchor's row. A cell
    the workbook holds something in, or one calc writes an input into, holds a value of
    its own: it cannot be part of the spill (Excel would show ``#SPILL!``).
    """
    grown: dict[CellRef, list[CellRef]] = {}
    written = set(s.resets)
    for array in s.spills:
        anchor = array.anchor
        sheet, top, left = anchor

        def filled(cell: CellRef) -> bool:
            if cell in written or s.graph.holds(cell):
                return False
            return s.engine.value(cell) is not None

        rows = array.last_row
        while rows < _MAX_ROW and filled(CellRef(sheet, rows + 1, left)):
            rows += 1
        cols = array.last_col
        while cols < _MAX_COL and filled(CellRef(sheet, top, cols + 1)):
            cols += 1
        for r in range(top, rows + 1):
            for c in range(left, cols + 1):
                if r > array.last_row or c > array.last_col:
                    grown.setdefault(CellRef(sheet, r, c), []).append(anchor)
    return grown


def _allowed_values(s: _Session) -> dict[str, ListItems | None]:
    return {name: s.graph.allowed_values(cell) for name, cell in s.inputs.items()}


def _set_policy(
    s: _Session, policy: Policy, allowed: dict[str, ListItems | None]
) -> tuple[list[Reason], dict[CellRef, tuple[str, str]]]:
    """Reset the inputs and set ``policy``'s values: the reasons for values outside a
    dropdown list, and per input cell written, (field name, value as written)."""
    s.reset()
    outside: list[Reason] = []
    written: dict[CellRef, tuple[str, str]] = {}
    for name, cell in s.inputs.items():
        raw = policy.values[name]
        options = allowed[name]
        what = f"policy {policy.id!r} field {name!r}"
        if not raw.strip():
            # Only a range field with a "blank" opt-in gets here (_policy_columns).
            s.set_blank(name, cell, what)
            continue
        written[cell] = (name, raw)
        if options is None or _allowed(raw, s.converted(cell, raw), options):
            s.set_input(cell, raw, what)
            continue
        detail = f"{name}={raw!r} not in {[_as_text(o) for o in options.items]!r}"
        outside.append(Reason(ReasonKind.input_outside_allowed_values, cell, detail))
        try:
            s.set_input(cell, raw, what)
        except CalcInputError:
            # Refused anyway; the cell keeps its stored value for this policy.
            continue
    return outside, written


def _policy_loop(
    s: _Session,
    policies: list[Policy],
    outputs: list[CellRef],
    variables: list[VariableCells],
    exercised: Exercised,
    static: StaticLabels,
    mismatches: dict[CellRef, _Mismatches],
    writer: PolicyWriter,
) -> None:
    """Recalculate each policy and hand its records to ``writer`` before the next one."""
    allowed = _allowed_values(s)
    for policy in policies:
        outside, written = _set_policy(s, policy, allowed)
        try:
            readings = s.recalc()
        except CalcError as exc:
            raise CalcError(f"policy {policy.id!r}: {exc}") from exc
        roots = policy_roots(s.plan, readings, exercised, include_unplaced=False)
        _mismatch_roots(roots, readings, mismatches)
        for cell, reasons in _early_dates(s, written).items():
            bucket = roots.setdefault(cell, [])
            bucket.extend(r for r in reasons if r not in bucket)
        values = {cell: s.engine.value(cell) for cell in outputs}
        for cell, value in values.items():
            code = engine_error_code(s.engine, cell, value)
            if code is not None:
                reason = Reason(ReasonKind.engine_error, cell, engine_error_detail(code))
            elif _new_name_error(s, cell, value):
                reason = Reason(ReasonKind.engine_error, cell, NAME_OFF_PATH)
            else:
                continue
            bucket = roots.setdefault(cell, [])
            if reason not in bucket:
                bucket.append(reason)
        dynamic = dict(readings.dynamic_refs)
        for cell, anchors in _spill_growth(s).items():
            dynamic[cell] = sorted({*dynamic.get(cell, ()), *anchors})
        not_read = s.not_read
        if s.landing is not None:
            for cell, reasons in s.landing.roots(dynamic).items():
                bucket = roots.setdefault(cell, [])
                bucket.extend(r for r in reasons if r not in bucket)
        assigned = assign(s.graph, outputs, roots, dynamic, static=static)
        computed: dict[CellRef, tuple[EngineValue, Status, list[Reason]]] = {}
        results: list[OutputValue] = []
        for cell in outputs:
            status, reasons = assigned[cell]
            if not_read:
                reasons = sorted([*reasons, *not_read], key=reason_key)
                if status is Status.OK:
                    status = Status.UNVERIFIED
            if outside:
                status, reasons = Status.REFUSED, sorted([*reasons, *outside], key=reason_key)
            value = values[cell]
            computed[cell] = (value, status, reasons)
            results.append(OutputValue(policy.id, cell, value, status, reasons))
        writer.write_policy(
            results,
            _paths(
                policy.id, s.plan, readings, exercised, _fed(s.graph, outputs, s.static_up, dynamic)
            ),
            rows_for(policy.id, variables, computed.__getitem__),
        )


@dataclass(slots=True, frozen=True)
class _Unread:
    """A map field only dynamic references may read: its name (a range field's, for
    all its cells), the cells it sets with their column names, and those references."""

    name: str
    cells: list[tuple[str, CellRef]]
    via: list[HiddenSource]


def _unread_watch(
    graph: WorkbookGraph,
    hidden: HiddenReads,
    inputs: dict[str, CellRef],
    use: dict[str, dict[str, object]],
    id_field: str,
    plan: ProbePlan,
    vectors: dict[str, _Vector],
) -> list[_Unread]:
    """The fields no formula provably reads whose read a policy's probes can settle.

    A one-cell field qualifies when its cell is ``"unknown"``; a range field when every
    one of its cells is (a range with a cell a formula provably reads is mapped where
    the formulas read). Every read that may reach a cell must be an ``OFFSET`` or
    ``INDIRECT`` in a formula cell, none with a dynamic-reference probe that could not
    be placed: where such a probe exists it reads where the call lands for each policy,
    and where none was planned the call is not upstream of a requested output. Any
    other hidden read (a name holding a formula, a 3-D reference, a formula calc
    cannot parse) leaves the field out: nothing tells whether it reads the cell. The id
    field is exempt."""
    in_vector = {column for vector in vectors.values() for column in vector.columns()}
    groups: list[tuple[str, list[str]]] = [
        (name, [name]) for name in inputs if name not in in_vector and name != id_field
    ]
    groups += [(name, vector.columns()) for name, vector in vectors.items()]
    out: list[_Unread] = []
    for field_name, columns in groups:
        if not all(only_hidden(graph, inputs[c], hidden) for c in columns):
            continue
        cells = [(c, inputs[c]) for c in columns]
        via = sorted(
            {src for _, cell in cells for src in hidden.sources_of(cell)},
            key=lambda src: (src.cell, src.what),
        )
        if via and all(
            src.dynamic and ProbeKind.dynamic_ref not in plan.unplaced.get(src.cell, ())
            for src in via
        ):
            out.append(_Unread(field_name, cells, via))
    return out


def _unread_in_run(s: _Session, watch: list[_Unread], policies: list[Policy]) -> list[_Unread]:
    """The watched fields no policy in the run reaches: for none did a dynamic
    reference land on a cell of the field, or on a formula upstream of one.

    A mapping error shows at run level (a row nobody reads); a field one policy's
    dynamic reads miss and another's hit is an ordinary schedule, so one policy that
    reaches it settles it. A policy for which a reference that may reach the field
    could not be read (its probe errored) or is itself in a landed cell (calc did not
    probe it there) settles it too: nothing is said. One recalculation per policy,
    before the policy loop, and only while a watched field is still unreached."""
    if not watch:
        return []
    left = list(watch)
    allowed = _allowed_values(s)
    for policy in policies:
        _set_policy(s, policy, allowed)
        try:
            readings = s.recalc()
        except CalcError as exc:
            raise CalcError(f"policy {policy.id!r}: {exc}") from exc
        dynamic = dict(readings.dynamic_refs)
        for cell, anchors in _spill_growth(s).items():
            dynamic[cell] = sorted({*dynamic.get(cell, ()), *anchors})
        reached = s.graph.upstream({c for targets in dynamic.values() for c in targets})
        left = [
            w
            for w in left
            if not any(cell in reached for _, cell in w.cells)
            and not any(src.cell in readings.dynamic_unread or src.cell in reached for src in w.via)
        ]
        if not left:
            break
    return left


def _not_read_what(watch: _Unread) -> str:
    column, first = watch.cells[0]
    if len(watch.cells) == 1:
        return f"map field {column!r} ({first.a1()})"
    return f"range field {watch.name!r} ({_span([cell for _, cell in watch.cells])})"


def _not_read_reason(watch: _Unread) -> Reason:
    """``input_not_read`` for a field no policy in the run reaches."""
    detail = (
        f"{_not_read_what(watch)} is not read: no formula provably reads it and no "
        f"dynamic reference reached it for any policy in this run "
        f"({_via_text(watch.via)}); check that the field sets the cells the formulas read"
    )
    return Reason(ReasonKind.input_not_read, watch.cells[0][1], detail)


def _not_read_warning(watch: _Unread) -> str:
    """The ``run.json``/stderr line for a field no policy in the run reaches."""
    return (
        f"{_not_read_what(watch)}: no formula provably reads it and no dynamic reference "
        f"reached it for any policy in this run ({_via_text(watch.via)}), so every "
        "output is unverified_path (input_not_read); check that it sets the cells the "
        "formulas read"
    )


_FIRST_SUPPORTED_SERIAL = 61  # 1900-03-01; below it Excel's 1900 leap-year error applies


def _date_reads(graph: WorkbookGraph, inputs: Iterable[CellRef]) -> dict[CellRef, list[CellRef]]:
    """Per input cell, the formula cells that pass it directly (a reference to that one
    cell) as a date argument of a :data:`DATE_ARGS` function. A date that reaches a date
    function through another formula is not found."""
    moving = set(inputs)
    out: dict[CellRef, list[CellRef]] = {}
    for cell in graph.formula_cells():
        text = graph.formula(cell)
        if text is None or not any(f"{name}(" in text.upper() for name in DATE_ARGS):
            continue
        root = parse_formula(text)
        if root is None:
            continue
        for ref, _ in _date_refs(root):
            source = _ref_cell(graph, cell, ref)
            if source is not None and source in moving:
                readers = out.setdefault(source, [])
                if cell not in readers:
                    readers.append(cell)
    return out


def _early_dates(
    s: _Session, set_cells: dict[CellRef, tuple[str, str]]
) -> dict[CellRef, list[Reason]]:
    """Roots, on each formula cell that reads it as a date, for every input this policy
    set to a number below serial 61. Excel's 1900 date system counts a
    29 February 1900, so serials 1-60 are a day off the calendar, and Excel computes
    with serial 0 where IronCalc gives ``#NUM!``: none of them is compared with Excel.

    ``set_cells`` maps each input cell this policy wrote to (field name, value as
    written)."""
    roots: dict[CellRef, list[Reason]] = {}
    for cell, readers in s.date_reads.items():
        written = set_cells.get(cell)
        if written is None:
            continue
        value = s.engine.value(cell)
        number = 0.0 if value is None else value
        if isinstance(number, str) or float(number) >= _FIRST_SUPPORTED_SERIAL:
            continue
        name, raw = written
        verb = "reads" if len(readers) == 1 else "read"
        detail = (
            f"{name}={raw!r} sets {cell.a1()} to {float(number):g}, which "
            f"{', '.join(r.a1() for r in readers[:3])} {verb} as a date: dates before "
            "1 March 1900 (serial 61) are not supported; enter a later date"
        )
        reason = Reason(ReasonKind.input_date_unsupported, cell, detail)
        for reader in readers:
            bucket = roots.setdefault(reader, [])
            if reason not in bucket:
                bucket.append(reason)
    return roots


def _new_name_error(s: _Session, cell: CellRef, value: EngineValue) -> bool:
    """True when ``cell`` is ``#NAME?`` for this policy but was not in the trust run.

    Excel's ``#NAME?`` comes from the formula's text, not its inputs, so one that only
    a new policy reaches is a function the engine lacks on an arm the trust run never
    took: the engine has nothing to offer for it.
    """
    if value != _NAME_ERROR or cell in s.stored_name_errors:
        return False
    return s.engine.is_error(cell)


def _refuse(req: CalcRequest, settings: WorkbookSettings, reasons: list[str], sha: str) -> NoReturn:
    write_trust_report(
        req.out_dir / "trust_report.json",
        _trust_report(
            graph=None,
            trust=None,
            patterns={},
            settings=settings,
            refused=reasons,
            held={},
            check=None,
        ),
    )
    write_run(
        req.out_dir / "run.json",
        _run_record(req, sha, ironcalc=engine_version(), plan=None, variables={}),
    )
    raise WorkbookRefused(f"workbook refused: {', '.join(reasons)}", reasons=reasons)


def _sha256(path: Path) -> str:
    try:
        return hashlib.sha256(path.read_bytes()).hexdigest()
    except OSError as exc:
        raise CalcInputError(f"cannot read {path}: {exc}") from exc


def calc(req: CalcRequest) -> CalcResult:
    """Recalculate every policy and write ``results.csv``, ``paths.csv``,
    ``trust_report.json``, ``run.json`` and (with ``variables``) ``rows.csv``.

    Raises:
        WorkbookRefused: when a workbook setting refuses the whole workbook; only
            ``trust_report.json`` and ``run.json`` are written.
        CalcInputError: on bad input files, unknown targets, or an input mapped onto
            a formula cell.
        CalcUnavailable: if ``ironcalc`` is not installed.
    """
    if not (math.isfinite(req.tolerance) and req.tolerance >= 0):
        raise CalcInputError(f"tolerance must be a finite number >= 0, got {req.tolerance}")
    if req.probe_cap < 0:
        raise CalcInputError(f"probe_cap must be >= 0, got {req.probe_cap}")
    guard_out_dir(
        req.out_dir,
        CALC_OUTPUTS,
        [req.workbook, req.policies, req.input_map, req.variables, req.check_against, req.ir],
    )
    clear_outputs(req.out_dir, CALC_OUTPUTS)
    sha = _sha256(req.workbook)
    settings = read_settings(req.workbook)
    refused = refusal_reasons(settings)
    if refused:
        _refuse(req, settings, refused, sha)

    input_map = load_input_map(req.input_map)
    policy_file = load_policy_file(req.policies, input_map)
    specs: list[VariableSpec] = load_variables(req.variables) if req.variables else []
    check = load_check_against(req.check_against) if req.check_against else None
    targets = parse_outputs(req.outputs)

    out = req.out_dir
    rows_csv = out / "rows.csv" if req.variables is not None else None
    with tempfile.TemporaryDirectory(prefix="marinade-calc-") as tmp:
        work = Path(tmp)
        graph = open_graph(req.workbook, req.ir, work / "ir")
        # Before the date-text swaps: a cell in an array's range is computed, not text.
        graph.add_arrays(array_ranges(req.workbook))
        graph.add_merges(merged_ranges(req.workbook))
        # Cells proved the same for every policy: they keep the value the trust run
        # compares with Excel's.
        moving_early = _moving_cells(graph, input_map, check)
        fixed = FixedCells(graph, moving_early)
        prepared = prepare_engine_copy(
            req.workbook,
            work / "engine.xlsx",
            as_of=req.as_of,
            date_text=date_text_swaps(graph, inputs=moving_early, fixed=fixed),
        )
        for cell, swaps in prepared.date_text.items():
            graph.set_formula(cell, replace_date_args(graph.formula(cell) or "", swaps))
        variables, outputs, inputs, vectors = _resolve_targets(graph, specs, targets, input_map)
        _policy_columns(policy_file, vectors)
        static_up = frozenset(graph.upstream(outputs))
        hidden = hidden_reads(graph)
        field_warnings: dict[str, str] = {}
        id_field = input_map.id_field or "id"
        input_use = _input_use(
            graph, inputs, static_up, id_field, vectors, hidden=hidden, warnings=field_warnings
        )
        vector_use = _vector_record(vectors, input_use)
        patterns = _merge_patterns(
            _with_unheld_externals(
                graph,
                prepared,
                scan_patterns(
                    graph,
                    as_of=req.as_of,
                    data_table_cells=prepared.data_table_cells,
                    engine_lacks=functions_engine_lacks,
                ),
            ),
            input_dependent_lookups(graph, set(inputs.values())),
            _relative_lists(graph, inputs),
        )
        moving = set(inputs.values())
        if check is not None and check.selector is not None:
            moving.add(_input_cell(graph, check.selector, "selector"))
        with quiet_native_output():
            engine = Engine.load(prepared.path, req.workbook)
        # Refused cells refuse their dependants anyway: probing them would only use up
        # the cap (and their readings vouch for nothing).
        upstream = [c for c in static_up if graph.formula(c) is not None and c not in patterns]
        region = _landing_region(graph, set(upstream), patterns)
        plan = plan_probes(
            graph, upstream, cap=req.probe_cap, as_of=req.as_of, inputs=moving, extra=region
        )
        covered = frozenset({*upstream, *region, *patterns})
        place_probes(engine, plan)
        with quiet_native_output():
            engine.evaluate()
        # A refused array formula refuses every cell of its range: none is checked.
        # A refused array formula refuses every cell of its range: none is checked.
        refused_why = _refused_reasons(graph, patterns, prepared.data_table_cells)
        trust = attribute_refused(
            graph,
            _with_date_text_hints(
                graph,
                set(prepared.date_text),
                run_trust(engine, graph, tolerance=req.tolerance, skip=set(refused_why)),
            ),
            refused_why,
        )
        trust, locale = locale_formula_texts(engine, graph, trust)
        failing = {f.cell for f in trust.failures}
        # The trust run matches Excel only within --tolerance: an unplaced probe is
        # dropped only where the engine gave Excel's value exactly, in every cell of an
        # array formula's range (read now, before --check-against moves the inputs).
        exact = {
            c
            for c in plan.unplaced
            if all(
                _same_exactly(engine.value(m), graph.stored(m))
                for m in (c, *graph.array_members(c))
            )
        }
        inexact = _inexact_arrays(engine, graph, plan)
        roots = root_failures(graph, trust.failures, refused_why)
        # A FORMULATEXT cell shown in Excel's language is not Excel's value: no evidence.
        evidence = ExercisedBuilder(plan, exclude=failing | set(patterns) | inexact | set(locale))
        evidence.add(read_probes(engine, plan))

        resets = list(dict.fromkeys(inputs.values()))
        if check is not None and check.selector is not None:
            resets.append(_input_cell(graph, check.selector, "selector"))
        stored_names = frozenset(c for c in outputs if engine.value(c) == _NAME_ERROR)
        session = _Session(
            req,
            graph,
            engine,
            plan,
            inputs,
            list(dict.fromkeys(resets)),
            stored_names,
            [a for a in graph.arrays() if a.dynamic],
            LandingCheck(graph, covered, lambda cell: probe_kinds(graph, cell)),
            static_up,
            vectors,
            {
                column: vector.field.blank
                for vector in vectors.values()
                if vector.field.blank is not None
                for column in vector.columns()
            },
            text_formatted(req.workbook, resets),
            _date_reads(graph, inputs.values()),
        )
        watch = _unread_watch(graph, hidden, inputs, input_use, id_field, plan, vectors)
        unreached = _unread_in_run(session, watch, policy_file.policies)
        session.not_read = [_not_read_reason(w) for w in unreached]
        # A watched field some policy reaches is read: no warning. One no policy
        # reaches keeps it, with what calc found.
        watched = {w.name for w in watch}
        warnings = [text for name, text in field_warnings.items() if name not in watched] + [
            _not_read_warning(w) for w in unreached
        ]
        mismatches: dict[CellRef, _Mismatches] = {}
        check_record: dict[str, Any] | None = None
        if check is not None:
            mismatches, check_record = _check_against(session, check, evidence)
        exercised = evidence.exercised
        static = propagate_static(
            graph,
            _static_roots(
                roots, patterns, plan, prepared, lambda c: c in exact and fixed(c), locale
            ),
        )
        with PolicyWriter(out / "results.csv", out / "paths.csv", rows_csv) as writer:
            _policy_loop(
                session,
                policy_file.policies,
                outputs,
                variables,
                exercised,
                static,
                mismatches,
                writer,
            )

    write_trust_report(
        out / "trust_report.json",
        _trust_report(
            graph=graph,
            trust=trust,
            patterns=patterns,
            settings=settings,
            refused=[],
            held=prepared.held_externals,
            check=check_record,
            plan=plan,
            roots=roots,
            locale=locale,
        ),
    )
    write_run(
        out / "run.json",
        _run_record(
            req,
            sha,
            ironcalc=engine.version,
            plan=plan,
            variables=variables_record(specs, variables),
            inputs=input_use,
            vectors=vector_use,
            warnings=warnings,
        ),
    )
    return CalcResult(
        out / "results.csv",
        rows_csv,
        out / "trust_report.json",
        out / "paths.csv",
        out / "run.json",
    )


def _relative_lists(
    graph: WorkbookGraph, inputs: dict[str, CellRef]
) -> dict[CellRef, list[Reason]]:
    """A ``refused_pattern`` on each mapped input whose dropdown list is a name with a
    relative reference: Excel's list depends on the cell validated, so it is unknown."""
    out: dict[CellRef, list[Reason]] = {}
    for cell in sorted(set(inputs.values())):
        found = graph.list_source_name(cell)
        if found is not None and found.relative:
            detail = f"{RELATIVE_NAME}: {found.name}"
            out[cell] = [Reason(ReasonKind.refused_pattern, cell, detail)]
    return out


def _landing_region(
    graph: WorkbookGraph, planned: set[CellRef], patterns: dict[CellRef, list[Reason]]
) -> list[CellRef]:
    """Formula cells to probe because a dynamic reference may land on them:
    every formula cell on a sheet an ``OFFSET``, a built range or an ``INDIRECT`` with a
    literal sheet reaches from the planned cells, and everything upstream of those, to
    a fixed point. Probing them lets the trust run and ``--check-against`` exercise
    their branches and lookups, as for any cell upstream of an output."""
    covered = set(planned)
    region: list[CellRef] = []
    done: set[str] = set()
    queue = sorted(planned)
    while queue:
        cell = queue.pop()
        for sheet in sorted(reach_sheets(graph, cell) - done):
            done.add(sheet)
            for found in sorted(graph.upstream(graph.formula_cells_on(sheet))):
                if found in covered or found in patterns or graph.formula(found) is None:
                    continue
                covered.add(found)
                region.append(found)
                queue.append(found)
    return region


def _merge_patterns(
    *sources: dict[CellRef, list[Reason]],
) -> dict[CellRef, list[Reason]]:
    out: dict[CellRef, list[Reason]] = {}
    for source in sources:
        for cell, reasons in source.items():
            bucket = out.setdefault(cell, [])
            bucket.extend(r for r in reasons if r not in bucket)
    return {cell: sorted(rs, key=reason_key) for cell, rs in sorted(out.items())}


def _with_unheld_externals(
    graph: WorkbookGraph, prepared: PreparedCopy, patterns: dict[CellRef, list[Reason]]
) -> dict[CellRef, list[Reason]]:
    """Add a ``refused_pattern`` for every formula cell whose engine copy still holds an
    external reference (a range, or one with no cached value): IronCalc errors on it, and
    off the stored path an ``IFERROR`` could turn that into a plausible value."""
    out = {cell: list(reasons) for cell, reasons in patterns.items()}
    for cell in graph.formula_cells():
        text = graph.formula(cell) or ""
        if count_external_refs(text) <= len(prepared.held_externals.get(cell, [])):
            continue
        reason = Reason(ReasonKind.refused_pattern, cell, NOT_HELD)
        bucket = out.setdefault(cell, [])
        if reason not in bucket:
            bucket.append(reason)
    return {cell: sorted(rs, key=reason_key) for cell, rs in sorted(out.items())}


def _moving_cells(
    graph: WorkbookGraph, input_map: InputMap, check: CheckAgainst | None
) -> set[CellRef]:
    """The cells policies set: mapped inputs (every cell of a range field) and the
    selector. Targets that do not resolve are skipped here; :func:`_resolve_targets`
    reports them."""
    targets = [(target, f"map field {name!r}") for name, target in input_map.fields.items()]
    if check is not None and check.selector is not None:
        targets.append((check.selector, "selector"))
    cells: set[CellRef] = set()
    for target, what in targets:
        try:
            cells.add(_input_cell(graph, target, what))
        except CalcInputError:
            continue
    for vf in input_map.vectors.values():
        try:
            cells.update(_vector_inputs(graph, vf)[1].values())
        except CalcInputError:
            continue
    return cells


def _refused_reasons(
    graph: WorkbookGraph,
    patterns: dict[CellRef, list[Reason]],
    data_table_cells: Iterable[CellRef],
) -> dict[CellRef, Reason]:
    """Each cell the trust run skips as refused, with the reason to name it by: a
    refused pattern's first reason, a refused array formula's for every cell of its
    range, and ``data table`` for a data-table cell."""
    out: dict[CellRef, Reason] = {}
    for cell, reasons in patterns.items():
        first = min(reasons, key=reason_key, default=None) or Reason(
            ReasonKind.refused_pattern, cell, "refused"
        )
        out[cell] = first
        for member in graph.array_members(cell):
            out.setdefault(member, first)
    for cell in data_table_cells:
        out.setdefault(cell, Reason(ReasonKind.refused_pattern, cell, "data table"))
    return out


def _with_date_text_hints(
    graph: WorkbookGraph, rewritten: set[CellRef], trust: TrustResult
) -> TrustResult:
    """``trust`` with each engine error or wrong value that reads date text from a
    constant cell saying so: the engine reads only ISO and US date text, and calc
    rewrites only text with one reading, for the date functions
    (:mod:`xl_marinade.calc.date_text`)."""
    failures: list[TrustFailure] = []
    for failure in trust.failures:
        reason = failure.reason
        date_error = reason.kind is ReasonKind.engine_error and "engine '#VALUE!'" in reason.detail
        if failure.cell not in rewritten and (
            date_error or reason.kind is ReasonKind.silently_wrong
        ):
            texts = [
                p
                for p in sorted(graph.precedents(failure.cell))
                if graph.formula(p) is None
                and isinstance(stored := graph.stored(p), str)
                and (_is_locale_date(stored.strip()) or read_date_text(stored) is not None)
            ]
            if texts:
                where = ", ".join(f"{graph.stored(p)!r} in {p.a1()}" for p in texts[:3])
                reason = Reason(
                    reason.kind,
                    reason.root,
                    f"{reason.detail}; reads date text the engine may read differently "
                    f"from Excel ({where}): enter it as a date, or as yyyy-mm-dd text",
                )
        failures.append(TrustFailure(failure.cell, reason))
    return TrustResult(trust.checked, trust.reproduced, failures)


def _inexact_arrays(engine: Engine, graph: WorkbookGraph, plan: ProbePlan) -> set[CellRef]:
    """Array formulas with probes placed whose trust-run values are not Excel's exactly,
    in some cell of their range: each of those probes is recorded unplaced in ``plan``,
    as every probe inside an array formula was before, and the cell's readings are no
    evidence.

    A probe inside an array formula is placed only over parts that are one value, the
    same as in a plain formula (:mod:`xl_marinade.calc.probes`). But an array formula
    was trusted only when its value was Excel's exactly, and a value within
    ``--tolerance`` that is not exact can hide an engine difference the probes do not
    see: a ``-0`` for Excel's ``0`` (``ATAN2`` downstream tells them apart), or an
    engine error where Excel holds text spelled like it. Such a cell keeps that rule."""
    placed: dict[CellRef, list[ProbeKind]] = {}
    for probe in plan.probes:
        if graph.is_array_formula(probe.cell):
            placed.setdefault(probe.cell, []).append(probe.kind)
    out: set[CellRef] = set()
    for cell, kinds in placed.items():
        members = (cell, *graph.array_members(cell))
        if all(_same_exactly(engine.value(m), graph.stored(m)) for m in members):
            continue
        plan.unplaced.setdefault(cell, []).extend(kinds)
        out.add(cell)
    return out


def _same_exactly(computed: object, stored: object) -> bool:
    """True when the engine's value is Excel's stored value exactly: the same number
    (not merely within ``--tolerance``), text or boolean. Never for anything spelled
    like an error code: the engine gives errors as ``#CODE`` text, so an engine error
    and Excel text that reads ``#DIV/0!`` would look alike. A blank and empty text
    differ too."""
    if any(isinstance(v, str) and v.strip().upper() in ERROR_CODES for v in (computed, stored)):
        return False
    if isinstance(computed, bool) or isinstance(stored, bool):
        return type(computed) is type(stored) and computed == stored
    if isinstance(computed, (int, float)) and isinstance(stored, (int, float)):
        a, b = float(computed), float(stored)
        # The engine can give -0.0 where Excel has 0, and ATAN2 tells them apart.
        return a == b and math.copysign(1.0, a) == math.copysign(1.0, b)
    return type(computed) is type(stored) and computed == stored


def _static_roots(
    failures: list[RootFailure],
    patterns: dict[CellRef, list[Reason]],
    plan: ProbePlan,
    prepared: PreparedCopy,
    fixed: Callable[[CellRef], bool],
    locale: dict[CellRef, Reason] | None = None,
) -> dict[CellRef, list[Reason]]:
    """Roots that hold for every policy: trust failures, refused patterns, unplaced
    probes and held external links. A ``--check-against`` mismatch is not one: it holds
    only for policies on the mismatching set's path (:func:`_mismatch_roots`).

    An unplaced probe does not count on a cell ``fixed`` accepts: one
    :class:`~xl_marinade.calc.fixed.FixedCells` proves the same for every policy and
    whose trust-run value is Excel's exactly. Its branches and comparisons go as they
    did in Excel, so a probe that cannot be placed there (in an array formula) has
    nothing to check."""
    roots: dict[CellRef, list[Reason]] = {}

    def add(cell: CellRef, reason: Reason) -> None:
        bucket = roots.setdefault(cell, [])
        if reason not in bucket:
            bucket.append(reason)

    # Only where a chain of failures starts: the cells downstream are reached from it.
    for root in failures:
        add(root.failure.cell, root.failure.reason)
    for cell, reasons in patterns.items():
        for reason in reasons:
            add(cell, reason)
    for cell, reasons in unplaced_roots(plan).items():
        if not fixed(cell):
            for reason in reasons:
                add(cell, reason)
    for cell, refs in prepared.held_externals.items():
        add(cell, Reason(ReasonKind.external_link_held, cell, ", ".join(refs)))
    for cell, reason in (locale or {}).items():
        add(cell, reason)
    return {cell: sorted(rs, key=reason_key) for cell, rs in sorted(roots.items())}
