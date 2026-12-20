"""Which input cells are formatted as Text, read from the xlsx (the IR has no formats).

Excel reads what is typed into a cell by the cell's number format, not by the value it
holds: a cell formatted Text (``@``) keeps ``200`` as the text ``200``, and any other cell
reads it as a number, whatever it held before (a placeholder ``-`` included). A cell's
format is its own style (the ``s`` attribute), or, for a cell the sheet does not list,
its row's style (when the row carries one) or its column's.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Iterable
from pathlib import Path

from xl_marinade.calc.models import CellRef
from xl_marinade.calc.prepare import _a1, _workbook_parts
from xl_marinade.errors import CalcInputError

_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
_TEXT_FORMAT_ID = "49"  # the builtin number format "@"
_TEXT_CODE = "@"
_C_TAG = re.compile(r"<c\s([^>]*?)/?>")
_ROW_TAG = re.compile(r"<row\s([^>]*?)/?>")
_COL_TAG = re.compile(r"<col\s([^>]*?)/?>")
_ATTR = re.compile(r'\b([A-Za-z0-9_:]+)="([^"]*)"')


def _text_styles(z: zipfile.ZipFile) -> frozenset[int]:
    """The indexes into ``cellXfs`` whose number format is Text."""
    if "xl/styles.xml" not in z.namelist():
        return frozenset()
    root = ET.fromstring(z.read("xl/styles.xml"))
    text_ids = {_TEXT_FORMAT_ID}
    for fmt in root.findall("m:numFmts/m:numFmt", _NS):
        if fmt.get("formatCode", "").strip() == _TEXT_CODE:
            text_ids.add(fmt.get("numFmtId", ""))
    xfs = root.findall("m:cellXfs/m:xf", _NS)
    return frozenset(i for i, xf in enumerate(xfs) if xf.get("numFmtId", "0") in text_ids)


def _sheet_text_cells(
    xml: str, sheet: str, wanted: set[CellRef], text: frozenset[int]
) -> set[CellRef]:
    """The cells of ``wanted`` (all on ``sheet``) whose style is in ``text``."""
    style: dict[CellRef, int] = {}
    for m in _C_TAG.finditer(xml):
        attrs = dict(_ATTR.findall(m.group(1)))
        pos = _a1(attrs.get("r", ""))
        if pos is None:
            continue
        cell = CellRef(sheet, pos[0], pos[1])
        if cell in wanted:
            s = attrs.get("s", "0")
            style[cell] = int(s) if s.isdigit() else 0
    rows: dict[int, int] = {}
    for m in _ROW_TAG.finditer(xml):
        attrs = dict(_ATTR.findall(m.group(1)))
        s, r = attrs.get("s"), attrs.get("r", "")
        if attrs.get("customFormat") in ("1", "true") and s is not None and s.isdigit():
            if r.isdigit():
                rows[int(r)] = int(s)
    cols: list[tuple[int, int, int]] = []
    for m in _COL_TAG.finditer(xml):
        attrs = dict(_ATTR.findall(m.group(1)))
        lo, hi, s = attrs.get("min", ""), attrs.get("max", ""), attrs.get("style")
        if lo.isdigit() and hi.isdigit() and s is not None and s.isdigit():
            cols.append((int(lo), int(hi), int(s)))
    out: set[CellRef] = set()
    for cell in wanted:
        s = style.get(cell)
        if s is None:
            s = rows.get(cell.row)
        if s is None:
            s = next((cs for lo, hi, cs in cols if lo <= cell.col <= hi), 0)
        if s in text:
            out.add(cell)
    return out


def text_formatted(src: Path, cells: Iterable[CellRef]) -> frozenset[CellRef]:
    """The cells of ``cells`` formatted as Text (builtin format 49, or a custom ``@``).

    Raises:
        CalcInputError: if ``src`` is not a readable xlsx package.
    """
    by_sheet: dict[str, set[CellRef]] = {}
    for cell in cells:
        by_sheet.setdefault(cell.sheet, set()).add(cell)
    if not by_sheet:
        return frozenset()
    out: set[CellRef] = set()
    try:
        with zipfile.ZipFile(src) as z:
            text = _text_styles(z)
            if not text:
                return frozenset()
            sheets, _ = _workbook_parts(z)
            names = set(z.namelist())
            for part, sheet in sheets.items():
                wanted = by_sheet.get(sheet)
                if wanted and part in names:
                    xml = z.read(part).decode("utf-8")
                    out |= _sheet_text_cells(xml, sheet, wanted, text)
    except (OSError, zipfile.BadZipFile, KeyError, ET.ParseError, UnicodeDecodeError) as exc:
        raise CalcInputError(f"cannot read workbook {src}: {exc}") from exc
    return frozenset(out)
