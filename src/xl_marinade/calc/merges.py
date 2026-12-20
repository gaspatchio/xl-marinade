"""Merged cells, read from the sheet XML (the IR does not record them).

Excel keeps a merged cell's value only in its top-left cell; the other cells of the
merge are empty and take no entry. An input mapped onto one of those cells would set a
value Excel could never hold there, which formulas reading the merge's range would
still see in the engine.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from xl_marinade.calc.models import CellRef
from xl_marinade.calc.prepare import _a1, _workbook_parts
from xl_marinade.errors import CalcInputError

_MERGE_RE = re.compile(r'<mergeCell\b[^>]*?\bref="([^"]+)"')


def merged_ranges(src: Path) -> list[tuple[CellRef, CellRef]]:
    """Every merge in ``src`` as (top-left cell, bottom-right cell), sorted.

    Raises:
        CalcInputError: if ``src`` is not a readable xlsx package.
    """
    out: list[tuple[CellRef, CellRef]] = []
    try:
        with zipfile.ZipFile(src) as z:
            sheets, _ = _workbook_parts(z)
            names = set(z.namelist())
            for part, sheet in sheets.items():
                if part not in names:
                    continue
                xml = z.read(part).decode("utf-8")
                if "<mergeCell" not in xml:
                    continue
                for ref in _MERGE_RE.findall(xml):
                    first, _, last = ref.partition(":")
                    a, b = _a1(first), _a1(last or first)
                    if a is None or b is None:
                        continue
                    top, left = min(a[0], b[0]), min(a[1], b[1])
                    bottom, right = max(a[0], b[0]), max(a[1], b[1])
                    out.append((CellRef(sheet, top, left), CellRef(sheet, bottom, right)))
    except (OSError, zipfile.BadZipFile, KeyError, ET.ParseError, UnicodeDecodeError) as exc:
        raise CalcInputError(f"cannot read workbook {src}: {exc}") from exc
    return sorted(out)
