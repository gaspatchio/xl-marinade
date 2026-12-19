"""Date text with a month name, or in day-month-year order, is not read as a date.

Builds a synthetic workbook in a temp directory, then prints the result Excel
documents next to the one IronCalc 0.9.1 gives. Run: uv run --extra calc python date_text.py
"""

import tempfile
from pathlib import Path

import ironcalc
import openpyxl

TEXTS = ["2023-12-31", "12/31/2023", "December 2023", "1-Dec-2023", "31-12-2023"]

with tempfile.TemporaryDirectory() as tmp:
    path = Path(tmp) / "book.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    for row, text in enumerate(TEXTS, start=1):
        ws.cell(row, 1).value = text
        ws.cell(row, 2).value = f"=YEAR(A{row})"
    wb.save(path)
    model = ironcalc.load_from_xlsx(str(path), "en", "UTC", "en")
    model.evaluate()
    print("YEAR(A1) where A1 holds date text")
    print("  Excel (documented): 2023 for each (text a date function takes is read as a date)")
    for row, text in enumerate(TEXTS, start=1):
        print(f"  IronCalc 0.9.1:     {text!r:16} -> {model.get_cell_value(0, row, 2)!r}")
