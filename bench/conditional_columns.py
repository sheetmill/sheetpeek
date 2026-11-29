"""Write a sheet whose conditional formats read whole columns, for ``layout.py`` to time.

    python bench/conditional_columns.py [DIR]

Writes ``DIR/conditional-columns.xlsx`` (by default in a temporary directory) and prints its path:
200 rows of numbers in columns A to L, each column under its own rule over its 200 cells,
``COUNTIF($A:$A,A1)>1`` for column A and likewise for the others (the cells whose number repeats
in the column, filled red). Each rule reads a whole column, 1,048,576 rows, for each of its cells;
``ARCHITECTURE.md`` §4.21 says how far the layout reads such a range. Time it with
``python bench/layout.py DIR/conditional-columns.xlsx LABEL`` in a fresh process, best of three.
"""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

ROWS = 200
COLUMNS = 12


def build(folder: Path) -> Path:
    """The workbook, written into ``folder``."""
    wb = Workbook()
    ws = wb.active
    red = PatternFill(fill_type="solid", start_color="FFFF0000", end_color="FFFF0000")
    for column in range(1, COLUMNS + 1):
        letter = get_column_letter(column)
        for row in range(1, ROWS + 1):
            ws.cell(row, column, (row * 7 + column * 13) % 97)
        ws.conditional_formatting.add(
            f"{letter}1:{letter}{ROWS}",
            FormulaRule(formula=[f"COUNTIF(${letter}:${letter},{letter}1)>1"], fill=red),
        )
    path = folder / "conditional-columns.xlsx"
    wb.save(path)
    return path


if __name__ == "__main__":
    folder = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(tempfile.mkdtemp())
    folder.mkdir(parents=True, exist_ok=True)
    print(build(folder))
