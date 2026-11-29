"""Capture how Excel draws conditional format data bars, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run cf_bars
    uv run --group capture python -m capture.screen read cf_bars     # the saved captures again
    uv run --group capture python -m capture.cf_bars build PATH      # the workbook only

ARCHITECTURE.md §4.21. One sheet, at zoom 100. Each case (:data:`CASES`) is a block of cells down
column C or F (36 characters wide, rows 20 pt; the first half of the cases in C), one value a row,
with one data bar rule over the block, an empty row between blocks; the columns beside them are
narrow and empty. Every value cell has the number format
``;;;``, so that no text is drawn and only the bar shows. The bars are Excel 2007's
(``<dataBar>`` alone, no extension): their color, ``minLength`` and ``maxLength`` and their two
stops vary. Groups:

- ``stops``: ``min`` to ``max`` over 0 to 10, equal values, negative values, ``num`` stops inside
  and beyond the values, ``percent`` stops, ``percentile`` stops.
- ``lengths``: ``minLength`` and ``maxLength`` at 0 and 100, and at 20 and 80.
- ``values``: text and a blank among the numbers, one number alone.
- ``color``: a red bar.

Measured per value cell at each zoom, inside the cell (past its gridlines): along its middle row,
the first and last pixel that is neither white nor gridline gray (``bar_left`` and ``bar_right``,
points from the cell's inside left edge; empty where nothing is drawn); down the bar's middle
column, its top and bottom (points from the cell's inside top); the cell's inside width and
height; the bar's color one pixel inside each end (``color_start``, ``color_end``, hex), which
tells a gradient from a solid fill. ``read`` writes ``tests/captures/cf_bars.tsv``, one row per
cell. The Windows job group ``cf_bars`` captures the same window.
"""

from __future__ import annotations

import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import DataBarRule

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "cf_bars"
OUTPUT = ROOT / "tests" / "captures" / "cf_bars.tsv"
BLOCK_COLUMNS = ("C", "F")
"""The two columns of blocks: the first half of the cases down C, the rest down F."""
TOP = 4
ZOOMS = (100,)
BLUE, RED = "FF638EC6", "FFFF0000"
COLUMNS = (
    "zoom", "group", "case", "cell", "value", "inside_width", "inside_height", "bar_left",
    "bar_right", "bar_top", "bar_bottom", "color_start", "color_end",
)  # fmt: skip


@dataclass(frozen=True)
class Case:
    group: str
    name: str
    values: tuple[Any, ...]
    start: tuple[str, str | None] = ("min", None)
    end: tuple[str, str | None] = ("max", None)
    color: str = BLUE
    min_length: int | None = None
    max_length: int | None = None


CASES: tuple[Case, ...] = (
    Case("stops", "min to max", (0, 2, 5, 8, 10)),
    Case("stops", "all equal", (5, 5, 5)),
    Case("stops", "negatives", (-10, -5, 0, 5, 10)),
    Case("stops", "num 0 to 100", (-20, 0, 50, 100, 120), ("num", "0"), ("num", "100")),
    Case("stops", "percent 25 to 75", (0, 25, 50, 75, 100), ("percent", "25"), ("percent", "75")),
    Case("stops", "percentile 20 to 80", (0, 1, 2, 3, 100), ("percentile", "20"),
         ("percentile", "80")),
    Case("lengths", "lengths 0 to 100", (0, 5, 10), min_length=0, max_length=100),
    Case("lengths", "lengths 20 to 80", (0, 5, 10), min_length=20, max_length=80),
    Case("values", "text and a blank", (1, "x", None, 10)),
    Case("values", "one number", (7,)),
    Case("color", "red", (0, 5, 10), color=RED),
)  # fmt: skip


def _placed() -> list[tuple[str, int]]:
    """Each case's column and first row."""
    half = (len(CASES) + 1) // 2
    found, rows = [], dict.fromkeys(BLOCK_COLUMNS, TOP)
    for k, case in enumerate(CASES):
        column = BLOCK_COLUMNS[0] if k < half else BLOCK_COLUMNS[1]
        found.append((column, rows[column]))
        rows[column] += len(case.values) + 1
    return found


PLACED = _placed()
LAST_ROW = max(row + len(case.values) - 1 for case, (_, row) in zip(CASES, PLACED, strict=True))
MARKERS = ("B2", f"H{LAST_ROW + 2}")


def cases() -> list[tuple[Case, str, Any]]:
    """Every value cell: its case, its cell and its value."""
    return [
        (case, f"{column}{first + k}", value)
        for case, (column, first) in zip(CASES, PLACED, strict=True)
        for k, value in enumerate(case.values)
    ]


def fill(ws: Any) -> list[str]:
    """Write every case into ``ws``; its value cells."""
    for narrow in ("B", "D", "E", "G"):
        ws.column_dimensions[narrow].width = 3
    for column in BLOCK_COLUMNS:
        ws.column_dimensions[column].width = 36
    for row in range(TOP, LAST_ROW + 1):
        ws.row_dimensions[row].height = 20
    for case, (column, first) in zip(CASES, PLACED, strict=True):
        for k, value in enumerate(case.values):
            cell = ws[f"{column}{first + k}"]
            if value is not None:
                cell.value = value
            cell.number_format = ";;;"
        rule = DataBarRule(
            start_type=case.start[0],
            start_value=case.start[1],
            end_type=case.end[0],
            end_value=case.end[1],
            color=case.color,
            minLength=case.min_length,
            maxLength=case.max_length,
        )
        ws.conditional_formatting.add(
            f"{column}{first}:{column}{first + len(case.values) - 1}", rule
        )
    return [cell for _, cell, _ in cases()]


def build(path: Path) -> list[str]:
    wb = openpyxl.Workbook()
    wb.active.title = "Bars"
    placed = fill(wb.active)
    wb.save(path)
    return placed


def run() -> None:
    """Capture the window at both zooms, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill,
        cells=[cell for _, cell, _ in cases()],
        out=BUILD_DIR,
        markers=MARKERS,
        zooms=ZOOMS,
        name="cf_bars",
    )
    write()


def _hex(rgb: tuple[int, int, int]) -> str:
    return "".join(f"{c:02X}" for c in rgb)


def _drawn(cap: Any, rgb: tuple[int, int, int]) -> bool:
    """Neither white nor the gridline's gray: the bar."""
    from capture.screen.ink import nearest

    palette = {"white": (255, 255, 255)}
    if cap.gridline is not None:
        palette["grid"] = cap.gridline
    return nearest(rgb, palette, 12.0) == "?"


def measure(cap: Any) -> list[dict[str, str]]:
    """Every value cell's record at one zoom."""
    from capture.cf_rules import _value_text
    from capture.screen.ink import content_box, pt

    records = []
    for case, cell, value in cases():
        left, top, right, bottom = content_box(cap, cell)
        record = {
            "zoom": str(cap.zoom),
            "group": case.group,
            "case": case.name,
            "cell": cell,
            "value": _value_text(value),
            "inside_width": pt(cap, right - left),
            "inside_height": pt(cap, bottom - top),
        }
        cy = (top + bottom) // 2
        xs = [x for x in range(left, right) if _drawn(cap, cap.image.pixel(x, cy))]
        if xs:
            cx = (xs[0] + xs[-1]) // 2
            ys = [y for y in range(top, bottom) if _drawn(cap, cap.image.pixel(cx, y))]
            record.update(
                bar_left=pt(cap, xs[0] - left),
                bar_right=pt(cap, xs[-1] + 1 - left),
                bar_top=pt(cap, ys[0] - top) if ys else "",
                bar_bottom=pt(cap, ys[-1] + 1 - top) if ys else "",
                color_start=_hex(cap.image.pixel(xs[0] + 1, cy)),
                color_end=_hex(cap.image.pixel(max(xs[0], xs[-1] - 1), cy)),
            )
        records.append(record)
    return records


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``cf_bars.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: cf_bars\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    if len(argv) == 2 and argv[0] == "build":
        placed = build(Path(argv[1]))
        print(f"{len(placed)} cells in {argv[1]}")
        return 0
    if argv == ["run"]:
        run()
        return 0
    if argv == ["read"]:
        write()
        return 0
    print(__doc__.split("\n\n")[1], file=sys.stderr)
    return 2


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
