"""Capture how Excel draws conditional format icon sets, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run cf_icons
    uv run --group capture python -m capture.screen read cf_icons     # the saved captures again
    uv run --group capture python -m capture.cf_icons build PATH      # the workbook only

ARCHITECTURE.md §4.21. One sheet at zoom 100, rows 20 pt, columns C, E, G, I, K, M and O 14
characters wide, the columns between them 2. Groups:

- ``sets``: each of Excel 2007's 17 icon sets in a row (:data:`SETS`), one cell per icon in C, E,
  G, I and K: the values 1 to n under ``num`` thresholds at 2 to n, so that cell k shows icon k;
  the values are hidden (``;;;``), so that only the icon shows.
- ``thresholds``: ``3TrafficLights1`` over a row of values: the default ``percent`` thresholds
  (0, 33, 67) over 0, 3, 4, 6, 7, 10; ``num`` thresholds at 4 and 7 with ``gte="0"`` on both (a
  value equal to a threshold falls below it); ``percentile`` thresholds; ``reverse``; text and a
  blank among the numbers (values hidden).
- ``text``: an icon beside a number (right-aligned, General), beside text (left-aligned), in an
  11 pt and a 20 pt cell, and with ``showValue="0"``.

Measured per cell, inside it (past its gridlines): the columns of pixels that are neither white
nor gridline gray, grouped into runs with gaps of under 2 points joined; the first run is the
icon (``icon_left``, ``icon_right``, points from the inside left edge; its ``icon_top`` and
``icon_bottom`` down its middle column), the rest the text (``text_left``, ``text_right``); the
icon's three most common colors (``icon_colors``, hex, with their shares), which tell the icons
of a set apart where their colors differ. ``read`` writes ``tests/captures/cf_icons.tsv``, one row
per cell. The Windows job group ``cf_icons`` captures the same window.
"""

from __future__ import annotations

import sys
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import FormatObject, IconSet, Rule
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from capture import cli

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "cf_icons"
OUTPUT = ROOT / "tests" / "captures" / "cf_icons.tsv"
ZOOMS = (100,)
TOP = 4
SLOTS = ("C", "E", "G", "I", "K", "M", "O")
"""The value columns, 14 characters wide, with narrow empty columns between."""
SETS = (
    ("3Arrows", 3), ("3ArrowsGray", 3), ("3Flags", 3), ("3TrafficLights1", 3),
    ("3TrafficLights2", 3), ("3Signs", 3), ("3Symbols", 3), ("3Symbols2", 3),
    ("4Arrows", 4), ("4ArrowsGray", 4), ("4RedToBlack", 4), ("4Rating", 4),
    ("4TrafficLights", 4), ("5Arrows", 5), ("5ArrowsGray", 5), ("5Rating", 5),
    ("5Quarters", 5),
)  # fmt: skip
COLUMNS = (
    "group", "case", "cell", "value", "inside_width", "inside_height", "icon_left", "icon_right",
    "icon_top", "icon_bottom", "icon_colors", "text_left", "text_right",
)  # fmt: skip


@dataclass(frozen=True)
class Case:
    """One row: an icon set over ``values`` from column C on."""

    group: str
    name: str
    icon_set: str
    values: tuple[Any, ...]
    stops: tuple[tuple[str, str, bool], ...]
    """Each threshold's type, value and ``gte``."""
    reverse: bool = False
    show_value: bool = True
    hidden: bool = True
    """The values are hidden (``;;;``)."""
    size: int = 11


def _num(n: int) -> tuple[tuple[str, str, bool], ...]:
    return (("num", "0", True), *(("num", str(k), True) for k in range(2, n + 1)))


PERCENT = (("percent", "0", True), ("percent", "33", True), ("percent", "67", True))
SPREAD = (0, 3, 4, 6, 7, 10)

CASES: tuple[Case, ...] = (
    *(Case("sets", name, name, tuple(range(1, n + 1)), _num(n)) for name, n in SETS),
    Case("thresholds", "default percent", "3TrafficLights1", SPREAD, PERCENT),
    Case("thresholds", "num 4 and 7, gte 0", "3TrafficLights1", (3, 4, 5, 7, 8),
         (("num", "0", True), ("num", "4", False), ("num", "7", False))),
    Case("thresholds", "percentile 25 and 75", "3TrafficLights1", (1, 2, 3, 4, 100),
         (("percentile", "0", True), ("percentile", "25", True), ("percentile", "75", True))),
    Case("thresholds", "reverse", "3TrafficLights1", SPREAD, PERCENT, reverse=True),
    Case("thresholds", "text and a blank", "3TrafficLights1", (0, "x", None, 10), PERCENT),
    Case("text", "number, 11 pt", "3TrafficLights1", (1, 5, 10), PERCENT, hidden=False),
    Case("text", "text, 11 pt", "3TrafficLights1", ("ab", 5, 10), PERCENT, hidden=False),
    Case("text", "number, 20 pt", "3TrafficLights1", (1, 5, 10), PERCENT, hidden=False, size=20),
    Case("text", "showValue 0", "3TrafficLights1", (1, 5, 10), PERCENT, hidden=False,
         show_value=False),
)  # fmt: skip


def row_of(case: Case) -> int:
    return TOP + CASES.index(case)


LAST_ROW = TOP + len(CASES) - 1
MARKERS = ("B2", f"P{LAST_ROW + 2}")


def cases() -> list[tuple[Case, str, Any]]:
    """Every value cell: its case, its cell and its value."""
    return [
        (case, f"{SLOTS[k]}{row_of(case)}", value)
        for case in CASES
        for k, value in enumerate(case.values)
    ]


def fill(ws: Any) -> list[str]:
    """Write every case into ``ws``; its value cells."""
    for k in range(2, 17):
        letter = get_column_letter(k)
        ws.column_dimensions[letter].width = 14 if letter in SLOTS else 2
    for case in CASES:
        row = row_of(case)
        ws.row_dimensions[row].height = 28 if case.size > 11 else 20
        for k, value in enumerate(case.values):
            cell = ws[f"{SLOTS[k]}{row}"]
            if value is not None:
                cell.value = value
            if case.hidden:
                cell.number_format = ";;;"
            if case.size != 11:
                cell.font = Font(name="Calibri", sz=case.size)
            if case.group == "text":
                cell.alignment = Alignment(vertical="bottom")
        stops = [
            FormatObject(type=t, val=v, gte=None if gte else False) for t, v, gte in case.stops
        ]
        icons = IconSet(
            iconSet=case.icon_set,
            cfvo=stops,
            reverse=case.reverse or None,
            showValue=None if case.show_value else False,
        )
        last = SLOTS[len(case.values) - 1]
        ws.conditional_formatting.add(f"C{row}:{last}{row}", Rule(type="iconSet", iconSet=icons))
    return [cell for _, cell, _ in cases()]


def build(path: Path) -> list[str]:
    wb = openpyxl.Workbook()
    wb.active.title = "Icons"
    placed = fill(wb.active)
    wb.save(path)
    return placed


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill,
        cells=[cell for _, cell, _ in cases()],
        out=BUILD_DIR,
        markers=MARKERS,
        zooms=ZOOMS,
        name="cf_icons",
    )
    write()


def _drawn(cap: Any, rgb: tuple[int, int, int]) -> bool:
    from capture.screen.ink import nearest

    palette = {"white": (255, 255, 255)}
    if cap.gridline is not None:
        palette["grid"] = cap.gridline
    return nearest(rgb, palette, 12.0) == "?"


def ink_runs(cap: Any, box: tuple[int, int, int, int]) -> dict[str, str]:
    """The icon's and the text's fields of a cell's record, from its inside ``box`` (pixels).

    The columns of pixels that are neither white nor gridline gray, grouped into runs with gaps
    of under 2 points joined: the first run is the icon, the rest the text.
    """
    from capture.screen.ink import pt

    left, top, right, bottom = box
    record: dict[str, str] = {}
    inked = [
        x for x in range(left, right)
        if any(_drawn(cap, cap.image.pixel(x, y)) for y in range(top, bottom))
    ]  # fmt: skip
    runs: list[list[int]] = []
    for x in inked:
        if runs and x - runs[-1][1] <= 2 * cap.scale:
            runs[-1][1] = x
        else:
            runs.append([x, x])
    if runs:
        x0, x1 = runs[0]
        cx = (x0 + x1) // 2
        ys = [y for y in range(top, bottom) if _drawn(cap, cap.image.pixel(cx, y))]
        colors = Counter(
            cap.image.pixel(x, y)
            for x in range(x0, x1 + 1)
            for y in range(top, bottom)
            if _drawn(cap, cap.image.pixel(x, y))
        )
        total = sum(colors.values())
        record.update(
            icon_left=pt(cap, x0 - left),
            icon_right=pt(cap, x1 + 1 - left),
            icon_top=pt(cap, ys[0] - top) if ys else "",
            icon_bottom=pt(cap, ys[-1] + 1 - top) if ys else "",
            icon_colors=" ".join(
                f"{''.join(f'{c:02X}' for c in rgb)}:{n / total:.2f}"
                for rgb, n in colors.most_common(3)
            ),
        )
    if len(runs) > 1:
        record.update(
            text_left=pt(cap, runs[1][0] - left), text_right=pt(cap, runs[-1][1] + 1 - left)
        )
    return record


def measure(cap: Any) -> list[dict[str, str]]:
    """Every value cell's record."""
    from capture.cf_rules import _value_text
    from capture.screen.ink import content_box, pt

    records = []
    for case, cell, value in cases():
        left, top, right, bottom = content_box(cap, cell)
        record = {
            "group": case.group,
            "case": case.name,
            "cell": cell,
            "value": _value_text(value),
            "inside_width": pt(cap, right - left),
            "inside_height": pt(cap, bottom - top),
        }
        record.update(ink_runs(cap, (left, top, right, bottom)))
        records.append(record)
    return records


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``cf_icons.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: cf_icons\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        placed = build(args.folder)
        print(f"{len(placed)} cells in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
