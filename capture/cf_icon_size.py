"""Capture an icon set's icon size and place against the cell's font and row, from the screen.

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run cf_icon_size
    uv run --group capture python -m capture.screen read cf_icon_size  # the saved captures again
    uv run --group capture python -m capture.cf_icon_size build PATH   # the workbook only

ARCHITECTURE.md §4.21. One sheet at zoom 100, columns C, E, G and I 24 characters wide with
narrow empty columns between. Every cell holds the number 10 under one ``3TrafficLights1`` rule
of its row whose default ``percent`` thresholds give it the top icon (a row of one value is its
own maximum), with the value shown. ``cf_icons`` measured an 11 pt and a 20 pt cell, each in a
row of its own height; these groups tell the font size, the row height, the alignment and the
face apart:

- ``sizes``: Calibri 6 to 48 pt in column C, bottom-aligned, each row a little taller than the
  font needs (:func:`row_height`).
- ``rows``: Calibri 11 pt in rows of 12, 20, 40 and 60 pt, and 20 pt in a 15 pt row, bottom-aligned.
  A row shorter than its icon has an empty 20 pt row above it, where an icon drawn past its own
  row's top shows alone (``overflow_above``, points of ink up from the spacer's bottom).
- ``aligned``: Calibri 11 pt in a 60 pt row, vertically top, center and bottom (C, E, G); and in a
  20 pt row horizontally left, center and right and as General (C, E, G, I).
- ``faces``: Calibri, Times New Roman and Arial at 20 pt (C, E, G), in a 30 pt row.

Measured per cell as ``cf_icons`` measures (inside it, past its gridlines): the icon's left, right,
top and bottom, its three most common colors, and the text's left and right. ``read`` writes
``tests/captures/cf_icon_size.tsv``, one row per cell. The Windows job group ``cf_icon_size``
captures the same window.
"""

from __future__ import annotations

import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import FormatObject, IconSet, Rule
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from capture import cf_icons, cli

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "cf_icon_size"
OUTPUT = ROOT / "tests" / "captures" / "cf_icon_size.tsv"
ZOOMS = (100,)
TOP = 4
SLOTS = ("C", "E", "G", "I")
"""The value columns, 24 characters wide, with narrow empty columns between."""
COLUMNS = (
    "group", "case", "cell", "font", "size", "row_height", "vertical", "horizontal",
    "inside_width", "inside_height", "icon_left", "icon_right", "icon_top", "icon_bottom",
    "icon_colors", "text_left", "text_right", "overflow_above",
)  # fmt: skip
SIZES = (6, 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48)


@dataclass(frozen=True)
class Slot:
    """One cell's font and alignment."""

    font: str = "Calibri"
    size: int = 11
    vertical: str = "bottom"
    horizontal: str | None = None
    """``None`` is General."""


@dataclass(frozen=True)
class Case:
    """One row: its cells from column C on, under one rule."""

    group: str
    name: str
    row_height: float
    slots: tuple[Slot, ...]
    spacer: bool = False
    """An empty 20 pt row above this one, for an icon taller than the row."""


def row_height(size: int) -> float:
    """A row taller than a Calibri font of ``size`` needs: 1.4 times the size, rounded, at least
    20 pt. Calibri's row is about 1.3 times its size (xlformat's rows give 1.27 to 1.5 at the
    suite's sizes on both platforms)."""
    return max(20.0, round(size * 1.4))


CASES: tuple[Case, ...] = (
    *(Case("sizes", f"{n} pt", row_height(n), (Slot(size=n),)) for n in SIZES),
    *(Case("rows", f"11 pt, row {h} pt", h, (Slot(),), spacer=h < 20) for h in (12, 20, 40, 60)),
    Case("rows", "20 pt, row 15 pt", 15, (Slot(size=20),), spacer=True),
    Case("aligned", "vertical", 60, tuple(Slot(vertical=v) for v in ("top", "center", "bottom"))),
    Case("aligned", "horizontal", 20,
         tuple(Slot(horizontal=h) for h in ("left", "center", "right", None))),
    Case("faces", "20 pt", 30,
         tuple(Slot(font=f, size=20) for f in ("Calibri", "Times New Roman", "Arial"))),
)  # fmt: skip


def row_of(case: Case) -> int:
    k = CASES.index(case)
    return TOP + k + sum(c.spacer for c in CASES[: k + 1])


LAST_ROW = row_of(CASES[-1])
MARKERS = ("B2", f"J{LAST_ROW + 2}")


def cases() -> list[tuple[Case, Slot, str]]:
    """Every value cell: its case, its slot and its cell."""
    return [
        (case, slot, f"{SLOTS[k]}{row_of(case)}")
        for case in CASES
        for k, slot in enumerate(case.slots)
    ]


def measured() -> list[str]:
    """Every cell the measuring places: the value cells and, above a short row, its spacer."""
    spacers = [f"C{row_of(case) - 1}" for case in CASES if case.spacer]
    return [cell for _, _, cell in cases()] + spacers


def fill(ws: Any) -> list[str]:
    """Write every case into ``ws``; its value cells."""
    for k in range(2, 11):
        letter = get_column_letter(k)
        ws.column_dimensions[letter].width = 24 if letter in SLOTS else 2
    for case in CASES:
        row = row_of(case)
        ws.row_dimensions[row].height = case.row_height
        if case.spacer:
            ws.row_dimensions[row - 1].height = 20
        for k, slot in enumerate(case.slots):
            cell = ws[f"{SLOTS[k]}{row}"]
            cell.value = 10
            cell.font = Font(name=slot.font, sz=slot.size)
            cell.alignment = Alignment(vertical=slot.vertical, horizontal=slot.horizontal)
        stops = [FormatObject(type="percent", val=v) for v in ("0", "33", "67")]
        icons = IconSet(iconSet="3TrafficLights1", cfvo=stops)
        last = SLOTS[len(case.slots) - 1]
        ws.conditional_formatting.add(f"C{row}:{last}{row}", Rule(type="iconSet", iconSet=icons))
    return [cell for _, _, cell in cases()]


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
        cells=measured(),
        out=BUILD_DIR,
        markers=MARKERS,
        zooms=ZOOMS,
        name="cf_icon_size",
    )
    write()


def measure(cap: Any) -> list[dict[str, str]]:
    """Every value cell's record."""
    from capture.screen.ink import content_box, pt

    records = []
    for case, slot, cell in cases():
        left, top, right, bottom = content_box(cap, cell)
        record = {
            "group": case.group,
            "case": case.name,
            "cell": cell,
            "font": slot.font,
            "size": str(slot.size),
            "row_height": f"{case.row_height:g}",
            "vertical": slot.vertical,
            "horizontal": slot.horizontal or "general",
            "inside_width": pt(cap, right - left),
            "inside_height": pt(cap, bottom - top),
        }
        record.update(cf_icons.ink_runs(cap, (left, top, right, bottom)))
        if case.spacer:
            above = f"{cell[0]}{row_of(case) - 1}"
            x0, y0, x1, y1 = content_box(cap, above)
            inked = [
                y for y in range(y0, y1)
                if any(cf_icons._drawn(cap, cap.image.pixel(x, y)) for x in range(x0, x1))
            ]  # fmt: skip
            record["overflow_above"] = pt(cap, y1 - inked[0]) if inked else "0"
        records.append(record)
    return records


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``cf_icon_size.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: cf_icon_size\n" + "\t".join(COLUMNS) + "\n")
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
