"""Capture the box Excel draws for a shown note, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run note_boxes
    uv run --group capture python -m capture.screen read note_boxes  # the saved captures again
    uv run --group capture python -m capture.note_boxes build PATH   # the workbook only

ARCHITECTURE.md §4.23. One sheet of default columns at zoom 100, row 22 hidden. Each case is a
shown note (``x:Visible``) in a region of its own, written as Excel writes it
(``capture/notes.py``): Excel's default look (its fill, line and shadow, a bold author run and a
plain one in Tahoma 9); a custom look (a green fill, a 2 pt blue line, no shadow, a dark red Arial
12 run); a ``style`` size far from the anchor's; no ``x:Anchor`` (as openpyxl writes a note), the
box only in the style, 600 pt across and 300 pt down from the sheet's corner; an anchor across the
hidden row; and a thread whose placeholder note says ``x:Visible``. Each anchor runs from the
column right of its cell, 15 pixels in, and the row above, 10 pixels down, to two columns and four
rows on, 15 and 4 pixels in, as Excel places a new note; how many points an anchor pixel takes on
each platform is what the boxes show. Measured per case in its region, for each color the cases
draw: its pixels' bounding box in points from A1's top-left corner, centroid and count; and the
``ink`` that is neither paper nor gridline, with its median color. ``read`` writes
``tests/captures/note_boxes.tsv``. The Windows job group ``note_boxes`` captures the same window.
"""

from __future__ import annotations

import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli
from capture.notes import Note, Run, Thread, add_notes

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "note_boxes"
OUTPUT = ROOT / "tests" / "captures" / "note_boxes.tsv"
ZOOMS = (100,)
HIDDEN_ROW = 22
COLUMNS = (
    "group", "case", "region", "ink", "left", "top", "right", "bottom", "cx", "cy", "pixels",
    "median",
)  # fmt: skip
NOTE_FILL, GREEN, BLACK, BLUE, DARK_RED = (
    (255, 255, 225), (204, 255, 204), (0, 0, 0), (0, 0, 255), (192, 0, 0),
)  # fmt: skip
RED, PURPLE = (255, 0, 0), (107, 103, 218)
INKS = (NOTE_FILL, GREEN, BLACK, BLUE, DARK_RED, RED, PURPLE)
MARKERS = ("A1", "R36")


@dataclass(frozen=True)
class Case:
    group: str
    name: str
    region: tuple[str, str]
    note: Note


def _anchor(ref: str) -> tuple[int, int, int, int, int, int, int, int]:
    """Excel's place for a new note's box: from the next column and the row above."""
    letters = ref.rstrip("0123456789")
    column = ord(letters) - 65
    row = int(ref[len(letters) :]) - 1
    return column + 1, 15, max(row - 1, 0), 10, column + 3, 15, row + 3, 4


TEXT = (Run("Ann:", bold=True), Run("\na shown note"))
CASES: tuple[Case, ...] = (
    Case("boxes", "default look", ("B2", "H9"), Note("C3", TEXT, visible=True,
                                                     anchor=_anchor("C3"))),
    Case("boxes", "custom look", ("J2", "P9"),
         Note("K3", (Run("Ann:", bold=True), Run("\ncustom", font="Arial", size=12,
                                                 color="C00000")),
              visible=True, anchor=_anchor("K3"), fill="#ccffcc",
              stroke=("#0000ff", "2pt"), shadow=False)),
    Case("boxes", "style against anchor", ("B11", "H18"),
         Note("C12", TEXT, visible=True, anchor=_anchor("C12"),
              style="margin-left:150pt;margin-top:160pt;width:200px;height:100px")),
    Case("boxes", "no anchor", ("K19", "Q26"),
         Note("K12", TEXT, visible=True,
              style="margin-left:600pt;margin-top:300pt;width:108pt;height:59.25pt")),
    Case("boxes", "over a hidden row", ("B20", "H27"), Note("C21", TEXT, visible=True,
                                                            anchor=_anchor("C21"))),
    Case("boxes", "visible thread placeholder", ("J29", "P35"),
         Note("K30", visible=True, anchor=_anchor("K30"), thread=Thread((("Ann", "a thread"),)))),
)  # fmt: skip


def measured() -> list[str]:
    cells = [cell for case in CASES for cell in (*case.region, case.note.ref)]
    return ["A1", *dict.fromkeys(cells)]


def fill(ws: Any) -> list[str]:
    """Hide row 22."""
    ws.row_dimensions[HIDDEN_ROW].hidden = True
    return measured()


def postprocess(path: Path) -> None:
    add_notes(path, [case.note for case in CASES])


def build(path: Path) -> list[str]:
    wb = openpyxl.Workbook()
    wb.active.title = "Notes"
    found = fill(wb.active)
    wb.save(path)
    postprocess(path)
    return found


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill,
        cells=measured(),
        out=BUILD_DIR,
        markers=MARKERS,
        zooms=ZOOMS,
        name="note_boxes",
        postprocess=postprocess,
    )
    write()


def measure(cap: Any) -> list[dict[str, str]]:
    """Every case's records."""
    from capture.picture_content import measure_regions

    regions = [(c.group, c.name, c.region, INKS) for c in CASES]
    return measure_regions(cap, regions, tolerance=12)


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``note_boxes.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: note_boxes\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        found = build(args.folder)
        print(f"{len(found)} cells in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
