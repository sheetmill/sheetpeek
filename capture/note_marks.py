"""Capture the marks Excel draws in a cell with a note or a threaded comment (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run note_marks
    uv run --group capture python -m capture.screen read note_marks  # the saved captures again
    uv run --group capture python -m capture.note_marks build PATH   # the workbook only

ARCHITECTURE.md §4.23. One sheet of default columns, captured at zooms 100 and 200. Each case is
one cell with a note, its box hidden (Excel's default), or a threaded comment, written as Excel
writes them (``capture/notes.py``): a plain cell; a filled cell; a cell whose right-aligned
number reaches its right edge; a cell inside thick borders; a cell in a 30 pt row; an open
thread, a resolved one and one with a reply. Measured per case, inside the cell, for each mark's
color (``RED``, ``PURPLE`` and ``GRAY``: the note indicator's red and the open and resolved thread
marks' purple and gray as the committed ``note_marks`` capture shows them on the Mac; Windows'
open-thread purple differs, as ``windows/note_marks`` shows and ``_pass_notes.MARK_COLOR`` holds
for each platform): its pixels' bounding box in sheet points from A1's top-left
corner, centroid and count; and the ``ink`` that is neither paper, gridline, the case's fill nor
its text and borders' black, with its median color. ``read`` writes
``tests/captures/note_marks.tsv``. The Windows job group ``note_marks`` captures the same window.
"""

from __future__ import annotations

import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, PatternFill, Side

from capture import cli
from capture.notes import Note, Run, Thread, add_notes

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "note_marks"
OUTPUT = ROOT / "tests" / "captures" / "note_marks.tsv"
ZOOMS = (100, 200)
COLUMNS = (
    "zoom", "group", "case", "region", "ink", "left", "top", "right", "bottom", "cx", "cy",
    "pixels", "median",
)  # fmt: skip
RED, PURPLE, GRAY = (255, 0, 0), (107, 103, 218), (121, 116, 114)
FILL = (189, 215, 238)
MARKERS = ("A1", "J12")


@dataclass(frozen=True)
class Case:
    group: str
    name: str
    cell: str
    note: Note


def _note(cell: str) -> Note:
    return Note(cell, (Run("Ann:", bold=True), Run("\na note")))


CASES: tuple[Case, ...] = (
    Case("notes", "plain", "C3", _note("C3")),
    Case("notes", "over a fill", "E3", _note("E3")),
    Case("notes", "over right-aligned text", "G3", _note("G3")),
    Case("notes", "inside borders", "I3", _note("I3")),
    Case("notes", "in a 30 pt row", "C6", _note("C6")),
    Case("threads", "open", "E6", Note("E6", thread=Thread((("Ann", "a thread"),)))),
    Case("threads", "resolved", "G6", Note("G6", thread=Thread((("Ann", "done"),), done=True))),
    Case("threads", "with a reply", "I6",
         Note("I6", thread=Thread((("Ann", "a thread"), ("Bob", "a reply"))))),
)  # fmt: skip


def measured() -> list[str]:
    return ["A1", *dict.fromkeys(case.cell for case in CASES)]


def fill(ws: Any) -> list[str]:
    """The cells' fill, number, borders and the tall row."""
    ws["E3"].fill = PatternFill("solid", fgColor="BDD7EE")
    ws["G3"] = 12345678
    ws["G3"].alignment = Alignment(horizontal="right")
    thick = Side("thick", color="000000")
    ws["I3"].border = Border(left=thick, right=thick, top=thick, bottom=thick)
    ws.row_dimensions[6].height = 30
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
    """Capture the window at both zooms, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill,
        cells=measured(),
        out=BUILD_DIR,
        markers=MARKERS,
        zooms=ZOOMS,
        name="note_marks",
        postprocess=postprocess,
    )
    write()


def measure(cap: Any) -> list[dict[str, str]]:
    """Every case's records at the capture's zoom."""
    from capture.picture_content import measure_regions

    regions = [(c.group, c.name, (c.cell, c.cell), (RED, PURPLE, GRAY)) for c in CASES]
    return [
        {"zoom": str(cap.zoom), **r}
        for r in measure_regions(cap, regions, ignore=(FILL, (0, 0, 0)))
    ]


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``note_marks.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: note_marks\n" + "\t".join(COLUMNS) + "\n")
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
