"""Capture whether Excel scales a picture with the sheet's zoom, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run picture_zoom
    uv run --group capture python -m capture.screen read picture_zoom  # the saved captures again
    uv run --group capture python -m capture.picture_zoom build PATH   # the workbook only

ARCHITECTURE.md §4.22. One sheet of default column widths and row heights, small enough to fit
the window at zoom 200, captured at zooms 100 and 200: a two-cell anchor on cell corners, one
with offsets, a one-cell anchor with offsets of a point and a half, and an absolute anchor, each a
picture of a solid color of its own (``capture/drawing.py``). Measured per case and zoom as
``picture_place`` measures (``picture_place.measure_cases``): the bounding box of its color in its
region, in sheet points from A1's top-left corner (image pixels divided by the pixels a sheet
point takes at the capture's zoom), so that a picture which scales with the sheet measures the
same at both zooms, and one drawn at a fixed size half as large at 200. ``read`` writes
``tests/captures/picture_zoom.tsv``. The Windows job group ``picture_zoom`` captures the same
window.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

import openpyxl

from capture import cli
from capture.drawing import Pic, add_pictures, png
from capture.picture_place import Case, _abs, _one, _two, measure_cases

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "picture_zoom"
OUTPUT = ROOT / "tests" / "captures" / "picture_zoom.tsv"
ZOOMS = (100, 200)
COLUMNS = ("zoom", "group", "case", "region", "color", "left", "top", "right", "bottom")
CASES: tuple[Case, ...] = (
    Case("zoom", "two-cell on corners", ("B2", "E6"), _two("C3", "D5")),
    Case("zoom", "two-cell with offsets", ("F2", "I6"), _two("G3", "H5", 7, 3, 11, 5)),
    Case("zoom", "one-cell", ("B7", "E11"), _one("C8", 50, 30, 1.5, 1.5)),
    # 270 pt lies in column F on both platforms (48 and 53 pt columns), 120 pt at row 9
    Case("zoom", "absolute", ("F7", "I11"), _abs(270, 120, 40, 20)),
)
PALETTE = ((230, 25, 75), (60, 180, 75), (0, 130, 200), (245, 130, 48))
MARKERS = ("A1", "J12")


def colors() -> dict[str, tuple[int, int, int]]:
    return {case.name: PALETTE[k] for k, case in enumerate(CASES)}


def measured() -> list[str]:
    return ["A1", *dict.fromkeys(cell for case in CASES for cell in case.region)]


def pictures() -> list[Pic]:
    shade = colors()
    return [
        Pic(**{**case.pic.__dict__, "image": png(4, 4, (shade[case.name],)), "name": case.name})
        for case in CASES
    ]


def fill(ws: Any) -> list[str]:
    """Nothing to set: default columns and rows; the regions' corners are measured."""
    return measured()


def postprocess(path: Path) -> None:
    add_pictures(path, pictures())


def build(path: Path) -> list[str]:
    wb = openpyxl.Workbook()
    wb.active.title = "Pictures"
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
        name="picture_zoom",
        postprocess=postprocess,
    )
    write()


def measure(cap: Any) -> list[dict[str, str]]:
    """Every case's record at the capture's zoom."""
    return [{"zoom": str(cap.zoom), **r} for r in measure_cases(cap, CASES, colors())]


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``picture_zoom.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: picture_zoom\n" + "\t".join(COLUMNS) + "\n")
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
