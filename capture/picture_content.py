"""Capture what Excel draws inside a picture's box, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen \
        run picture_content
    uv run --group capture python -m capture.screen read picture_content  # the captures again
    uv run --group capture python -m capture.picture_content build PATH  # the workbook only

ARCHITECTURE.md §4.22. One sheet at zoom 100 of default column widths and row heights. Each case
lies in a region of its own, 4 columns by 7 rows, with its picture one column and two rows in: a
one-cell anchor 72 by 36 pt, its shape's ``a:xfrm`` written as Excel writes it (the box's place
and size in EMU), its image 40 by 20 pixels of four colored quadrants (``capture/drawing.py``:
red top left, green top right, blue bottom left, gold bottom right), so that the quadrants show
scale, crop, rotation and flips at once. Groups:

- ``formats``: PNG; BMP; an SVG with a PNG fallback in other colors (which one Excel draws); a
  PNG of one color at half opacity; a hidden picture; a square image in the 2:1 box.
- ``crop``: ``a:srcRect`` of 25 % on the left; 25 % top and 10 % right; 10 % each side; -25 %
  on the left (an outset); -25 % top and bottom; 25 % left with a rotation of 90.
- ``rotation``: 30, 45, 90, 180, 270 and 330 degrees.
- ``flips``: ``flipH``; ``flipV``; both; ``flipH`` with a rotation of 90; ``flipV`` with 30;
  ``flipH`` with 25 % cropped on the left.
- ``lines``: a solid line of 1 pt, of 6 pt, of 6 pt with a rotation of 30, and of 1 pt around a
  crop of -25 %.
- ``zorder``: an absolute anchor, a two-cell anchor and a one-cell anchor overlapping, in that
  file order, each of one color; the same three with the one-cell anchor first.
- ``alternate``: ``mc:AlternateContent`` whose choice requires ``a14`` (a picture of one color)
  and whose fallback is another; the same with a choice requiring a namespace no Excel knows.

Measured per case, inside its region, for each color the case draws: the bounding box of the
pixels within 40 of it in points from A1's top-left corner (``left``, ``top``, ``right``,
``bottom``), their centroid (``cx``, ``cy``) and their count in device pixels (``pixels``); and
one row ``ink`` for whatever is neither paper nor gridline (a line, a blend), with its median
color (``median``). ``read`` writes ``tests/captures/picture_content.tsv``. The Windows job group
``picture_content`` captures the same window.
"""

from __future__ import annotations

import statistics
import sys
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

from capture import cli
from capture.drawing import EMU, QUADRANTS, Pic, add_pictures, bmp, png, svg

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "picture_content"
OUTPUT = ROOT / "tests" / "captures" / "picture_content.tsv"
ZOOMS = (100,)
COLUMN_PT, ROW_PT = 48.0, 15.0
"""A default column and row in points on Windows (64 and 20 pixels at 100 %); a column is 53 pt
on the Mac. Only the ``a:xfrm`` a picture's shape carries, which Excel writes from the box, takes
these: an anchor is on cells."""
MIDDLE_PT = (48.0 + 53.0) / 2
"""A column's points between the two platforms', for an absolute anchor: in the first regions it
lies within 15 pt of its cell on both."""
BOX = (72.0, 36.0)
COLUMNS = (
    "group", "case", "region", "ink", "left", "top", "right", "bottom", "cx", "cy", "pixels",
    "median",
)  # fmt: skip
FALLBACK = ((0, 200, 200), (120, 60, 0), (0, 0, 120), (160, 160, 0))
"""A fallback's quadrants: none near the main image's colors."""
LINE = (90, 0, 160)
ONE, TWO, THREE = (230, 25, 75), (60, 180, 75), (0, 130, 200)
"""The single-color pictures' colors (alternate content, z-order)."""
ZORDER = (ONE, TWO, THREE)
HALF_BLUE = (0, 0, 255)
BLEND = (127, 127, 255)
"""Half-opaque blue over white paper."""
MARKERS = ("B1", "AA52")


@dataclass(frozen=True)
class Case:
    group: str
    name: str
    pics: tuple[Pic, ...]
    """The case's pictures, in z-order, placed at the region's picture cell (``placed``)."""
    colors: tuple[tuple[int, int, int], ...] = QUADRANTS
    """The colors measured."""


def _quad(**fields: Any) -> Pic:
    return Pic("oneCell", image=png(40, 20), **fields)


def _one(color: tuple[int, int, int], **fields: Any) -> Pic:
    return Pic("oneCell", image=png(4, 4, (color,)), **fields)


GROUPS: tuple[tuple[str, tuple[Case, ...]], ...] = (
    ("formats", (
        Case("formats", "png", (_quad(),)),
        Case("formats", "bmp", (Pic("oneCell", image=bmp(40, 20), content_type="image/bmp"),)),
        Case("formats", "svg over its fallback",
             (Pic("oneCell", image=png(40, 20, FALLBACK), svg=svg(40, 20)),),
             (*QUADRANTS, *FALLBACK)),
        Case("formats", "half opaque", (Pic("oneCell", image=png(4, 4, (HALF_BLUE,), 128)),),
             (BLEND, HALF_BLUE)),
        Case("formats", "hidden", (_quad(hidden=True),)),
        Case("formats", "square image", (Pic("oneCell", image=png(40, 40)),)),
    )),
    ("crop", (
        Case("crop", "left 25", (_quad(crop=(25000, 0, 0, 0)),)),
        Case("crop", "top 25 right 10", (_quad(crop=(0, 25000, 10000, 0)),)),
        Case("crop", "10 each side", (_quad(crop=(10000, 10000, 10000, 10000)),)),
        Case("crop", "left -25", (_quad(crop=(-25000, 0, 0, 0)),)),
        Case("crop", "top and bottom -25", (_quad(crop=(0, -25000, 0, -25000)),)),
        Case("crop", "left 25 rotated 90", (_quad(crop=(25000, 0, 0, 0), rotation=90),)),
    )),
    ("rotation", tuple(
        Case("rotation", f"{degrees}", (_quad(rotation=degrees),))
        for degrees in (30, 45, 90, 180, 270, 330)
    )),
    ("flips", (
        Case("flips", "flipH", (_quad(flip_h=True),)),
        Case("flips", "flipV", (_quad(flip_v=True),)),
        Case("flips", "both", (_quad(flip_h=True, flip_v=True),)),
        Case("flips", "flipH rotated 90", (_quad(flip_h=True, rotation=90),)),
        Case("flips", "flipV rotated 30", (_quad(flip_v=True, rotation=30),)),
        Case("flips", "flipH left 25", (_quad(flip_h=True, crop=(25000, 0, 0, 0)),)),
    )),
    ("lines", (
        Case("lines", "1 pt", (_quad(line=(EMU, "5A00A0")),), (*QUADRANTS, LINE)),
        Case("lines", "6 pt", (_quad(line=(6 * EMU, "5A00A0")),), (*QUADRANTS, LINE)),
        Case("lines", "6 pt rotated 30", (_quad(line=(6 * EMU, "5A00A0"), rotation=30),),
             (*QUADRANTS, LINE)),
        Case("lines", "1 pt crop -25", (_quad(line=(EMU, "5A00A0"), crop=(-25000, 0, 0, 0)),),
             (*QUADRANTS, LINE)),
    )),
    ("zorder", (
        Case("zorder", "absolute two-cell one-cell",
             (Pic("absolute", image=png(4, 4, (ONE,))), Pic("twoCell", image=png(4, 4, (TWO,))),
              _one(THREE)), (ONE, TWO, THREE)),
        Case("zorder", "one-cell absolute two-cell",
             (_one(THREE), Pic("absolute", image=png(4, 4, (ONE,))),
              Pic("twoCell", image=png(4, 4, (TWO,)))), (ONE, TWO, THREE)),
    )),
    ("alternate", (
        Case("alternate", "choice a14", (replace(_one(ONE), fallback=_one(TWO)),), (ONE, TWO)),
        Case("alternate", "choice unknown",
             (replace(_one(ONE), fallback=_one(TWO), requires="xyz"),), (ONE, TWO)),
    )),
)  # fmt: skip
CASES: tuple[Case, ...] = tuple(case for _, cases in GROUPS for case in cases)


def region(case: Case) -> tuple[int, int]:
    """The region's top-left cell as (column, row), 1-based: a band of 7 rows a group."""
    band = next(b for b, (_, cases) in enumerate(GROUPS) if case in cases)
    k = GROUPS[band][1].index(case)
    return 2 + 4 * k, 2 + 7 * band


def cells(case: Case) -> tuple[str, str]:
    column, row = region(case)
    return f"{get_column_letter(column)}{row}", f"{get_column_letter(column + 3)}{row + 6}"


def placed(case: Case) -> list[Pic]:
    """The case's pictures at their places: a 72 by 36 pt box at the region's picture cell.

    Z-order cases overlap: the absolute anchor near the cell (``MIDDLE_PT``), the two-cell one
    24 pt right and 9 pt down, the one-cell one 12 pt right and 18 pt down.
    """
    column, row = region(case)
    y = (row + 1) * ROW_PT  # the cell one column and two rows in
    return [_at(pic, column * COLUMN_PT, y, case, column * MIDDLE_PT) for pic in case.pics]


def _at(pic: Pic, x: float, y: float, case: Case, middle: float) -> Pic:
    w, h = BOX
    if pic.anchor == "absolute":
        frame = _emu(middle, y, w, h)
        fields: dict[str, Any] = {"pos": frame[:2], "ext": frame[2:]}
    elif pic.anchor == "twoCell":
        x, y = x + 24, y + 9
        frame = _emu(x, y, w, h)
        fields = {"start": _marker(x, y), "end": _marker(x + w, y + h)}
    else:
        if case.group == "zorder":
            x, y = x + 12, y + 18
        frame = _emu(x, y, w, h)
        fields = {"start": _marker(x, y), "ext": frame[2:]}
    fallback = _at(pic.fallback, x, y, case, middle) if pic.fallback is not None else None
    name = case.name if pic.fallback is None else f"{case.name} choice"
    return replace(pic, frame=frame, fallback=fallback, name=name, **fields)


def _emu(x: float, y: float, w: float, h: float) -> tuple[int, int, int, int]:
    return round(x * EMU), round(y * EMU), round(w * EMU), round(h * EMU)


def _marker(x: float, y: float) -> tuple[int, int, int, int]:
    """A point on the default grid as a marker: column, offset, row, offset (EMU)."""
    column, dx = divmod(x, COLUMN_PT)
    row, dy = divmod(y, ROW_PT)
    return int(column), round(dx * EMU), int(row), round(dy * EMU)


def measured() -> list[str]:
    """Every cell whose geometry the measuring reads: A1 and each region's corners."""
    return ["A1", *dict.fromkeys(cell for case in CASES for cell in cells(case))]


def pictures() -> list[Pic]:
    return [pic for case in CASES for pic in placed(case)]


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
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill,
        cells=measured(),
        out=BUILD_DIR,
        markers=MARKERS,
        zooms=ZOOMS,
        name="picture_content",
        postprocess=postprocess,
    )
    write()


def measure(cap: Any) -> list[dict[str, str]]:
    """Every case's records: one a color, and its ``ink``."""
    return measure_regions(cap, [(c.group, c.name, cells(c), c.colors) for c in CASES])


def measure_regions(
    cap: Any,
    regions: list[tuple[str, str, tuple[str, str], tuple[tuple[int, int, int], ...]]],
    paper: tuple[int, int, int] = (255, 255, 255),
    ignore: tuple[tuple[int, int, int], ...] = (),
    tolerance: float = 40,
) -> list[dict[str, str]]:
    """Each region's records (group, case, its corner cells, its colors): one a color, the pixels
    within ``tolerance`` of it, and its ``ink``, whatever is neither ``paper``, gridline nor a
    color of ``ignore``."""
    from capture.picture_place import _gridline
    from capture.screen.ink import nearest

    origin = cap.geometry["A1"]
    scale = cap.grid.scale_x or cap.grid.scale
    plain = {"paper": paper, "grid": cap.gridline, **{f"i{k}": c for k, c in enumerate(ignore)}}
    records = []
    for group, name, (first, last), colors in regions:
        left, top = _gridline(cap, first)
        right, bottom = round(cap.edge(last, "right")), round(cap.edge(last, "bottom"))
        cell = cap.geometry[first]
        x0, y0 = cell["left"] - origin["left"], cell["top"] - origin["top"]

        def points(px: float, edge: int, base: float) -> str:
            return f"{round(base + (px - edge) / scale, 3):g}"

        found: dict[str, list[tuple[int, int]]] = {}
        ink: list[tuple[int, int, tuple[int, int, int]]] = []
        for y in range(top, bottom):
            for x in range(left, right):
                rgb = cap.image.pixel(x, y)
                for color in colors:
                    if sum((a - b) ** 2 for a, b in zip(rgb, color, strict=True)) <= tolerance**2:
                        found.setdefault(_hex(color), []).append((x, y))
                if nearest(rgb, plain, min(tolerance, 40)) == "?":
                    ink.append((x, y, rgb))
        base = {"group": group, "case": name, "region": f"{first}:{last}"}
        groups = [(_hex(c), found.get(_hex(c), [])) for c in dict.fromkeys(colors)]
        groups.append(("ink", [(x, y) for x, y, _ in ink]))
        for name, pixels in groups:
            record = {**base, "ink": name, "pixels": str(len(pixels))}
            if pixels:
                xs, ys = [p[0] for p in pixels], [p[1] for p in pixels]
                record.update(
                    left=points(min(xs), left, x0),
                    top=points(min(ys), top, y0),
                    right=points(max(xs) + 1, left, x0),
                    bottom=points(max(ys) + 1, top, y0),
                    cx=points(sum(xs) / len(xs) + 0.5, left, x0),
                    cy=points(sum(ys) / len(ys) + 0.5, top, y0),
                )
            if name == "ink" and ink:
                record["median"] = "".join(
                    f"{round(statistics.median(p[2][i] for p in ink)):02X}" for i in range(3)
                )
            records.append(record)
    return records


def _hex(color: tuple[int, int, int]) -> str:
    return "".join(f"{c:02X}" for c in color)


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``picture_content.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: picture_content\n" + "\t".join(COLUMNS) + "\n")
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
