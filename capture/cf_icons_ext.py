"""Capture how Excel draws the Excel 2010 extension's icon sets, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run cf_icons_ext
    uv run --group capture python -m capture.screen read cf_icons_ext  # the saved captures again
    uv run --group capture python -m capture.cf_icons_ext build PATH   # the workbook only

ARCHITECTURE.md §4.21. Laid out and measured as ``cf_icons`` (one sheet at zoom 100, rows 20 pt,
value columns C, E, G, I and K 14 characters wide), one case a row. Each case's rule lives in the
sheet's conditional formatting extension alone, an ``x14:cfRule`` of type ``iconSet`` with ``num``
thresholds at 2 to n over the values 1 to n, so that cell k takes icon k; openpyxl writes no
extension, so it is added to the saved sheet's XML (``postprocess``). Groups:

- ``sets``: the extension's sets ``3Stars``, ``3Triangles`` and ``5Boxes``, values hidden.
- ``custom``: icons chosen one by one (``custom="1"``, an ``x14:cfIcon`` a threshold): a mix of
  three sets' icons; a mix with ``NoIcons`` (no icon) for the middle one; the first mix reversed;
  and the first with ``showValue="0"``, its values shown in General.

``read`` writes ``tests/captures/cf_icons_ext.tsv``, one row per cell. The Windows job group
``cf_icons_ext`` captures the same window.
"""

from __future__ import annotations

import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

from capture import cf_icons, cli, xmlform
from capture.cf_package import _X14, _XM, URI

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "cf_icons_ext"
OUTPUT = ROOT / "tests" / "captures" / "cf_icons_ext.tsv"
ZOOMS = (100,)
TOP = 4
SLOTS = ("C", "E", "G", "I", "K")
COLUMNS = cf_icons.COLUMNS


@dataclass(frozen=True)
class Case:
    """One row: an extension icon set over 1 to n from column C on."""

    group: str
    name: str
    icon_set: str
    count: int
    icons: tuple[tuple[str, int], ...] = ()
    """Custom icons, (set, index) a threshold; none: the set's own."""
    reverse: bool = False
    show_value: bool = True
    hidden: bool = True


MIX = (("3Flags", 0), ("3Stars", 2), ("3Symbols2", 1))
CASES: tuple[Case, ...] = (
    Case("sets", "3Stars", "3Stars", 3),
    Case("sets", "3Triangles", "3Triangles", 3),
    Case("sets", "5Boxes", "5Boxes", 5),
    Case("custom", "mix", "3Arrows", 3, MIX),
    Case("custom", "mix with no icon", "3Arrows", 3, (MIX[0], ("NoIcons", 0), MIX[2])),
    Case("custom", "mix reversed", "3Arrows", 3, MIX, reverse=True),
    Case("custom", "mix, showValue 0", "3Arrows", 3, MIX, show_value=False, hidden=False),
)


def row_of(case: Case) -> int:
    return TOP + CASES.index(case)


LAST_ROW = TOP + len(CASES) - 1
MARKERS = ("B2", f"L{LAST_ROW + 2}")


def cases() -> list[tuple[Case, str, int]]:
    """Every value cell: its case, its cell and its value."""
    return [(case, f"{SLOTS[k]}{row_of(case)}", k + 1) for case in CASES for k in range(case.count)]


def fill(ws: Any) -> list[str]:
    """Write every case's values into ``ws`` (its rules are added after the save); its cells."""
    for k in range(2, 13):
        letter = get_column_letter(k)
        ws.column_dimensions[letter].width = 14 if letter in SLOTS else 2
    for case in CASES:
        ws.row_dimensions[row_of(case)].height = 20
    for case, cell, value in cases():
        ws[cell] = value
        if case.hidden:
            ws[cell].number_format = ";;;"
    return [cell for _, cell, _ in cases()]


def _rule(k: int, case: Case) -> str:
    row = row_of(case)
    options = f' iconSet="{case.icon_set}"'
    if case.icons:
        options += ' custom="1"'
    if case.reverse:
        options += ' reverse="1"'
    if not case.show_value:
        options += ' showValue="0"'
    stops = "".join(
        f'<x14:cfvo type="num"><xm:f>{value}</xm:f></x14:cfvo>'
        for value in (0, *range(2, case.count + 1))
    )
    icons = "".join(f'<x14:cfIcon iconSet="{s}" iconId="{i}" />' for s, i in case.icons)
    return (
        f'<x14:conditionalFormatting xmlns:xm="{_XM}">'
        f'<x14:cfRule type="iconSet" priority="{k + 1}" '
        f'id="{{7C1D0000-0000-4000-8000-{k:012d}}}"><x14:iconSet{options}>{stops}{icons}'
        f"</x14:iconSet></x14:cfRule><xm:sqref>C{row}:{SLOTS[case.count - 1]}{row}</xm:sqref>"
        "</x14:conditionalFormatting>"
    )


def extended(text: str) -> str:
    """The sheet's XML with its conditional formatting extension."""
    if "<extLst>" in text:
        raise ValueError("the sheet already holds an extLst")
    rules = "".join(_rule(k, case) for k, case in enumerate(CASES))
    ext = (
        f'<ext uri="{URI}" xmlns:x14="{_X14}"><x14:conditionalFormattings>{rules}'
        "</x14:conditionalFormattings></ext>"
    )
    return text.replace("</worksheet>", f"<extLst>{ext}</extLst></worksheet>")


def postprocess(path: Path) -> None:
    """Add the extension to the saved workbook's sheet."""
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                data = extended(xmlform.standard_form(data.decode("utf-8"))).encode("utf-8")
            archive.writestr(info, data)


def build(path: Path) -> list[str]:
    wb = openpyxl.Workbook()
    wb.active.title = "Icons"
    placed = fill(wb.active)
    wb.save(path)
    postprocess(path)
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
        name="cf_icons_ext",
        postprocess=postprocess,
    )
    write()


def measure(cap: Any) -> list[dict[str, str]]:
    """Every value cell's record."""
    from capture.screen.ink import content_box, pt

    records = []
    for case, cell, value in cases():
        left, top, right, bottom = content_box(cap, cell)
        record = {
            "group": case.group,
            "case": case.name,
            "cell": cell,
            "value": str(value),
            "inside_width": pt(cap, right - left),
            "inside_height": pt(cap, bottom - top),
        }
        record.update(cf_icons.ink_runs(cap, (left, top, right, bottom)))
        records.append(record)
    return records


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``cf_icons_ext.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: cf_icons_ext\n" + "\t".join(COLUMNS) + "\n")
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
