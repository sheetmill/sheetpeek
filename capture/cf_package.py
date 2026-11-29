"""Capture how Excel reads a conditional format's Excel 2010 extension, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run cf_package
    uv run --group capture python -m capture.screen read cf_package     # the saved captures again
    uv run --group capture python -m capture.cf_package build PATH      # the workbook only

ARCHITECTURE.md §4.21. One sheet at zoom 100, column C 36 characters wide, rows 20 pt. openpyxl
writes no ``x14`` rules, so the sheet's ``extLst`` is written into its XML after the save
(``postprocess``). Groups:

- ``uri``: five cells, each under one rule in an ``<ext>`` of its own holding only
  ``x14:conditionalFormattings``: an ``expression`` rule (``xm:f`` ``TRUE``) whose inline
  ``x14:dxf`` is a red fill. The ``<ext>``'s ``uri`` is the conditional formatting extension's,
  ``{78C0D931-6437-407d-A8EE-F0AAD7539E65}``, as Excel writes it; with ``407D`` in upper case;
  all in lower case; all in upper case; and without its braces. A red cell is a rule Excel read.
- ``id``: two blocks of three values (0, 5, 10), each under a 2007 ``dataBar`` rule whose
  ``x14:id`` names an extension ``dataBar`` with ``gradient="0"``, ``minLength="0"`` and
  ``maxLength="100"``: once with the extension rule's ``id`` written as the base rule's, once with
  it in lower case where the base rule's is in upper case. A solid bar the cell's full room long at
  10 is the pair joined; a fading bar 90 % long is the 2007 bar alone.

Measured per cell, as ``cf_bars`` measures (inside the cell, past its gridlines): the drawn run
along the middle row and its colors at both ends; and for the ``uri`` cells the display format's
fill. ``read`` writes ``tests/captures/cf_package.tsv``. The Windows job group ``cf_package``
captures the same window.
"""

from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import DataBarRule

from capture import xmlform

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "cf_package"
OUTPUT = ROOT / "tests" / "captures" / "cf_package.tsv"
ZOOMS = (100,)
URI = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
URIS = (
    ("as Excel writes it", URI),
    ("407D upper case", URI.replace("407d", "407D")),
    ("lower case", URI.lower()),
    ("upper case", URI.upper()),
    ("no braces", URI.strip("{}")),
)
BAR_URI = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"
"""The rule extension a base data bar names its ``x14:id`` under."""
_ID = "{1A2B3C4D-0000-4000-8000-00000000000%s}"
IDS = (
    ("id as written", _ID % "A", _ID % "A"),
    ("id in another case", _ID % "B", (_ID % "B").lower()),
)
"""Each pair: its name, the base rule's ``x14:id`` and the extension rule's ``id``."""
URI_ROWS = tuple(range(4, 4 + len(URIS)))
BAR_ROWS = ((10, 11, 12), (14, 15, 16))
BAR_VALUES = (0, 5, 10)
MARKERS = ("B2", "E18")
COLUMNS = (
    "group", "case", "cell", "value", "inside_width", "display_fill", "drawn_left", "drawn_right",
    "color_start", "color_end",
)  # fmt: skip
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_XM = "http://schemas.microsoft.com/office/excel/2006/main"


def cases() -> list[tuple[str, str, str, Any]]:
    """Every measured cell: group, case, cell, value."""
    found: list[tuple[str, str, str, Any]] = [
        ("uri", name, f"C{row}", "x") for (name, _), row in zip(URIS, URI_ROWS, strict=True)
    ]
    for (name, _, _), rows in zip(IDS, BAR_ROWS, strict=True):
        found += [("id", name, f"C{r}", v) for r, v in zip(rows, BAR_VALUES, strict=True)]
    return found


def fill(ws: Any) -> list[str]:
    """Write the cells and the 2007 bars into ``ws``; ``postprocess`` adds the extensions."""
    ws.column_dimensions["B"].width = 3
    ws.column_dimensions["C"].width = 36
    ws.column_dimensions["D"].width = 3
    for row in range(URI_ROWS[0], BAR_ROWS[-1][-1] + 1):
        ws.row_dimensions[row].height = 20
    for row in URI_ROWS:
        ws[f"C{row}"] = "x"
    for rows in BAR_ROWS:
        for r, v in zip(rows, BAR_VALUES, strict=True):
            ws[f"C{r}"] = v
            ws[f"C{r}"].number_format = ";;;"
        ws.conditional_formatting.add(
            f"C{rows[0]}:C{rows[-1]}",
            DataBarRule(start_type="min", end_type="max", color="FF638EC6"),
        )
    return [cell for _, _, cell, _ in cases()]


def _uri_ext(uri: str, row: int, priority: int) -> str:
    return (
        f'<ext uri="{uri}" xmlns:x14="{_X14}"><x14:conditionalFormattings>'
        f'<x14:conditionalFormatting xmlns:xm="{_XM}">'
        f'<x14:cfRule type="expression" priority="{priority}" '
        f'id="{{5E0F0000-0000-4000-8000-0000000000{priority}}}"><xm:f>TRUE</xm:f>'
        '<x14:dxf><fill><patternFill><bgColor rgb="FFFF0000" /></patternFill></fill></x14:dxf>'
        f"</x14:cfRule><xm:sqref>C{row}</xm:sqref></x14:conditionalFormatting>"
        "</x14:conditionalFormattings></ext>"
    )


def _bar_ext(ext_id: str, rows: tuple[int, ...]) -> str:
    return (
        f'<x14:conditionalFormatting xmlns:xm="{_XM}"><x14:cfRule type="dataBar" id="{ext_id}">'
        '<x14:dataBar minLength="0" maxLength="100" gradient="0">'
        '<x14:cfvo type="autoMin" /><x14:cfvo type="autoMax" />'
        '<x14:negativeFillColor rgb="FFFF0000" /><x14:axisColor rgb="FF000000" />'
        "</x14:dataBar></x14:cfRule>"
        f"<xm:sqref>C{rows[0]}:C{rows[-1]}</xm:sqref></x14:conditionalFormatting>"
    )


def postprocess(path: Path) -> None:
    """Add each base bar's ``x14:id`` and the sheet's ``extLst`` to the saved workbook."""
    with zipfile.ZipFile(path) as archive:
        items = [(info, archive.read(info.filename)) for info in archive.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                text = xmlform.standard_form(data.decode("utf-8"))
                if "<extLst>" in text:
                    raise ValueError("the sheet already holds an extLst")
                for (_, base_id, _), rows in zip(IDS, BAR_ROWS, strict=True):
                    block = re.compile(
                        rf'(<conditionalFormatting sqref="C{rows[0]}:C{rows[-1]}">.*?</dataBar>)',
                        re.S,
                    )
                    tag = (
                        f'<extLst><ext uri="{BAR_URI}" xmlns:x14="{_X14}">'
                        f"<x14:id>{base_id}</x14:id></ext></extLst>"
                    )
                    text, count = block.subn(lambda m, tag=tag: m.group(1) + tag, text)
                    if count != 1:
                        raise ValueError(f"no data bar rule over C{rows[0]}")
                bars = "".join(
                    _bar_ext(ext_id, rows)
                    for (_, _, ext_id), rows in zip(IDS, BAR_ROWS, strict=True)
                )
                exts = [
                    f'<ext uri="{URI}" xmlns:x14="{_X14}"><x14:conditionalFormattings>'
                    f"{bars}</x14:conditionalFormattings></ext>"
                ]
                exts += [
                    _uri_ext(uri, row, 11 + k)
                    for k, ((_, uri), row) in enumerate(zip(URIS, URI_ROWS, strict=True))
                ]
                text = text.replace("</worksheet>", f"<extLst>{''.join(exts)}</extLst></worksheet>")
                data = text.encode("utf-8")
            archive.writestr(info, data)


def build(path: Path) -> list[str]:
    wb = openpyxl.Workbook()
    wb.active.title = "Package"
    placed = fill(wb.active)
    wb.save(path)
    postprocess(path)
    return placed


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill,
        cells=[cell for _, _, cell, _ in cases()],
        out=BUILD_DIR,
        markers=MARKERS,
        zooms=ZOOMS,
        name="cf_package",
        postprocess=postprocess,
    )
    write()


def measure(cap: Any) -> list[dict[str, str]]:
    """Every cell's record."""
    from capture.cf_bars import _drawn, _hex
    from capture.cf_rules import _value_text
    from capture.screen.ink import content_box, pt

    records = []
    for group, name, cell, value in cases():
        left, top, right, bottom = content_box(cap, cell)
        record = {
            "group": group,
            "case": name,
            "cell": cell,
            "value": _value_text(value),
            "inside_width": pt(cap, right - left),
            "display_fill": cap.value(cell, "display.fill") or "",
        }
        cy = (top + bottom) // 2
        xs = [x for x in range(left, right) if _drawn(cap, cap.image.pixel(x, cy))]
        if xs:
            record.update(
                drawn_left=pt(cap, xs[0] - left),
                drawn_right=pt(cap, xs[-1] + 1 - left),
                color_start=_hex(cap.image.pixel(xs[0] + 1, cy)),
                color_end=_hex(cap.image.pixel(max(xs[0], xs[-1] - 1), cy)),
            )
        records.append(record)
    return records


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``cf_package.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: cf_package\n" + "\t".join(COLUMNS) + "\n")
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
