"""Capture how Excel reads a conditional format's Excel 2010 extension, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run cf_package
    uv run --group capture python -m capture.screen read cf_package     # the saved captures again
    uv run --group capture python -m capture.cf_package build PATH      # the workbook only

ARCHITECTURE.md §4.21. Each group (:data:`GROUPS`) is a workbook of its own, one sheet at zoom
100, column C 36 characters wide, rows 20 pt, since Excel may refuse a file for what it holds: a
refusal is the group's answer, kept as its one row (``case`` ``refused:`` and Excel's message).
openpyxl writes no ``x14`` rules, so each sheet's ``extLst`` is written into its XML after the save
(``postprocess``). Groups:

- ``uri_exact``, ``uri_407D``, ``uri_lower``, ``uri_braces``: C4 under one rule in
  an ``<ext>`` holding only ``x14:conditionalFormattings``, an ``expression`` rule (``xm:f``
  ``TRUE``) whose inline ``x14:dxf`` is a red fill. The ``<ext>``'s ``uri`` is the conditional
  formatting extension's, ``{78C0D931-6437-407d-A8EE-F0AAD7539E65}``, as Excel writes it; with
  ``407D`` in upper case (its only lower-case letter, so also the URI all in upper case); all in
  lower case; without its braces. A red cell is a rule Excel read. (The Windows job of the
  committed capture also ran a group ``uri_upper``, the URI all in upper case: the same workbook
  as ``uri_407D``, byte for byte. Its rows are left out of both captures.)
- ``id_exact``, ``id_case``: C4 to C6 (0, 5, 10) under a 2007 ``dataBar`` rule whose ``x14:id``
  names an extension ``dataBar`` with ``gradient="0"``, ``minLength="0"`` and
  ``maxLength="100"``: with the extension rule's ``id`` as the base rule writes it, and in lower
  case where the base rule's is upper case. A solid bar the cell's full room long at 10 is the
  pair joined; a fading bar 90 % long is the 2007 bar alone.

Measured per cell, as ``cf_bars`` measures (inside the cell, past its gridlines): the drawn run
along the middle row and its colors at both ends, and the display format's fill. ``read`` writes
``tests/captures/cf_package.tsv``. The Windows job group ``cf_package`` captures each group's
window.
"""

from __future__ import annotations

import re
import sys
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import DataBarRule

from capture import cli, xmlform

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "cf_package"
OUTPUT = ROOT / "tests" / "captures" / "cf_package.tsv"
ZOOMS = (100,)
URI = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
URIS = (
    ("as Excel writes it", URI),
    ("407D upper case", URI.replace("407d", "407D")),
    ("lower case", URI.lower()),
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
URI_GROUPS = dict(zip(("uri_exact", "uri_407D", "uri_lower", "uri_braces"), URIS, strict=True))
ID_GROUPS = dict(zip(("id_exact", "id_case"), IDS, strict=True))
GROUPS = (*URI_GROUPS, *ID_GROUPS)
"""Each group is a workbook of its own: Excel may refuse one's file, which is the answer."""
URI_ROW = 4
BAR_ROWS = (4, 5, 6)
BAR_VALUES = (0, 5, 10)
MARKERS = ("B2", "E8")
COLUMNS = (
    "group", "case", "cell", "value", "inside_width", "display_fill", "drawn_left", "drawn_right",
    "color_start", "color_end",
)  # fmt: skip
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_XM = "http://schemas.microsoft.com/office/excel/2006/main"


def cases(group: str) -> list[tuple[str, str, Any]]:
    """A group's measured cells: case, cell, value."""
    if group in URI_GROUPS:
        return [(URI_GROUPS[group][0], f"C{URI_ROW}", "x")]
    name = ID_GROUPS[group][0]
    return [(name, f"C{r}", v) for r, v in zip(BAR_ROWS, BAR_VALUES, strict=True)]


def fill(ws: Any, group: str) -> list[str]:
    """Write a group's cells (and its 2007 bars) into ``ws``; ``postprocess`` adds the rest."""
    ws.column_dimensions["B"].width = 3
    ws.column_dimensions["C"].width = 36
    ws.column_dimensions["D"].width = 3
    for row in range(URI_ROW, BAR_ROWS[-1] + 1):
        ws.row_dimensions[row].height = 20
    if group in URI_GROUPS:
        ws[f"C{URI_ROW}"] = "x"
    else:
        for r, v in zip(BAR_ROWS, BAR_VALUES, strict=True):
            ws[f"C{r}"] = v
            ws[f"C{r}"].number_format = ";;;"
        ws.conditional_formatting.add(
            f"C{BAR_ROWS[0]}:C{BAR_ROWS[-1]}",
            DataBarRule(start_type="min", end_type="max", color="FF638EC6"),
        )
    return [cell for _, cell, _ in cases(group)]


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


def postprocess(group: str) -> Callable[[Path], None]:
    """The edit that adds a group's extension (and a bar's ``x14:id``) to its saved workbook."""

    def edit(path: Path) -> None:
        with zipfile.ZipFile(path) as archive:
            items = [(info, archive.read(info.filename)) for info in archive.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
            for info, data in items:
                if info.filename == "xl/worksheets/sheet1.xml":
                    data = _extended(xmlform.standard_form(data.decode("utf-8")), group)
                    data = data.encode("utf-8")
                archive.writestr(info, data)

    return edit


def _extended(text: str, group: str) -> str:
    if "<extLst>" in text:
        raise ValueError("the sheet already holds an extLst")
    if group in URI_GROUPS:
        ext = _uri_ext(URI_GROUPS[group][1], URI_ROW, 11)
    else:
        _, base_id, ext_id = ID_GROUPS[group]
        block = re.compile(r'(<conditionalFormatting sqref="C\d+:C\d+">.*?</dataBar>)', re.S)
        tag = (
            f'<extLst><ext uri="{BAR_URI}" xmlns:x14="{_X14}">'
            f"<x14:id>{base_id}</x14:id></ext></extLst>"
        )
        text, count = block.subn(lambda m: m.group(1) + tag, text)
        if count != 1:
            raise ValueError("no data bar rule")
        ext = (
            f'<ext uri="{URI}" xmlns:x14="{_X14}"><x14:conditionalFormattings>'
            f"{_bar_ext(ext_id, BAR_ROWS)}</x14:conditionalFormattings></ext>"
        )
    return text.replace("</worksheet>", f"<extLst>{ext}</extLst></worksheet>")


def build(path: Path, group: str = "uri_exact") -> list[str]:
    wb = openpyxl.Workbook()
    wb.active.title = "Package"
    placed = fill(wb.active, group)
    wb.save(path)
    postprocess(group)(path)
    return placed


def run() -> None:
    """Capture each group's window, a refusal kept as its answer, then write the TSV."""
    from capture.screen.run import capture
    from capture.screen.session import ExcelError

    for group in GROUPS:
        try:
            capture(
                lambda ws, group=group: fill(ws, group),
                cells=[cell for _, cell, _ in cases(group)],
                out=BUILD_DIR / group,
                markers=MARKERS,
                zooms=ZOOMS,
                name=f"cf_package_{group}",
                postprocess=postprocess(group),
            )
        except ExcelError as error:
            out = BUILD_DIR / group
            out.mkdir(parents=True, exist_ok=True)
            reason = str(error).rpartition("execution error: ")[2].strip() or str(error)
            (out / "refused.txt").write_text(reason + "\n", encoding="utf-8")
            print(f"{group}: Excel refused the file", file=sys.stderr)
    write()


def measure(cap: Any, group: str) -> list[dict[str, str]]:
    """A group's records."""
    from capture.cf_bars import _drawn, _hex
    from capture.cf_rules import _value_text
    from capture.screen.ink import content_box, pt

    records = []
    for name, cell, value in cases(group):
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


def refused(group: str, reason: str) -> dict[str, str]:
    """A group whose file Excel refused: its one row."""
    return {"group": group, "case": f"refused: {reason}"}


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``cf_package.tsv``."""
    from capture.screen.run import header, load

    records: list[dict[str, str]] = []
    first: dict[str, str] = {}
    for group in GROUPS:
        out = BUILD_DIR / group
        if (out / "refused.txt").exists():
            records.append(
                refused(group, (out / "refused.txt").read_text(encoding="utf-8").strip())
            )
            continue
        first = first or header(out)
        records += [record for cap in load(out) for record in measure(cap, group)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out_file:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out_file.write(f"# {key}: {value}\n")
        out_file.write("# suite: cf_package\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out_file.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        for group in GROUPS:
            build(args.folder / f"cf_package_{group}.xlsx", group)
        print(f"{len(GROUPS)} workbooks in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
