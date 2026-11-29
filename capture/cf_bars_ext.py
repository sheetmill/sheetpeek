"""Capture how Excel draws a data bar with the Excel 2010 extension, from the screen (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run cf_bars_ext
    uv run --group capture python -m capture.screen read cf_bars_ext   # the saved captures again
    uv run --group capture python -m capture.cf_bars_ext build PATH    # the workbook only

ARCHITECTURE.md §4.21. Laid out as ``cf_bars`` (blocks of values down columns, 36
characters wide, rows 20 pt, an empty row between blocks, the values hidden with ``;;;``), in
three block columns, C, F and I, so that the window holds every row on both platforms. Each
case's rule is a 2007 ``<dataBar>`` (``min`` to ``max``, blue ``638EC6``) whose ``x14:id`` names an
extension ``dataBar`` in the sheet's one conditional formatting extension, as Excel writes them;
openpyxl writes no extension, so each is added to the saved sheet's XML (``postprocess``). The
extension bar's stops are ``autoMin`` and ``autoMax``, its lengths 0 and 100 and its fill solid
unless a case says otherwise; its negative fill red ``FF0000`` and its axis black. Groups:

- ``fills``: solid and gradient over 0 to 10; lengths 20 and 80; a border (red ``FF0000``) on a
  solid bar and on a gradient one; right to left.
- ``negatives``: -10 to 10 with the axis ``automatic``, ``middle`` and ``none``; the negative fill
  the positive's; a border with a green ``00B050`` negative border; all negative; -2 to 8, the axis
  off center.
- ``shown``: a 2007 bar alone (no extension) with ``showValue="0"`` over values shown in General,
  and the same bar showing them: whether the value is drawn.

Measured per value cell, inside it (past its gridlines), as ``cf_bars`` measures (``bar_left``,
``bar_right``, ``bar_top``, ``bar_bottom``, ``color_start``, ``color_end``), with: along the middle
row, each run of drawn pixels as ``left-right`` (``runs``, points; an axis's dash can split a bar);
the bar's first pixel's color (``edge_color``: a border's, where there is one; ``color_start`` and
``color_end`` are taken a unit and a pixel in, past a border); the columns drawn
from the cell's top to its bottom, an axis (``axis_left``, ``axis_right``, their most common color
``axis_color`` and the share of the height drawn, ``axis_drawn``); and the count of pixels with
every channel under 110, outside the axis (``text_ink``), the value's text where it is drawn.
``read`` writes ``tests/captures/cf_bars_ext.tsv``, one row per cell. The Windows job group
``cf_bars_ext`` captures the same window.
"""

from __future__ import annotations

import re
import sys
import zipfile
from collections import Counter
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import DataBar, FormatObject, Rule

from capture import cf_bars, cli, xmlform
from capture.cf_package import _X14, _XM, BAR_URI, URI

ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "cf_bars_ext"
OUTPUT = ROOT / "tests" / "captures" / "cf_bars_ext.tsv"
BLOCK_COLUMNS = ("C", "F", "I")
TOP = 4
ZOOMS = (100,)
BLUE = "FF638EC6"
COLUMNS = (
    "zoom", "group", "case", "cell", "value", "inside_width", "inside_height", "bar_left",
    "bar_right", "bar_top", "bar_bottom", "runs", "color_start", "color_end", "edge_color",
    "axis_left", "axis_right", "axis_color", "axis_drawn", "text_ink",
)  # fmt: skip


@dataclass(frozen=True)
class Case:
    group: str
    name: str
    values: tuple[Any, ...]
    ext: dict[str, str] | None = field(default_factory=dict)
    """The extension bar's attributes over the defaults; ``None``: no extension."""
    colors: dict[str, str] = field(default_factory=dict)
    """The extension bar's colors over the defaults (``borderColor`` and the like)."""
    show_value: bool = True
    hidden: bool = True
    """The values are hidden (``;;;``)."""


SPREAD = (0, 2.5, 5, 7.5, 10)
SIGNED = (-10, -5, 0, 5, 10)
RED_BORDER = {"borderColor": "FFFF0000"}

CASES: tuple[Case, ...] = (
    Case("fills", "solid", SPREAD, {"gradient": "0"}),
    Case("fills", "gradient", SPREAD, {"gradient": "1"}),
    Case("fills", "lengths 20 to 80", SPREAD, {"gradient": "0", "minLength": "20",
         "maxLength": "80"}),
    Case("fills", "solid, border", SPREAD, {"gradient": "0", "border": "1"}, RED_BORDER),
    Case("fills", "gradient, border", SPREAD, {"gradient": "1", "border": "1"}, RED_BORDER),
    Case("fills", "right to left", SPREAD, {"gradient": "0", "direction": "rightToLeft"}),
    Case("negatives", "axis automatic", SIGNED, {"gradient": "0"}),
    Case("negatives", "axis middle", (-2, 0, 5, 10), {"gradient": "0", "axisPosition": "middle"}),
    Case("negatives", "axis none", SIGNED, {"gradient": "0", "axisPosition": "none"}),
    Case("negatives", "negative fill the positive's", SIGNED,
         {"gradient": "0", "negativeBarColorSameAsPositive": "1"}),
    Case("negatives", "negative border", SIGNED,
         {"gradient": "0", "border": "1", "negativeBarBorderColorSameAsPositive": "0"},
         {**RED_BORDER, "negativeBorderColor": "FF00B050"}),
    Case("negatives", "all negative", (-10, -6, -2), {"gradient": "0"}),
    Case("negatives", "axis off center", (-2, 0, 4, 8), {"gradient": "0"}),
    Case("shown", "showValue 0", (1, 5, 10), None, show_value=False, hidden=False),
    Case("shown", "value shown", (1, 5, 10), None, hidden=False),
)  # fmt: skip
GROUPS = ("fills", "negatives", "shown")


def _placed() -> list[tuple[str, int]]:
    """Each case's column and first row: the cases in order, a third of them a column."""
    share = -(-len(CASES) // len(BLOCK_COLUMNS))
    found, rows = [], dict.fromkeys(BLOCK_COLUMNS, TOP)
    for k, case in enumerate(CASES):
        column = BLOCK_COLUMNS[k // share]
        found.append((column, rows[column]))
        rows[column] += len(case.values) + 1
    return found


PLACED = _placed()
LAST_ROW = max(row + len(case.values) - 1 for case, (_, row) in zip(CASES, PLACED, strict=True))
MARKERS = ("B2", f"K{LAST_ROW + 2}")


def cases() -> list[tuple[Case, str, Any]]:
    """Every value cell: its case, its cell and its value."""
    return [
        (case, f"{column}{first + k}", value)
        for case, (column, first) in zip(CASES, PLACED, strict=True)
        for k, value in enumerate(case.values)
    ]


def _area(k: int) -> str:
    case, (column, first) = CASES[k], PLACED[k]
    return f"{column}{first}:{column}{first + len(case.values) - 1}"


def _id(k: int) -> str:
    """A case's extension rule id, which its base rule's ``x14:id`` names, as Excel writes it."""
    return f"{{6A1B0000-0000-4000-8000-{k:012d}}}"


def fill(ws: Any) -> list[str]:
    """Write every case into ``ws``; its value cells."""
    for narrow in ("B", "D", "E", "G", "H", "J"):
        ws.column_dimensions[narrow].width = 3
    for column in BLOCK_COLUMNS:
        ws.column_dimensions[column].width = 36
    for row in range(TOP, LAST_ROW + 1):
        ws.row_dimensions[row].height = 20
    for k, (case, (column, first)) in enumerate(zip(CASES, PLACED, strict=True)):
        for j, value in enumerate(case.values):
            cell = ws[f"{column}{first + j}"]
            if value is not None:
                cell.value = value
            if case.hidden:
                cell.number_format = ";;;"
        bar = DataBar(
            cfvo=[FormatObject(type="min"), FormatObject(type="max")],
            color=BLUE,
            showValue=None if case.show_value else False,
        )
        ws.conditional_formatting.add(_area(k), Rule(type="dataBar", dataBar=bar))
    return [cell for _, cell, _ in cases()]


def _ext_bar(k: int) -> str:
    case = CASES[k]
    attributes = {"minLength": "0", "maxLength": "100", **(case.ext or {})}
    colors = {"negativeFillColor": "FFFF0000", "axisColor": "FF000000", **case.colors}
    order = ("borderColor", "negativeFillColor", "negativeBorderColor", "axisColor")
    ext_id = _id(k)
    return (
        f'<x14:conditionalFormatting xmlns:xm="{_XM}"><x14:cfRule type="dataBar" id="{ext_id}">'
        "<x14:dataBar " + " ".join(f'{a}="{v}"' for a, v in attributes.items()) + ">"
        '<x14:cfvo type="autoMin" /><x14:cfvo type="autoMax" />'
        + "".join(f'<x14:{name} rgb="{colors[name]}" />' for name in order if name in colors)
        + f"</x14:dataBar></x14:cfRule><xm:sqref>{_area(k)}</xm:sqref>"
        "</x14:conditionalFormatting>"
    )


def extended(text: str) -> str:
    """The sheet's XML with each extended case's ``x14:id`` and the sheet's extension."""
    if "<extLst>" in text:
        raise ValueError("the sheet already holds an extLst")
    rules = []
    for k, case in enumerate(CASES):
        if case.ext is None:
            continue
        base_id = _id(k)
        block = re.compile(rf'(<conditionalFormatting sqref="{_area(k)}">.*?</dataBar>)', re.S)
        tag = (
            f'<extLst><ext uri="{BAR_URI}" xmlns:x14="{_X14}">'
            f"<x14:id>{base_id}</x14:id></ext></extLst>"
        )
        text, count = block.subn(lambda m, tag=tag: m.group(1) + tag, text)
        if count != 1:
            raise ValueError(f"no data bar rule over {_area(k)}")
        rules.append(_ext_bar(k))
    ext = (
        f'<ext uri="{URI}" xmlns:x14="{_X14}"><x14:conditionalFormattings>'
        f"{''.join(rules)}</x14:conditionalFormattings></ext>"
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
    wb.active.title = "Bars"
    placed = fill(wb.active)
    wb.save(path)
    postprocess(path)
    return placed


def run() -> None:
    """Capture the window at zoom 100, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill,
        cells=[cell for _, cell, _ in cases()],
        out=BUILD_DIR,
        markers=MARKERS,
        zooms=ZOOMS,
        name="cf_bars_ext",
        postprocess=postprocess,
    )
    write()


def _runs(xs: list[int]) -> list[tuple[int, int]]:
    found: list[list[int]] = []
    for x in xs:
        if found and x == found[-1][1] + 1:
            found[-1][1] = x
        else:
            found.append([x, x])
    return [(a, b) for a, b in found]


def measure(cap: Any) -> list[dict[str, str]]:
    """Every value cell's record at one zoom."""
    from capture.cf_rules import _value_text
    from capture.screen.ink import content_box, pt

    drawn: Callable[[tuple[int, int, int]], bool] = lambda rgb: cf_bars._drawn(cap, rgb)  # noqa: E731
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
        tall = bottom - top
        unit = max(1, round(cap.scale * 0.75))  # a unit of bar geometry in pixels, both platforms
        full = []
        for x in range(left, right):  # an axis runs the cell's height; a bar 3 units less
            ys = [y for y in range(top, bottom) if drawn(cap.image.pixel(x, y))]
            if ys and ys[-1] - ys[0] + 1 >= tall - 2 * unit:
                full.append(x)
        if full:
            a, b = full[0], full[-1]
            colors = Counter(
                cap.image.pixel(x, y)
                for x in range(a, b + 1)
                for y in range(top, bottom)
                if drawn(cap.image.pixel(x, y))
            )
            share = sum(drawn(cap.image.pixel(a, y)) for y in range(top, bottom)) / tall
            record.update(
                axis_left=pt(cap, a - left),
                axis_right=pt(cap, b + 1 - left),
                axis_color=cf_bars._hex(colors.most_common(1)[0][0]),
                axis_drawn=f"{share:.2f}",
            )
        cy = (top + bottom) // 2
        xs = [x for x in range(left, right) if drawn(cap.image.pixel(x, cy))]
        bar = [x for x in xs if x not in full]
        if bar:
            cx = (bar[0] + bar[-1]) // 2
            ys = [y for y in range(top, bottom) if drawn(cap.image.pixel(cx, y))]
            record.update(
                bar_left=pt(cap, bar[0] - left),
                bar_right=pt(cap, bar[-1] + 1 - left),
                bar_top=pt(cap, ys[0] - top) if ys else "",
                bar_bottom=pt(cap, ys[-1] + 1 - top) if ys else "",
                runs=" ".join(f"{pt(cap, a - left)}-{pt(cap, b + 1 - left)}" for a, b in _runs(xs)),
                color_start=cf_bars._hex(cap.image.pixel(min(bar[0] + unit + 1, bar[-1]), cy)),
                color_end=cf_bars._hex(cap.image.pixel(max(bar[0], bar[-1] - unit - 1), cy)),
                edge_color=cf_bars._hex(cap.image.pixel(bar[0], cy)),
            )
        record["text_ink"] = str(
            sum(
                max(cap.image.pixel(x, y)) < 110
                for x in range(left, right)
                if x not in full
                for y in range(top, bottom)
            )
        )
        records.append(record)
    return records


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``cf_bars_ext.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8", newline="\n") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: cf_bars_ext\n" + "\t".join(COLUMNS) + "\n")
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
