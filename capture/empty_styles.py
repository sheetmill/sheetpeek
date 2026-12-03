"""Capture whether Excel draws anything for an empty cell that carries only a style (route C).

    EXCEL_EDITION="Microsoft 365" uv run --group capture python -m capture.screen run empty_styles
    uv run --group capture python -m capture.screen read empty_styles   # the saved captures again
    uv run --group capture python -m capture.empty_styles build PATH     # the workbook only

Each case is one empty cell (no value, no formula) styled with one property: wrap; a horizontal
or vertical alignment, an indent, shrink to fit, a rotation or stacked text; a number format
(fixed decimals, a literal text in every section, a fill character); a font color, bold,
italic, each underline, strikethrough, a size or a face; and all of the text styles at once.
The controls draw: a solid and a pattern fill, a bottom and a four-sided border, a diagonal, a
conditional format that is true on a blank (``containsBlanks``, an ``expression`` of ``TRUE``,
``cellIs`` equal to 0) with a fill, and a ``containsBlanks`` rule whose format sets only the
font. The cases lie in columns C, E, G and I (12 characters wide) by rows 4 to 20 (24 pt high,
custom), apart; C4 is unstyled, the control every case in those rows is compared with. Row 22
is left at its default height: C22 holds an empty cell in a 36 pt font (does the row grow?), E22
is unstyled (its control) and I22 holds the font-only rule; row 24 is unstyled throughout, the
height of a plain row. One window at the file's zoom, 100, markers B2 and K26.

Measured on each case: the cell's width and height from Excel; the image pixels, in the cell's
box widened by 2 pixels on each side, that differ from its control's by more than 12 in a
channel (0 when the cell draws nothing), with the darkest such pixel; and the text Excel shows.

``read`` writes ``tests/captures/empty_styles.tsv``: one row per case.
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle

from capture import cli

SHEET_COLUMNS = ("C", "E", "G", "I")
CASE_ROWS = tuple(range(4, 21, 2))
CASES = (
    "none", "wrap", "h_center", "h_right",
    "h_fill", "h_center_across", "h_justify", "h_distributed",
    "v_top", "v_center", "indent", "shrink",
    "rotate_45", "rotate_90", "stacked", "format_fixed",
    "format_literal", "format_fill_char", "font_color", "font_bold",
    "font_italic", "underline_single", "underline_double", "underline_accounting",
    "strike", "font_size_20", "font_face", "text_styles_all",
    "fill_solid", "fill_pattern", "border_bottom", "border_box",
    "diagonal", "cf_blanks_fill", "cf_expression_fill", "cf_equal_zero_fill",
)  # fmt: skip
CELLS = {case: f"{SHEET_COLUMNS[k % 4]}{CASE_ROWS[k // 4]}" for k, case in enumerate(CASES)} | {
    "font_size_36": "C22",
    "none_row_22": "E22",
    "cf_blanks_font": "I22",
    "plain_row": "C24",
}
"""Each case's cell."""
CONTROLS = {"font_size_36": "E22", "none_row_22": "E22", "cf_blanks_font": "E22", "plain_row": ""}
"""The control of a case outside the rows of fixed height; every other case's is C4."""
MARKERS = ("B2", "K26")
ZOOMS = (100,)
MARGIN = 2
"""Image pixels taken past each side of a cell."""
TOLERANCE = 12
"""A pixel differs from the control's when a channel differs by more than this."""
YELLOW = "FFFFFF00"
RED = "FFFF0000"
ROOT = Path(__file__).resolve().parents[1]
BUILD_DIR = ROOT / "capture" / "build" / "empty_styles"
OUTPUT = ROOT / "tests" / "captures" / "empty_styles.tsv"
COLUMNS = ("zoom", "case", "cell", "control", "width_pt", "height_pt", "differs_px", "ink", "text")

_ALIGNMENTS = {
    "wrap": Alignment(wrap_text=True),
    "h_center": Alignment(horizontal="center"),
    "h_right": Alignment(horizontal="right"),
    "h_fill": Alignment(horizontal="fill"),
    "h_center_across": Alignment(horizontal="centerContinuous"),
    "h_justify": Alignment(horizontal="justify"),
    "h_distributed": Alignment(horizontal="distributed"),
    "v_top": Alignment(vertical="top"),
    "v_center": Alignment(vertical="center"),
    "indent": Alignment(horizontal="left", indent=3),
    "shrink": Alignment(shrink_to_fit=True),
    "rotate_45": Alignment(text_rotation=45),
    "rotate_90": Alignment(text_rotation=90),
    "stacked": Alignment(text_rotation=255),
}
_FORMATS = {
    "format_fixed": "0.00",
    "format_literal": '"x";"x";"x";"x"',
    "format_fill_char": "@*-",
}
_FONTS = {
    "font_color": Font(color=RED),
    "font_bold": Font(bold=True),
    "font_italic": Font(italic=True),
    "underline_single": Font(underline="single"),
    "underline_double": Font(underline="double"),
    "underline_accounting": Font(underline="singleAccounting"),
    "strike": Font(strike=True),
    "font_size_20": Font(size=20),
    "font_face": Font(name="Courier New"),
    "font_size_36": Font(size=36),
}


def _rule(ws: Any, cell: str, kind: str, dxf: DifferentialStyle) -> None:
    if kind == "blanks":
        rule = Rule(type="containsBlanks", dxf=dxf, formula=[f"LEN(TRIM({cell}))=0"])
    elif kind == "expression":
        rule = Rule(type="expression", dxf=dxf, formula=["TRUE"])
    else:
        rule = Rule(type="cellIs", operator="equal", dxf=dxf, formula=["0"])
    ws.conditional_formatting.add(cell, rule)


def fill(ws: Any) -> list[tuple[str, str]]:
    """Lay the cases out on a worksheet; each case's cell address with the case."""
    for column in SHEET_COLUMNS:
        ws.column_dimensions[column].width = 12
    for column in ("D", "F", "H"):
        ws.column_dimensions[column].width = 3
    for row in CASE_ROWS:
        ws.row_dimensions[row].height = 24
        if row != CASE_ROWS[-1]:
            ws.row_dimensions[row + 1].height = 10
    yellow = PatternFill("solid", fgColor=YELLOW)
    black = Side(style="thin", color="FF000000")
    dxf_fill = DifferentialStyle(fill=PatternFill(bgColor=YELLOW))
    for case, cell in CELLS.items():
        c = ws[cell]
        if case in _ALIGNMENTS:
            c.alignment = _ALIGNMENTS[case]
        elif case in _FORMATS:
            c.number_format = _FORMATS[case]
        elif case in _FONTS:
            c.font = _FONTS[case]
        elif case == "text_styles_all":
            c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
            c.number_format = "0.00"
            c.font = Font(color=RED, bold=True, italic=True, underline="double", strike=True)
        elif case == "fill_solid":
            c.fill = yellow
        elif case == "fill_pattern":
            c.fill = PatternFill("gray125", fgColor="FF000000")
        elif case == "border_bottom":
            c.border = Border(bottom=black)
        elif case == "border_box":
            c.border = Border(left=black, right=black, top=black, bottom=black)
        elif case == "diagonal":
            c.border = Border(diagonal=black, diagonalUp=True)
        elif case == "cf_blanks_fill":
            _rule(ws, cell, "blanks", dxf_fill)
        elif case == "cf_expression_fill":
            _rule(ws, cell, "expression", dxf_fill)
        elif case == "cf_equal_zero_fill":
            _rule(ws, cell, "equal", dxf_fill)
        elif case == "cf_blanks_font":
            font = Font(color=RED, bold=True, underline="single", strike=True)
            _rule(ws, cell, "blanks", DifferentialStyle(font=font))
    return [(cell, case) for case, cell in CELLS.items()]


def build(path: Path) -> list[tuple[str, str]]:
    """Write the cases to one workbook at ``path``; each case's cell address with the case."""
    wb = openpyxl.Workbook()
    wb.active.title = "Sheet"
    placed = fill(wb.active)
    wb.save(path)
    return placed


def measured() -> tuple[str, ...]:
    """Every cell whose geometry the measure needs: the cases' (their controls among them)."""
    return tuple(CELLS.values())


def run() -> None:
    """Capture the window, then write the TSV (needs Excel)."""
    from capture.screen.run import capture

    capture(
        fill, cells=list(measured()), out=BUILD_DIR, markers=MARKERS, zooms=ZOOMS,
        name="empty_styles",
    )  # fmt: skip
    write()


def _box(cap: Any, cell: str) -> tuple[int, int, int, int]:
    return (
        round(cap.edge(cell, "left")) - MARGIN,
        round(cap.edge(cell, "top")) - MARGIN,
        round(cap.edge(cell, "right")) + MARGIN,
        round(cap.edge(cell, "bottom")) + MARGIN,
    )


def _differs(cap: Any, cell: str, control: str) -> tuple[str, str]:
    """Pixels of ``cell``'s box that differ from ``control``'s, and the darkest of them; two
    empty fields when the boxes differ in size."""
    x0, y0, x1, y1 = _box(cap, cell)
    c0, d0, c1, d1 = _box(cap, control)
    if (x1 - x0, y1 - y0) != (c1 - c0, d1 - d0):
        return "", ""
    found = []
    for dy in range(y1 - y0):
        for dx in range(x1 - x0):
            a = cap.image.pixel(x0 + dx, y0 + dy)
            b = cap.image.pixel(c0 + dx, d0 + dy)
            if any(abs(p - q) > TOLERANCE for p, q in zip(a, b, strict=True)):
                found.append(a)
    darkest = min(found, key=sum) if found else None
    return str(len(found)), "" if darkest is None else "".join(f"{v:02X}" for v in darkest)


def measure(cap: Any) -> list[dict[str, str]]:
    """Every case's record at one zoom."""
    records = []
    for case, cell in CELLS.items():
        control = CONTROLS.get(case, CELLS["none"])
        g = cap.geometry[cell]
        differs, ink = _differs(cap, cell, control) if control else ("", "")
        records.append(
            {
                "zoom": str(cap.zoom),
                "case": case,
                "cell": cell,
                "control": control,
                "width_pt": f"{g['width']:g}",
                "height_pt": f"{g['height']:g}",
                "differs_px": differs,
                "ink": ink,
                "text": cap.value(cell, "geometry.text") or "",
            }
        )
    return records


def write() -> None:
    """Measure the saved captures again (no Excel) and write ``empty_styles.tsv``."""
    from capture.screen.run import header, load

    first = header(BUILD_DIR)
    records = [record for cap in load(BUILD_DIR) for record in measure(cap)]
    with open(OUTPUT, "w", encoding="utf-8") as out:
        for key, value in first.items():
            if key not in ("markers", "suite", "workbooks_open_after"):
                out.write(f"# {key}: {value}\n")
        out.write("# suite: empty_styles\n" + "\t".join(COLUMNS) + "\n")
        for record in records:
            out.write("\t".join(record.get(c, "") for c in COLUMNS) + "\n")
    print(f"{len(records)} rows written to {OUTPUT}")


def main(argv: list[str]) -> int:
    args = cli.parse(argv, __doc__, {"build": cli.FOLDER, "run": (), "read": ()})
    if args.action == "build":
        placed = build(args.folder / "empty_styles.xlsx")
        print(f"{len(placed)} cells in {args.folder}")
        return 0
    if args.action == "run":
        run()
    else:
        write()
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
