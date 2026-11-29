"""Conditional formats: the rules a sheet holds, and what they draw (``ARCHITECTURE.md`` §4.21)."""

import pytest

import sheetpeek
from sheetpeek._read_conditional import NOT_COMPUTED, areas

openpyxl = pytest.importorskip("openpyxl")
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule  # noqa: E402
from openpyxl.styles import Font, PatternFill  # noqa: E402

from tests.workbooks import save  # noqa: E402

RED = PatternFill(bgColor="FFFF0000")


def _book(tmp_path, build):
    wb = openpyxl.Workbook()
    build(wb.active)
    return save(wb, tmp_path / "cf.xlsx")


def test_the_rules_are_read_by_priority_with_their_formats(tmp_path):
    def build(ws):
        for row in range(1, 6):
            ws.cell(row, 1, row)
        ws["C9"] = 0  # the used range reaches the expression rule's
        ws.conditional_formatting.add(
            "A1:A5", CellIsRule(operator="greaterThan", formula=["3"], fill=RED, font=Font(b=True))
        )
        ws.conditional_formatting.add("C1:C9", FormulaRule(formula=["$A1=2"], stopIfTrue=True))
        ws.conditional_formatting.add(
            "A1:A5",
            ColorScaleRule(
                start_type="min", start_color="FF0000", end_type="max", end_color="00FF00"
            ),
        )

    sheet = sheetpeek.read(_book(tmp_path, build), platform="mac")
    rules = sheet.conditional_formats
    assert [r.priority for r in rules] == sorted(r.priority for r in rules)
    by_type = {r.type: r for r in rules}
    cell_is = by_type["cellIs"]
    assert (cell_is.operator, cell_is.formulas) == ("greaterThan", ("3",))
    assert cell_is.format.bold is True
    assert cell_is.format.fill.color == "FF0000"
    assert cell_is.status == "shown"
    expression = by_type["expression"]
    assert expression.ranges == (sheetpeek.CellRange(1, 3, 9, 3),)
    assert expression.stop_if_true
    assert expression.formulas == ("$A1=2",)
    assert by_type["colorScale"].status == NOT_COMPUTED
    assert expression.applies_to(9, 3)
    assert not expression.applies_to(1, 1)


def test_a_rule_format_reads_its_font_size_and_position(tmp_path):
    def build(ws):
        ws["A1"] = 1
        font = Font(sz=20, vertAlign="superscript")
        ws.conditional_formatting.add("A1", FormulaRule(formula=["TRUE"], font=font))

    sheet = sheetpeek.read(_book(tmp_path, build), platform="mac")
    found = sheet.conditional_formats[0].format
    assert (found.size, found.vert_align, found.bold) == (20.0, "superscript", None)


def test_rules_outside_the_range_read_are_left_out(tmp_path):
    def build(ws):
        ws["A1"] = 1
        ws["Z99"] = 1
        ws.conditional_formatting.add("Z90:Z99", CellIsRule(operator="equal", formula=["1"]))

    path = _book(tmp_path, build)
    assert sheetpeek.read(path, ref="A1:B2").conditional_formats == ()
    assert len(sheetpeek.read(path).conditional_formats) == 1


@pytest.mark.parametrize(
    ("sqref", "found"),
    [
        ("A1", ((1, 1, 1, 1),)),
        ("$B$2:C5 E1", ((2, 2, 5, 3), (1, 5, 1, 5))),
        ("C:D", ((1, 3, 1_048_576, 4),)),
        ("2:3", ((2, 1, 3, 16_384),)),
        ("C5:A1", ((1, 1, 5, 3),)),
        ("A0", None),
        ("XFE1", None),
        ("", None),
    ],
)
def test_a_range_list_reads_as_its_areas(sqref, found):
    got = areas(sqref)
    expected = None if found is None else tuple(sheetpeek.CellRange(*f) for f in found)
    assert got == expected
