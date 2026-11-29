"""The capture suite ``cf_icon_size`` (an icon's size and place against the cell's font, row and
alignment, ARCHITECTURE.md §4.21), without Excel: the workbook reads back as built."""

import pytest
from capture import cf_icon_size as suite
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

import sheetpeek

pytest.importorskip("openpyxl")


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("cf_icon_size") / "cf_icon_size.xlsx"
    assert len(suite.build(path)) == len(suite.cases())
    return path


def _position(cell):
    letters, row = coordinate_from_string(cell)
    return row, column_index_from_string(letters)


def test_every_cell_takes_the_top_icon_in_its_font_and_alignment(built):
    sheet = sheetpeek.read(built, platform="mac")
    rendered = sheet.layout("excel")
    heights = {r.index: r.height for r in sheet.rows}
    for case, slot, cell in suite.cases():
        row, column = _position(cell)
        icon = rendered.cell(row, column).icon
        assert (icon.icon_set, icon.index) == ("3TrafficLights1", 2), cell
        style = sheet.cell(row, column).style
        assert (style.font.name, style.font.size) == (slot.font, slot.size), cell
        assert style.v_align == slot.vertical, cell
        assert style.h_align == (slot.horizontal or "general"), cell
        assert heights[row] == case.row_height, cell


def test_the_groups_and_the_window():
    assert {c.group for c in suite.CASES} == {"sizes", "rows", "aligned", "faces"}
    assert len(suite.cases()) == 14 + 5 + 3 + 4 + 3
    spacers = sum(20 for c in suite.CASES if c.spacer)
    assert sum(c.row_height for c in suite.CASES) + spacers < 900  # one window at zoom 100
    rows = [suite.row_of(c) for c in suite.CASES]
    assert len(set(rows)) == len(rows)
    for case in suite.CASES:  # a spacer row holds no case
        assert not case.spacer or suite.row_of(case) - 1 not in rows


def test_every_cell_the_measuring_places_has_its_geometry_read():
    spacers = {f"C{suite.row_of(c) - 1}" for c in suite.CASES if c.spacer}
    assert len(spacers) == 2
    assert spacers <= set(suite.measured())
    assert {cell for _, _, cell in suite.cases()} <= set(suite.measured())
