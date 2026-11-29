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


CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "cf_icon_size.tsv",
}


def _captured(platform):
    lines = [
        line
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if not line.startswith("#")
    ]
    names = lines[0].split("\t")
    return {
        r["cell"]: r
        for r in (dict(zip(names, line.split("\t"), strict=True)) for line in lines[1:])
    }


def _box(record):
    left, right = float(record["icon_left"]), float(record["icon_right"])
    top, bottom = float(record["icon_top"]), float(record["icon_bottom"])
    return left, top, right - left, bottom - top


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_the_icon_is_square_and_grows_with_the_font_size(platform):
    captured = _captured(platform)
    sides = []
    for case, _, cell in suite.cases():
        if case.group == "sizes":
            _, _, width, height = _box(captured[cell])
            assert width == height, cell
            sides.append(width)
    assert sides == sorted(sides)
    assert sides[0] < 8
    assert sides[-1] > 40


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_the_row_height_and_the_face_leave_the_icon_s_size_alone(platform):
    captured = _captured(platform)
    by_case = {}
    for case, slot, cell in suite.cases():
        by_case.setdefault((case.group, case.name), []).append((slot, captured[cell]))
    at_11 = [_box(r)[2] for (group, name), cells in by_case.items() for _, r in cells
             if group == "rows" and name.startswith("11 pt") and "12 pt" not in name]  # fmt: skip
    faces = [_box(r)[2] for _, r in by_case[("faces", "20 pt")]]
    assert len(set(at_11)) == 1
    assert len(set(faces)) == 1


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_row_too_short_clips_the_icon_on_windows_and_not_on_the_mac(platform):
    captured = _captured(platform)
    for case, _, cell in suite.cases():
        if case.spacer:
            overflow = float(captured[cell]["overflow_above"])
            assert (overflow > 0) == (platform == "mac"), cell


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_the_icon_follows_the_vertical_alignment_and_stays_left(platform):
    captured = _captured(platform)
    tops = {}
    lefts = set()
    for case, slot, cell in suite.cases():
        if case.group == "aligned":
            left, top, _, _ = _box(captured[cell])
            lefts.add(left)
            if case.name == "vertical":
                tops[slot.vertical] = top
    assert tops["top"] < tops["center"] < tops["bottom"]
    assert len(lefts) == 1
