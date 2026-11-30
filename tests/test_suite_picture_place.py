"""The capture suite ``picture_place`` (where Excel draws a picture for each anchor,
ARCHITECTURE.md §4.22), without Excel: the workbook reads back as built."""

import pytest
from capture import picture_place as suite

import sheetpeek

pytest.importorskip("openpyxl")


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("picture_place") / "picture_place.xlsx"
    suite.build(path)
    return path


def test_each_case_is_one_picture_in_its_own_color(built):
    sheet = sheetpeek.read(built, platform="mac")
    assert [p.name for p in sheet.pictures] == [
        f"{c.name} {k}" for k, c in enumerate(suite.CASES, 1)
    ]
    shades = list(suite.colors().values())
    assert len(set(shades)) == len(shades)
    assert all(p.image is not None and p.image.data.startswith(b"\x89PNG") for p in sheet.pictures)


def test_no_region_corner_or_marker_is_hidden(built):
    from openpyxl.utils.cell import coordinate_from_string

    for cell in [*suite.measured(), *suite.MARKERS]:
        letters, row = coordinate_from_string(cell)
        assert row not in suite.HIDDEN_ROWS, cell
        assert letters != suite.HIDDEN_COLUMN, cell


def test_no_case_draws_the_markers_magenta():
    assert all(sum(abs(a - b) for a, b in zip(c, (255, 0, 255), strict=True)) > 120
               for c in suite.PALETTE)  # fmt: skip


CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "picture_place.tsv",
}


def _captured(platform):
    lines = [
        line
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if not line.startswith("#")
    ]
    names = lines[0].split("\t")
    records = (dict(zip(names, line.split("\t"), strict=True)) for line in lines[1:])
    return {(r["group"], r["case"]): r for r in records}


def _size(record):
    return (
        float(record["right"]) - float(record["left"]),
        float(record["bottom"]) - float(record["top"]),
    )


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_excel_draws_no_picture_of_no_size_or_wholly_hidden(platform):
    captured = _captured(platform)
    for key in [
        ("anchors", "from equal to to"),
        ("hidden_rows", "two-cell wholly in"),
        ("hidden_columns", "two-cell wholly in"),
    ]:
        assert captured[key]["left"] == "", key


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_hidden_row_shrinks_a_two_cell_box_and_leaves_a_one_cell_box_whole(platform):
    captured = _captured(platform)
    assert _size(captured[("hidden_rows", "two-cell spanning")])[1] == 30  # 45 less 15 hidden
    assert _size(captured[("hidden_rows", "one-cell spanning")])[1] == 45  # its own size
    pixel = {"mac": 0.5, "windows": 0.75}[platform]  # a size snaps to whole device pixels
    assert abs(_size(captured[("hidden_rows", "one-cell wholly in")])[1] - 5) < pixel
    width = _size(captured[("hidden_columns", "two-cell spanning")])[0]
    assert width == _size(captured[("anchors", "two-cell on corners")])[0] / 2  # one of two hidden
