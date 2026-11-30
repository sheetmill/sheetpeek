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
