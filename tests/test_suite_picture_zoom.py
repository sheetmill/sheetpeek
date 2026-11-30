"""The capture suite ``picture_zoom`` (whether Excel scales a picture with the zoom,
ARCHITECTURE.md §4.22), without Excel: the workbook reads back as built."""

import pytest

pytest.importorskip("openpyxl")

from capture import picture_zoom as suite

import sheetpeek


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("picture_zoom") / "picture_zoom.xlsx"
    suite.build(path)
    return path


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_each_case_lies_inside_its_own_region_on_both_platforms(built, platform):
    rendered = sheetpeek.read(built, ref="A1:J12", platform=platform).layout("excel")
    xs = {c.index: c.x_pt for c in rendered.columns}
    ys = {r.index: r.y_pt for r in rendered.rows}
    draws = {d.picture.name.rsplit(" ", 1)[0]: d for d in rendered.pictures}
    assert list(draws) == [case.name for case in suite.CASES]
    for case in suite.CASES:
        (first, last), draw = case.region, draws[case.name]
        left = xs[ord(first[0]) - 64]
        right = xs[ord(last[0]) - 64 + 1]
        top, bottom = ys[int(first[1:])], ys[int(last[1:]) + 1]
        assert left < draw.left < draw.left + draw.width < right, case.name
        assert top < draw.top < draw.top + draw.height < bottom, case.name


def test_no_two_cases_share_a_color():
    shades = list(suite.colors().values())
    assert len(set(shades)) == len(shades)
