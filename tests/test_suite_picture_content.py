"""The capture suite ``picture_content`` (what Excel draws inside a picture's box,
ARCHITECTURE.md §4.22), without Excel: the workbook reads back as built."""

import pytest

pytest.importorskip("openpyxl")

from capture import picture_content as suite

import sheetpeek


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("picture_content") / "picture_content.xlsx"
    suite.build(path)
    return path


@pytest.fixture(scope="module", params=["mac", "windows"])
def sheet(built, request):
    return sheetpeek.read(built, ref="A1:AA52", platform=request.param)


def test_every_picture_reads_back_in_z_order(sheet):
    names = [p.name.rsplit(" ", 1)[0] for p in sheet.pictures]
    expected = []
    for case in suite.CASES:
        for pic in case.pics:
            # A choice Excel knows is read; one requiring an unknown namespace gives its fallback.
            choice = pic.fallback is not None and pic.requires == "a14"
            expected.append(f"{case.name} choice" if choice else case.name)
    assert names == expected


def test_the_transforms_read_back_as_written(sheet):
    found = {p.name.rsplit(" ", 1)[0]: p for p in sheet.pictures}
    assert found["left 25"].crop == (0.25, 0.0, 0.0, 0.0)
    assert found["left -25"].crop == (-0.25, 0.0, 0.0, 0.0)
    assert (found["flipH rotated 90"].rotation, found["flipH rotated 90"].flip_h) == (90.0, True)
    assert found["svg over its fallback"].image.svg is not None
    assert found["bmp"].image.data.startswith(b"BM")
    assert found["hidden"].hidden


def test_each_case_lies_inside_its_own_region(sheet):
    rendered = sheet.layout("excel")
    xs = {c.index: c.x_pt for c in rendered.columns}
    ys = {r.index: r.y_pt for r in rendered.rows}
    by_name = {}
    for draw in rendered.pictures:
        name = draw.picture.name.rsplit(" ", 1)[0].removesuffix(" choice")
        by_name.setdefault(name, []).append(draw)
    for case in suite.CASES:
        column, row = suite.region(case)
        left, right, top, bottom = xs[column], xs[column + 4], ys[row], ys[row + 7]
        for draw in by_name.get(case.name, []):
            # room for a rotation of 30 or 45 degrees and a 6 pt line about the box's center
            cx, cy = draw.left + draw.width / 2, draw.top + draw.height / 2
            turned = draw.picture.rotation % 180 != 0
            half = (draw.width**2 + draw.height**2) ** 0.5 / 2
            reach_x = (half if turned else draw.width / 2) + 3
            reach_y = (half if turned else draw.height / 2) + 3
            assert left < cx - reach_x < cx + reach_x < right, case.name
            assert top < cy - reach_y < cy + reach_y < bottom, case.name


def test_the_z_order_cases_overlap_on_both_platforms(sheet):
    rendered = sheet.layout("excel")
    for case in (c for c in suite.CASES if c.group == "zorder"):
        boxes = [d for d in rendered.pictures if d.picture.name.startswith(case.name)]
        assert len(boxes) == 3
        for a in boxes:
            for b in boxes:
                overlap_x = min(a.left + a.width, b.left + b.width) - max(a.left, b.left)
                overlap_y = min(a.top + a.height, b.top + b.height) - max(a.top, b.top)
                assert min(overlap_x, overlap_y) > 10, case.name


def test_no_case_draws_the_markers_magenta():
    colors = {c for case in suite.CASES for c in case.colors} | {suite.LINE}
    for color in colors:
        assert sum((a - b) ** 2 for a, b in zip(color, (255, 0, 255), strict=True)) > 100**2
