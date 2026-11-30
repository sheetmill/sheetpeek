"""Pictures (``Sheet.pictures``, ``Book.image``, ARCHITECTURE.md §4.22)."""

import pytest

import sheetpeek

openpyxl = pytest.importorskip("openpyxl")

from capture.drawing import EMU, Pic, add_pictures, png, svg  # noqa: E402

QUAD = png(80, 40)
BLUE = png(8, 8, ((0, 0, 255),))


@pytest.fixture
def book(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    path = tmp_path / "pictures.xlsx"
    wb.save(path)
    add_pictures(
        path,
        [
            Pic("twoCell", (2, 0, 3, 0), (4, 10 * EMU, 6, 0), image=QUAD, description="alt",
                crop=(25000, 0, 0, 50000), edit_as="oneCell"),
            Pic("oneCell", (1, 0, 1, 0), ext=(60 * EMU, 30 * EMU), image=BLUE, svg=svg(8, 8),
                rotation=90, flip_h=True, hidden=True),
            Pic("absolute", pos=(100 * EMU, 200 * EMU), ext=(40 * EMU, 20 * EMU),
                link="file:///nowhere.png"),
        ],
    )  # fmt: skip
    return path


def test_pictures_read_in_z_order_with_xlio_s_names(book):
    pictures = sheetpeek.read(book).pictures
    assert [p.anchor.kind for p in pictures] == ["twoCell", "oneCell", "absolute"]
    first, second, third = pictures
    assert first.anchor.from_.column == 2
    assert first.anchor.to.row_offset == 0
    assert first.anchor.to.column_offset == 10 * EMU
    assert first.anchor.edit_as == "oneCell"
    assert (first.description, first.crop) == ("alt", (0.25, 0.0, 0.0, 0.5))
    assert (second.rotation, second.flip_h, second.hidden) == (90.0, True, True)
    assert second.anchor.ext == (60 * EMU, 30 * EMU)
    assert third.anchor.pos == (100 * EMU, 200 * EMU)
    assert (third.link_target, third.link_external) == ("file:///nowhere.png", True)


def test_read_reads_the_images_before_it_closes_the_file(book):
    first, second, third = sheetpeek.read(book).pictures
    assert first.image.data == QUAD
    assert first.image.media_type == "image/png"
    assert second.image.svg == svg(8, 8)
    assert third.image is None  # linked only: never fetched


def test_a_book_reads_images_on_demand_while_it_is_open(book):
    with sheetpeek.open(book) as opened:
        pictures = opened.sheet().pictures
        assert [p.image for p in pictures] == [None, None, None]
        assert opened.image(pictures[0]).data == QUAD
        assert opened.image(pictures[2]) is None
    with pytest.raises(ValueError, match="closed"):
        opened.image(pictures[1])


def test_a_sheet_without_a_drawing_has_no_pictures(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.save(tmp_path / "plain.xlsx")
    assert sheetpeek.read(tmp_path / "plain.xlsx").pictures == ()


def test_a_picture_anchored_outside_the_range_is_reported(book):
    sheet = sheetpeek.read(book, ref="A1:B2")
    rendered = sheet.layout("excel")
    assert rendered.pictures == ()
    # the two-cell picture's anchor and the absolute one lie past B2; the one-cell is hidden
    found = [n for n in rendered.notices if n.code == "picture.outside"]
    assert sum(n.count for n in found) == 2  # one notice a picture, named
