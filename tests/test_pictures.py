"""Pictures (``Sheet.pictures``, ``Book.image``, ARCHITECTURE.md §4.22)."""

import base64
import re

import pytest
import xlio

import sheetpeek
from sheetpeek.backends import get_backend
from tests.workbooks import rewrite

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


# --- drawn in HTML (backends/html/_pictures.py)


def _html(sheet, **options):
    return sheetpeek.render(sheet, sheetpeek.backends.HTMLBackend(**options), on_notice="ignore")


def _images(page):
    return re.findall(r'<img class="sp-picture" alt="([^"]*)" src="data:([^;]+);base64,([^"]+)" '
                      r'style="([^"]+)">', page)  # fmt: skip


def _codes(sheet, backend="html"):
    rendered = sheet.layout(get_backend(backend).mode)
    return {n.code: n for n in sheetpeek.notices(rendered, get_backend(backend))}


def _retype(path, content_type):
    """Declare the workbook's PNG parts of another content type."""
    edit = lambda t: t.replace('ContentType="image/png"', f'ContentType="{content_type}"')  # noqa: E731
    rewrite(path, "[Content_Types].xml", edit)


def _book(tmp_path, *pictures, cells="A1:F8", freeze=None):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.active[cells.split(":")[1]] = "y"
    wb.active.freeze_panes = freeze
    path = tmp_path / f"drawn{len(list(tmp_path.iterdir()))}.xlsx"
    wb.save(path)
    add_pictures(path, list(pictures))
    return path


def test_html_draws_a_picture_in_its_box_as_a_data_uri(tmp_path):
    path = _book(tmp_path, Pic("twoCell", (1, 0, 1, 0), (3, 0, 4, 0), image=QUAD,
                               description='a "quad" <b>'))  # fmt: skip
    page = _html(sheetpeek.read(path))
    [(alt, media_type, data, style)] = _images(page)
    assert alt == "a &quot;quad&quot; &lt;b&gt;"
    assert (media_type, base64.b64decode(data)) == ("image/png", QUAD)
    # B2 to D5 of default columns (48 pt, 64 px) and rows (15 pt, 20 px)
    assert style == "left:64px;top:20px;width:128px;height:60px"
    assert "picture" not in _codes(sheetpeek.read(path))  # shown


def test_html_draws_the_svg_version_where_there_is_one(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=BLUE, svg=svg(8, 8)))
    [(_, media_type, data, _)] = _images(_html(sheetpeek.read(path)))
    assert (media_type, base64.b64decode(data)) == ("image/svg+xml", svg(8, 8))


def test_html_takes_the_image_type_from_its_bytes(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD))
    _retype(path, "image/jpeg")
    [(_, media_type, _, _)] = _images(_html(sheetpeek.read(path)))
    assert media_type == "image/png"


def test_a_picture_html_cannot_draw_is_an_empty_box_and_reported(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=b"\x01\x00\x00\x00EMF"),
                 Pic("twoCell", end=(1, 0, 1, 0), link="file:///nowhere.png"))  # fmt: skip
    _retype(path, "image/x-emf")
    sheet = sheetpeek.read(path)
    page = _html(sheet)
    assert _images(page) == []
    assert page.count('class="sp-picture sp-placeholder"') == 2
    found = _codes(sheet)
    assert (found["picture.format"].outcome, found["picture.linked"].reason) == (
        "omitted",
        "unsafe",
    )
    assert "never fetches" in found["picture.linked"].message


def test_a_picture_from_a_closed_book_is_an_empty_box_and_reported(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD))
    with sheetpeek.open(path) as opened:
        sheet = opened.sheet()
        assert len(_images(_html(sheet))) == 1  # read while the book is open
    page = _html(sheet)
    assert (_images(page), page.count("sp-placeholder")) == ([], 2)  # the class and the box
    assert _codes(sheet)["picture.unread"].outcome == "omitted"


def test_crop_rotation_and_flips_are_drawn_in_a_frame(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD, crop=(25000, 0, 0, 0)),
                 Pic("twoCell", end=(1, 0, 1, 0), image=QUAD, rotation=90, flip_h=True),
                 Pic("twoCell", end=(1, 0, 1, 0), image=QUAD))  # fmt: skip
    sheet = sheetpeek.read(path)
    assert "picture.transform" not in _codes(sheet)  # shown
    page = _html(sheet)
    frames = re.findall(r'<div class="sp-frame" style="([^"]+)"><img class="sp-image" alt="" '
                        r'src="data:image/png;base64,[^"]+" style="([^"]+)">', page)  # fmt: skip
    # A1 is 64 by 20 px: the crop moves the image a third of the frame left and widens it;
    # the turned frame is the box with its sides swapped, flipped and then turned
    assert frames == [
        ("left:0px;top:0px;width:64px;height:20px",
         "left:-21.33px;top:0px;width:85.33px;height:20px"),
        ("left:22px;top:-22px;width:20px;height:64px;transform:rotate(90deg) scale(-1,1)",
         "left:0px;top:0px;width:20px;height:64px"),
    ]  # fmt: skip
    assert len(_images(page)) == 1  # the plain one


def test_an_outline_is_reported_until_drawn(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD, line=(EMU, "FF0000")),
                 Pic("twoCell", end=(1, 0, 1, 0), image=QUAD))  # fmt: skip
    found = _codes(sheetpeek.read(path))["picture.line"]
    assert (found.outcome, found.count) == ("approximated", 1)
    no_fill = path.parent / "no_fill.xlsx"
    no_fill.write_bytes(path.read_bytes())
    solid = r'<a:solidFill><a:srgbClr val="FF0000" ?/></a:solidFill>'  # either XML form
    rewrite(no_fill, "xl/drawings/drawing1.xml", lambda t: re.sub(solid, "<a:noFill/>", t))
    assert "picture.line" not in _codes(sheetpeek.read(no_fill))


def test_outputs_that_draw_no_pictures_report_them_once(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD, rotation=30,
                               line=(EMU, "FF0000")),
                 Pic("twoCell", end=(1, 0, 1, 0), link="file:///nowhere.png"),
                 Pic("twoCell", end=(1, 0, 1, 0), image=QUAD, hidden=True))  # fmt: skip
    sheet = sheetpeek.read(path)
    for backend in ("text", "rich", "markdown", "csv"):
        found = {c: n for c, n in _codes(sheet, backend).items() if c.startswith("picture")}
        assert list(found) == ["picture"], backend
        assert (found["picture"].outcome, found["picture"].count) == ("omitted", 2)


def test_a_picture_reaching_past_the_range_is_cut_at_its_edge(tmp_path):
    path = _book(tmp_path, Pic("twoCell", (1, 0, 1, 0), (5, 0, 3, 0), image=QUAD), cells="A1:C3")
    sheet = sheetpeek.read(path)
    rendered = sheet.layout("excel")
    [draw] = rendered.pictures
    # B2 to F4: D to F lie past the range at the default width
    assert (draw.left, draw.top, draw.width, draw.height) == (48.0, 15.0, 192.0, 30.0)
    assert [n.code for n in rendered.notices] == ["picture.cut"]
    page = _html(sheet)
    assert 'class="sp-pictures" style="left:0px;top:0px;width:192px;height:60px"' in page
    [(_, _, _, style)] = _images(page)
    assert style == "left:64px;top:20px;width:256px;height:40px"


def test_a_picture_starting_before_the_range_is_cut_at_its_edge(tmp_path):
    path = _book(tmp_path, Pic("twoCell", (0, 0, 0, 0), (3, 0, 3, 0), image=QUAD))
    rendered = sheetpeek.read(path, ref="B2:F8").layout("excel")
    [draw] = rendered.pictures
    assert (draw.left, draw.top, draw.width, draw.height) == (-48.0, -15.0, 144.0, 45.0)
    assert [n.code for n in rendered.notices] == ["picture.cut"]


def test_a_frozen_pane_draws_the_pictures_that_start_in_it(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD),
                 Pic("twoCell", (3, 0, 4, 0), (4, 0, 5, 0), image=BLUE), freeze="C3")  # fmt: skip
    page = _html(sheetpeek.read(path))
    # the scrolling page draws both; each of the three panes' copies draws the first only
    assert len(_images(page)) == 2 + 3


def test_the_uri_states_a_type_of_sheetpeek_s_never_the_file_s():
    # kind() already leaves a type a browser does not draw to a placeholder; this is the second
    # line: an image whose own media type is not one of ours gives no URI.
    from sheetpeek._picture_model import Image, Picture, PictureDraw
    from sheetpeek.backends.html._pictures import _source

    anchor = xlio.Anchor("twoCell", xlio.Marker(0, 0, 0, 0), xlio.Marker(1, 0, 1, 0))
    for media_type, expected in (('image/png" onerror="x', None), ("image/JPG", "image/jpeg")):
        image = Image(media_type, b"no magic")
        draw = PictureDraw(Picture(anchor, content_type="image/png", image=image), 0, 0, 1, 1)
        found = _source(draw)
        assert (found and found.split(";")[0].removeprefix("data:")) == expected


def test_a_workbook_that_hides_objects_shows_no_pictures(tmp_path):
    path = _book(tmp_path, Pic("twoCell", end=(1, 0, 1, 0), image=QUAD))
    hide = '<workbookPr showObjects="none"'
    rewrite(path, "xl/workbook.xml", lambda t: re.sub(r"<workbookPr\b", hide, t, count=1))
    sheet = sheetpeek.read(path)
    assert sheet.pictures == ()
    assert not any(c.startswith("picture") for c in _codes(sheet, "text"))


def test_html_draws_a_picture_at_its_zoom(tmp_path):
    # Excel scales a picture with the sheet's zoom (captures picture_zoom and its Windows twin)
    path = _book(tmp_path, Pic("twoCell", (1, 0, 1, 0), (3, 0, 4, 0), image=QUAD))
    [(_, _, _, style)] = _images(_html(sheetpeek.read(path), zoom=200))
    assert style == "left:128px;top:40px;width:256px;height:120px"
