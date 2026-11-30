"""Pictures over the cells (§4.22): each an absolutely placed ``<img>`` with a ``data:`` URI.

The layout has placed each picture's box (``RenderedSheet.pictures``); here it is snapped to the
page's pixels and drawn in z-order (document order), inside a box over the cells that cuts what
lies past the range. A picture's SVG version is drawn where it has one, as Excel draws it; an
SVG in ``<img>`` runs no script. Crop, rotation and flips are not drawn yet: the image fills its
box (the census reports them). A picture with nothing a browser can draw (linked, never fetched;
EMF, WMF or TIFF; an image that cannot be read) is a placeholder box of its size.
"""

from __future__ import annotations

import base64
import html
from typing import TYPE_CHECKING, TextIO

from sheetpeek._pass_pictures import DRAWN_TYPES, kind
from sheetpeek._picture_model import Image, PictureDraw

if TYPE_CHECKING:
    from sheetpeek.backends.html._table import Page

_MAGIC = (
    (b"\x89PNG\r\n\x1a\n", "image/png"),
    (b"\xff\xd8\xff", "image/jpeg"),
    (b"GIF87a", "image/gif"),
    (b"GIF89a", "image/gif"),
    (b"BM", "image/bmp"),
)

_DECLARED = {t: "image/jpeg" if t == "image/jpg" else t for t in DRAWN_TYPES}
"""A declared content type a browser draws → the type the URI states."""


def write(page: Page, out: TextIO, window: tuple[float, float] | None = None) -> None:
    """Write the pictures over the cells; ``window`` as for ``Page.write``."""
    sheet = page.sheet
    if not sheet.pictures:
        return
    left, top = page.x(0), page.y(0)
    marks = []
    for draw in sheet.pictures:
        x, y = page.x(draw.left), page.y(draw.top)
        if window is not None and not (x < window[0] and y < window[1]):
            continue
        width = page.x(draw.left + draw.width) - x
        height = page.y(draw.top + draw.height) - y
        if width <= 0 or height <= 0:
            continue
        box = f"left:{x - left}px;top:{y - top}px;width:{width}px;height:{height}px"
        marks.append(_picture(draw, box))
    if not marks:
        return
    last = sheet.rows[-1]
    width = page.x(sheet.width_pt) - left
    height = page.y((last.y_pt or 0.0) + (last.height_pt or 0.0)) - top
    out.write(
        f'<div class="sp-pictures" style="left:{left}px;top:{top}px;'
        f'width:{width}px;height:{height}px">{"".join(marks)}</div>'
    )


def _picture(draw: PictureDraw, box: str) -> str:
    picture = draw.picture
    alt = html.escape(picture.description or "", quote=True)
    source = _source(draw) if kind(picture) == "image" else None
    if source is None:
        return f'<div class="sp-picture sp-placeholder" title="{alt}" style="{box}"></div>'
    return f'<img class="sp-picture" alt="{alt}" src="{source}" style="{box}">'


def _source(draw: PictureDraw) -> str | None:
    """The picture's ``data:`` URI, or ``None`` when its image cannot be read or drawn."""
    picture = draw.picture
    image: Image | None = picture.image
    if image is None and picture._load is not None:
        try:
            image = picture._load()
        except ValueError:  # the book closed after kind() looked
            return None
    if image is None:
        return None
    if image.svg is not None:
        return _uri("image/svg+xml", image.svg)
    media_type = next((t for magic, t in _MAGIC if image.data.startswith(magic)), None)
    if media_type is None:  # the declared type, as one of ours: no text of the file's
        media_type = _DECLARED.get((image.media_type or "").lower())
    if media_type is None:
        return None
    return _uri(media_type, image.data)


def _uri(media_type: str, data: bytes) -> str:
    return f"data:{media_type};base64,{base64.b64encode(data).decode('ascii')}"
