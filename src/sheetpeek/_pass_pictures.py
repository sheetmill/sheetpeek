"""Place the sheet's pictures on the page (§4.22): ``RenderedSheet.pictures``.

Only the ``excel`` mode places them, in points. A two-cell picture's corners lie on the cell grid
plus their offsets, an offset clamped to its cell (so one into a hidden row or column, of no size,
is dropped), and a box of no width or height is not drawn; a one-cell picture lies at its corner
at its own size; an absolute one at its position from the sheet's corner. A hidden picture is not
drawn. As captured on both platforms (``picture_place``).
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from typing import TYPE_CHECKING, Literal, TypeAlias

import xlformat
import xlio

from sheetpeek._model import Row
from sheetpeek._picture_model import Picture, PictureDraw
from sheetpeek._read_pictures import Loader
from sheetpeek._rows import row_height

if TYPE_CHECKING:
    from sheetpeek._layout import Draft
    from sheetpeek._rendered import RenderedSheet

EMU = 12_700

DRAWN_TYPES = frozenset({"image/png", "image/jpeg", "image/jpg", "image/gif", "image/bmp"})
"""The content types a browser draws (with SVG, which a picture's ``svgBlip`` holds)."""

Kind: TypeAlias = Literal["image", "linked", "format", "unread"]


def kind(picture: Picture) -> Kind:
    """What an output can draw of a picture, told without reading its image.

    ``image``: its image (or SVG version); ``linked``: a linked picture, never fetched;
    ``format``: an image a browser does not draw (EMF, WMF, TIFF); ``unread``: its image part is
    missing, or the book is closed.
    """
    image, loader = picture.image, picture._load
    svg = image.svg is not None if image is not None else isinstance(loader, Loader) and loader.svg
    if image is None and picture.content_type is None and not svg:
        return "linked" if picture.link_target is not None else "unread"
    if not svg and (picture.content_type or "").lower() not in DRAWN_TYPES:
        return "format"
    if image is None and (loader is None or (isinstance(loader, Loader) and loader.closed())):
        return "unread"
    return "image"


def transformed(picture: Picture) -> bool:
    """Whether the picture is cropped, rotated or flipped."""
    crop = picture.crop is not None and any(picture.crop)
    return crop or picture.rotation % 360 != 0 or picture.flip_h or picture.flip_v


def presence(rendered: RenderedSheet) -> dict[str, int]:
    """The census's picture codes and their counts.

    In ``excel`` mode the pictures placed, and how each can be drawn; in the others, which place
    none, only the count of the pictures the sheet draws.
    """
    if rendered.mode != "excel":
        return {"picture": sum(1 for p in rendered.sheet.pictures if not p.hidden)}
    pictures = [draw.picture for draw in rendered.pictures]
    counts = {"picture": len(pictures), "picture.transform": 0, "picture.line": 0}
    for picture in pictures:
        found = kind(picture)
        if found != "image":
            code = f"picture.{found}"
            counts[code] = counts.get(code, 0) + 1
            continue
        counts["picture.transform"] += transformed(picture)
        counts["picture.line"] += picture._lined
    return counts


def pictures_pass(draft: Draft) -> None:
    """Each picture of the sheet the rendered range shows, placed, in z-order.

    A corner past the range lies on the columns and rows beyond it at their default sizes, as
    the columns added for spilled text are (``range_edge``): the range was not read past its
    edge. A picture that reaches past the range is drawn as far as its edge, and reported.
    """
    sheet = draft.sheet
    if draft.mode != "excel" or not sheet.pictures or not draft.rows or not draft.columns:
        return
    columns = _Axis([(c.index, c.x_pt or 0.0, 0.0 if c.hidden else c.width_pt or 0.0)
                     for c in draft.columns], _default_width(draft))  # fmt: skip
    rows = _Axis([(r.index, r.y_pt or 0.0, r.height_pt or 0.0) for r in draft.rows],
                 row_height(Row(1), sheet))  # an unlisted row  # fmt: skip
    corner = (draft.columns[0].index, draft.rows[0].index)
    placed = []
    for picture in sheet.pictures:
        if picture.hidden:
            continue
        box = _box(picture.anchor, columns, rows, corner == (1, 1))
        if box is not None:
            left, top, width, height = box
            if width <= 0 or height <= 0:
                continue  # Excel draws nothing
            right, bottom = left + width, top + height
            if left >= columns.end or top >= rows.end or right <= 0 or bottom <= 0:
                box = None  # wholly past the range
            elif left < 0 or top < 0 or right > columns.end or bottom > rows.end:
                draft.notes.add(
                    "picture.cut", "approximated", "not_implemented", detail=picture.name or ""
                )
        if box is None:
            draft.notes.add(
                "picture.outside", "omitted", "not_implemented", detail=picture.name or ""
            )
            continue
        placed.append(PictureDraw(picture, *box))
    draft.extra["pictures"] = tuple(placed)


def _default_width(draft: Draft) -> float:
    """A column's default width in points, as the columns added past the range take it."""
    sheet = draft.sheet
    return float(
        xlformat.file_column_metrics(
            None,
            base_col_width=sheet.base_column_width,
            default_col_width=sheet.default_column_width,
            normal_font=draft.fonts.get(sheet.normal_font),
            platform=sheet.platform,
        ).points
    )


class _Axis:
    """The range's columns or rows: each index's start and size in points.

    An index the range skips (a hidden row) starts where the next one shown does, with no size;
    one before or past the range lies on indices of the default size.
    """

    def __init__(self, found: list[tuple[int, float, float]], default: float) -> None:
        self.at: dict[int, tuple[float, float]] = {}
        found.sort()
        for (index, start, size), after in zip(found, [*found[1:], None], strict=True):
            self.at[index] = (start, size)
            if after is not None:
                for skipped in range(index + 1, after[0]):
                    self.at[skipped] = (after[1], 0.0)
        self.first = found[0][0]
        self.last = found[-1][0]
        self.end = found[-1][1] + found[-1][2]
        """Where the range ends, in points from its start."""
        self.default = default

    def get(self, index: int) -> tuple[float, float]:
        found = self.at.get(index)
        if found is not None:
            return found
        if index < self.first:
            return (index - self.first) * self.default, self.default
        return self.end + (index - self.last - 1) * self.default, self.default


def _at(marker: xlio.Marker, columns: _Axis, rows: _Axis) -> tuple[float, float]:
    """A marker's point: its cell's corner plus its offsets, each clamped to its cell."""
    column, row = columns.get(marker.column + 1), rows.get(marker.row + 1)
    x = column[0] + min(max(marker.column_offset / EMU, 0.0), column[1])
    y = row[0] + min(max(marker.row_offset / EMU, 0.0), row[1])
    return x, y


def _box(
    anchor: xlio.Anchor, columns: _Axis, rows: _Axis, from_a1: bool
) -> tuple[float, float, float, float] | None:
    """Left, top, width and height in points from the range's corner; ``None``: not placed."""
    if anchor.kind == "absolute":
        if anchor.pos is None or anchor.ext is None or not from_a1:
            return None  # a position from the sheet's corner needs the range to start there
        return anchor.pos[0] / EMU, anchor.pos[1] / EMU, anchor.ext[0] / EMU, anchor.ext[1] / EMU
    if anchor.from_ is None:
        return None
    start = _at(anchor.from_, columns, rows)
    if anchor.kind == "oneCell":
        if anchor.ext is None:
            return None
        return start[0], start[1], anchor.ext[0] / EMU, anchor.ext[1] / EMU
    if anchor.to is None:
        return None
    end = _at(anchor.to, columns, rows)
    return start[0], start[1], end[0] - start[0], end[1] - start[1]


@dataclass(frozen=True, slots=True)
class Frame:
    """Where a placed picture's image is drawn: its frame before rotation, centered on the box.

    Captured on both platforms (``picture_content``): the image's crop (``a:srcRect``) selects
    the part drawn and stretches it over the frame, a negative crop leaving a transparent margin;
    the frame is flipped, then turned clockwise about the box's center; from 45 degrees it is the
    box with its width and height swapped, so that at 90 the turned image fills the box (30 and
    330 not swapped; 45, 90 and 270 swapped; 180 not). The swap's upper ends, 135 and 315, are
    unverified (no capture in this repository yet).
    """

    left: float
    top: float
    width: float
    height: float
    rotation: float
    """Degrees clockwise, from 0 up to 360."""
    flip_h: bool
    flip_v: bool
    crop: tuple[float, float, float, float]
    """Left, top, right and bottom, as fractions of the image (negative: a margin)."""


def frame(draw: PictureDraw) -> Frame:
    """The frame the picture's image is drawn in, in points as ``draw``'s box is."""
    picture = draw.picture
    rotation = picture.rotation % 360
    swapped = 45 <= rotation < 135 or 225 <= rotation < 315
    width, height = (draw.height, draw.width) if swapped else (draw.width, draw.height)
    cx, cy = draw.left + draw.width / 2, draw.top + draw.height / 2
    crop = picture.crop or (0.0, 0.0, 0.0, 0.0)
    return Frame(
        cx - width / 2, cy - height / 2, width, height, rotation, picture.flip_h, picture.flip_v,
        crop,
    )  # fmt: skip


def point(found: Frame, u: float, v: float) -> tuple[float, float]:
    """Where the image's point (``u``, ``v``, fractions of its width and height) is drawn."""
    left, top, right, bottom = found.crop
    x = (u - left) / (1 - left - right) * found.width
    y = (v - top) / (1 - top - bottom) * found.height
    if found.flip_h:
        x = found.width - x
    if found.flip_v:
        y = found.height - y
    dx, dy = x - found.width / 2, y - found.height / 2
    turn = math.radians(found.rotation)
    cx, cy = found.left + found.width / 2, found.top + found.height / 2
    return (
        cx + dx * math.cos(turn) - dy * math.sin(turn),
        cy + dx * math.sin(turn) + dy * math.cos(turn),
    )
