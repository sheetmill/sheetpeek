"""Place the sheet's pictures on the page (§4.22): ``RenderedSheet.pictures``.

Only the ``excel`` mode places them, in points. A two-cell picture's corners lie on the cell grid
plus their offsets, an offset clamped to its cell (so one into a hidden row or column, of no size,
is dropped), and a box of no width or height is not drawn; a one-cell picture lies at its corner
at its own size; an absolute one at its position from the sheet's corner. A hidden picture is not
drawn. As captured on both platforms (``picture_place``).
"""

from __future__ import annotations

from typing import TYPE_CHECKING

import xlio

from sheetpeek._picture_model import PictureDraw

if TYPE_CHECKING:
    from sheetpeek._layout import Draft

EMU = 12_700


def pictures_pass(draft: Draft) -> None:
    """Each picture of the sheet the rendered range shows, placed, in z-order."""
    sheet = draft.sheet
    if draft.mode != "excel" or not sheet.pictures or not draft.rows or not draft.columns:
        return
    columns = _axis([(c.index, c.x_pt or 0.0, 0.0 if c.hidden else c.width_pt or 0.0)
                     for c in draft.columns])  # fmt: skip
    rows = _axis([(r.index, r.y_pt or 0.0, r.height_pt or 0.0) for r in draft.rows])
    corner = (draft.columns[0].index, draft.rows[0].index)
    last_column, last_row = draft.columns[-1], draft.rows[-1]
    wide = (last_column.x_pt or 0.0) + (last_column.width_pt or 0.0)
    tall = (last_row.y_pt or 0.0) + (last_row.height_pt or 0.0)
    placed = []
    for picture in sheet.pictures:
        if picture.hidden:
            continue
        box = _box(picture.anchor, columns, rows, corner == (1, 1))
        if box is not None and (box[0] >= wide or box[1] >= tall):
            box = None  # wholly past the range: drawn where it meets the range, else reported
        if box is None:
            draft.notes.add(
                "picture.outside", "omitted", "not_implemented", detail=picture.name or ""
            )
            continue
        left, top, width, height = box
        if width > 0 and height > 0:
            placed.append(PictureDraw(picture, left, top, width, height))
    draft.extra["pictures"] = tuple(placed)


def _axis(found: list[tuple[int, float, float]]) -> dict[int, tuple[float, float]]:
    """Each index of the range to its start and size.

    An index the range skips (a hidden row) starts where the next one shown does, with no size.
    """
    out: dict[int, tuple[float, float]] = {}
    found.sort()
    for (index, start, size), after in zip(found, [*found[1:], None], strict=True):
        out[index] = (start, size)
        if after is not None:
            for skipped in range(index + 1, after[0]):
                out[skipped] = (after[1], 0.0)
    return out


def _at(
    marker: xlio.Marker,
    columns: dict[int, tuple[float, float]],
    rows: dict[int, tuple[float, float]],
) -> tuple[float, float] | None:
    """A marker's point: its cell's corner plus its offsets, each clamped to its cell."""
    column, row = columns.get(marker.column + 1), rows.get(marker.row + 1)
    if column is None or row is None:
        return None
    x = column[0] + min(max(marker.column_offset / EMU, 0.0), column[1])
    y = row[0] + min(max(marker.row_offset / EMU, 0.0), row[1])
    return x, y


def _box(
    anchor: xlio.Anchor,
    columns: dict[int, tuple[float, float]],
    rows: dict[int, tuple[float, float]],
    from_a1: bool,
) -> tuple[float, float, float, float] | None:
    """Left, top, width and height in points from the range's corner; ``None``: outside it."""
    if anchor.kind == "absolute":
        if anchor.pos is None or anchor.ext is None or not from_a1:
            return None  # a position from the sheet's corner needs the range to start there
        return anchor.pos[0] / EMU, anchor.pos[1] / EMU, anchor.ext[0] / EMU, anchor.ext[1] / EMU
    start = _at(anchor.from_, columns, rows) if anchor.from_ is not None else None
    if start is None:
        return None
    if anchor.kind == "oneCell":
        if anchor.ext is None:
            return None
        return start[0], start[1], anchor.ext[0] / EMU, anchor.ext[1] / EMU
    end = _at(anchor.to, columns, rows) if anchor.to is not None else None
    if end is None:
        return None
    return start[0], start[1], end[0] - start[0], end[1] - start[1]
