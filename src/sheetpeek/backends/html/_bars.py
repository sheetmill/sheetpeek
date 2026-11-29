"""Data bars: a conditional format's bar, drawn as the cell's background image (§4.21).

The bar lies beneath the cell's text and over its fill, where ``_conditional_model.bar_box``
places it on the sheet's platform. A 2007 bar fades from its color to 85 % of the way to white
at its far end, as Excel's measured end colors show (captures ``cf_bars`` and
``windows/cf_bars``).
"""

from __future__ import annotations

from typing import TYPE_CHECKING

from sheetpeek._conditional_model import bar_box
from sheetpeek._fill_border_model import blend

if TYPE_CHECKING:
    from sheetpeek._conditional_model import DataBarDraw
    from sheetpeek._rendered import RenderedColumn, RenderedRow
    from sheetpeek.backends.html._table import Page

FADE = 0.85
"""How far toward white a 2007 bar's far end is."""


Layer = tuple[str, float, float, float, float]
"""A background layer: its image, width, height, left and top, in points from the cell's top
left (its gridlines included)."""


def layer(page: Page, row: RenderedRow, column: RenderedColumn, bar: DataBarDraw) -> Layer | None:
    """The background layer that draws ``bar``; ``None`` for a bar of no length."""
    box = bar_box(bar, column.width_pt or 0.0, row.height_pt or 0.0, page.platform)
    if box is None:
        return None
    left, top, width, height = box
    end = blend("FFFFFF", bar.color, FADE) if bar.gradient else bar.color
    return f"linear-gradient(to right,#{bar.color},#{end})", width, height, left, top


def style(page: Page, layers: list[Layer]) -> list[str]:
    """The cell's style declarations that draw ``layers``, the first on top."""
    if not layers:
        return []

    def px(points: float) -> str:
        return f"{points * 4 / 3 * page.zoom / 100:g}px"

    def each(values: list[str]) -> str:
        return ",".join(values)

    return [
        f"background-image:{each([image for image, *_ in layers])}",
        f"background-size:{each([f'{px(w)} {px(h)}' for _, w, h, _, _ in layers])}",
        f"background-position:{each([f'{px(x)} {px(y)}' for _, _, _, x, y in layers])}",
        "background-repeat:no-repeat",
        "background-origin:border-box",
    ]
