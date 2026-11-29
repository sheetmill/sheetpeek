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


def style(page: Page, row: RenderedRow, column: RenderedColumn, bar: DataBarDraw) -> list[str]:
    """The cell's style declarations that draw ``bar``; none for a bar of no length."""
    box = bar_box(bar, column.width_pt or 0.0, row.height_pt or 0.0, page.platform)
    if box is None:
        return []
    left, top, width, height = box

    def px(points: float) -> str:
        return f"{points * 4 / 3 * page.zoom / 100:g}px"

    end = blend("FFFFFF", bar.color, FADE) if bar.gradient else bar.color
    return [
        f"background-image:linear-gradient(to right,#{bar.color},#{end})",
        f"background-size:{px(width)} {px(height)}",
        f"background-position:{px(left)} {px(top)}",
        "background-repeat:no-repeat",
        "background-origin:border-box",
    ]
