"""Conditional formats: a sheet's rules as the file states them (``ARCHITECTURE.md`` §4.21)."""

from __future__ import annotations

from dataclasses import dataclass

from sheetpeek._model import CellRange
from sheetpeek._table_model import DifferentialFormat

SHOWN = "shown"
"""The :attr:`ConditionalRule.status` of a rule sheetpeek computes and draws."""


@dataclass(frozen=True, slots=True)
class Cfvo:
    """A threshold of a color scale, data bar or icon set, as the file states it."""

    type: str | None
    """How the value is taken, one of ``min``, ``max``, ``num``, ``percent``, ``percentile``,
    ``formula`` (and the extension's ``autoMin`` and ``autoMax``); ``None`` for another."""
    value: str | None = None
    """The value or formula as written, or ``None``."""
    gte: bool = True
    """The threshold includes its value (icon sets)."""


@dataclass(frozen=True, slots=True)
class ColorScale:
    """A color scale: its thresholds and their colors (``RRGGBB``), in order."""

    cfvos: tuple[Cfvo, ...] = ()
    colors: tuple[str, ...] = ()


@dataclass(frozen=True, slots=True)
class DataBar:
    """A data bar: its two thresholds, its color and lengths, as the file states them."""

    cfvos: tuple[Cfvo, ...] = ()
    """The minimum and maximum thresholds."""
    color: str = "638EC6"
    """The bar's color, ``RRGGBB``."""
    min_length: int = 10
    """The shortest bar, in percent of the cell's bar room."""
    max_length: int = 90
    """The longest bar, in percent of the cell's bar room."""
    show_value: bool = True
    """The cell's value is shown beside the bar."""
    gradient: bool = True
    """The bar fades to white (Excel 2007's); a solid bar is an extension's choice."""


@dataclass(frozen=True, slots=True)
class DataBarDraw:
    """The data bar drawn in a cell, for an output to place (§4.21).

    ``length`` is the share of the cell's bar room the bar fills, from 0 to 1, its rule's
    ``min_length`` and ``max_length`` applied; where the room lies in the cell is the output's to
    work out on its platform.
    """

    length: float
    color: str
    """``RRGGBB``."""
    gradient: bool
    """It fades from ``color`` toward white along its length."""
    priority: int
    """The priority of the rule that draws it."""


ICON_SETS = {
    "3Arrows": 3, "3ArrowsGray": 3, "3Flags": 3, "3TrafficLights1": 3, "3TrafficLights2": 3,
    "3Signs": 3, "3Symbols": 3, "3Symbols2": 3, "4Arrows": 4, "4ArrowsGray": 4,
    "4RedToBlack": 4, "4Rating": 4, "4TrafficLights": 4, "5Arrows": 5, "5ArrowsGray": 5,
    "5Rating": 5, "5Quarters": 5,
}  # fmt: skip
"""Excel 2007's icon sets and how many icons each holds."""


@dataclass(frozen=True, slots=True)
class IconSet:
    """An icon set: its icons, thresholds and options, as the file states them."""

    icon_set: str = "3TrafficLights1"
    """The set's name, as written."""
    cfvos: tuple[Cfvo, ...] = ()
    """The thresholds, one an icon, the first counting always."""
    show_value: bool = True
    """The cell's value is shown beside the icon."""
    percent: bool = True
    """Thresholds are percentages."""
    reverse: bool = False
    """The icons are in reverse order."""
    custom: bool = False
    """The icons are chosen one by one (an extension's)."""


@dataclass(frozen=True, slots=True)
class IconDraw:
    """The icon drawn in a cell, for an output to draw (§4.21)."""

    icon_set: str
    """The set's name."""
    index: int
    """Which of the set's icons, 0 the one it lists first (the lowest values' unless reversed)."""
    priority: int
    """The priority of the rule that draws it."""


BAR_UNIT = {"mac": 1.0, "windows": 0.75}
"""A platform's unit of data bar geometry, in points: a point on the Mac, a device pixel on
Windows."""


def bar_box(
    bar: DataBarDraw, width: float, height: float, platform: str
) -> tuple[float, float, float, float] | None:
    """Where ``bar`` lies in a cell ``width`` by ``height`` points: left, top, width, height.

    In points from the cell's top left (its gridlines included), as Excel draws a 2007 bar on
    ``platform`` (captures ``cf_bars`` and ``windows/cf_bars``): two units in from the left and
    the top (past the gridline, then one unit), in a room the cell's width less three units, its
    length rounded to a whole unit with a half rounded up, its height the cell's less four units.
    ``None`` for a bar of no length or no height. Every output that draws geometry places a bar
    with this.
    """
    import math

    unit = BAR_UNIT.get(platform, BAR_UNIT["windows"])
    length = math.floor(bar.length * (width - 3 * unit) / unit + 0.5) * unit
    tall = height - 4 * unit
    if length <= 0 or tall <= 0:
        return None
    return 2 * unit, 2 * unit, length, tall


@dataclass(frozen=True, slots=True)
class ConditionalRule:
    """One conditional formatting rule, with the range it applies to.

    A rule's format is drawn where the rule is true, over the cell's own format, property by
    property, the higher-priority true rule winning each property (§4.21).
    """

    priority: int
    """Lower wins; rules a file gives no priority come after the others, in file order."""
    type: str
    """The rule's type as the file states it (``cellIs``, ``expression``, ``top10``, ...)."""
    ranges: tuple[CellRange, ...]
    """The areas it applies to, whole rows and columns included."""
    stop_if_true: bool = False
    """Where it is true, lower-priority rules are not applied."""
    format: DifferentialFormat | None = None
    """What it draws, holding only the properties its format sets."""
    formulas: tuple[str, ...] = ()
    """Its formulas as written, without ``=``: an expression rule's, a ``cellIs`` rule's bounds,
    the standard formulas of text, blank and error rules."""
    operator: str | None = None
    """A ``cellIs`` rule's operator (``between``, ``greaterThan``, ...), or ``None``."""
    time_period: str | None = None
    """A ``timePeriod`` rule's period (``today``, ``last7Days``, ``thisMonth``, ...), as written,
    or ``None``."""
    color_scale: ColorScale | None = None
    """A ``colorScale`` rule's scale, or ``None``."""
    data_bar: DataBar | None = None
    """A ``dataBar`` rule's bar, or ``None``."""
    icon_set: IconSet | None = None
    """An ``iconSet`` rule's set, or ``None``."""
    status: str = SHOWN
    """``"shown"`` when sheetpeek computes the rule, else why it does not."""

    def applies_to(self, row: int, column: int) -> bool:
        """Whether the cell at ``row`` and ``column`` is in one of the rule's areas."""
        return any(
            r.min_row <= row <= r.max_row and r.min_col <= column <= r.max_col for r in self.ranges
        )
