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
    status: str = SHOWN
    """``"shown"`` when sheetpeek computes the rule, else why it does not."""

    def applies_to(self, row: int, column: int) -> bool:
        """Whether the cell at ``row`` and ``column`` is in one of the rule's areas."""
        return any(
            r.min_row <= row <= r.max_row and r.min_col <= column <= r.max_col for r in self.ranges
        )
