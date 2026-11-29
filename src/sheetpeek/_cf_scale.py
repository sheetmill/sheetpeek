"""Color scales and data bars: what a ``colorScale`` or ``dataBar`` rule gives each number (§4.21).

As Excel draws them (capture ``cf_scales``, both platforms): only numbers take a color (text,
logicals, blanks and errors in the range are left out and change nothing); the stops are
``min`` and ``max`` of the numbers, a ``num`` (a number, or a formula giving one), a ``percent``
of the way from the minimum to the maximum, a ``percentile`` (``PERCENTILE.INC``) or a
``formula``; their values are sorted, the colors keeping their places; a number at or past an end
stop takes its color, all numbers equal taking the last; between two stops each channel is
``a + trunc((b - a) * t)``, ``t`` the number's share of the segment, taken from its share of the
whole scale (in floating point, so that a step of a whole number can fall one short: 0.6 of the
way is 0.19999999999999996 of the upper half of a three-color scale, as Excel draws it).
"""

from __future__ import annotations

import math
from collections.abc import Callable, Iterable
from typing import Any

from sheetpeek._conditional_model import Cfvo, ColorScale

STOPS = ("min", "max", "num", "percent", "percentile", "formula")
"""The stop types sheetpeek computes."""


def numbers(values: Iterable[Any]) -> list[float]:
    """The values a scale measures: finite numbers, logicals left out."""
    return [
        float(v)
        for v in values
        if isinstance(v, int | float) and not isinstance(v, bool) and math.isfinite(v)
    ]


def _percentile(found: list[float], share: float) -> float:
    ordered = sorted(found)
    h = (len(ordered) - 1) * min(max(share, 0.0), 1.0)
    low = math.floor(h)
    high = min(low + 1, len(ordered) - 1)
    return ordered[low] + (h - low) * (ordered[high] - ordered[low])


def stops(
    scale: ColorScale, found: list[float], value_of: Callable[[str], float | None]
) -> list[float] | None:
    """Each stop's value over the numbers ``found``, sorted, or ``None`` when one cannot be had.

    ``value_of`` gives a ``num`` or ``formula`` stop's text as a number, or ``None``.
    """
    values = thresholds(scale.cfvos, found, value_of)
    return None if values is None else sorted(values)


def thresholds(
    cfvos: tuple[Cfvo, ...], found: list[float], value_of: Callable[[str], float | None]
) -> list[float] | None:
    """Each threshold's value over the numbers ``found``, in order, or ``None`` (as ``stops``)."""
    low, high = min(found), max(found)
    out = []
    for cfvo in cfvos:
        if cfvo.type == "min":
            out.append(low)
        elif cfvo.type == "max":
            out.append(high)
        elif cfvo.type in ("num", "formula", "percent", "percentile"):
            number = value_of(cfvo.value or "")
            if number is None or not math.isfinite(number):
                return None
            if cfvo.type == "percent":
                number = low + (high - low) * number / 100
            elif cfvo.type == "percentile":
                number = _percentile(found, number / 100)
            out.append(number)
        else:
            return None
    return out


def _channels(color: str) -> tuple[int, int, int]:
    return int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16)


def color_at(value: float, at: list[float], colors: tuple[str, ...]) -> str:
    """The color of ``value`` on stops ``at`` (sorted) of ``colors``."""
    if value >= at[-1]:
        return colors[-1]
    if value <= at[0]:
        return colors[0]
    span = at[-1] - at[0]
    share = (value - at[0]) / span  # the number's share of the whole scale, then of its segment
    marks = [(stop - at[0]) / span for stop in at]
    for k in range(len(at) - 1):
        if marks[k] <= share <= marks[k + 1] and marks[k + 1] > marks[k]:
            t = (share - marks[k]) / (marks[k + 1] - marks[k])
            a, b = _channels(colors[k]), _channels(colors[k + 1])
            return "".join(f"{x + math.trunc((y - x) * t):02X}" for x, y in zip(a, b, strict=True))
    return colors[-1]


def bar_length(value: float, at: list[float], min_length: int, max_length: int) -> float:
    """A data bar's share of its room for ``value`` on stops ``at`` (capture ``cf_bars``).

    The number's place between the two stops, clipped to them (half way when they are equal),
    takes the bar from ``min_length`` to ``max_length`` percent; lengths past 0 or 100 are held
    there.
    """
    low = min(max(min_length, 0), 100)
    high = min(max(max_length, 0), 100)
    lo, hi = at[0], at[-1]
    place = 0.5 if hi == lo else min(max((value - lo) / (hi - lo), 0.0), 1.0)
    return (low + (high - low) * place) / 100


def icon_index(value: float, at: list[float], gte: list[bool], reverse: bool) -> int:
    """The icon a number takes in a set of ``len(at)`` icons (capture ``cf_icons``).

    The highest threshold the number reaches, the first counting always: at or past it, or past it
    where ``gte`` is false; ``reverse`` turns the order. 0 is the icon the set lists first.
    """
    index = 0
    for k in range(1, len(at)):
        if value > at[k] or (gte[k] and value == at[k]):
            index = k
    return len(at) - 1 - index if reverse else index
