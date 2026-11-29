"""The reader's conditional formats: xlio's rules, with their formats, as the model's (§4.21)."""

from __future__ import annotations

import re
from typing import Any

import xlio

from sheetpeek._cf_period import PERIODS
from sheetpeek._cf_scale import STOPS
from sheetpeek._conditional_model import (
    ICON_SETS,
    SHOWN,
    Cfvo,
    ColorScale,
    ConditionalRule,
    DataBar,
    IconSet,
)
from sheetpeek._model import CellRange
from sheetpeek._read_tables import differential
from sheetpeek._style import Context
from sheetpeek._style.fill import color

_MAX_ROW, _MAX_COL = 1_048_576, 16_384
_AREA = re.compile(r"^\$?([A-Za-z]{1,3})?\$?(\d{1,7})?(?::\$?([A-Za-z]{1,3})?\$?(\d{1,7})?)?$")
FORMULA_TYPES = (
    "expression",
    "containsText",
    "notContainsText",
    "beginsWith",
    "endsWith",
    "containsBlanks",
    "notContainsBlanks",
    "containsErrors",
    "notContainsErrors",
)
"""The rule types whose stored formula decides where they apply: Excel follows a text, blank or
error rule's formula, not its attributes (capture ``windows/cf_rules``)."""
COMPUTED = ("cellIs", "timePeriod", "colorScale", "dataBar", "iconSet", *FORMULA_TYPES)
"""The rule types sheetpeek computes: ``cellIs`` and the formula types through xlrecalc's
``ConditionalFormula``; ``timePeriod``, color scales, data bars and icon sets in sheetpeek."""
NOT_COMPUTED = "not computed by sheetpeek yet"
"""The status of every other rule type."""


def _column(letters: str) -> int:
    number = 0
    for letter in letters.upper():
        number = number * 26 + ord(letter) - 64
    return number


def _area(text: str) -> CellRange | None:
    """One area of a range list: a cell, a rectangle, whole columns (``C:D``) or rows (``2:3``)."""
    found = _AREA.match(text)
    if not found or not any(found.groups()):
        return None
    c1, r1, c2, r2 = found.groups()
    if found.group(0).count(":") == 0:
        c2, r2 = c1, r1
    if (c1 is None) != (c2 is None) or (r1 is None) != (r2 is None) or (c1 is None and r1 is None):
        return None
    cols = (1, _MAX_COL) if c1 is None else sorted((_column(c1), _column(c2)))
    rows = (1, _MAX_ROW) if r1 is None else sorted((int(r1), int(r2)))
    if not (rows[0] >= 1 and rows[1] <= _MAX_ROW and cols[0] >= 1 and cols[1] <= _MAX_COL):
        return None
    return CellRange(rows[0], cols[0], rows[1], cols[1])


def areas(sqref: str) -> tuple[CellRange, ...] | None:
    """The areas of a range list as a file writes it, or ``None`` when one is not a range."""
    found = tuple(_area(part) for part in sqref.split())
    return None if not found or any(a is None for a in found) else found  # type: ignore[return-value]


def read_conditional(
    source: xlio.Sheet, ref: CellRange | None, context: Context
) -> tuple[ConditionalRule, ...]:
    """The rules whose ranges touch ``ref``, by priority (lower first; none given last)."""
    if ref is None:
        return ()
    found: list[tuple[tuple[int, int, int], ConditionalRule]] = []
    order = 0
    for group in source.conditional_formats:
        ranges = areas(group.sqref)
        if ranges is None or not any(r.intersects(ref) for r in ranges):
            continue
        for rule in group.rules:
            order += 1
            made = _rule(rule, ranges, context)
            if made is not None:
                key = (rule.priority is None, rule.priority or 0, order)
                found.append((key, made))
    return tuple(rule for _, rule in sorted(found, key=lambda item: item[0]))


def _rule(rule: Any, ranges: tuple[CellRange, ...], context: Context) -> ConditionalRule | None:
    if rule.type is None:
        return None
    return ConditionalRule(
        priority=rule.priority if rule.priority is not None else 0,
        type=rule.type,
        ranges=ranges,
        stop_if_true=bool(rule.stop_if_true),
        format=differential(rule.dxf, context, gradients=True) if rule.dxf is not None else None,
        formulas=tuple(rule.formulas),
        operator=rule.operator,
        time_period=rule.time_period,
        color_scale=_scale(rule.color_scale, context),
        data_bar=_bar(rule.data_bar, context),
        icon_set=_icons(rule.icon_set),
        status=SHOWN if _computed(rule) else NOT_COMPUTED,
    )


def _computed(rule: Any) -> bool:
    if rule.type == "timePeriod":
        return rule.time_period in PERIODS
    if rule.type == "colorScale":
        scale = rule.color_scale
        return (
            scale is not None
            and len(scale.cfvos) in (2, 3)
            and len(scale.colors) == len(scale.cfvos)
            and all(c.type in STOPS for c in scale.cfvos)
        )
    if rule.type == "dataBar":  # Excel 2007's bar; an extension's is not captured yet
        bar = rule.data_bar
        return (
            bar is not None
            and rule.x14 is None
            and not rule.extension
            and len(bar.cfvos) == 2
            and all(c.type in STOPS for c in bar.cfvos)
        )
    if rule.type == "iconSet":  # Excel 2007's sets; custom icons are an extension's
        icons = rule.icon_set
        return (
            icons is not None
            and not icons.custom
            and ICON_SETS.get(icons.icon_set) == len(icons.cfvos)
            and all(c.type in STOPS for c in icons.cfvos)
        )
    return rule.type in COMPUTED


def _scale(scale: Any, context: Context) -> ColorScale | None:
    if scale is None:
        return None
    return ColorScale(
        cfvos=tuple(Cfvo(c.type, c.value, c.gte) for c in scale.cfvos),
        colors=tuple(color(c, context) or "000000" for c in scale.colors),
    )


def _bar(bar: Any, context: Context) -> DataBar | None:
    if bar is None:
        return None
    return DataBar(
        cfvos=tuple(Cfvo(c.type, c.value, c.gte) for c in bar.cfvos),
        color=(color(bar.color, context) if bar.color is not None else None) or "638EC6",
        min_length=bar.min_length,
        max_length=bar.max_length,
        show_value=bool(bar.show_value),
        gradient=bool(bar.gradient),
    )


def _icons(icons: Any) -> IconSet | None:
    if icons is None:
        return None
    return IconSet(
        icon_set=icons.icon_set,
        cfvos=tuple(Cfvo(c.type, c.value, c.gte) for c in icons.cfvos),
        show_value=bool(icons.show_value),
        percent=bool(icons.percent),
        reverse=bool(icons.reverse),
        custom=bool(icons.custom),
    )
