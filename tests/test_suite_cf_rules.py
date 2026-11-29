"""The capture suite ``cf_rules`` (the cells each conditional format rule marks, ARCHITECTURE.md
§4.21), without Excel.

The workbook is built and laid out with sheetpeek. Where sheetpeek computes a rule (``cellIs``,
``expression``, the text, blank and error types and ``timePeriod``, and no ``cf.formula`` notice
on the cell),
the cells it marks must be the ones Excel marks in ``tests/captures/cf_rules.tsv`` (Excel for
Mac) and ``tests/captures/windows/cf_rules.tsv``, but for :data:`KNOWN`; the two platforms mark
the same cells. The other rule types are reported, not drawn; what Excel marks for them is the
reference for their build.
"""

import datetime as dt
import types

import pytest
from capture import cf_rules as suite

import sheetpeek
from sheetpeek import _cf_period

pytest.importorskip("openpyxl")

CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "cf_rules.tsv",
}

KNOWN = {
    (platform, cell): reason
    for platform in ("mac", "windows")
    for cell, reason in {
        "D28": 'COUNTIF($B28:$K28,D28) with D28 the number 3 counts the text "3" in G28 in '
        "Excel (two, so the cell is marked); xlrecalc's COUNTIF counts the number only",
        **{
            cell: f"notContainsBlanks marks the error in {cell} in Excel, where its formula "
            "LEN(TRIM(c))>0 gives an error: the rule's own semantics, not its formula's, which "
            "the released xlrecalc's ConditionalFormula does not apply"
            for cell in ("G42", "H42")
        },
    }.items()
}
"""Known deviations: (platform, cell) and the reason."""


def _day(platform):
    """The day the capture ran: what Excel measured its time periods and TODAY() from."""
    for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines():
        if line.startswith(("# date: ", "# captured: ")):
            return dt.date.fromisoformat(line.split(": ", 1)[1][:10])
    raise AssertionError("no capture date")


def _pin(monkeypatch, day):
    """Measure the rules and compute TODAY() from ``day``: sheetpeek's clock, and xlrecalc's
    (its private date modules, as ``tools/reader_snapshot.py`` pins them)."""
    from xlrecalc import _engine, _numtext
    from xlrecalc._functions import _datetime

    class Fixed(dt.datetime):
        @classmethod
        def now(cls, tz=None):
            return dt.datetime(day.year, day.month, day.day, 12, tzinfo=tz)

    class Day(dt.date):
        @classmethod
        def today(cls):
            return day

    shim = types.ModuleType("dt_fixed")
    shim.__dict__.update(dt.__dict__)
    shim.__dict__.update(datetime=Fixed, date=Day)
    for module in (_engine, _numtext, _datetime):
        assert module.dt is dt, module.__name__
        monkeypatch.setattr(module, "dt", shim)
    monkeypatch.setattr(_cf_period, "today", lambda: day)


def _captured(platform):
    rows = [
        line.split("\t")
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if line and not line.startswith("#")
    ]
    return {r[2]: dict(zip(rows[0], r, strict=True)) for r in rows[1:]}


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    return suite.build(tmp_path_factory.mktemp("cf_rules") / suite.WORKBOOK)


def _marks(path, platform):
    """sheetpeek's mark for every value cell: True, False, or None where it does not compute."""
    sheet = sheetpeek.read(path, platform=platform)
    rendered = sheet.layout("excel")
    uncomputed = [a for n in rendered.notices if n.code == "cf.formula" for a in n.cells]
    marks = {}
    for case in suite.CASES:
        row = suite.row_of(case)
        (rule,) = (r for r in sheet.conditional_formats if any(a.min_row == row for a in r.ranges))
        for k, cell in enumerate(suite.cells_of(case)):
            column = suite.FIRST + k
            if rule.status != "shown" or any((row, column) in a for a in uncomputed):
                marks[cell] = None
            else:
                marks[cell] = rendered.cell(row, column).display_style.fill == suite.RED
    return marks


def test_each_case_is_one_rule_over_its_row(built):
    sheet = sheetpeek.read(built, platform="mac")
    assert len(sheet.conditional_formats) == len(suite.CASES)
    rows = sorted(a.min_row for r in sheet.conditional_formats for a in r.ranges[:1])
    assert rows == [suite.row_of(c) for c in suite.CASES]
    base = next(c for c in suite.CASES if c.name.startswith("areas D:E then"))
    (rule,) = (r for r in sheet.conditional_formats if r.ranges[0].min_row == suite.row_of(base))
    assert [str(a) for a in rule.ranges] == suite._ranges(base).split()  # the order as written


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_sheetpeek_marks_the_cells_excel_marks(built, platform, monkeypatch):
    _pin(monkeypatch, _day(platform))
    captured = _captured(platform)
    marks = _marks(built, platform)
    assert set(marks) == set(captured)
    wrong = {
        cell: (mark, captured[cell]["marked"])
        for cell, mark in marks.items()
        if mark is not None and mark != (captured[cell]["marked"] == "1")
    }
    assert set(wrong) == {cell for (p, cell) in KNOWN if p == platform}, wrong
    computed = sum(m is not None for m in marks.values())
    # cellIs 128, expression 137 (INFO's row not), base 15, text 64, blanks 28, period 143
    assert computed == 515


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_every_rule_excel_draws_marks_some_cell_and_spares_another(platform):
    # Each case asks something: no rule marks all of its cells or none, but the constants.
    captured = _captured(platform)
    constant = {
        "TRUE",
        "FALSE",
        "1",
        "0",
        '"TRUE"',
        '"x"',
        "NA()",
        "today, formula FALSE",
        "$B{r}>2 (column fixed)",
    }
    for case in suite.CASES:
        marked = {captured[c]["marked"] for c in suite.cells_of(case)}
        if case.name not in constant and not case.name.startswith(("INFO", "containsText 'zz'")):
            assert marked == {"0", "1"}, case.name


@pytest.mark.excel
def test_the_two_platforms_mark_the_same_cells():
    mac, windows = _captured("mac"), _captured("windows")
    assert {c: r["marked"] for c, r in mac.items()} == {c: r["marked"] for c, r in windows.items()}
