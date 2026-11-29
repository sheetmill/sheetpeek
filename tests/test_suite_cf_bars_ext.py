"""The capture suite ``cf_bars_ext`` (data bars with the Excel 2010 extension, ARCHITECTURE.md
§4.21), without Excel: the workbook reads back as built."""

import pytest
from capture import cf_bars_ext as suite

import sheetpeek
from sheetpeek._read_conditional import NOT_COMPUTED

pytest.importorskip("openpyxl")


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("cf_bars_ext") / "cf_bars_ext.xlsx"
    assert len(suite.build(path)) == len(suite.cases())
    return path


def test_each_case_is_one_rule_extended_where_it_says(built):
    rules = sheetpeek.read(built, platform="mac").conditional_formats
    assert len(rules) == len(suite.CASES)
    for rule, case in zip(rules, suite.CASES, strict=True):
        assert rule.type == "dataBar"
        if case.ext is None:  # a 2007 bar alone: computed, its showValue read
            assert rule.status == "shown", case.name
            assert rule.data_bar.show_value == case.show_value, case.name
        else:  # the extension's half is not computed yet
            assert rule.status == NOT_COMPUTED, case.name


def test_the_extension_is_joined_to_each_extended_rule(built):
    import zipfile

    with zipfile.ZipFile(built) as archive:
        text = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
    extended = [k for k, case in enumerate(suite.CASES) if case.ext is not None]
    for k in extended:
        assert text.count(suite._id(k)) == 2  # the base rule's x14:id and the extension rule's id
    assert text.count(f'<ext uri="{suite.URI}"') == 1
    assert text.count('<x14:cfRule type="dataBar"') == len(extended)
    assert 'direction="rightToLeft"' in text
    assert '<x14:negativeBorderColor rgb="FF00B050" />' in text


def test_the_cases_fit_one_window_on_both_platforms():
    # Windows' window holds about 40 rows of 20 pt under its ribbon at zoom 100.
    assert (suite.LAST_ROW - suite.TOP + 1) * 20 < 700


CAPTURES = {
    "mac": suite.OUTPUT,
    "windows": suite.ROOT / "tests" / "captures" / "windows" / "cf_bars_ext.tsv",
}


def _captured(platform):
    lines = [
        line
        for line in CAPTURES[platform].read_text(encoding="utf-8").splitlines()
        if not line.startswith("#")
    ]
    names = lines[0].split("\t")
    records = (dict(zip(names, line.split("\t"), strict=True)) for line in lines[1:])
    return {r["cell"]: r for r in records}


def _position(cell):
    letters = cell.rstrip("0123456789")
    return int(cell[len(letters) :]), ord(letters) - 64


@pytest.mark.excel
@pytest.mark.parametrize("platform", sorted(CAPTURES))
def test_a_data_bar_with_show_value_0_hides_the_value_as_excel_does(built, platform):
    captured = _captured(platform)
    rendered = sheetpeek.read(built, platform=platform).layout("excel")
    checked = 0
    for case, cell, _ in suite.cases():
        if case.group != "shown":
            continue
        drawn_text = int(captured[cell]["text_ink"]) > 0
        assert drawn_text == case.show_value, cell
        assert rendered.cell(*_position(cell)).value_shown == drawn_text, cell
        checked += 1
    assert checked == 6
