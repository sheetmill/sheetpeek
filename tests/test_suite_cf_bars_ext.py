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
