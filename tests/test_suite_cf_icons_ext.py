"""The capture suite ``cf_icons_ext`` (the Excel 2010 extension's icon sets, ARCHITECTURE.md
§4.21), without Excel: the workbook reads back as built."""

import pytest
from capture import cf_icons_ext as suite

import sheetpeek

pytest.importorskip("openpyxl")


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("cf_icons_ext") / "cf_icons_ext.xlsx"
    assert len(suite.build(path)) == len(suite.cases())
    return path


def test_each_case_is_one_extension_rule_as_written(built):
    rules = sheetpeek.read(built, platform="mac").conditional_formats
    assert len(rules) == len(suite.CASES)
    for rule, case in zip(rules, suite.CASES, strict=True):
        assert rule.type == "iconSet", case.name
        icons = rule.icon_set
        assert icons.icon_set == case.icon_set, case.name
        assert icons.custom == bool(case.icons), case.name
        assert icons.reverse == case.reverse, case.name
        assert icons.show_value == case.show_value, case.name
        assert [c.value for c in icons.cfvos] == ["0", *map(str, range(2, case.count + 1))]


def test_the_window():
    assert len(suite.cases()) == 3 + 3 + 5 + 4 * 3
    assert len(suite.CASES) == suite.LAST_ROW - suite.TOP + 1
