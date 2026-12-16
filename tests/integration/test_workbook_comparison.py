from __future__ import annotations

import pytest
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font
from openpyxl.workbook.workbook import Workbook


def save_workbook(path, modify=None) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Table"
    sheet.append(["Header 1", "Header 2"])
    sheet.append([1, "text"])
    sheet.append([2.5, None])
    sheet.conditional_formatting.add("A2:A3", CellIsRule(operator="greaterThan", formula=["1"], font=Font(bold=True)))
    if modify is not None:
        modify(workbook)
    workbook.save(path)


class TestAssertMatchesGolden:
    def test_identical_workbooks_pass(self, assert_matches_golden, tmp_path):
        save_workbook(tmp_path / "golden.xlsx")
        save_workbook(tmp_path / "output.xlsx")
        assert_matches_golden(tmp_path / "output.xlsx", tmp_path / "golden.xlsx")

    def test_missing_golden_workbook_fails(self, assert_matches_golden, tmp_path):
        save_workbook(tmp_path / "output.xlsx")
        with pytest.raises(pytest.fail.Exception):
            assert_matches_golden(tmp_path / "output.xlsx", tmp_path / "golden.xlsx")

    @pytest.mark.parametrize(
        ["modify", "location"],
        [
            (lambda wb: setattr(wb["Table"]["B2"], "value", "other"), "cell B2, value"),
            (lambda wb: setattr(wb["Table"]["A2"], "value", True), "cell A2, data_type"),
            (lambda wb: setattr(wb["Table"]["A1"], "font", Font(bold=True)), "cell A1, font"),
            (lambda wb: setattr(wb["Table"]["A2"], "hyperlink", "#Table!A1"), "cell A2, hyperlink"),
            (lambda wb: setattr(wb["Table"].column_dimensions["B"], "width", 30), "column dimensions 'B:B'"),
            (lambda wb: setattr(wb["Table"].row_dimensions[2], "height", 40), "row heights 2"),
            (lambda wb: setattr(wb["Table"], "freeze_panes", "A2"), "freeze panes"),
            (lambda wb: setattr(wb["Table"].auto_filter, "ref", "A1:B3"), "autofilter"),
            (lambda wb: wb["Table"].merge_cells("A3:B3"), "merged cells"),
            (lambda wb: setattr(wb["Table"].sheet_properties, "tabColor", "FF0000"), "tab color"),
            (
                lambda wb: wb["Table"].conditional_formatting.add("B2:B3", CellIsRule(operator="equal", formula=["1"])),
                "conditional formats 'B2:B3'",
            ),
            (lambda wb: wb.create_sheet("Other"), "sheet names"),
        ],
    )
    def test_fails_naming_where_workbooks_differ(self, assert_matches_golden, tmp_path, modify, location):
        save_workbook(tmp_path / "golden.xlsx")
        save_workbook(tmp_path / "output.xlsx", modify)
        with pytest.raises(pytest.fail.Exception) as error:
            assert_matches_golden(tmp_path / "output.xlsx", tmp_path / "golden.xlsx")
        differences = str(error.value).splitlines()[1:]
        assert differences
        assert all(location in difference for difference in differences)
