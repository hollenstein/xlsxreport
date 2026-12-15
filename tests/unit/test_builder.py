from __future__ import annotations

import openpyxl
import pandas as pd
import pytest

from xlsxreport.builder import ReportBuilder


@pytest.fixture
def table() -> pd.DataFrame:
    return pd.DataFrame({"C1": [1, 2], "C2": ["a", "b"]})


class TestReportBuilderContextManager:
    def test_report_file_is_written_on_exit(self, tmp_path, table):
        filepath = tmp_path / "report.xlsx"
        with ReportBuilder(str(filepath)) as builder:
            builder.add_table(table, "Tab 1")
            builder.add_table(table, "Tab 2")
        assert openpyxl.load_workbook(filepath).sheetnames == ["Tab 1", "Tab 2"]

    def test_no_report_file_is_written_when_an_exception_is_raised_in_the_context(self, tmp_path, table):
        filepath = tmp_path / "report.xlsx"
        with pytest.raises(RuntimeError, match="interrupted"):
            with ReportBuilder(str(filepath)) as builder:
                builder.add_table(table, "Tab 1")
                raise RuntimeError("interrupted")
        assert not filepath.exists()


class TestReportBuilderClose:
    def test_close_removes_the_workbook_from_the_builder(self, tmp_path, table):
        builder = ReportBuilder(str(tmp_path / "report.xlsx"))
        builder.add_table(table, "Tab 1")
        builder.build()
        builder.close()
        assert builder.workbook is None
