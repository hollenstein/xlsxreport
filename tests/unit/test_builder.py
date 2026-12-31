from __future__ import annotations

import contextlib
import pathlib
import warnings
import zipfile

import numpy as np
import openpyxl
import pandas as pd
import pytest
from xlsxwriter.exceptions import FileCreateError

import xlsxreport
from xlsxreport.builder import ReportBuilder, TabInfo, TocWriter, _name_tab_in_warnings
from xlsxreport.exceptions import TemplateError, TemplateWarning
from xlsxreport.template import TableTemplate


@pytest.fixture
def table() -> pd.DataFrame:
    return pd.DataFrame({"C1": [1, 2], "C2": ["a", "b"]})


class FailingWriter:
    def set_tab_descriptions(self, tab_descriptions):
        pass

    def write(self, workbook, worksheet):
        raise TypeError("unsupported value")


class TestReportBuilderContextManager:
    def test_report_file_is_written_on_exit(self, tmp_path, table):
        filepath = tmp_path / "report.xlsx"
        with ReportBuilder(str(filepath)) as builder:
            builder.add_table(table, "Tab 1")
            builder.add_table(table, "Tab 2")
        assert openpyxl.load_workbook(filepath).sheetnames == ["Tab 1", "Tab 2"]

    def test_report_can_exceed_the_zip_size_limit(self, tmp_path, table, monkeypatch):
        filepath = tmp_path / "large.xlsx"
        monkeypatch.setattr(zipfile, "ZIP64_LIMIT", 32768)
        with ReportBuilder(str(filepath)) as builder:
            builder.add_table(pd.concat([table] * 500, ignore_index=True), "Tab 1")
        assert openpyxl.load_workbook(filepath)["Tab 1"]["B1001"].value == "b"

    def test_no_report_file_is_written_when_an_exception_is_raised_in_the_context(self, tmp_path, table):
        filepath = tmp_path / "report.xlsx"
        with pytest.raises(RuntimeError, match="interrupted"):
            with ReportBuilder(str(filepath)) as builder:
                builder.add_table(table, "Tab 1")
                raise RuntimeError("interrupted")
        assert not filepath.exists()


class TestReportBuilderInit:
    def test_non_xlsx_report_path_warns(self, tmp_path):
        with pytest.warns(UserWarning, match=r"\.xlsx"):
            ReportBuilder(tmp_path / "report.xls")


class TestReportBuilderClose:
    def test_close_can_be_repeated_after_a_failure_but_not_after_the_file_was_written(self, tmp_path, table):
        filepath = tmp_path / "output" / "report.xlsx"
        filepath.parent.mkdir()
        builder = ReportBuilder(filepath)
        builder.add_table(table, "Tab 1")
        with pytest.raises(ValueError, match="has not been built"):
            builder.close()
        builder.build()
        filepath.parent.rmdir()
        with pytest.raises(FileCreateError) as excinfo:
            builder.close()
        assert not any("open in Excel" in note for note in getattr(excinfo.value, "__notes__", ()))
        filepath.parent.mkdir()
        builder.close()
        assert openpyxl.load_workbook(filepath)["Tab 1"]["B3"].value == "b"
        assert builder.workbook is None
        with pytest.raises(ValueError, match="already been closed"):
            builder.close()

    def test_close_adds_note_when_file_is_locked(self, tmp_path, table, monkeypatch):
        builder = ReportBuilder(tmp_path / "report.xlsx")
        builder.add_table(table, "Tab 1")
        builder.build()

        def raise_permission_error():
            raise FileCreateError(PermissionError(13, "Permission denied"))

        monkeypatch.setattr(builder.workbook, "close", raise_permission_error)
        with pytest.raises(FileCreateError) as excinfo:
            builder.close()
        assert any("open in Excel" in note for note in excinfo.value.__notes__)


class TestReportBuilderAfterBuild:
    @pytest.mark.parametrize("closed", [False, True])
    def test_adding_a_tab_or_building_again_raises_value_error(self, tmp_path, table, closed):
        builder = ReportBuilder(tmp_path / "report.xlsx")
        builder.add_table(table, "Tab 1")
        builder.build()
        if closed:
            builder.close()
        with pytest.raises(ValueError, match="'Tab 2' cannot be added"):
            builder.add_table(table, "Tab 2")
        with pytest.raises(ValueError, match="'TOC' cannot be added"):
            builder.add_toc()
        with pytest.raises(ValueError, match="cannot be built again"):
            builder.build()


class TestReportBuilderTabOptions:
    @pytest.mark.parametrize("method", ["add_table", "add_report_table", "add_tab_writer", "add_toc_writer"])
    def test_tab_options_are_keyword_only_and_reach_the_toc_writer(self, tmp_path, table, method):
        arguments = {
            "add_table": (table, "Tab 1"),
            "add_report_table": (table, TableTemplate(sections={"All": {"tag": "^C"}}), "Tab 1"),
            "add_tab_writer": (TocWriter(), "Tab 1"),
            "add_toc_writer": (TocWriter(), "Tab 1"),
        }[method]
        builder = ReportBuilder(tmp_path / "report.xlsx")
        with pytest.raises(TypeError, match="positional"):
            getattr(builder, method)(*arguments, "Description")
        toc_writer = TocWriter()
        builder.add_toc_writer(toc_writer, "TOC")
        getattr(builder, method)(*arguments, tab_description="Description", tab_color="#ff0000", add_to_toc=False)
        builder.build()
        assert toc_writer.tab_descriptions["Tab 1"] == TabInfo("Description", "#ff0000", False)


class TestReportBuilderTabNames:
    @pytest.mark.parametrize("tab_name, match", [("Data", "already used"), ("data", "already used"), ("", "empty")])
    def test_duplicate_or_empty_tab_name_raises_value_error_when_added(self, tmp_path, table, tab_name, match):
        builder = ReportBuilder(str(tmp_path / "report.xlsx"))
        builder.add_table(table, "Data")
        with pytest.raises(ValueError, match=match):
            builder.add_table(table, tab_name)


class TestReportBuilderBuild:
    def test_build_raises_file_not_found_for_missing_directory_before_writing_tabs(self, tmp_path):
        builder = ReportBuilder(tmp_path / "missing" / "report.xlsx")
        builder.add_tab_writer(FailingWriter(), "Tab 1")
        with pytest.raises(FileNotFoundError, match="Output directory does not exist"):
            builder.build()
        assert builder.workbook is None

    @pytest.mark.parametrize("add_writer", [ReportBuilder.add_tab_writer, ReportBuilder.add_toc_writer])
    def test_a_failing_tab_is_named_in_the_error_and_no_file_is_written(self, tmp_path, table, add_writer):
        filepath = tmp_path / "report.xlsx"
        with pytest.raises(TypeError, match="unsupported value") as excinfo:
            with ReportBuilder(str(filepath)) as builder:
                builder.add_table(table, "Tab 1")
                add_writer(builder, FailingWriter(), "Broken tab")
        assert any("'Broken tab'" in note for note in excinfo.value.__notes__)
        assert not filepath.exists()

    def test_an_invalid_tab_color_is_named_with_its_tab(self, tmp_path, table):
        builder = ReportBuilder(str(tmp_path / "report.xlsx"))
        builder.add_table(table, "Tab 1", tab_color="light_blue")
        with pytest.raises(ValueError) as excinfo:
            builder.build()
        assert any("'Tab 1'" in note for note in excinfo.value.__notes__)

    def test_each_warning_names_its_tab(self, tmp_path, table):
        template = TableTemplate(sections={"S": {"tag": "^C", "format": "nope"}})
        with pytest.warns(TemplateWarning) as caught:
            with ReportBuilder(tmp_path / "report.xlsx") as builder:
                builder.add_report_table(table, template, "Tab 1")
                builder.add_report_table(table, template, "Tab 2")
        messages = [str(warning.message) for warning in caught]
        assert len(messages) == 2
        assert "'nope'" in messages[0] and "'Tab 1'" in messages[0]
        assert "'nope'" in messages[1] and "'Tab 2'" in messages[1]

    def test_template_warning_turned_into_an_error_stops_before_the_table_is_written(self, tmp_path):
        filepath = tmp_path / "report.xlsx"
        table = pd.DataFrame({"Text": ["a" * 32_768]})
        template = TableTemplate(sections={"S": {"tag": "^Text", "format": "nope"}})
        with warnings.catch_warnings():
            warnings.simplefilter("error", TemplateWarning)
            with pytest.raises(TemplateWarning, match="'Tab 1'") as excinfo:
                with ReportBuilder(filepath) as builder:
                    builder.add_report_table(table, template, "Tab 1")
        assert excinfo.value.__context__ is None
        assert not filepath.exists()

    @pytest.mark.parametrize("category", [UserWarning, FutureWarning])
    @pytest.mark.parametrize("action, expected", [("always", ["other"]), ("ignore", [])])
    def test_warnings_of_other_packages_are_not_changed(self, category, action, expected):
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always")
            warnings.filterwarnings(action, module=__name__)
            with _name_tab_in_warnings("Tab 1"):
                warnings.warn("other", category, stacklevel=1)
        assert [str(warning.message) for warning in caught] == expected

    def test_warnings_are_emitted_when_writing_the_tab_fails(self, tmp_path):
        table = pd.DataFrame({"Text": ["a" * 32_768]})
        template = TableTemplate(sections={"S": {"tag": "^Text", "format": "nope"}})
        builder = ReportBuilder(tmp_path / "report.xlsx")
        builder.add_report_table(table, template, "Tab 1")
        with pytest.warns(TemplateWarning, match="'Tab 1'"), pytest.raises(ValueError, match="32,767"):
            builder.build()


class TestReportBuilderTableValues:
    @pytest.mark.parametrize("log2, expected", [(False, ["inf", "-inf", 4]), (True, ["inf", None, 2])])
    def test_infinite_numbers_are_written_as_text_and_minus_infinity_is_blank_after_log2(
        self, tmp_path, log2, expected
    ):
        filepath = tmp_path / "report.xlsx"
        template = TableTemplate(sections={"Values": {"tag": "^Value", "log2": log2}})
        expected_warning = pytest.warns(TemplateWarning, match="negative") if log2 else contextlib.nullcontext()
        with expected_warning, ReportBuilder(str(filepath)) as builder:
            builder.add_report_table(pd.DataFrame({"Value": [np.inf, -np.inf, 4.0]}), template, "Tab 1")
        cells = [row[0] for row in openpyxl.load_workbook(filepath)["Tab 1"].iter_rows(min_row=2)]
        assert [cell.value for cell in cells] == expected

    @pytest.mark.parametrize(
        "table, match",
        [
            (pd.DataFrame({0: [1], 1: [2]}), "not text"),
            (pd.DataFrame({"Date": pd.to_datetime(["2026-01-01"]).tz_localize("UTC")}), "timezone"),
        ],
        ids=["non-string column names", "timezone"],
    )
    def test_add_table_rejects_non_string_column_names_and_timezones(self, tmp_path, table, match):
        filepath = tmp_path / "report.xlsx"
        with pytest.raises(TypeError, match=match):
            with ReportBuilder(str(filepath)) as builder:
                builder.add_table(table, "Tab 1")
        assert not filepath.exists()

    def test_add_table_names_repeated_columns_but_no_section(self, tmp_path):
        builder = ReportBuilder(tmp_path / "report.xlsx")
        builder.add_table(pd.DataFrame([[1, 2]], columns=["A", "A"]), "Tab 1")
        with pytest.raises(ValueError, match="'A'") as excinfo:
            builder.build()
        assert "section" not in str(excinfo.value)

    @pytest.mark.parametrize("use_report_table", [False, True])
    def test_adding_a_table_with_a_named_index_warns(self, tmp_path, table, use_report_table):
        table = table.set_index("C2")
        with pytest.warns(UserWarning, match="'C2'"):
            with ReportBuilder(str(tmp_path / "report.xlsx")) as builder:
                if use_report_table:
                    builder.add_report_table(table, TableTemplate(sections={"All": {"tag": "^C"}}), "Tab 1")
                else:
                    builder.add_table(table, "Tab 1")

    def test_add_table_writes_empty_and_newline_column_names(self, tmp_path):
        filepath = tmp_path / "report.xlsx"
        columns = ["", "\nNote", "Value"]
        with pytest.warns(UserWarning, match="empty header"):
            with ReportBuilder(str(filepath)) as builder:
                builder.add_table(pd.DataFrame({name: [1] for name in columns}), "Tab 1")
        worksheet = openpyxl.load_workbook(filepath)["Tab 1"]
        assert [cell.value or "" for cell in worksheet[1]] == columns


class TestTocWriter:
    @pytest.mark.parametrize(
        "toc_flags, expected_names",
        [
            ({"TOC": True, "Tab 1": True, "Hidden": False, "Tab 2": True}, ["TOC", "Tab 1", "Tab 2"]),
            ({"TOC": True, "Tab 1": True, "Tab 2": True, "Hidden": False}, ["TOC", "Tab 1", "Tab 2"]),
            ({"TOC": False, "Hidden": False}, []),
        ],
    )
    def test_toc_lists_only_tabs_added_to_the_toc_without_gaps(self, tmp_path, table, toc_flags, expected_names):
        filepath = tmp_path / "report.xlsx"
        with ReportBuilder(str(filepath)) as builder:
            for tab_name, add_to_toc in toc_flags.items():
                if tab_name == "TOC":
                    builder.add_toc_writer(TocWriter(), "TOC", add_to_toc=add_to_toc)
                else:
                    builder.add_table(table, tab_name, add_to_toc=add_to_toc)
        worksheet = openpyxl.load_workbook(filepath)["TOC"]
        bottom_row = len(expected_names) + 2
        names = [worksheet.cell(row, 1).value for row in range(2, bottom_row + 1)]
        assert names == [*expected_names, None]
        assert worksheet.cell(bottom_row, 1).border.top.style == "medium"

    def test_toc_description_starting_with_equals_sign_is_written_as_text(self, tmp_path, table):
        filepath = tmp_path / "report.xlsx"
        with ReportBuilder(str(filepath)) as builder:
            builder.add_toc()
            builder.add_table(table, "Tab 1", tab_description="=1+1")
        cell = openpyxl.load_workbook(filepath)["TOC"]["B2"]
        assert (cell.value, cell.data_type) == ("=1+1", "s")

    def test_toc_link_escapes_an_apostrophe_in_the_tab_name(self, tmp_path, table):
        filepath = tmp_path / "report.xlsx"
        with ReportBuilder(str(filepath)) as builder:
            builder.add_toc()
            builder.add_table(table, "Bob's data")
        assert openpyxl.load_workbook(filepath)["TOC"]["A2"].hyperlink.location == "'Bob''s data'!A1"

    def test_add_toc_uses_plural_heading_and_does_not_list_itself(self, tmp_path, table):
        filepath = tmp_path / "report.xlsx"
        with ReportBuilder(str(filepath)) as builder:
            builder.add_toc()
            builder.add_table(table, "Tab 1")
        worksheet = openpyxl.load_workbook(filepath)["TOC"]
        assert worksheet["A1"].value == "Table of contents"
        assert [worksheet.cell(row, 1).value for row in range(2, 4)] == ["Tab 1", None]


class TestWriteReport:
    def test_writes_single_tab_report_from_table_template(self, tmp_path, table):
        filepath = tmp_path / "report.xlsx"
        template = TableTemplate(sections={"One": {"tag": "^C1"}}, settings={"append_remaining_columns": False})
        table_match = xlsxreport.write_report(table, template, filepath, tab_name="Data")
        assert table_match == xlsxreport.match_columns(table, template)
        workbook = openpyxl.load_workbook(filepath)
        assert workbook.sheetnames == ["Data"]
        assert [cell.value for cell in workbook["Data"][1]] == ["C1"]

    def test_no_file_is_written_after_an_error(self, tmp_path):
        filepath = tmp_path / "report.xlsx"
        template = TableTemplate(sections={"All": {"tag": "^Text"}})
        with pytest.raises(ValueError, match="32,767"):
            xlsxreport.write_report(pd.DataFrame({"Text": ["a" * 32_768]}), template, filepath)
        assert not filepath.exists()

    @pytest.mark.parametrize("sections, append", [({"S": {"columns": ["Gone"]}}, True), ({}, False)])
    def test_template_that_selects_no_columns_raises_without_writing_a_file(self, tmp_path, table, sections, append):
        filepath = tmp_path / "report.xlsx"
        template = TableTemplate(sections=sections, settings={"append_remaining_columns": append})
        with pytest.raises(TemplateError):
            xlsxreport.write_report(table, template, filepath)
        assert not filepath.exists()


class TestRequireTableTemplate:
    @pytest.mark.parametrize("function", ["write_report", "match_columns", "add_report_table"])
    @pytest.mark.parametrize("wrong_template", ["maxquant.yaml", pathlib.Path("maxquant.yaml"), "swapped"])
    def test_anything_but_a_table_template_raises_type_error(self, tmp_path, table, function, wrong_template):
        filepath = tmp_path / "report.xlsx"
        arguments = (table, wrong_template)
        if wrong_template == "swapped":
            arguments = (TableTemplate(sections={"All": {"tag": "^C"}}), table)
        calls = {
            "write_report": lambda: xlsxreport.write_report(*arguments, filepath),
            "match_columns": lambda: xlsxreport.match_columns(*arguments),
            "add_report_table": lambda: ReportBuilder(filepath).add_report_table(*arguments, "Tab 1"),
        }
        with pytest.raises(TypeError, match=r"TableTemplate\.load\(get_template_path\(.*table is the first"):
            calls[function]()
        assert not filepath.exists()

    @pytest.mark.parametrize("function", ["write_report", "match_columns", "add_table", "add_report_table"])
    def test_anything_but_a_dataframe_raises_type_error(self, tmp_path, function):
        filepath = tmp_path / "report.xlsx"
        template = TableTemplate(sections={"All": {"tag": "^C"}})
        not_a_table = {"C1": [1, 2]}
        calls = {
            "write_report": lambda: xlsxreport.write_report(not_a_table, template, filepath),
            "match_columns": lambda: xlsxreport.match_columns(not_a_table, template),
            "add_table": lambda: ReportBuilder(filepath).add_table(not_a_table, "Tab 1"),
            "add_report_table": lambda: ReportBuilder(filepath).add_report_table(not_a_table, template, "Tab 1"),
        }
        with pytest.raises(TypeError, match="pandas DataFrame"):
            calls[function]()
        assert not filepath.exists()
