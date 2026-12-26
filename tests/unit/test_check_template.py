from __future__ import annotations

from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import pytest

from xlsxreport import TableTemplate, write_report
from xlsxreport.validate import IssueLevel, TemplateIssue, check_template

ERROR = IssueLevel.ERROR
WARNING = IssueLevel.WARNING


def write_template(tmp_path: Path, text: str) -> Path:
    path = tmp_path / "template.yaml"
    path.write_text(text, encoding="utf-8")
    return path


def issues_at(issues: list[TemplateIssue], level: IssueLevel, path: tuple) -> list[str]:
    return [issue.message for issue in issues if issue.level is level and issue.path == path]


class TestTemplateIssue:
    @pytest.mark.parametrize(
        "path, text",
        [(("sections", "A", "columns", 0), "ERROR sections.A.columns.0: Wrong."), ((), "ERROR Wrong.")],
    )
    def test_str_shows_level_path_and_message(self, path, text):
        assert str(TemplateIssue(ERROR, path, "Wrong.")) == text


class TestCheckTemplate:
    def test_valid_template_has_no_issues(self):
        document = {
            "sections": {"A": {"columns": ["a"]}, "B": {"tag": "Intensity", "log2": True}},
            "formats": {"bold": {"bold": True}},
            "conditional_formats": {"scale": {"type": "2_color_scale"}},
            "settings": {"freeze_cols": 2},
        }
        assert check_template(document) == []

    def test_empty_main_sections_count_as_missing(self):
        document = {
            "sections": None,
            "formats": None,
            "conditional_formats": None,
            "settings": None,
        }
        assert check_template(document) == []

    @pytest.mark.parametrize(
        "document, path, fragment",
        [
            (
                {"sections": {"A": {"columns": [1]}}},
                ("sections", "A", "columns", 0),
                "must be of string type",
            ),
            (
                {"sections": {1: {"columns": ["a"]}}},
                ("sections", 1),
                "Section names must be text",
            ),
            (
                {"sections": {"A": ["a"]}},
                ("sections", "A"),
                "must be a mapping of section parameters, but it is a list",
            ),
            (
                {"sections": {"A": None}},
                ("sections", "A"),
                "must be a mapping of section parameters, but it is empty",
            ),
            ({"sections": ["a"]}, ("sections",), "'sections' must be a mapping"),
            (
                {"sections": {"A": {"columns": ["a"], "supheader_fromat": "x"}}},
                ("sections", "A", "supheader_fromat"),
                "Did you mean 'supheader_format'?",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "hide_section": True}}},
                ("sections", "A", "hide_section"),
                "Use 'hidden' instead",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "hidden": "yes"}}},
                ("sections", "A", "hidden"),
                "must be of boolean type",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "min_section_width": -1}}},
                ("sections", "A", "min_section_width"),
                "min value is 0",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "column_width": 90}}},
                ("sections", "A", "column_width"),
                "must be of dict type",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "column_width": {"a": -1}}}},
                ("sections", "A", "column_width", "a"),
                "min value is 0",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "log2": True}}},
                ("sections", "A", "log2"),
                "not allowed in a standard section",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "labels": ["x"]}}},
                ("sections", "A"),
                "needs 'columns' (standard section)",
            ),
            (
                {"sections": {"A": {"tag": " ("}}},
                ("sections", "A", "tag"),
                "not a valid regular expression",
            ),
            (
                {"sections": {"A": {"tag": " (", "labels": ["x"]}}},
                ("sections", "A", "tag"),
                "not a valid regular expression",
            ),
            (
                {"settings": {"freeze_cols": "two"}},
                ("settings", "freeze_cols"),
                "must be of integer type",
            ),
            ({"settings": {1: True}}, ("settings", 1), "Setting names must be text"),
            (
                {"settings": {"evaluate_log2_transformation": True}},
                ("settings", "evaluate_log2_transformation"),
                "set 'log2: false'",
            ),
            ({"formats": {"bold": "yes"}}, ("formats", "bold"), "must be a mapping"),
            ({"formats": {1: {"bold": True}}}, ("formats", 1), "Format names must be text"),
            (
                {"conditional_formats": {"bad": "red"}},
                ("conditional_formats", "bad"),
                "The conditional format 'bad' must be a mapping",
            ),
            (
                {"formats": {"bad": {"border": "thin"}}},
                ("formats", "bad"),
                "prevents writing the report",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "header_format": {"border": "thin"}}}},
                ("sections", "A", "header_format"),
                "prevents writing the report",
            ),
            (
                {"sections": {"A": {"tag": "a", "supheader_format": {"border": "thin"}}}},
                ("sections", "A", "supheader_format"),
                "prevents writing the report",
            ),
            (
                {"formats": {"bad": {"bg_color": "not_a_color"}}},
                ("formats", "bad"),
                "Invalid color value",
            ),
            (
                {"formats": {"bad": {1: "red"}}},
                ("formats", "bad"),
                "prevents writing the report",
            ),
            (
                {"conditional_formats": {"bad": {"type": "2_color_scale", "max_type": "percentil"}}},
                ("conditional_formats", "bad"),
                "invalid max_type 'percentil'",
            ),
            (
                {"conditional_formats": {"bad": {"type": "3_color_scale", "mid_type": "min"}}},
                ("conditional_formats", "bad"),
                "invalid mid_type 'min'",
            ),
            (
                {"conditional_formats": {"bad": {"type": "data_bar", "min_type": "max"}}},
                ("conditional_formats", "bad"),
                "invalid min_type 'max'",
            ),
            (
                {
                    "conditional_formats": {
                        "bad": {"type": "cell", "criteria": ">", "value": 1, "format": {"bg_color": "red"}}
                    }
                },
                ("conditional_formats", "bad"),
                "not supported yet",
            ),
            (
                {"conditional_formats": {"bad": {"type": ["cell"]}}},
                ("conditional_formats", "bad"),
                "prevents writing the report",
            ),
            (
                {"formats": {"bad": {"font_name": ["Arial"]}}},
                ("formats", "bad"),
                "cannot be lists or mappings",
            ),
            (
                {"formats": {"bad": {"valign": ["top"]}}},
                ("formats", "bad"),
                "cannot be lists or mappings",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "header_format": {"align": ["center"]}}}},
                ("sections", "A", "header_format"),
                "cannot be lists or mappings",
            ),
            (
                {"conditional_formats": {"bad": {"type": "2_color_scale", "min_type": None}}},
                ("conditional_formats", "bad"),
                "invalid min_type None",
            ),
            (
                {"conditional_formats": {"bad": {"type": "3_color_scale", "mid_type": None}}},
                ("conditional_formats", "bad"),
                "invalid mid_type None",
            ),
            (
                {"conditional_formats": {"bad": {"type": "data_bar", "bar_color": [1]}}},
                ("conditional_formats", "bad"),
                "prevents writing the report",
            ),
        ],
    )
    def test_reports_error_at_the_path_of_the_parameter(self, document, path, fragment):
        messages = issues_at(check_template(document), ERROR, path)
        assert any(fragment in message for message in messages), messages

    def test_valid_icon_set_has_no_issues(self, tmp_path):
        document = {
            "sections": {"A": {"columns": ["a"], "column_conditional_format": {"a": "icons"}}},
            "conditional_formats": {"icons": {"type": "icon_set", "icon_style": "3_traffic_lights"}},
        }
        assert check_template(document) == []
        report = tmp_path / "report.xlsx"
        write_report(pd.DataFrame({"a": [1, 2, 3]}), TableTemplate.from_dict(document), report)
        sheet = openpyxl.load_workbook(report).active
        assert len(sheet.conditional_formatting) == 1

    def test_unused_mid_type_and_empty_data_bar_bounds_are_accepted(self):
        document = {
            "conditional_formats": {
                "scale": {"type": "2_color_scale", "mid_type": "min"},
                "bar": {"type": "data_bar", "min_type": None, "max_type": None},
                "empty_fmt": {"type": "2_color_scale", "format": {}},
            }
        }
        assert check_template(document) == []

    def test_unsupported_conditional_format_is_ignored_in_write_report(self, tmp_path):
        with pytest.warns(UserWarning, match="not supported"):
            template = TableTemplate(
                sections={"A": {"columns": ["a"], "column_conditional_format": {"a": "unsupported"}}},
                conditional_formats={"unsupported": {"type": "cell"}},
            )
        report = tmp_path / "report.xlsx"
        write_report(pd.DataFrame({"a": [1, 2]}), template, report)
        sheet = openpyxl.load_workbook(report).active
        assert len(sheet.conditional_formatting) == 0

    def test_literal_tag_of_a_comparison_section_is_not_a_regex(self):
        document = {"sections": {"A": {"tag": " vs (", "columns": ["x"]}}}
        assert check_template(document) == []

    def test_suggestion_only_names_parameters_of_the_section_kind(self):
        issues = check_template({"sections": {"A": {"columns": ["a"], "log_2": True}}})
        messages = issues_at(issues, ERROR, ("sections", "A", "log_2"))
        assert messages == ["Unknown parameter 'log_2'."]

    @pytest.mark.parametrize(
        "document, path, fragment",
        [
            (
                {"settings": {"freeze_colz": 1}},
                ("settings", "freeze_colz"),
                "Unknown setting",
            ),
            (
                {"settings": {"evaluate_log2_transformation": False}},
                ("settings", "evaluate_log2_transformation"),
                "deprecated and has no effect",
            ),
            ({"groups": {}}, ("groups",), "used 'groups' for 'sections'"),
            ({"args": {}}, ("args",), "used 'args' for 'settings'"),
            ({"extra": {}}, ("extra",), "Unknown top-level key 'extra' is ignored."),
            (
                {"sections": {"A": {"columns": ["a"], "format": "flot"}}, "formats": {"float": {}}},
                ("sections", "A", "format"),
                "The format 'flot' is not defined in 'formats'. Did you mean 'float'?",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "column_conditional_format": {"a": "cf"}}}},
                ("sections", "A", "column_conditional_format", "a"),
                "conditional format 'cf'",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "column_format": {"a": ["float", "bold"]}}}},
                ("sections", "A", "column_format", "a"),
                "The format ['float', 'bold']",
            ),
            (
                {"sections": {"A": {"columns": ["a"], "supheader": "Title"}}},
                ("sections", "A", "supheader"),
                "'write_supheader' is not set",
            ),
            (
                {"sections": {"A": {"tag": " vs ", "columns": ["P"], "supheader": "Title"}}},
                ("sections", "A", "supheader"),
                "no effect in a comparison section",
            ),
            (
                {
                    "sections": {"A": {"columns": ["Q-value"], "column_format": {"Q-valu": "float"}}},
                    "formats": {"float": {}},
                },
                ("sections", "A", "column_format", "Q-valu"),
                "Did you mean 'Q-value'?",
            ),
            (
                {
                    "sections": {
                        "A": {"tag": " vs ", "columns": ["P"], "column_conditional_format": {"P a vs b": "cf"}}
                    },
                    "conditional_formats": {"cf": {"type": "data_bar"}},
                },
                ("sections", "A", "column_conditional_format", "P a vs b"),
                "not in the 'columns'",
            ),
            (
                {"sections": {"A": {"columns": ["Name"], "column_width": {"Nam": 90}}}},
                ("sections", "A", "column_width", "Nam"),
                "Did you mean 'Name'?",
            ),
            (
                {"formats": {"bad": {"bold": "no", "align": None}}},
                ("formats", "bad"),
                "whole format is ignored",
            ),
            (
                {"conditional_formats": {"bad": {"type": "unknown_type"}}},
                ("conditional_formats", "bad"),
                "Unknown value 'unknown_type' for parameter 'type'",
            ),
            (
                {"conditional_formats": {"bad": {"type": "2_color_scale", "foo": 1}}},
                ("conditional_formats", "bad"),
                "Unknown parameter 'foo'",
            ),
            (
                {"conditional_formats": {"bad": {"type": "cell"}}},
                ("conditional_formats", "bad"),
                "not supported and will be ignored",
            ),
            (
                {"formats": {"bad": {"rotation": 100}}},
                ("formats", "bad"),
                "outside range",
            ),
        ],
    )
    def test_reports_warning_at_the_path_of_the_parameter(self, document, path, fragment):
        issues = check_template(document)
        assert any(fragment in message for message in issues_at(issues, WARNING, path))
        assert not any(issue.level is ERROR for issue in issues)

    def test_accepts_supheader_without_effect_on_purpose_and_unknown_columns_of_a_tag_section(self):
        document = {
            "sections": {"A": {"tag": "^x", "supheader": "Title", "column_format": {"x 1": "float"}}},
            "formats": {"float": {}},
            "settings": {"write_supheader": False},
        }
        assert check_template(document) == []

    @pytest.mark.parametrize("values", [pd.Index(["a"]), np.array(["a", "b"])], ids=["Index", "array"])
    @pytest.mark.parametrize("param, section", [("columns", {}), ("labels", {"tag": "x"})])
    def test_suggests_a_list_for_pandas_and_numpy_values(self, values, param, section):
        issues = check_template({"sections": {"A": {**section, param: values}}})
        messages = issues_at(issues, ERROR, ("sections", "A", param))
        assert len(messages) == 1
        assert "list(...)" in messages[0]

    @pytest.mark.parametrize(
        "place, path",
        [
            (lambda fmt: {"formats": {"F": fmt}}, ("formats", "F")),
            (
                lambda fmt: {"sections": {"A": {"columns": ["a"], "header_format": fmt}}},
                ("sections", "A", "header_format"),
            ),
            (
                lambda fmt: {"sections": {"A": {"tag": "a", "supheader_format": fmt}}},
                ("sections", "A", "supheader_format"),
            ),
        ],
        ids=["formats", "header_format", "supheader_format"],
    )
    @pytest.mark.parametrize(
        "description, fragments",
        [
            ({"colr": "red", "bold": True}, ["Unknown property 'colr'. Did you mean 'color'?"]),
            ({"valign": "center"}, ["Invalid value 'center' for property 'valign'. Did you mean 'vcenter'?"]),
            ({"bold": "no"}, ["Invalid value 'no' for property 'bold'"]),
            ({"underline": 3, "border": -1}, ["for property 'underline'", "for property 'border'"]),
            ({"locked": False, "size": 9, "diag_type": 1}, []),
            ({"align": "Centre", "valign": "VCENTRE", "border": True, "bold": 1, "underline": None}, []),
            ({"align": "vcenter"}, []),
        ],
    )
    def test_names_wrong_properties_in_every_place(self, place, path, description, fragments):
        issues = check_template(place(description))
        messages = issues_at(issues, WARNING, path)
        assert len(issues) == len(messages) == len(fragments)
        assert all(fragment in message for fragment, message in zip(fragments, messages, strict=True))

    def test_checks_a_table_template_like_its_document(self):
        template = TableTemplate(sections={"A": {"columns": ["a"], "format": "missing"}})
        template.sections["A"]["columns"].append(1)
        issues = check_template(template)
        assert {issue.level for issue in issues} == {ERROR, WARNING}
        assert issues == check_template(template.to_dict())

    def test_raises_file_not_found_for_missing_file(self, tmp_path):
        with pytest.raises(FileNotFoundError):
            check_template(tmp_path / "missing.yaml")

    def test_raises_type_error_for_list(self):
        with pytest.raises(TypeError):
            check_template(["sections"])


class TestCheckTemplateFile:
    @pytest.mark.parametrize(
        "text, fragment",
        [
            ("sections: [unclosed", "Invalid YAML at line 1"),
            ("sections:\n  A: b: c\n", "in this line or in a line above: `A: b: c`"),
            ("a: 1\n---\nb: 2\n", "expected a single document in the stream"),
            ("- a\n- b\n", "must be a mapping"),
            ("", "but it is empty"),
        ],
    )
    def test_reports_error_for_unreadable_or_non_mapping_file(self, tmp_path, text, fragment):
        issues = check_template(write_template(tmp_path, text))
        assert any(issue.level is ERROR and fragment in issue.message for issue in issues), issues

    @pytest.mark.parametrize(
        "text, fragments",
        [
            ("sections:\n  A: \x00\n", ["line 2, column 6", "U+0000", "text file"]),
            ("sections:\n  A: 2026-02-30\n", ["date", "quotes"]),
        ],
        ids=["control character", "impossible date"],
    )
    def test_reports_unreadable_character_and_invalid_date(self, tmp_path, text, fragments):
        [issue] = check_template(write_template(tmp_path, text))
        assert issue.level is ERROR
        assert issue.path == ()
        assert all(fragment in issue.message for fragment in fragments), issue.message

    def test_syntax_error_names_location_and_line_before_parser_message(self, tmp_path):
        text = "sections:\n  A:\n    width: 3\n     format: x\n"
        [issue] = check_template(write_template(tmp_path, text))
        parts = ["line 4", "wrong indentation", "format: x", "mapping values are not allowed", "not checked"]
        positions = [issue.message.find(part) for part in parts]
        assert -1 not in positions
        assert positions == sorted(positions)

    def test_syntax_error_shortens_long_line(self, tmp_path):
        text = "\t".join(f"Column {number}" for number in range(500)) + "\n"
        [issue] = check_template(write_template(tmp_path, text))
        assert "Column 0" in issue.message
        assert "Column 499" not in issue.message
        assert len(issue.message) < 500

    @pytest.mark.parametrize(
        "text, path, fragment",
        [
            ("sections: {}\nsections: {}\n", ("sections",), "lines 1, 2"),
            ("sections: {}\nsections: {}\nsections: {}\n", ("sections",), "lines 1, 2, 3"),
            (
                "sections:\n  A:\n    columns: [a]\n  A:\n    columns: [b]\n",
                ("sections", "A"),
                "lines 2, 4",
            ),
            (
                "sections:\n  A:\n    columns: [a]\n    format: x\n    format: y\n",
                ("sections", "A", "format"),
                "lines 4, 5",
            ),
        ],
    )
    def test_reports_duplicate_keys_at_their_path(self, tmp_path, text, path, fragment):
        issues = check_template(write_template(tmp_path, text))
        messages = issues_at(issues, ERROR, path)
        assert any("defined more than once" in m and fragment in m for m in messages), issues
