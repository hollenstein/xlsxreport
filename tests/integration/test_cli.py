from __future__ import annotations

import datetime
import io
import json
import os
import shutil
import stat
import subprocess
import sys
from collections.abc import Callable
from pathlib import Path
from typing import NamedTuple

import openpyxl
import pandas as pd
import pytest
import xlsxwriter
import xlsxwriter.exceptions
import yaml

import xlsxreport
import xlsxreport.appdir
from xlsxreport import TableTemplate, match_columns, template_reference
from xlsxreport.exceptions import TemplateWarning
from xlsxreport.schemas import DEFAULT_SETTINGS, SectionCategory, identify_section_category
from xlsxreport.scripts import _app
from xlsxreport.scripts.cli import main
from xlsxreport.scripts.init_template import STARTER_TEMPLATE
from xlsxreport.validate import IssueLevel, TemplateIssue, check_template

TESTDATA = Path(__file__).parent / "testdata"
TABLE = TESTDATA / "table.tsv"
TEMPLATE = TESTDATA / "quantification_template.yaml"
BUNDLED_TEMPLATES = ["fragpipe.yaml", "maxquant.yaml"]
BUNDLED_TEMPLATE_DIR = Path(xlsxreport.__file__).parent / "default_templates"


class CliResult(NamedTuple):
    exit_code: int
    stdout: str
    stderr: str


@pytest.fixture(autouse=True)
def appdir(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    appdir = tmp_path / "appdir"
    monkeypatch.setattr(xlsxreport.appdir, "locate_appdir", lambda: str(appdir))
    return appdir


@pytest.fixture()
def table(tmp_path: Path) -> Path:
    return Path(shutil.copy(TABLE, tmp_path / TABLE.name))


@pytest.fixture()
def run_cli(capsys: pytest.CaptureFixture[str], monkeypatch: pytest.MonkeyPatch) -> Callable[..., CliResult]:
    monkeypatch.delenv("FORCE_COLOR", raising=False)
    monkeypatch.setenv("NO_COLOR", "1")
    monkeypatch.setattr(_app.app.console, "no_color", True)
    monkeypatch.setattr(_app.app.error_console, "no_color", True)

    def _run(*args: str | Path) -> CliResult:
        capsys.readouterr()
        exit_code = main([str(arg) for arg in args])
        captured = capsys.readouterr()
        return CliResult(exit_code, captured.out, captured.err)

    return _run


def read_report(path: Path) -> tuple[list[str], int]:
    with open(path, "rb") as file:
        workbook = openpyxl.load_workbook(file)
    return workbook.sheetnames, workbook.active.max_column


class TestCompileCommand:
    @pytest.mark.parametrize(
        "filename, report_name",
        [("table.tsv", "table.report.xlsx"), ("table", "table.report.xlsx")],
    )
    def test_writes_report_sheet_in_the_input_directory(self, run_cli, tmp_path, filename, report_name):
        input_table = Path(shutil.copy(TABLE, tmp_path / filename))
        result = run_cli("compile", input_table, TEMPLATE)
        assert result.exit_code == 0, result.stderr
        assert read_report(tmp_path / report_name)[0] == ["Report"]

    @pytest.mark.parametrize("option, deprecated", [("-o", False), ("--outpath", True)])
    def test_writes_report_to_a_path_relative_to_the_current_directory(
        self, run_cli, table, tmp_path, monkeypatch, option, deprecated
    ):
        (tmp_path / "out").mkdir()
        monkeypatch.chdir(tmp_path)
        result = run_cli("compile", table, TEMPLATE, option, "out/custom.xlsx")
        assert result.exit_code == 0, result.stderr
        assert read_report(tmp_path / "out" / "custom.xlsx")[0] == ["Report"]
        assert ("`--outpath` option of `xlsxreport compile` is deprecated" in result.stderr) == deprecated

    @pytest.mark.parametrize(
        "outfile, exit_code, message",
        [
            ("missing/custom.xlsx", 2, "Output directory does not exist"),
            ("missing/", 2, "is a directory"),
            (".", 2, "is a directory"),
        ],
    )
    def test_unusable_outfile_fails_with_message(
        self, run_cli, table, tmp_path, monkeypatch, outfile, exit_code, message
    ):
        monkeypatch.chdir(tmp_path)
        result = run_cli("compile", table, TEMPLATE, "-o", outfile)
        assert result.exit_code == exit_code
        assert message in result.stderr

    def test_missing_table_exits_with_2(self, run_cli, tmp_path):
        result = run_cli("compile", tmp_path / "missing.tsv", TEMPLATE)
        assert result.exit_code == 2
        assert "missing.tsv" in result.stderr

    def test_unknown_option_exits_with_2(self, run_cli, table):
        result = run_cli("compile", table, TEMPLATE, "--unknown")
        assert result.exit_code == 2
        assert "--unknown" in result.stderr

    def test_missing_template_exits_with_2(self, run_cli, table):
        result = run_cli("compile", table, "missing.yaml")
        assert result.exit_code == 2
        assert "missing.yaml" in result.stderr

    def test_reveal_opens_the_report(self, run_cli, table, monkeypatch):
        launches = []
        report = table.parent / "table.report.xlsx"
        monkeypatch.setattr(_app, "open_path", lambda path: launches.append(Path(path)))
        result = run_cli("compile", table, TEMPLATE, "--reveal")
        assert result.exit_code == 0, result.stderr
        assert launches == [report]

    @pytest.mark.parametrize("options, sep", [([], ","), (["-s", "\t"], "\t")])
    def test_csv_file_is_read_with_comma_unless_sep_is_given(self, run_cli, tmp_path, options, sep):
        csv_table = tmp_path / "table.csv"
        pd.read_csv(TABLE, sep="\t").to_csv(csv_table, sep=sep, index=False)
        result = run_cli("compile", csv_table, TEMPLATE, *options)
        assert result.exit_code == 0, result.stderr
        assert read_report(tmp_path / "table.report.xlsx") == (["Report"], 32)

    def test_invalid_template_exits_with_1_before_reading_the_table(self, run_cli, tmp_path):
        empty_table = tmp_path / "table.tsv"
        empty_table.write_text("", encoding="utf-8")
        bad_template = tmp_path / "bad.yaml"
        bad_template.write_text("sections:\n  ids:\n    columns: [Protein ID]\n    widht: 10\n", encoding="utf-8")
        result = run_cli("compile", empty_table, bad_template)
        assert (result.exit_code, result.stdout) == (1, "")
        assert "widht" in result.stderr
        assert not (tmp_path / "table.report.xlsx").exists()

    def test_rows_with_more_fields_than_the_header_exit_with_1(self, run_cli, tmp_path):
        wide_table = tmp_path / "table.csv"
        wide_table.write_text("ID,Value A,Value B\n1,3,5,7\n2,3,5,8\n", encoding="utf-8")
        template = tmp_path / "template.yaml"
        template.write_text("sections: {all: {columns: [ID, Value A, Value B]}}\n", encoding="utf-8")
        result = run_cli("compile", wide_table, template)
        assert (result.exit_code, result.stdout) == (1, "")
        assert "--sep" in result.stderr
        assert not (tmp_path / "table.report.xlsx").exists()

    @pytest.mark.parametrize(
        "content, options, messages",
        [
            ("sections: {ids: {columns: [ID]}}\n", ["--sep", ";"], ["--sep", "validate"]),
            (
                "sections: {ids: {columns: [Unknown]}}\nsettings: {append_remaining_columns: true}\n",
                [],
                ["--sep", "validate"],
            ),
            (STARTER_TEMPLATE.read_text(encoding="utf-8"), [], ["no sections"]),
            ("sections: {ids: {columns: [ID, ID]}}\n", [], ["'ID'"]),
            ("sections: {names: {tag: ^Name, log2: true}}\n", [], ["'Name'"]),
        ],
        ids=["wrong separator", "only remaining columns", "starter template", "column selected twice", "log2 of text"],
    )
    def test_template_that_does_not_fit_exits_with_1_without_report(
        self, run_cli, tmp_path, content, options, messages
    ):
        (tmp_path / "table.csv").write_text("ID,Name\n1,a\n", encoding="utf-8")
        (tmp_path / "template.yaml").write_text(content, encoding="utf-8")
        result = run_cli("compile", tmp_path / "table.csv", tmp_path / "template.yaml", *options)
        assert (result.exit_code, result.stdout) == (1, "")
        assert all(message in result.stderr for message in messages)
        assert not (tmp_path / "table.report.xlsx").exists()

    @pytest.mark.parametrize(
        "sections, exit_code, names_missing_column, has_sep_hint",
        [
            ("{ids: {columns: [ID]}, taken: {tag: ^ID}}", 0, False, False),
            ("{ids: {columns: [ID, Extras]}, taken: {tag: ^ID}}", 1, True, False),
            ("{ids: {columns: [Gone]}}", 1, False, True),
        ],
        ids=["complete", "missing column", "no match"],
    )
    def test_require_all_writes_no_report_if_something_is_missing(
        self, run_cli, tmp_path, sections, exit_code, names_missing_column, has_sep_hint
    ):
        (tmp_path / "table.csv").write_text("ID,Extra\n1,2\n", encoding="utf-8")
        template = tmp_path / "template.yaml"
        template.write_text(f"sections: {sections}\n", encoding="utf-8")
        result = run_cli("compile", tmp_path / "table.csv", template, "--require-all")
        assert result.exit_code == exit_code
        assert (tmp_path / "table.report.xlsx").exists() is (exit_code == 0)
        assert bool(result.stdout) is (exit_code == 0)
        assert ("'Extras' (did you mean 'Extra'?)" in result.stderr) is names_missing_column
        assert ("--sep" in result.stderr) is has_sep_hint

    def test_template_without_sections_can_append_all_columns(self, run_cli, tmp_path):
        (tmp_path / "table.csv").write_text("ID,Value\n1,2\n", encoding="utf-8")
        template = tmp_path / "template.yaml"
        template.write_text("sections: {}\nsettings: {append_remaining_columns: true}\n", encoding="utf-8")
        result = run_cli("compile", tmp_path / "table.csv", template)
        assert (result.exit_code, result.stderr) == (0, "")
        assert read_report(tmp_path / "table.report.xlsx") == (["Report"], 2)
        result = run_cli("validate", template, "--table", tmp_path / "table.csv", "--strict")
        assert result.exit_code == 0, result.stdout

    def test_identifiers_are_written_unchanged(self, run_cli, tmp_path):
        table = tmp_path / "table.tsv"
        table.write_text("ID\tClone\tCount\n007\t2310009E13\t7\nNA\t1E5\t8\n", encoding="utf-8")
        template = tmp_path / "template.yaml"
        template.write_text("sections: {all: {columns: [ID, Clone, Count]}}\n", encoding="utf-8")
        result = run_cli("compile", table, template)
        assert result.exit_code == 0, result.stderr
        report = pd.read_excel(tmp_path / "table.report.xlsx", header=None, dtype=object, keep_default_na=False)
        assert report.to_numpy().tolist()[-2:] == [["007", "2310009E13", 7], ["", "1E5", 8]]

    @pytest.mark.parametrize("value", ["", "NA"])
    def test_log2_accepts_a_column_without_values(self, run_cli, tmp_path, value):
        table = tmp_path / "table.tsv"
        table.write_text(f"ID\tIntensity\nA\t{value}\nB\t{value}\n", encoding="utf-8")
        template = tmp_path / "template.yaml"
        template.write_text("sections: {values: {tag: Intensity, log2: true}}\n", encoding="utf-8")
        result = run_cli("compile", table, template)
        assert result.exit_code == 0, result.stderr

    @pytest.mark.filterwarnings("default::UserWarning")
    def test_warnings_are_printed_to_stderr_without_source_lines(self, run_cli, tmp_path):
        (tmp_path / "table.csv").write_text("ID\n1\n", encoding="utf-8")
        template = tmp_path / "template.yaml"
        template.write_text(
            "sections: {ids: {columns: [ID], format: missing}}\nsettings: {unknown: 1}\n", encoding="utf-8"
        )
        result = run_cli("compile", tmp_path / "table.csv", template)
        assert result.exit_code == 0, result.stderr
        lines = result.stderr.splitlines()
        assert len(lines) == 2
        assert all(line.startswith("Warning: ") for line in lines)
        assert "unknown" in lines[0]
        assert "missing" in lines[1]

    @pytest.mark.filterwarnings("default::UserWarning")
    @pytest.mark.parametrize(
        "formats",
        [
            "formats: {used: {colr: red}}",
            "conditional_formats: {used: {type: 2_color_scale, colr: red}}",
            "conditional_formats: {used: {type: icon_set}}",
        ],
        ids=["format", "conditional format", "icon_set without icon_style"],
    )
    def test_template_warning_is_reported_once(self, run_cli, tmp_path, formats):
        (tmp_path / "table.csv").write_text("ID\n1\n", encoding="utf-8")
        param = "conditional_format" if formats.startswith("conditional") else "format"
        template = tmp_path / "template.yaml"
        template.write_text(f"sections: {{ids: {{columns: [ID], {param}: used}}}}\n{formats}\n", encoding="utf-8")
        result = run_cli("compile", tmp_path / "table.csv", template, "--json")
        assert result.exit_code == 0, result.stderr
        messages = json.loads(result.stdout)["warnings"]
        assert len(messages) == 1
        assert "conditional_format()" not in messages[0]
        assert result.stderr == f"Warning: {messages[0]}\n"

    @pytest.mark.filterwarnings("default::UserWarning")
    @pytest.mark.parametrize(
        "table_text, template_text, message",
        [
            ("X A,A X\n1,2\n", "sections: {values: {tag: X, remove_tag: true}}\n", "header"),
            (
                'X\n"1,5"\n"2,5"\n',
                "sections: {values: {tag: X, conditional_format: scale}}\n"
                "conditional_formats: {scale: {type: 2_color_scale}}\n",
                "decimal comma",
            ),
        ],
        ids=["repeated header", "decimal commas"],
    )
    def test_warning_that_only_occurs_while_writing_is_reported(
        self, run_cli, tmp_path, table_text, template_text, message
    ):
        (tmp_path / "table.csv").write_text(table_text, encoding="utf-8")
        template = tmp_path / "template.yaml"
        template.write_text(template_text, encoding="utf-8")
        result = run_cli("compile", tmp_path / "table.csv", template, "--json")
        assert result.exit_code == 0, result.stderr
        messages = json.loads(result.stdout)["warnings"]
        assert len(messages) == 1
        assert message in messages[0]
        assert result.stderr == f"Warning: {messages[0]}\n"

    @pytest.mark.filterwarnings("default::UserWarning")
    def test_warnings_are_printed_if_no_report_is_written(self, run_cli, table, tmp_path):
        template = tmp_path / "template.yaml"
        template.write_text("sections: {ids: {columns: [Gone]}}\nsettings: {unknown: 1}\n", encoding="utf-8")
        result = run_cli("compile", table, template, "--json")
        assert (result.exit_code, result.stdout) == (1, "")
        assert result.stderr.startswith("Warning: ")
        assert "unknown" in result.stderr.splitlines()[0]

    def test_no_report_file_is_written_when_writing_the_report_fails(self, run_cli, tmp_path):
        long_table = tmp_path / "table.tsv"
        pd.DataFrame({"Protein ID": ["a" * 32_768]}).to_csv(long_table, sep="\t", index=False)
        result = run_cli("compile", long_table, TEMPLATE)
        assert result.exit_code == 1
        assert "'Report'" in result.stderr
        assert not (tmp_path / "table.report.xlsx").exists()

    def test_file_create_error_exits_with_1(self, run_cli, table, tmp_path):
        report = tmp_path / "readonly.xlsx"
        report.write_bytes(b"existing")
        report.chmod(stat.S_IREAD)
        try:
            if sys.platform != "win32" and os.geteuid() == 0:
                pytest.skip("root ignores read-only file permissions")
            result = run_cli("compile", table, TEMPLATE, "-o", report)
            assert result.exit_code == 1
            assert "readonly.xlsx" in result.stderr
            assert "Excel" in result.stderr
            assert report.read_bytes() == b"existing"
        finally:
            report.chmod(stat.S_IREAD | stat.S_IWRITE)

    @pytest.mark.parametrize(
        "error, message",
        [
            (xlsxwriter.exceptions.FileSizeError("use_zip64"), "too large"),
            (xlsxwriter.exceptions.XlsxFileError("other problem"), "other problem"),
        ],
    )
    def test_other_file_errors_exit_with_1(self, run_cli, table, monkeypatch, error, message):
        real_close = xlsxwriter.Workbook.close

        def fail_close(self):
            # Skip the in-memory workbooks created during template validation.
            if self.filename and not hasattr(self.filename, "write"):
                raise error
            return real_close(self)

        monkeypatch.setattr(xlsxwriter.Workbook, "close", fail_close)
        result = run_cli("compile", table, TEMPLATE)
        assert result.exit_code == 1
        assert message in result.stderr
        assert "use_zip64" not in result.stderr

    def test_template_that_is_not_utf8_exits_with_1(self, run_cli, table, tmp_path):
        binary_template = tmp_path / "binary.yaml"
        binary_template.write_bytes(b"\xff\xfe")
        result = run_cli("compile", table, binary_template)
        assert result.exit_code == 1
        assert "binary.yaml" in result.stderr

    def test_nrows_writes_only_first_rows_to_preview_file(self, run_cli, table):
        existing_report = table.parent / "table.report.xlsx"
        existing_report.write_bytes(b"existing")
        result = run_cli("compile", table, TEMPLATE, "--nrows", "2")
        assert result.exit_code == 0, result.stderr
        assert existing_report.read_bytes() == b"existing"
        preview = table.parent / "table.preview.xlsx"
        with open(preview, "rb") as file:
            workbook = openpyxl.load_workbook(file)
        assert workbook["Report"].max_row == 4

    def test_nrows_with_outfile_writes_to_given_path(self, run_cli, table, tmp_path):
        outfile = tmp_path / "custom.xlsx"
        result = run_cli("compile", table, TEMPLATE, "--nrows", "2", "-o", outfile)
        assert result.exit_code == 0, result.stderr
        assert outfile.exists()
        assert not (table.parent / "table.preview.xlsx").exists()

    @pytest.mark.parametrize("nrows", ["0", "-1"])
    def test_nrows_rejects_non_positive_values(self, run_cli, table, nrows):
        result = run_cli("compile", table, TEMPLATE, "--nrows", nrows)
        assert result.exit_code == 2

    def test_prints_summary_line_matching_table_and_template(self, run_cli, tmp_path):
        small_table = tmp_path / "small.csv"
        small_table.write_text("Protein ID,Intensity A,Extra\np1,1,2\n", encoding="utf-8")
        small_template = tmp_path / "small.yaml"
        small_template.write_text(
            "sections:\n"
            "  ids: {columns: [Protein ID, Missing]}\n"
            "  values: {tag: ^Intensity}\n"
            "  empty: {columns: [Gone1, Gone2]}\n",
            encoding="utf-8",
        )
        result = run_cli("compile", small_table, small_template)
        assert result.exit_code == 0, result.stderr
        summary = "Wrote 1 row. Matched 2 sections with 2 columns. Not found: 3 template columns."
        lines = result.stdout.splitlines()
        assert f"Report file:   {(tmp_path / 'small.report.xlsx').as_posix()}" in lines
        assert f"{summary} Not written: 1 table column." in lines
        assert lines[-3:-1] == ["  Section ids: 'Missing'", "  Section empty: 'Gone1', 'Gone2'"]
        assert lines[-1].startswith("Empty sections: 1 of 3: 'empty'.")

        with small_template.open("a", encoding="utf-8") as file:
            file.write("settings: {append_remaining_columns: true}\n")
        result = run_cli("compile", small_table, small_template)
        assert f"{summary} Appended as hidden columns: 1 table column." in result.stdout.splitlines()

    @pytest.mark.parametrize("options, suffix, rows", [([], "report", 2), (["--nrows", "1"], "preview", 1)])
    def test_json_holds_the_report_and_the_same_match_as_validate(self, run_cli, tmp_path, options, suffix, rows):
        table = tmp_path / "table.csv"
        table.write_text("ID,Value\n1,2\n3,4\n", encoding="utf-8")
        template = tmp_path / "template.yaml"
        template.write_text("sections: {ids: {columns: [ID]}, empty: {tag: ^Gone}}\n", encoding="utf-8")
        result = run_cli("compile", table, template, "--json", *options)
        assert (result.exit_code, result.stderr) == (0, "")
        report_path = tmp_path / f"table.{suffix}.xlsx"
        assert report_path.exists()
        validated = json.loads(run_cli("validate", template, "--table", table, "--json").stdout)
        assert json.loads(result.stdout) == {
            "report": {"path": report_path.as_posix(), "rows": rows, "preview": bool(options)},
            "table_match": validated["table_match"],
            "warnings": [],
        }

    def test_finds_template_by_name_in_the_appdir(self, run_cli, table, appdir, monkeypatch):
        appdir.mkdir()
        shutil.copy(TEMPLATE, appdir)
        monkeypatch.chdir(table.parent)
        result = run_cli("compile", table, TEMPLATE.name)
        assert result.exit_code == 0, result.stderr
        assert read_report(table.parent / "table.report.xlsx")[0] == ["Report"]


class TestValidateCommand:
    @pytest.mark.parametrize("template_name", BUNDLED_TEMPLATES)
    @pytest.mark.parametrize("options", [[], ["--strict"]])
    def test_bundled_template_is_valid(self, run_cli, template_name, options):
        result = run_cli("validate", template_name, *options)
        assert result.exit_code == 0, result.stdout
        assert "Template is valid" in result.stdout

    def test_only_a_usable_template_gets_a_hint_to_compare_a_table(self, run_cli, tmp_path):
        broken = tmp_path / "broken.yaml"
        broken.write_text("sections: [unclosed", encoding="utf-8")
        assert "--table" in run_cli("validate", TEMPLATE).stdout
        assert "--table" not in run_cli("validate", broken).stdout

    def test_missing_template_exits_with_2(self, run_cli):
        result = run_cli("validate", "missing.yaml")
        assert result.exit_code == 2
        assert "missing.yaml" in result.stderr

    @pytest.mark.parametrize("options", [[], ["--strict"]])
    def test_template_with_errors_exits_with_1(self, run_cli, tmp_path, options):
        bad_template = tmp_path / "broken.yaml"
        bad_template.write_text("sections: [unclosed", encoding="utf-8")
        result = run_cli("validate", bad_template, *options)
        assert result.exit_code == 1
        assert "Invalid YAML at line 1" in result.stdout

    @pytest.mark.parametrize("options, exit_code", [([], 0), (["--strict"], 1)])
    def test_warnings_exit_with_1_only_with_strict(self, run_cli, tmp_path, options, exit_code):
        warning_template = tmp_path / "old.yaml"
        warning_template.write_text("groups: {}\n", encoding="utf-8")
        result = run_cli("validate", warning_template, *options)
        assert result.exit_code == exit_code
        assert "used 'groups' for 'sections'" in result.stdout

    def test_template_that_is_not_utf8_exits_with_1(self, run_cli, tmp_path):
        (tmp_path / "binary.yaml").write_bytes(b"\xff\xfe")
        result = run_cli("validate", tmp_path / "binary.yaml")
        assert result.exit_code == 1
        assert "binary.yaml" in result.stderr

    def test_unreadable_character_exits_with_1_without_traceback(self, run_cli, tmp_path):
        bad_template = tmp_path / "broken.yaml"
        bad_template.write_text("sections:\n  A: \x00\n", encoding="utf-8")
        result = run_cli("validate", bad_template)
        assert (result.exit_code, result.stderr) == (1, "")
        assert "Invalid YAML at line 2, column 6" in result.stdout

    @pytest.mark.parametrize(
        "content, level, exit_code",
        [("sections: {}\n", None, 0), ("groups: {}\n", "warning", 0), ("sections: [unclosed", "error", 1)],
    )
    def test_json_holds_only_the_issues_without_table(self, run_cli, tmp_path, content, level, exit_code):
        template = tmp_path / "template.yaml"
        template.write_text(content, encoding="utf-8")
        result = run_cli("validate", template, "--json")
        assert result.exit_code == exit_code
        output = json.loads(result.stdout)
        assert list(output) == ["issues", "table_match"]
        assert [issue["level"] for issue in output["issues"]] == ([level] if level else [])
        assert all(list(issue) == ["level", "path", "message"] for issue in output["issues"])
        assert output["table_match"] is None


class TestValidateCommandWithTable:
    @pytest.fixture()
    def fit_table(self, tmp_path: Path) -> Path:
        path = tmp_path / "fit.csv"
        path.write_text("Protein ID,Intensity A,Extra\nsecret,1,2\n", encoding="utf-8")
        return path

    @pytest.fixture()
    def fit_template(self, tmp_path: Path) -> Path:
        path = tmp_path / "fit.yaml"
        path.write_text(
            "sections:\n"
            "  ids: {columns: [Protein ID, Protein IDs, Unknown]}\n"
            "  values: {tag: ^Intensity |^Protein, remove_tag: true, column_format: {A: int}}\n"
            "formats: {int: {num_format: '0'}}\n"
            "groups: {}\n",
            encoding="utf-8",
        )
        return path

    def test_shows_the_text_of_the_match(self, run_cli, fit_template, fit_table):
        result = run_cli("validate", fit_template, "--table", fit_table)
        assert result.exit_code == 0, result.stderr
        with pytest.warns(TemplateWarning, match="groups"):
            template = TableTemplate.load(fit_template)
        assert result.stdout.endswith(f"\n{match_columns(pd.read_csv(fit_table), template)}\n")
        assert "secret" not in result.stdout

    @pytest.mark.parametrize("extra_count, has_hint", [(5, False), (6, True)])
    def test_shortened_unused_columns_hint_at_json(self, run_cli, tmp_path, extra_count, has_hint):
        template = tmp_path / "template.yaml"
        template.write_text("sections: {ids: {columns: [ID]}}\n", encoding="utf-8")
        table = tmp_path / "table.csv"
        columns = ["ID", *(f"Extra {i}" for i in range(extra_count))]
        table.write_text(",".join(columns) + "\n", encoding="utf-8")
        result = run_cli("validate", template, "--table", table)
        assert result.exit_code == 0, result.stderr
        assert ("--json" in result.stdout) is has_hint

    def test_empty_section_does_not_fail_with_strict(self, run_cli, tmp_path, fit_table):
        template = tmp_path / "empty.yaml"
        template.write_text("sections: {ids: {columns: [Protein ID]}, empty: {tag: ^Gone}}\n", encoding="utf-8")
        result = run_cli("validate", template, "--table", fit_table, "--strict")
        assert result.exit_code == 0, result.stderr
        assert "'^Gone'" in result.stdout

    def test_json_holds_issues_and_table_match(self, run_cli, fit_template, fit_table):
        result = run_cli("validate", fit_template, "--table", fit_table, "--json")
        assert result.exit_code == 0, result.stderr
        output = json.loads(result.stdout)
        assert [issue["path"] for issue in output["issues"]] == [["groups"]]
        assert output["table_match"] == {
            "sections": [
                {
                    "name": "ids",
                    "kind": "standard section",
                    "tag": "",
                    "matched": [{"name": "Protein ID", "header": "Protein ID", "supheader": ""}],
                    "unmatched": [
                        {"name": "Protein IDs", "similar_columns": ["Protein ID"], "comparison": ""},
                        {"name": "Unknown", "similar_columns": [], "comparison": ""},
                    ],
                    "taken": [],
                    "unused_keys": [],
                },
                {
                    "name": "values",
                    "kind": "tag section",
                    "tag": "^Intensity |^Protein",
                    "matched": [{"name": "Intensity A", "header": "A", "supheader": ""}],
                    "unmatched": [],
                    "taken": [{"name": "Protein ID", "section": "ids"}],
                    "unused_keys": [{"parameter": "column_format", "name": "A"}],
                },
            ],
            "unused_columns": ["Extra"],
            "unused_columns_appended": False,
            "is_complete": False,
            "warnings": [],
        }

    def test_template_warning_is_reported_once(self, run_cli, fit_template, fit_table):
        result = run_cli("validate", fit_template, "--table", fit_table)
        assert (result.stdout + result.stderr).count("used 'groups' for 'sections'") == 1

    @pytest.mark.parametrize("options, exit_code", [([], 0), (["--strict"], 1)])
    def test_template_that_matches_no_column_gives_a_table_warning(
        self, run_cli, tmp_path, fit_table, options, exit_code
    ):
        template = tmp_path / "other.yaml"
        template.write_text("sections: {ids: {columns: [Unknown]}}\n", encoding="utf-8")
        result = run_cli("validate", template, "--table", fit_table, *options)
        assert result.exit_code == exit_code
        assert "WARNING" in result.stdout
        result = run_cli("validate", template, "--table", fit_table, "--json", *options)
        assert result.exit_code == exit_code
        output = json.loads(result.stdout)
        assert output["issues"] == []
        assert len(output["table_match"]["warnings"]) == 1

    @pytest.mark.parametrize("columns, exit_code", [("[Protein ID]", 0), ("[Protein ID, Gone]", 1)])
    def test_require_all_exits_with_1_if_something_is_missing(self, run_cli, tmp_path, fit_table, columns, exit_code):
        template = tmp_path / "template.yaml"
        template.write_text(f"sections: {{ids: {{columns: {columns}}}}}\n", encoding="utf-8")
        args = ["validate", template, "--table", fit_table, "--require-all"]
        result = run_cli(*args)
        assert result.exit_code == exit_code
        assert ("--require-all" in result.stdout) is bool(exit_code)
        assert result.stdout.count("Template columns not in the table") == exit_code
        result = run_cli(*args, "--json")
        assert result.exit_code == exit_code
        assert json.loads(result.stdout)["table_match"]["is_complete"] is not bool(exit_code)

    def test_table_is_not_read_if_the_template_has_errors(self, run_cli, tmp_path):
        (tmp_path / "empty.tsv").write_text("", encoding="utf-8")
        (tmp_path / "broken.yaml").write_text("sections: [unclosed", encoding="utf-8")
        args = ["validate", tmp_path / "broken.yaml", "--table", tmp_path / "empty.tsv"]
        result = run_cli(*args)
        assert (result.exit_code, result.stderr) == (1, "")
        assert "Invalid YAML at line 1" in result.stdout
        assert "not compared" in result.stdout
        result = run_cli(*args, "--json")
        assert (result.exit_code, result.stderr) == (1, "")
        output = json.loads(result.stdout)
        assert [issue["level"] for issue in output["issues"]] == ["error"]
        assert output["table_match"] is None

    def test_section_with_the_same_column_twice_exits_with_1(self, run_cli, tmp_path, fit_table):
        template = tmp_path / "twice.yaml"
        template.write_text("sections: {ids: {columns: [Extra, Extra]}}\n", encoding="utf-8")
        result = run_cli("validate", template, "--table", fit_table)
        assert result.exit_code == 1
        assert "'Extra'" in result.stderr

    def test_sep_is_used_for_the_table(self, run_cli, tmp_path, fit_template):
        table = tmp_path / "semicolon.csv"
        table.write_text("Protein ID;Extra\n", encoding="utf-8")
        result = run_cli("validate", fit_template, "--table", table, "--sep", ";")
        assert result.exit_code == 0, result.stderr
        assert "Protein ID -> Protein ID" in result.stdout

    @pytest.mark.parametrize("options", [["--sep", ";"], ["--require-all"]])
    def test_table_options_without_table_exit_with_2(self, run_cli, fit_template, options):
        result = run_cli("validate", fit_template, *options)
        assert result.exit_code == 2
        assert "--table" in result.stderr


class TestInspectCommand:
    @pytest.fixture()
    def small_table(self, tmp_path: Path) -> Path:
        path = tmp_path / "small.tsv"
        path.write_text("Protein ID\tScore\nsecret\t1.5\nsecret\t\n", encoding="utf-8")
        return path

    def test_lists_columns_without_cell_values(self, run_cli, small_table):
        result = run_cli("inspect", small_table)
        assert result.exit_code == 0, result.stderr
        protein_line, score_line = result.stdout.splitlines()[-2:]
        assert protein_line.split()[1:] == ["0", "Protein", "ID"]
        assert score_line.split() == ["float64", "1", "Score"]
        assert "Number of rows: 2" in result.stdout
        assert "secret" not in result.stdout

    def test_json_holds_only_the_rows_and_columns(self, run_cli, small_table):
        result = run_cli("inspect", small_table, "--json")
        assert result.exit_code == 0, result.stderr
        output = json.loads(result.stdout)
        assert list(output) == ["rows", "columns"]
        assert output["rows"] == 2
        assert [list(column) for column in output["columns"]] == [["name", "dtype", "missing"]] * 2
        assert output["columns"][1] == {"name": "Score", "dtype": "float64", "missing": 1}
        assert "secret" not in result.stdout

    @pytest.mark.parametrize(
        "filename, content, options",
        [
            ("table.csv", "a,b\n1,2\n", []),
            ("table.CSV", "a,b\n1,2\n", []),
            ("table.txt", "a\tb\n1\t2\n", []),
            ("table.csv", "a;b\n1;2\n", ["--sep", ";"]),
            ("table.txt", "a, b\n1, 2\n", ["-s", ", "]),
        ],
    )
    def test_separator_depends_on_file_extension_unless_sep_is_given(
        self, run_cli, tmp_path, filename, content, options
    ):
        table = tmp_path / filename
        table.write_text(content, encoding="utf-8")
        result = run_cli("inspect", table, "--json", *options)
        assert result.exit_code == 0, result.stderr
        assert [column["name"] for column in json.loads(result.stdout)["columns"]] == ["a", "b"]

    @pytest.mark.parametrize(
        "filename, content, message",
        [
            ("empty.tsv", b"", "is empty"),
            ("excel.xlsx", b"PK\x03\x04\x9c", "UTF-8"),
            ("ragged.tsv", b"a\tb\n1\t2\n1\t2\t3\n", "--sep"),
            ("wide.csv", b"ID,Value A,Value B\n1,3,5,7\n2,3,5,8\n", "more fields than the header"),
            ("row_names.csv", b"ID,Value\nx,1,NA\ny,2,NA\n", "more fields than the header"),
            ("broken.zip", b"not a zip file", "could not be read"),
        ],
    )
    def test_unreadable_table_exits_with_1(self, run_cli, tmp_path, filename, content, message):
        (tmp_path / filename).write_bytes(content)
        result = run_cli("inspect", tmp_path / filename, "--json")
        assert result.exit_code == 1
        assert result.stdout == ""
        assert filename in result.stderr
        assert message in result.stderr

    def test_separator_at_the_end_of_rows_does_not_shift_the_values(self, run_cli, tmp_path):
        table = tmp_path / "trailing.csv"
        table.write_text("a,b\nx,1,\ny,2,\n", encoding="utf-8")
        result = run_cli("inspect", table, "--json")
        assert result.exit_code == 0, result.stderr
        columns = json.loads(result.stdout)["columns"]
        assert [column["name"] for column in columns] == ["a", "b"]
        assert columns[1]["dtype"] == "int64"

    @pytest.mark.parametrize(
        "values, dtype",
        [
            (["007", "8"], "text"),
            (["007", "NA"], "text"),
            (["0", "0.5"], "float64"),
            (["1234567890123456", "1"], "text"),
            (["12345678901234567890", "1"], "text"),
            (["1234567890123456789012345", "NA"], "text"),
            (["123456789012345", "1"], "int64"),
            (["0.12345678901234567", "1"], "float64"),
            (["1E5", "2310009E13"], "text"),
            (["1e5", "2"], "text"),
            (["1E-05", "1", "0.05"], "float64"),
            (["1.2E+08", "3E+08"], "float64"),
            (["5E8", "5.1E8"], "float64"),
            (["5E8", "3E+08"], "float64"),
            (["NA", ""], "float64"),
        ],
    )
    @pytest.mark.parametrize("sep", ["\t", ", "])
    def test_only_columns_with_identifiers_stay_text(self, run_cli, tmp_path, values, dtype, sep):
        table = tmp_path / "ids.tsv"
        table.write_text("".join(f"{value}{sep}x\n" for value in ["ID", *values]), encoding="utf-8")
        result = run_cli("inspect", table, "--json", "--sep", sep)
        assert result.exit_code == 0, result.stderr
        text_dtype = str(pd.read_csv(io.StringIO("a\nx\n"))["a"].dtype)
        column = json.loads(result.stdout)["columns"][0]
        assert column["dtype"] == (text_dtype if dtype == "text" else dtype)

    @pytest.mark.parametrize("name", ["missing.tsv", "."])
    def test_missing_table_or_directory_exits_with_2(self, run_cli, tmp_path, name):
        assert run_cli("inspect", tmp_path / name).exit_code == 2

    @pytest.mark.parametrize("sep", ["", "\n", "((("])
    def test_unusable_separator_exits_with_2(self, run_cli, small_table, sep):
        result = run_cli("inspect", small_table, "--sep", sep)
        assert result.exit_code == 2
        assert "--sep" in result.stderr


class TestReferenceCommand:
    def test_prints_all_parameters(self, run_cli):
        result = run_cli("reference")
        assert result.exit_code == 0, result.stderr
        for param in template_reference():
            assert param.name in result.stdout
            assert param.description in result.stdout

    def test_parameter_name_prints_each_meaning_of_only_this_parameter(self, run_cli):
        result = run_cli("reference", "tag")
        assert result.exit_code == 0, result.stderr
        headings = [line for line in result.stdout.splitlines() if line and not line.startswith(" ")]
        assert headings == ["tag (tag section)", "tag (label tag section)", "tag (comparison section)"]

    @pytest.mark.parametrize(
        "name, headings",
        [
            ("bg_color", ["bg_color (format property)"]),
            ("supheader", ["supheader (all sections)", "supheader (special format name)"]),
            ("data_bar", ["data_bar (conditional format type)"]),
            ("bar_color", ["bar_color (conditional format parameter)"]),
        ],
    )
    def test_format_names_are_described(self, run_cli, name, headings):
        result = run_cli("reference", name)
        assert result.exit_code == 0, result.stderr
        assert [line for line in result.stdout.splitlines() if line and not line.startswith(" ")] == headings

    def test_json_holds_only_the_parameters(self, run_cli):
        result = run_cli("reference", "log2", "--json")
        assert result.exit_code == 0, result.stderr
        output = json.loads(result.stdout)
        assert list(output) == ["parameters"]
        (param,) = output["parameters"]
        assert param.pop("description")
        assert param == {
            "name": "log2",
            "area": "sections",
            "section_kinds": ["tag section", "label tag section"],
            "type": "boolean",
            "required": False,
            "default": False,
        }

    def test_unknown_parameter_exits_with_2_and_suggests_a_name(self, run_cli):
        result = run_cli("reference", "colum_width", "--json")
        assert result.exit_code == 2
        assert result.stdout == ""
        assert "'column_width'" in result.stderr


class TestAppdirCommand:
    def test_prints_the_appdir(self, run_cli, appdir):
        appdir.mkdir()
        result = run_cli("appdir")
        assert result.exit_code == 0
        assert result.stdout.strip() == appdir.as_posix()
        assert "`xlsxreport appdir` is deprecated" in result.stderr

    def test_setup_copies_the_bundled_templates_into_an_empty_appdir(self, run_cli, appdir):
        result = run_cli("appdir", "--setup")
        assert result.exit_code == 0, result.stderr
        assert sorted(path.name for path in appdir.iterdir()) == BUNDLED_TEMPLATES

    @pytest.mark.parametrize("options, overwritten", [([], False), (["--overwrite"], True)])
    def test_setup_overwrites_existing_templates_only_with_overwrite(self, run_cli, appdir, options, overwritten):
        appdir.mkdir()
        edited_template = appdir / BUNDLED_TEMPLATES[0]
        edited_template.write_text("edited", encoding="utf-8")
        result = run_cli("appdir", "--setup", *options)
        assert result.exit_code == 0, result.stderr
        assert (edited_template.read_text(encoding="utf-8") != "edited") == overwritten

    def test_reveal_with_missing_appdir_exits_with_1(self, run_cli, appdir):
        result = run_cli("appdir", "--reveal")
        assert result.exit_code == 1
        assert appdir.as_posix() in result.stderr


class TestTemplatesListCommand:
    def test_lists_bundled_templates(self, run_cli):
        result = run_cli("templates", "list")
        assert result.exit_code == 0, result.stderr
        assert result.stdout.splitlines() == [f"{name}  bundled" for name in BUNDLED_TEMPLATES]

    def test_lists_user_templates_and_notes_overridden_bundled_ones(self, run_cli, appdir):
        appdir.mkdir()
        shutil.copy(TEMPLATE, appdir / BUNDLED_TEMPLATES[0])
        shutil.copy(TEMPLATE, appdir / "custom.yaml")
        result = run_cli("templates", "list")
        assert result.exit_code == 0, result.stderr
        assert result.stdout.splitlines() == [
            "custom.yaml  user",
            f"{BUNDLED_TEMPLATES[0]}  user (overrides bundled)",
            f"{BUNDLED_TEMPLATES[1]}  bundled",
        ]

    def test_lists_templates_as_json(self, run_cli, appdir):
        appdir.mkdir()
        shutil.copy(TEMPLATE, appdir / BUNDLED_TEMPLATES[0])
        result = run_cli("templates", "list", "--json")
        assert result.exit_code == 0, result.stderr
        output = json.loads(result.stdout)
        assert list(output) == ["templates"]
        assert [list(entry) for entry in output["templates"]] == [
            ["name", "path", "source", "overrides_bundled"]
        ] * len(BUNDLED_TEMPLATES)
        assert output["templates"] == [
            {
                "name": BUNDLED_TEMPLATES[0],
                "path": (appdir / BUNDLED_TEMPLATES[0]).as_posix(),
                "source": "user",
                "overrides_bundled": True,
            },
            {
                "name": BUNDLED_TEMPLATES[1],
                "path": (BUNDLED_TEMPLATE_DIR / BUNDLED_TEMPLATES[1]).as_posix(),
                "source": "bundled",
                "overrides_bundled": False,
            },
        ]


class TestTemplatesAddCommand:
    def test_adds_new_template_and_creates_appdir(self, run_cli, appdir):
        result = run_cli("templates", "add", TEMPLATE)
        assert result.exit_code == 0, result.stderr
        assert (appdir / TEMPLATE.name).read_bytes() == TEMPLATE.read_bytes()

    @pytest.mark.parametrize("options, exit_code", [([], 2), (["--overwrite"], 0)])
    def test_existing_file_is_replaced_only_with_overwrite(self, run_cli, appdir, options, exit_code):
        appdir.mkdir()
        target = appdir / TEMPLATE.name
        target.write_text("edited", encoding="utf-8")
        result = run_cli("templates", "add", TEMPLATE, *options)
        assert result.exit_code == exit_code
        assert (target.read_text(encoding="utf-8") != "edited") == bool(options)

    def test_missing_file_exits_with_2(self, run_cli, tmp_path, appdir):
        result = run_cli("templates", "add", tmp_path / "missing.yaml")
        assert result.exit_code == 2
        assert "missing.yaml" in result.stderr
        assert not appdir.exists()

    def test_wrong_extension_exits_with_2(self, run_cli, tmp_path, appdir):
        file = tmp_path / "template.txt"
        file.write_text("sections: {}\n", encoding="utf-8")
        result = run_cli("templates", "add", file)
        assert result.exit_code == 2
        assert "lowercase" in result.stderr
        assert not appdir.exists()

    def test_copying_onto_itself_exits_with_2(self, run_cli, appdir):
        appdir.mkdir()
        file = Path(shutil.copy(TEMPLATE, appdir / "custom.yaml"))
        result = run_cli("templates", "add", file)
        assert result.exit_code == 2
        assert "cannot be copied onto itself" in result.stderr
        assert file.read_bytes() == TEMPLATE.read_bytes()

    def test_template_with_errors_exits_with_1_without_changing_existing(self, run_cli, tmp_path, appdir):
        bad = tmp_path / "bad.yaml"
        bad.write_text("sections: [unclosed", encoding="utf-8")
        appdir.mkdir()
        existing = appdir / "bad.yaml"
        existing.write_text("existing", encoding="utf-8")
        result = run_cli("templates", "add", bad, "--overwrite")
        assert result.exit_code == 1
        assert "Invalid YAML at line 1" in result.stdout
        assert existing.read_text(encoding="utf-8") == "existing"

    def test_readonly_target_exits_with_1(self, run_cli, appdir):
        appdir.mkdir()
        target = appdir / TEMPLATE.name
        target.write_bytes(b"existing")
        target.chmod(stat.S_IREAD)
        try:
            if sys.platform != "win32" and os.geteuid() == 0:
                pytest.skip("root ignores read-only file permissions")
            result = run_cli("templates", "add", TEMPLATE, "--overwrite")
            assert result.exit_code == 1
            assert target.name in result.stderr
            assert target.read_bytes() == b"existing"
        finally:
            target.chmod(stat.S_IREAD | stat.S_IWRITE)

    def test_non_utf8_template_exits_with_1(self, run_cli, tmp_path, appdir):
        binary = tmp_path / "binary.yaml"
        binary.write_bytes(b"\xff\xfe")
        result = run_cli("templates", "add", binary)
        assert result.exit_code == 1
        assert "binary.yaml" in result.stderr
        assert not appdir.exists()

    def test_template_with_warnings_is_added(self, run_cli, tmp_path, appdir):
        warning_template = tmp_path / "warn.yaml"
        warning_template.write_text("groups: {}\n", encoding="utf-8")
        result = run_cli("templates", "add", warning_template)
        assert result.exit_code == 0, result.stderr
        assert "used 'groups' for 'sections'" in result.stdout
        assert (appdir / "warn.yaml").read_bytes() == warning_template.read_bytes()


class TestInitCommand:
    def test_writes_valid_starter_template_with_default_settings_and_supheaders(self, run_cli, tmp_path, monkeypatch):
        monkeypatch.chdir(tmp_path)
        result = run_cli("init")
        assert result.exit_code == 0, result.stderr
        target = tmp_path / "template.yaml"
        assert target.is_file()
        assert check_template(target) == []
        document = yaml.safe_load(target.read_text(encoding="utf-8"))
        assert document["settings"] == DEFAULT_SETTINGS | {"write_supheader": True}

    def test_starter_section_examples_are_valid_when_uncommented(self, run_cli, tmp_path, monkeypatch):
        monkeypatch.chdir(tmp_path)
        assert run_cli("init").exit_code == 0
        lines = (tmp_path / "template.yaml").read_text(encoding="utf-8").splitlines()
        uncommented = [line.replace("  # ", "  ", 1) if line.startswith("  # ") else line for line in lines]
        target = tmp_path / "uncommented.yaml"
        target.write_text("\n".join(uncommented) + "\n", encoding="utf-8")
        assert check_template(target) == []
        document = yaml.safe_load(target.read_text(encoding="utf-8"))
        categories = {identify_section_category(section) for section in document["sections"].values()}
        assert categories == {
            SectionCategory.STANDARD,
            SectionCategory.TAG,
            SectionCategory.LABEL_TAG,
            SectionCategory.COMPARISON,
        }

    def test_starter_template_is_not_in_templates_list(self, run_cli):
        result = run_cli("templates", "list", "--json")
        assert result.exit_code == 0, result.stderr
        names = [entry["name"] for entry in json.loads(result.stdout)["templates"]]
        assert "starter_template.yaml" not in names

    @pytest.mark.parametrize("source_kind", ["bundled", "user", "path"])
    def test_from_copies_template_byte_for_byte(self, run_cli, tmp_path, appdir, monkeypatch, source_kind):
        monkeypatch.chdir(tmp_path)
        if source_kind == "bundled":
            arg: str | Path = "maxquant.yaml"
            expected = (BUNDLED_TEMPLATE_DIR / "maxquant.yaml").read_bytes()
        elif source_kind == "user":
            appdir.mkdir()
            user_file = appdir / "mine.yaml"
            expected = b"# user comment\nsections: {}\n"
            user_file.write_bytes(expected)
            arg = "mine.yaml"
        else:
            source_file = tmp_path / "source.yaml"
            expected = b"# local comment\r\nsections: {}\r\n"
            source_file.write_bytes(expected)
            arg = source_file

        result = run_cli("init", "--from", arg)
        assert result.exit_code == 0, result.stderr
        assert (tmp_path / "template.yaml").read_bytes() == expected

    def test_from_rejects_source_that_is_not_utf8(self, run_cli, tmp_path):
        source = tmp_path / "source.yaml"
        source.write_bytes("# Größe\nsections: {}\n".encode("cp1252"))
        target = tmp_path / "template.yaml"
        result = run_cli("init", "--from", source, "-o", target)
        assert result.exit_code == 1
        assert "UTF-8" in result.stderr
        assert not target.exists()

    def test_outfile_writes_to_given_path(self, run_cli, tmp_path):
        target = tmp_path / "custom.yaml"
        result = run_cli("init", "-o", target)
        assert result.exit_code == 0, result.stderr
        assert target.is_file()

    @pytest.mark.parametrize(
        "outfile, message",
        [
            ("missing/template.yaml", "Output directory does not exist"),
            ("missing/", "is a directory"),
        ],
    )
    def test_unusable_outfile_exits_with_2(self, run_cli, tmp_path, monkeypatch, outfile, message):
        monkeypatch.chdir(tmp_path)
        result = run_cli("init", "-o", outfile)
        assert result.exit_code == 2
        assert message in result.stderr

    def test_existing_file_requires_overwrite(self, run_cli, tmp_path, monkeypatch):
        monkeypatch.chdir(tmp_path)
        target = tmp_path / "template.yaml"
        target.write_text("existing", encoding="utf-8")

        refused = run_cli("init")
        assert refused.exit_code == 2
        assert "--overwrite" in refused.stderr
        assert target.read_text(encoding="utf-8") == "existing"

        replaced = run_cli("init", "--overwrite")
        assert replaced.exit_code == 0, replaced.stderr
        assert check_template(target) == []

    def test_missing_from_template_exits_with_2(self, run_cli, tmp_path, monkeypatch):
        monkeypatch.chdir(tmp_path)
        result = run_cli("init", "--from", "missing.yaml")
        assert result.exit_code == 2
        assert "--from" in result.stderr
        assert "missing.yaml" in result.stderr
        assert not (tmp_path / "template.yaml").exists()

    def test_unwritable_target_exits_with_1(self, run_cli, tmp_path, monkeypatch):
        monkeypatch.chdir(tmp_path)
        target = tmp_path / "template.yaml"
        target.write_text("existing", encoding="utf-8")
        target.chmod(stat.S_IREAD)
        try:
            if sys.platform != "win32" and os.geteuid() == 0:
                pytest.skip("root ignores read-only file permissions")
            result = run_cli("init", "--overwrite")
            assert result.exit_code == 1
            assert target.name in result.stderr
            assert target.read_text(encoding="utf-8") == "existing"
        finally:
            target.chmod(stat.S_IREAD | stat.S_IWRITE)

    def test_copying_onto_itself_exits_with_2(self, run_cli, tmp_path, monkeypatch):
        monkeypatch.chdir(tmp_path)
        source = tmp_path / "template.yaml"
        source.write_text("# keep\nsections: {}\n", encoding="utf-8")
        result = run_cli("init", "--from", source, "--overwrite")
        assert result.exit_code == 2
        assert "same file" in result.stderr
        assert source.read_text(encoding="utf-8") == "# keep\nsections: {}\n"


class TestTemplatesDirCommand:
    @pytest.mark.parametrize("options, created, launched", [([], False, []), (["--reveal"], True, [True])])
    def test_prints_appdir_and_creates_only_with_reveal(self, run_cli, appdir, monkeypatch, options, created, launched):
        launches = []
        monkeypatch.setattr(_app, "open_path", lambda path: launches.append(Path(path) == appdir))
        result = run_cli("templates", "dir", *options)
        assert result.exit_code == 0, result.stderr
        assert result.stdout.strip() == appdir.as_posix()
        assert appdir.is_dir() == created
        assert launches == launched


class TestVersionOption:
    def test_prints_the_installed_version(self, run_cli):
        result = run_cli("--version")
        assert result.exit_code == 0, result.stderr
        assert result.stdout.strip() == xlsxreport.__version__


class TestCliSharedBehavior:
    @pytest.mark.parametrize(
        "args",
        [
            ["--help"],
            ["-h"],
            ["compile", "--help"],
            ["init", "--help"],
            ["inspect", "--help"],
            ["reference", "--help"],
            ["validate", "--help"],
            ["templates", "--help"],
            ["templates", "list", "--help"],
            ["templates", "add", "--help"],
            ["templates", "dir", "--help"],
            ["appdir", "--help"],
        ],
    )
    def test_help_exits_with_0(self, run_cli, args):
        result = run_cli(*args)
        assert result.exit_code == 0, result.stderr
        assert "Usage:" in result.stdout

    @pytest.mark.parametrize("args", [[], ["templates"]])
    def test_missing_subcommand_exits_with_0(self, run_cli, args):
        result = run_cli(*args)
        assert result.exit_code == 0, result.stderr
        assert "Usage:" in result.stdout

    @pytest.mark.parametrize("args", [["compile", TABLE], ["validate"], ["init", "--from"]])
    @pytest.mark.parametrize(
        "name, suggestion",
        [("maxquant", "'maxquant.yaml'"), ("my_templat.yaml", "'my_template.yaml'"), ("other.yaml", None)],
    )
    def test_missing_template_suggests_a_similar_name(
        self, run_cli, tmp_path, appdir, monkeypatch, args, name, suggestion
    ):
        monkeypatch.chdir(tmp_path)
        appdir.mkdir()
        shutil.copy(TEMPLATE, appdir / "my_template.yaml")
        result = run_cli(*args, name)
        assert result.exit_code == 2
        if suggestion is None:
            assert "Did you mean" not in result.stderr
        else:
            assert f"Did you mean {suggestion}?" in result.stderr

    def test_deprecated_entries_are_hidden_from_help(self, run_cli):
        assert "appdir" not in run_cli("--help").stdout
        assert "--outpath" not in run_cli("compile", "--help").stdout

    @pytest.mark.parametrize(
        "args, exit_code",
        [
            (["compile", "--unknown"], 2),
            (["validate", "missing.yaml"], 2),
            (["inspect", TESTDATA / "report.xlsx"], 1),
        ],
    )
    def test_errors_print_single_error_line_to_stderr_only(self, run_cli, args, exit_code):
        result = run_cli(*args)
        assert result.exit_code == exit_code
        assert result.stdout == ""
        lines = result.stderr.splitlines()
        assert len(lines) == 1
        assert lines[0].startswith("Error: ")

    def test_echo_json_writes_dataclasses_with_enums_and_dates(self, capsys):
        issue = TemplateIssue(IssueLevel.ERROR, ("formats", 1, datetime.date(2026, 1, 2)), "wrong")
        _app.echo_json({"issues": [issue]})
        assert json.loads(capsys.readouterr().out) == {
            "issues": [{"level": "error", "path": ["formats", 1, "2026-01-02"], "message": "wrong"}]
        }

    def test_path_with_brackets_is_printed_literally(self, run_cli, tmp_path):
        template = Path(shutil.copy(TEMPLATE, tmp_path / "t[b].yaml"))
        result = run_cli("validate", template)
        assert result.exit_code == 0, result.stderr
        assert template.as_posix() in result.stdout

    @pytest.mark.parametrize(
        "is_terminal, encoding, name",
        [(False, "utf-8", "t\u03b1.yaml"), (True, "cp1252", "t\\u03b1.yaml")],
    )
    def test_output_is_utf8_unless_written_to_a_terminal(self, tmp_path, monkeypatch, is_terminal, encoding, name):
        template = Path(shutil.copy(TEMPLATE, tmp_path / "t\u03b1.yaml"))
        stdout_buf = io.BytesIO()
        stderr_buf = io.BytesIO()
        stdout = io.TextIOWrapper(stdout_buf, encoding="cp1252")
        stderr = io.TextIOWrapper(stderr_buf, encoding="cp1252")
        monkeypatch.setattr(stdout, "isatty", lambda: is_terminal)
        monkeypatch.setattr(sys, "stdout", stdout)
        monkeypatch.setattr(sys, "stderr", stderr)
        monkeypatch.setattr(_app.app.console, "no_color", True)
        monkeypatch.setattr(_app.app.error_console, "no_color", True)

        exit_code = main(["validate", str(template)])
        stdout.flush()
        stderr.flush()

        assert exit_code == 0
        assert name in stdout_buf.getvalue().decode(encoding)
        assert stderr_buf.getvalue() == b""

    @pytest.mark.parametrize(
        "command, template_text, exit_code",
        [
            (["compile", "table.tsv", "template.yaml"], TEMPLATE.read_text(encoding="utf-8"), 0),
            (["validate", "template.yaml"], "sections: 1", 1),
            (["validate", "template.yaml", "--json"], "sections: 1", 1),
        ],
        ids=["compile", "validate", "validate_json"],
    )
    def test_closed_output_pipe_keeps_report_and_exit_code(self, table, tmp_path, command, template_text, exit_code):
        (tmp_path / "template.yaml").write_text(template_text, encoding="utf-8")
        read_end, write_end = os.pipe()
        os.close(read_end)
        try:
            result = subprocess.run(
                [sys.executable, "-m", "xlsxreport", *command],
                cwd=tmp_path,
                stdout=write_end,
                stderr=subprocess.PIPE,
                text=True,
            )
        finally:
            os.close(write_end)
        assert result.returncode == exit_code, result.stderr
        assert result.stderr == ""
        assert (tmp_path / "table.report.xlsx").exists() == (command[0] == "compile")

    @pytest.mark.parametrize("command", ["compile", "templates_dir", "appdir"])
    def test_failed_reveal_exits_with_1_and_names_path(self, run_cli, table, appdir, monkeypatch, command):
        opened: list[Path] = []

        def fail_open(path: str | Path) -> None:
            opened.append(Path(path))
            raise OSError("cannot launch")

        monkeypatch.setattr(_app, "open_path", fail_open)

        if command == "compile":
            expected = table.parent / "table.report.xlsx"
            result = run_cli("compile", table, TEMPLATE, "--reveal")
            assert "written" in result.stderr
        elif command == "templates_dir":
            expected = appdir
            result = run_cli("templates", "dir", "--reveal")
        else:
            appdir.mkdir()
            expected = appdir
            result = run_cli("appdir", "--reveal")

        assert result.exit_code == 1
        assert opened == [expected]
        assert expected.as_posix() in result.stderr
        assert "cannot launch" in result.stderr

    def test_open_path_converts_macos_called_process_error_to_os_error(self, monkeypatch, tmp_path):
        target = tmp_path / "report.xlsx"

        def fail_run(*args, **kwargs):
            raise subprocess.CalledProcessError(1, args[0])

        monkeypatch.setattr(sys, "platform", "darwin")
        monkeypatch.setattr(subprocess, "run", fail_run)

        with pytest.raises(OSError, match=target.name):
            _app.open_path(target)
