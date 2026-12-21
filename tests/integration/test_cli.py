from __future__ import annotations

import shutil
from collections.abc import Callable
from pathlib import Path
from typing import NamedTuple

import openpyxl
import pandas as pd
import pytest
from click.testing import CliRunner

import xlsxreport
import xlsxreport.appdir
from xlsxreport.scripts.cli import cli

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
def run_cli() -> Callable[..., CliResult]:
    def _run(*args: str | Path) -> CliResult:
        result = CliRunner().invoke(cli, [str(arg) for arg in args], catch_exceptions=False)
        return CliResult(result.exit_code, result.stdout, result.stderr)

    return _run


def read_report(path: Path) -> tuple[list[str], int]:
    with open(path, "rb") as file:
        workbook = openpyxl.load_workbook(file)
    return workbook.sheetnames, workbook.active.max_column


class TestCompileCommand:
    def test_writes_report_sheet_in_the_input_directory(self, run_cli, table):
        result = run_cli("compile", table, TEMPLATE)
        assert result.exit_code == 0, result.stderr
        assert read_report(table.parent / "table.report.xlsx")[0] == ["Report"]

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
            ("missing/custom.xlsx", 1, "Output directory does not exist"),
            ("missing/", 1, "is a directory"),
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

    def test_missing_template_exits_with_1(self, run_cli, table):
        result = run_cli("compile", table, "missing.yaml")
        assert result.exit_code == 1
        assert "missing.yaml" in result.stderr

    def test_reveal_opens_the_report(self, run_cli, table, monkeypatch):
        launches = []
        report = table.parent / "table.report.xlsx"
        monkeypatch.setattr("click.launch", lambda path: launches.append(Path(path)))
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
        assert result.exit_code == 1
        assert "widht" in result.stderr
        assert not (tmp_path / "table.report.xlsx").exists()

    def test_no_report_file_is_written_when_writing_the_report_fails(self, run_cli, tmp_path):
        long_table = tmp_path / "table.tsv"
        pd.DataFrame({"Protein ID": ["a" * 32_768]}).to_csv(long_table, sep="\t", index=False)
        with pytest.raises(ValueError) as exc_info:
            run_cli("compile", long_table, TEMPLATE)
        assert any("'Report'" in note for note in exc_info.value.__notes__)
        assert not (tmp_path / "table.report.xlsx").exists()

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

    def test_missing_template_exits_with_1(self, run_cli):
        result = run_cli("validate", "missing.yaml")
        assert result.exit_code == 1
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


class TestTemplatesCopyCommand:
    @pytest.mark.parametrize(
        "dest, copied", [(None, "fragpipe.yaml"), ("out", "out/fragpipe.yaml"), ("new.yaml", "new.yaml")]
    )
    def test_copies_template_to_destination(self, run_cli, tmp_path, monkeypatch, dest, copied):
        monkeypatch.chdir(tmp_path)
        (tmp_path / "out").mkdir()
        result = run_cli("templates", "copy", "fragpipe.yaml", *([dest] if dest else []))
        assert result.exit_code == 0, result.stderr
        assert (tmp_path / copied).read_bytes() == (BUNDLED_TEMPLATE_DIR / "fragpipe.yaml").read_bytes()

    @pytest.mark.parametrize("options, exit_code", [([], 1), (["--overwrite"], 0)])
    def test_existing_file_is_replaced_only_with_overwrite(self, run_cli, tmp_path, options, exit_code):
        target = tmp_path / "fragpipe.yaml"
        target.write_text("edited", encoding="utf-8")
        result = run_cli("templates", "copy", "fragpipe.yaml", tmp_path, *options)
        assert result.exit_code == exit_code
        assert (target.read_text(encoding="utf-8") != "edited") == bool(options)

    def test_copies_the_user_template_that_overrides_a_bundled_one(self, run_cli, tmp_path, appdir):
        appdir.mkdir()
        shutil.copy(TEMPLATE, appdir / "fragpipe.yaml")
        result = run_cli("templates", "copy", "fragpipe.yaml", tmp_path / "copy.yaml")
        assert result.exit_code == 0, result.stderr
        assert (tmp_path / "copy.yaml").read_bytes() == TEMPLATE.read_bytes()

    @pytest.mark.parametrize(
        "name, dest, message",
        [
            ("missing.yaml", ".", "Unknown template 'missing.yaml'"),
            ("fragpipe.yaml", "missing/", "does not exist"),
            ("custom.yaml", "appdir", "cannot be copied onto itself"),
        ],
    )
    def test_fails_without_copying(self, run_cli, tmp_path, appdir, monkeypatch, name, dest, message):
        appdir.mkdir()
        shutil.copy(TEMPLATE, appdir / "custom.yaml")
        monkeypatch.chdir(tmp_path)
        result = run_cli("templates", "copy", name, dest)
        assert result.exit_code == 1
        assert message in result.stderr
        assert sorted(path.name for path in tmp_path.iterdir()) == ["appdir"]
        assert (appdir / "custom.yaml").read_bytes() == TEMPLATE.read_bytes()


class TestTemplatesDirCommand:
    @pytest.mark.parametrize("options, launched", [([], []), (["--reveal"], [True])])
    def test_prints_and_creates_the_appdir(self, run_cli, appdir, monkeypatch, options, launched):
        launches = []
        monkeypatch.setattr("click.launch", lambda path: launches.append(Path(path) == appdir))
        result = run_cli("templates", "dir", *options)
        assert result.exit_code == 0, result.stderr
        assert result.stdout.strip() == appdir.as_posix()
        assert appdir.is_dir()
        assert launches == launched


class TestVersionOption:
    def test_prints_the_installed_version(self, run_cli):
        result = run_cli("--version")
        assert result.exit_code == 0, result.stderr
        assert result.stdout.strip().endswith(xlsxreport.__version__)
