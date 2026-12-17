from __future__ import annotations

import shutil
from pathlib import Path

import openpyxl
import pandas as pd
import pytest
from click.testing import CliRunner

import xlsxreport.appdir
from xlsxreport.scripts.cli import cli

TESTDATA = Path(__file__).parent / "testdata"
TABLE = TESTDATA / "table.tsv"
TEMPLATE = TESTDATA / "quantification_template.yaml"
BUNDLED_TEMPLATES = ["fragpipe.yaml", "maxquant.yaml"]


@pytest.fixture(autouse=True)
def appdir(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    appdir = tmp_path / "appdir"
    monkeypatch.setattr(xlsxreport.appdir, "locate_appdir", lambda: str(appdir))
    return appdir


@pytest.fixture()
def table(tmp_path: Path) -> Path:
    return Path(shutil.copy(TABLE, tmp_path / TABLE.name))


def invoke(*args: str | Path) -> str:
    result = CliRunner().invoke(cli, [str(arg) for arg in args], catch_exceptions=False)
    assert result.exit_code == 0, result.output
    return result.output


def read_report(path: Path) -> tuple[list[str], int]:
    with open(path, "rb") as file:
        workbook = openpyxl.load_workbook(file)
    return workbook.sheetnames, workbook.active.max_column


class TestCompileCommand:
    @pytest.mark.parametrize(
        "options, report_name",
        [([], "table.report.xlsx"), (["-o", "custom.xlsx"], "custom.xlsx")],
    )
    def test_writes_report_sheet_in_the_input_directory(self, table, options, report_name):
        invoke("compile", table, TEMPLATE, *options)
        assert read_report(table.parent / report_name)[0] == ["Report"]

    def test_outpath_writes_new_file_in_another_directory(self, table, tmp_path):
        out_dir = tmp_path / "out"
        out_dir.mkdir()
        outpath = out_dir / "custom.xlsx"
        invoke("compile", table, TEMPLATE, "--outpath", outpath)
        assert read_report(outpath)[0] == ["Report"]

    def test_outpath_in_missing_directory_fails_with_message(self, table, tmp_path):
        missing_dir = tmp_path / "missing"
        result = CliRunner().invoke(
            cli,
            ["compile", str(table), str(TEMPLATE), "--outpath", str(missing_dir / "custom.xlsx")],
            catch_exceptions=False,
        )
        assert result.exit_code != 0
        assert "Output directory does not exist" in result.output

    def test_sep_option_reads_a_comma_separated_file(self, tmp_path):
        csv_table = tmp_path / "table.csv"
        pd.read_csv(TABLE, sep="\t").to_csv(csv_table, index=False)
        invoke("compile", csv_table, TEMPLATE, "-s", ",")
        assert read_report(tmp_path / "table.report.xlsx") == (["Report"], 32)

    def test_no_report_file_is_written_when_writing_the_report_fails(self, tmp_path):
        long_table = tmp_path / "table.tsv"
        pd.DataFrame({"Protein ID": ["a" * 32_768]}).to_csv(long_table, sep="\t", index=False)
        result = CliRunner().invoke(cli, ["compile", str(long_table), str(TEMPLATE)])
        assert isinstance(result.exception, ValueError)
        assert any("'Report'" in note for note in result.exception.__notes__)
        assert not (tmp_path / "table.report.xlsx").exists()

    def test_finds_template_by_name_in_the_appdir(self, table, appdir, monkeypatch):
        appdir.mkdir()
        shutil.copy(TEMPLATE, appdir)
        monkeypatch.chdir(table.parent)
        invoke("compile", table, TEMPLATE.name)
        assert read_report(table.parent / "table.report.xlsx")[0] == ["Report"]


class TestValidateCommand:
    @pytest.mark.parametrize("template_name", BUNDLED_TEMPLATES)
    @pytest.mark.parametrize("options", [[], ["--strict"]])
    def test_bundled_template_is_valid(self, template_name, options):
        assert "Template is valid" in invoke("validate", template_name, *options)

    @pytest.mark.parametrize("options", [[], ["--strict"]])
    def test_template_with_errors_exits_with_1(self, tmp_path, options):
        bad_template = tmp_path / "broken.yaml"
        bad_template.write_text("sections: [unclosed", encoding="utf-8")
        result = CliRunner().invoke(cli, ["validate", str(bad_template), *options])
        assert result.exit_code == 1
        assert "Invalid YAML at line 1" in result.output

    @pytest.mark.parametrize("options, exit_code", [([], 0), (["--strict"], 1)])
    def test_warnings_exit_with_1_only_with_strict(self, tmp_path, options, exit_code):
        warning_template = tmp_path / "old.yaml"
        warning_template.write_text("groups: {}\n", encoding="utf-8")
        result = CliRunner().invoke(cli, ["validate", str(warning_template), *options])
        assert result.exit_code == exit_code
        assert "used 'groups' for 'sections'" in result.output


class TestAppdirCommand:
    def test_prints_the_appdir(self, appdir):
        appdir.mkdir()
        assert invoke("appdir").strip() == appdir.as_posix()

    def test_setup_copies_the_bundled_templates_into_an_empty_appdir(self, appdir):
        invoke("appdir", "--setup")
        assert sorted(path.name for path in appdir.iterdir()) == BUNDLED_TEMPLATES

    @pytest.mark.parametrize("options, overwritten", [([], False), (["--overwrite"], True)])
    def test_setup_overwrites_existing_templates_only_with_overwrite(self, appdir, options, overwritten):
        appdir.mkdir()
        edited_template = appdir / BUNDLED_TEMPLATES[0]
        edited_template.write_text("edited", encoding="utf-8")
        invoke("appdir", "--setup", *options)
        assert (edited_template.read_text(encoding="utf-8") != "edited") == overwritten
