from __future__ import annotations

from importlib.resources import as_file, files
from pathlib import Path

import openpyxl
import pandas as pd
import pytest
import xlsxwriter

from xlsxreport.builder import ReportBuilder
from xlsxreport.compiler import get_section_compiler, prepare_compiled_sections
from xlsxreport.template import TableTemplate
from xlsxreport.writer import SectionWriter

TESTDATA_DIRECTORY = Path(__file__).parent / "testdata"
TEMPLATE_FILES = ["quantification_template.yaml", "identification_template.yaml"]


def read_table() -> pd.DataFrame:
    return pd.read_csv(TESTDATA_DIRECTORY / "table.tsv", sep="\t")


def load_template(file_name: str) -> TableTemplate:
    return TableTemplate.load(TESTDATA_DIRECTORY / file_name)


class TestTestData:
    @pytest.mark.parametrize("template_file", TEMPLATE_FILES)
    def test_every_template_section_selects_columns_of_the_table(self, template_file):
        table = read_table()
        template = load_template(template_file)
        sections_without_columns = []
        for name, section in template.sections.items():
            compiler = get_section_compiler(section.category)(template)
            compiled_sections = compiler.compile(section.to_dict(), table)
            if not compiled_sections or any(compiled.data.shape[1] == 0 for compiled in compiled_sections):
                sections_without_columns.append(name)
        assert sections_without_columns == []


class TestBundledTemplates:
    @pytest.mark.parametrize(
        "template_name, matching_column",
        [("maxquant.yaml", "Majority protein IDs"), ("fragpipe.yaml", "Protein")],
    )
    def test_bundled_template_compiles_without_warnings(self, template_name, matching_column):
        with as_file(files("xlsxreport") / "default_templates" / template_name) as template_path:
            template = TableTemplate.load(template_path)
        table = pd.DataFrame({matching_column: ["P1"]})
        compiled = prepare_compiled_sections(template, table)
        assert len(compiled) == 1


class TestReportBuilder:
    def test_report_matches_golden_workbook(self, tmp_path, assert_matches_golden):
        table = read_table()
        with ReportBuilder(str(tmp_path / "report.xlsx")) as builder:
            builder.add_toc()
            builder.add_report_table(
                table,
                load_template("quantification_template.yaml"),
                "Quantification",
                tab_description="Quantification results",
                tab_color="#60abc6",
            )
            builder.add_report_table(table, load_template("identification_template.yaml"), "Identification")
            builder.add_table(table, "Table", tab_description="All columns")

        assert_matches_golden(tmp_path / "report.xlsx", TESTDATA_DIRECTORY / "report.xlsx")


class TestSectionWriter:
    def test_table_without_rows_writes_headers_without_conditional_formats(self, tmp_path):
        table = read_table().iloc[:0]
        table_template = load_template("quantification_template.yaml")
        compiled_sections = prepare_compiled_sections(table_template, table)
        with xlsxwriter.Workbook(tmp_path / "output.xlsx") as workbook:
            worksheet = workbook.add_worksheet("Quantification")
            section_writer = SectionWriter(workbook)
            section_writer.write_sections(worksheet, compiled_sections, settings=table_template.settings)

        with open(TESTDATA_DIRECTORY / "report.xlsx", "rb") as f1, open(tmp_path / "output.xlsx", "rb") as f2:
            reference_sheet = openpyxl.load_workbook(f1)["Quantification"]
            sheet = openpyxl.load_workbook(f2).active

        reference_headers = [[cell.value for cell in row] for row in reference_sheet.iter_rows(max_row=2)]
        headers = [[cell.value for cell in row] for row in sheet.iter_rows()]
        assert headers == reference_headers
        assert len(sheet.conditional_formatting) == 0
