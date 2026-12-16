import os

import openpyxl
import pandas as pd
import xlsxwriter

from xlsxreport.compiler import prepare_compiled_sections
from xlsxreport.template import TableTemplate
from xlsxreport.writer import SectionWriter

TESTDATA_DIRECTORY = os.path.join(os.path.dirname(__file__), "testdata")


class TestCorrectCreationOfFormattedExcelFile:
    def test_new_xlsx_report_implementation(self, tmp_path, assert_matches_golden):
        template_path = os.path.join(TESTDATA_DIRECTORY, "mq_protein_template.yaml")
        mq_path = os.path.join(TESTDATA_DIRECTORY, "mq_proteinGroups.txt")
        table = pd.read_csv(mq_path, sep="\t")

        table_template = TableTemplate.load(template_path)
        compiled_sections = prepare_compiled_sections(table_template, table)
        with xlsxwriter.Workbook(tmp_path / "output.xlsx") as workbook:
            worksheet = workbook.add_worksheet("Proteins")
            section_writer = SectionWriter(workbook)
            section_writer.write_sections(worksheet, compiled_sections, settings=table_template.settings)

        assert_matches_golden(tmp_path / "output.xlsx", os.path.join(TESTDATA_DIRECTORY, "mq_proteinGroups.xlsx"))

    def test_table_without_rows_writes_headers_without_conditional_formats(self, tmp_path):
        template_path = os.path.join(TESTDATA_DIRECTORY, "mq_protein_template.yaml")
        mq_path = os.path.join(TESTDATA_DIRECTORY, "mq_proteinGroups.txt")
        table = pd.read_csv(mq_path, sep="\t").iloc[:0]

        table_template = TableTemplate.load(template_path)
        compiled_sections = prepare_compiled_sections(table_template, table)
        with xlsxwriter.Workbook(tmp_path / "output.xlsx") as workbook:
            worksheet = workbook.add_worksheet("Proteins")
            section_writer = SectionWriter(workbook)
            section_writer.write_sections(worksheet, compiled_sections, settings=table_template.settings)

        reference_excel_path = os.path.join(TESTDATA_DIRECTORY, "mq_proteinGroups.xlsx")
        with open(reference_excel_path, "rb") as f1, open(tmp_path / "output.xlsx", "rb") as f2:
            reference_sheet = openpyxl.load_workbook(f1).active
            sheet = openpyxl.load_workbook(f2).active

        reference_headers = [[cell.value for cell in row] for row in reference_sheet.iter_rows(max_row=2)]
        headers = [[cell.value for cell in row] for row in sheet.iter_rows()]
        assert headers == reference_headers
        assert len(sheet.conditional_formatting) == 0
