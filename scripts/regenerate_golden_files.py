"""Regenerate the golden workbooks of the integration tests from the current code.

A golden workbook is a reference Excel file in `tests/integration/testdata/` that pins
the output of the library. The integration tests write the same workbook and fail if it
differs from the golden one.

Regenerate a golden workbook only on purpose, after a change that alters the output and
after checking the differences that the failing test reports; never to make a failing
test pass without understanding why. Say in the commit message and the changelog why the
output changed. Usage:

    uv run python scripts/regenerate_golden_files.py              # all golden workbooks
    uv run python scripts/regenerate_golden_files.py <file name>  # only the named ones

The tests write the workbooks with their own code. If you change how a golden workbook
is made here, change the test as well.
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
import xlsxwriter

from xlsxreport.compiler import prepare_compiled_sections
from xlsxreport.template import TableTemplate
from xlsxreport.writer import SectionWriter

TESTDATA_DIRECTORY = (
    Path(__file__).resolve().parents[1] / "tests" / "integration" / "testdata"
)


@dataclass(frozen=True)
class GoldenWorkbook:
    """A golden workbook: a table written with a table template into one sheet."""

    output: str
    table: str
    template: str
    sheet_name: str


GOLDEN_WORKBOOKS = [
    GoldenWorkbook(
        output="mq_proteinGroups.xlsx",
        table="mq_proteinGroups.txt",
        template="mq_protein_template.yaml",
        sheet_name="Proteins",
    ),
]


def main() -> None:
    names = [golden.output for golden in GOLDEN_WORKBOOKS]
    parser = argparse.ArgumentParser(
        description="Regenerate the golden workbooks of the integration tests."
    )
    parser.add_argument(
        "outputs",
        nargs="*",
        choices=names,
        help="golden workbooks to regenerate (default: all)",
    )
    selected = parser.parse_args().outputs or names
    for golden in GOLDEN_WORKBOOKS:
        if golden.output in selected:
            write_golden_workbook(golden)
            print(f"Wrote {TESTDATA_DIRECTORY / golden.output}")


def write_golden_workbook(golden: GoldenWorkbook) -> None:
    table = pd.read_csv(TESTDATA_DIRECTORY / golden.table, sep="\t")
    template = TableTemplate.load(TESTDATA_DIRECTORY / golden.template)
    compiled_sections = prepare_compiled_sections(template, table)
    with xlsxwriter.Workbook(TESTDATA_DIRECTORY / golden.output) as workbook:
        worksheet = workbook.add_worksheet(golden.sheet_name)
        SectionWriter(workbook).write_sections(
            worksheet, compiled_sections, settings=template.settings
        )


if __name__ == "__main__":
    main()
