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
from collections.abc import Callable
from pathlib import Path

import pandas as pd

from xlsxreport.builder import ReportBuilder
from xlsxreport.template import TableTemplate

TESTDATA_DIRECTORY = (
    Path(__file__).resolve().parents[1] / "tests" / "integration" / "testdata"
)


def main() -> None:
    names = list(GOLDEN_WORKBOOKS)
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
    for name in selected:
        GOLDEN_WORKBOOKS[name](TESTDATA_DIRECTORY / name)
        print(f"Wrote {TESTDATA_DIRECTORY / name}")


def write_report(output: Path) -> None:
    """Write a report with a table of contents and three tabs of the test table."""
    table = pd.read_csv(TESTDATA_DIRECTORY / "table.tsv", sep="\t")
    quantification = TableTemplate.load(
        TESTDATA_DIRECTORY / "quantification_template.yaml"
    )
    identification = TableTemplate.load(
        TESTDATA_DIRECTORY / "identification_template.yaml"
    )
    with ReportBuilder(str(output)) as builder:
        builder.add_toc()
        builder.add_report_table(
            table,
            quantification,
            "Quantification",
            tab_description="Quantification results",
            tab_color="#60abc6",
        )
        builder.add_report_table(table, identification, "Identification")
        builder.add_table(table, "Table", tab_description="All columns")


GOLDEN_WORKBOOKS: dict[str, Callable[[Path], None]] = {"report.xlsx": write_report}


if __name__ == "__main__":
    main()
