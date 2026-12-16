"""Comparison of written workbooks with golden workbooks.

A golden workbook is a reference Excel file in `testdata/` that pins the output of the
current code. Tests write a workbook and compare it with its golden workbook through
openpyxl, using the `assert_matches_golden` fixture. The tests never write a golden
workbook; `scripts/regenerate_golden_files.py` does, and its docstring says when.
"""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path

import openpyxl
import pytest
from openpyxl.cell.cell import Cell, MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

MAX_REPORTED_DIFFERENCES = 50
CELL_ATTRIBUTES = (
    "value",
    "data_type",
    "number_format",
    "font",
    "border",
    "fill",
    "alignment",
    "protection",
    "style",
    "quotePrefix",
    "pivotButton",
)


@pytest.fixture()
def assert_matches_golden() -> Callable[[str | Path, str | Path], None]:
    """Return a function that fails the test if a written workbook differs from its golden workbook."""

    def assert_matches(output_path: str | Path, golden_path: str | Path) -> None:
        golden_name = Path(golden_path).name
        if not Path(golden_path).exists():
            pytest.fail(
                f"Golden workbook {golden_name!r} does not exist. "
                "Create it with 'uv run python scripts/regenerate_golden_files.py'.",
                pytrace=False,
            )
        with open(golden_path, "rb") as golden_file, open(output_path, "rb") as output_file:
            differences = _workbook_differences(
                openpyxl.load_workbook(golden_file), openpyxl.load_workbook(output_file)
            )
        if differences:
            pytest.fail(_format_failure(golden_name, differences), pytrace=False)

    return assert_matches


def _format_failure(golden_name: str, differences: list[str]) -> str:
    lines = [f"Written workbook differs from golden workbook {golden_name!r} (expected != actual):"]
    lines.extend(f"  {difference}" for difference in differences[:MAX_REPORTED_DIFFERENCES])
    if len(differences) > MAX_REPORTED_DIFFERENCES:
        lines.append(f"  ... and {len(differences) - MAX_REPORTED_DIFFERENCES} more differences")
    return "\n".join(lines)


def _workbook_differences(expected: Workbook, actual: Workbook) -> list[str]:
    if expected.sheetnames != actual.sheetnames:
        return [f"sheet names: {expected.sheetnames!r} != {actual.sheetnames!r}"]
    differences = []
    for name in expected.sheetnames:
        differences.extend(_worksheet_differences(expected[name], actual[name]))
    return differences


def _worksheet_differences(expected: Worksheet, actual: Worksheet) -> list[str]:
    differences = []
    for aspect, value_of in _SHEET_ASPECTS.items():
        expected_value, actual_value = value_of(expected), value_of(actual)
        if isinstance(expected_value, dict) and isinstance(actual_value, dict):
            keys = list(expected_value) + [key for key in actual_value if key not in expected_value]
            for key in keys:
                expected_item, actual_item = expected_value.get(key), actual_value.get(key)
                if expected_item != actual_item:
                    location = f"sheet {expected.title!r}, {aspect} {key!r}"
                    differences.append(f"{location}: {expected_item!r} != {actual_item!r}")
        elif expected_value != actual_value:
            differences.append(f"sheet {expected.title!r}, {aspect}: {expected_value!r} != {actual_value!r}")

    max_row = max(expected.max_row, actual.max_row)
    max_column = max(expected.max_column, actual.max_column)
    for row in range(1, max_row + 1):
        for column in range(1, max_column + 1):
            expected_cell, actual_cell = expected.cell(row, column), actual.cell(row, column)
            for attribute, expected_value, actual_value in _cell_differences(expected_cell, actual_cell):
                location = f"sheet {expected.title!r}, cell {expected_cell.coordinate}"
                differences.append(f"{location}, {attribute}: {expected_value!r} != {actual_value!r}")
    return differences


def _cell_differences(expected: Cell | MergedCell, actual: Cell | MergedCell) -> list[tuple[str, object, object]]:
    differences = []
    for attribute in CELL_ATTRIBUTES:
        expected_value = _comparable(getattr(expected, attribute, None))
        actual_value = _comparable(getattr(actual, attribute, None))
        if expected_value != actual_value:
            differences.append((attribute, expected_value, actual_value))
    expected_link, actual_link = _hyperlink(expected), _hyperlink(actual)
    if expected_link != actual_link:
        differences.append(("hyperlink", expected_link, actual_link))
    return differences


def _comparable(value: object) -> object:
    """Return the value itself for plain values and its string form for openpyxl style objects."""
    if value is None or isinstance(value, str | int | float | bool):
        return value
    return str(value)


def _hyperlink(cell: Cell | MergedCell) -> tuple[str | None, ...] | None:
    link = getattr(cell, "hyperlink", None)
    if link is None:
        return None
    return (link.target, link.location, link.tooltip, link.display)


def _column_dimensions(sheet: Worksheet) -> dict[str, dict[str, object]]:
    """Return the column dimensions by their column range, for example 'N:AW'."""
    return {
        f"{get_column_letter(dimension.min)}:{get_column_letter(dimension.max)}": {
            "width": dimension.width,
            "hidden": dimension.hidden,
            "outline_level": dimension.outline_level,
            "collapsed": dimension.collapsed,
        }
        for dimension in sheet.column_dimensions.values()
    }


def _row_heights(sheet: Worksheet) -> dict[int, float | None]:
    return {row: dimension.height for row, dimension in sheet.row_dimensions.items()}


def _conditional_formats(sheet: Worksheet) -> dict[str, list[str]]:
    """Return the conditional formatting rules by cell range.

    The order of the ranges in the file depends on the xlsxwriter version, so they are
    compared by range and not by order.
    """
    return {str(cf.cells): [str(rule) for rule in cf.rules] for cf in sheet.conditional_formatting}


_SHEET_ASPECTS: dict[str, Callable[[Worksheet], object]] = {
    "tab color": lambda sheet: _comparable(sheet.sheet_properties.tabColor),
    "freeze panes": lambda sheet: sheet.freeze_panes,
    "autofilter": lambda sheet: sheet.auto_filter.ref,
    "merged cells": lambda sheet: sorted(str(cell_range) for cell_range in sheet.merged_cells.ranges),
    "column dimensions": _column_dimensions,
    "row heights": _row_heights,
    "conditional formats": _conditional_formats,
}
