"""This module provides a class for writing compiled sections to an Excel file."""

from __future__ import annotations

import decimal
import math
import numbers
import warnings
from collections.abc import Collection, Iterable, Mapping
from typing import Protocol

import pandas as pd
import xlsxwriter.format  # type: ignore
import xlsxwriter.worksheet  # type: ignore
from xlsxwriter.utility import xl_col_to_name, xl_rowcol_to_cell  # type: ignore

from xlsxreport.exceptions import TemplateWarning
from xlsxreport.schemas import DEFAULT_SETTINGS, SUPPORTED_CONDITIONAL_FORMAT_TYPES

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLUMNS = 16_384
EXCEL_MAX_STRING_LENGTH = 32_767


class CompiledSection(Protocol):
    """Contains information for writing and formatting a section of a table."""

    data: pd.DataFrame
    column_formats: dict
    column_conditional_formats: dict
    column_widths: dict
    headers: dict
    header_formats: dict
    supheader: str
    supheader_format: dict
    section_conditional_format: dict
    hide_section: bool


class SectionWriter:
    """Class for writing `CompiledSection`s to an Excel file.

    The `SectionWriter` provides the method `write_sections` to write a list of
    `CompiledSection`s to a worksheet in an Excel file.

    Attributes:
        workbook: The xlsxwriter.Workbook instance that represents the Excel file to
            which `CompiledSection`s will be written.
    """

    def __init__(self, workbook: xlsxwriter.Workbook):
        """Initialize a `SectionWriter`.

        Args:
            workbook: The xlsxwriter.Workbook instance that represents the Excel file to
                which `CompiledSection`s will be written.
        """
        self.workbook = workbook
        self._xlsxwriter_formats: dict = {}  # use dictionary hash as key

    def write_sections(
        self,
        worksheet: xlsxwriter.worksheet.Worksheet,
        sections: Iterable[CompiledSection],
        settings: Mapping | None = None,
        start_row: int = 0,
        start_column: int = 0,
    ) -> None:
        """Write a list of `CompiledSection`s to the `worksheet` in an Excel file.

        Strings are always written as text, also when they start with `'='` or look
        like a URL. An empty string `''` is written as a blank cell. The numbers
        infinity and minus infinity, which Excel can't store, are written as the text
        `'inf'` and `'-inf'`. Other values are written with the cell type that matches
        their Python type; dates and times keep the number format of their column.

        Args:
            worksheet: The Excel worksheet to write to.
            sections: A list of `CompiledSection`s that will be written as a
                continuous table to the `worksheet`.
            settings: Optional, specify general settings for the table. The following
                settings are available: `write_supheader`, `supheader_height`, and
                `header_height`.
            start_row: The row in the Excel worksheet to start writing the sections at.
                The first row as seen in Excel starts at 0. The default is 0.
            start_column: The column in the Excel worksheet to start writing the
                sections at. The first column as seen in Excel starts at 0. The default
                is 0.

        Raises:
            ValueError: If the sections don't fit into an Excel worksheet, which has
                1,048,576 rows and 16,384 columns. Nothing is written in this case.
            ValueError: If a string is longer than the 32,767 characters that an
                Excel cell can hold.
            TypeError: If a value has a type that can't be written to an Excel cell,
                for example a list, or is a date or time with a timezone.
        """
        sections = list(sections)
        settings = {**DEFAULT_SETTINGS, **(settings or {})}
        write_supheader: bool = settings["write_supheader"]
        supheader_height: float = settings["supheader_height"]
        header_height: float = settings["header_height"]
        add_autofiler: bool = settings["add_autofilter"]
        freeze_cols: int = settings["freeze_cols"]

        header_row = start_row
        values_row = start_row + 1
        if write_supheader:
            header_row += 1
            values_row += 1
        _check_sheet_limits(worksheet, sections, values_row, start_column)
        next_column = start_column
        last_value_row = start_row
        previous_hidden = False

        for section in sections:
            num_columns = section.data.shape[1]
            self._write_section(
                worksheet=worksheet,
                section=section,
                start_row=start_row,
                start_column=next_column,
                write_supheader=write_supheader,
                collapse_first_column=previous_hidden and not section.hide_section,
            )
            last_value_row = max(last_value_row, section.data.shape[0] + header_row)
            next_column += num_columns
            if num_columns > 0:
                previous_hidden = section.hide_section
        if previous_hidden and next_column < EXCEL_MAX_COLUMNS:
            worksheet.set_column(next_column, next_column, options={"collapsed": True})

        # TODO - not tested from here on (including calculation of last_value_row)
        if write_supheader:
            worksheet.set_row_pixels(start_row, supheader_height)
        worksheet.set_row_pixels(header_row, header_height)
        if freeze_cols > 0:
            worksheet.freeze_panes(values_row, start_column + freeze_cols)
        if add_autofiler and next_column > start_column:
            worksheet.autofilter(
                header_row,
                start_column,
                last_value_row,
                next_column - 1,
            )

    def _write_section(
        self,
        worksheet: xlsxwriter.worksheet.Worksheet,
        section: CompiledSection,
        start_row: int,
        start_column: int,
        write_supheader: bool,
        collapse_first_column: bool = False,
    ) -> None:
        """Write a `CompiledSection` to the workbook."""
        num_values, num_rows = section.data.shape
        header_row = start_row
        values_row = start_row + 1

        if write_supheader:
            header_row += 1
            values_row += 1
            self._write_supheader(
                worksheet=worksheet,
                row=start_row,
                column=start_column,
                num_columns=section.data.shape[1],
                supheader=section.supheader,
                supheader_format=section.supheader_format,
            )
        for column_position, column in enumerate(section.data.columns):
            if section.hide_section:
                column_options: dict[str, bool | int] | None = {
                    "level": 1,
                    "hidden": True,
                }
            elif collapse_first_column and column_position == 0:
                column_options = {"collapsed": True}
            else:
                column_options = None
            self._write_column(
                worksheet=worksheet,
                row=header_row,
                column=start_column + column_position,
                header=section.headers[column],
                values=section.data[column],
                header_format=section.header_formats[column],
                values_format=section.column_formats[column],
                conditional_format=section.column_conditional_formats[column],
                column_width=section.column_widths[column],
                column_options=column_options,
            )
        if section.section_conditional_format and num_values > 0:
            _write_conditional_format(
                worksheet,
                values_row,
                start_column,
                values_row + num_values - 1,
                start_column + num_rows - 1,
                section.section_conditional_format,
            )

    def _write_supheader(
        self,
        worksheet: xlsxwriter.worksheet.Worksheet,
        row: int,
        column: int,
        num_columns: int,
        supheader: str,
        supheader_format: dict[str, float | str | bool],
    ) -> None:
        """Write a supheader to the workbook by merging a range of cells."""
        supheader_xlsx_format = self.get_xlsx_format(supheader_format)
        if not supheader:
            return
        if num_columns > 1:
            last_column = column + num_columns - 1
            # merge_range() would turn a supheader starting with "=" into a formula,
            # so merge an empty range and write the supheader as text afterwards.
            return_code = worksheet.merge_range(
                row, column, row, last_column, "", supheader_xlsx_format
            )
            _check_return_code(return_code, worksheet, row, column, supheader)
        _write_cell(worksheet, row, column, supheader, supheader_xlsx_format, supheader)

    def _write_column(
        self,
        worksheet: xlsxwriter.worksheet.Worksheet,
        row: int,
        column: int,
        header: str,
        values: Collection,
        header_format: dict[str, float | str | bool],
        values_format: dict[str, float | str | bool],
        conditional_format: dict[str, float | str | bool],
        column_width: float,
        column_options: dict[str, bool | int] | None = None,
    ) -> None:
        """Write a column to the workbook."""
        header_xlsx_format = self.get_xlsx_format(header_format)
        values_xlsx_format = self.get_xlsx_format(values_format)
        _write_cell(worksheet, row, column, header, header_xlsx_format, header)
        for value_row, value in enumerate(values, start=row + 1):
            _write_cell(worksheet, value_row, column, value, values_xlsx_format, header)
        worksheet.set_column_pixels(
            column, column, column_width, options=column_options
        )
        if conditional_format and len(values) > 0:
            _write_conditional_format(
                worksheet,
                row + 1,
                column,
                row + len(values),
                column,
                conditional_format,
            )

    def get_xlsx_format(
        self, format_description: dict[str, float | str | bool]
    ) -> xlsxwriter.format.Format:
        """Converts a format description to an `xlsxwriter` format.

        Args:
            format_description: A dictionary describing the format.
        """
        _hash = _hashable_from_dict(format_description)
        if _hash not in self._xlsxwriter_formats:
            try:
                xlsx_format = self.workbook.add_format(format_description)
            except AttributeError:
                warnings.warn(
                    f"Invalid xlsxwriter format description: {format_description}",
                    TemplateWarning,
                    stacklevel=2,
                )
                xlsx_format = self.workbook.add_format({})
            self._xlsxwriter_formats[_hash] = xlsx_format
        return self._xlsxwriter_formats[_hash]


def _check_sheet_limits(
    worksheet: xlsxwriter.worksheet.Worksheet,
    sections: list[CompiledSection],
    values_row: int,
    start_column: int,
) -> None:
    """Raise a `ValueError` if the sections don't fit into an Excel worksheet."""
    num_rows = max((section.data.shape[0] for section in sections), default=0)
    if values_row + num_rows > EXCEL_MAX_ROWS:
        raise ValueError(
            f"The table for worksheet {worksheet.get_name()!r} has {num_rows:,} rows "
            f"of values, which start in row {values_row + 1:,} below the header rows, "
            f"but an Excel worksheet has only {EXCEL_MAX_ROWS:,} rows. Remove rows "
            "from the table, or split it into several tables."
        )
    column = start_column
    for section in sections:
        for header_column in section.data.columns:
            if column >= EXCEL_MAX_COLUMNS:
                num_columns = sum(other.data.shape[1] for other in sections)
                raise ValueError(
                    f"The table for worksheet {worksheet.get_name()!r} has "
                    f"{num_columns:,} columns and starts in column "
                    f"{xl_col_to_name(start_column)}, but an Excel worksheet has only "
                    f"{EXCEL_MAX_COLUMNS:,} columns; column "
                    f"{section.headers[header_column]!r} and the columns after it "
                    "don't fit. Remove columns from the table or the template."
                )
            column += 1


def _write_cell(
    worksheet: xlsxwriter.worksheet.Worksheet,
    row: int,
    column: int,
    value: object,
    cell_format: xlsxwriter.format.Format,
    header: object,
) -> None:
    """Write a value to a cell, with strings always as text and `''` as a blank cell.

    Infinite numbers are written as the text `'inf'` or `'-inf'`. `header` is the
    header of the column, used only in error messages.
    """
    if isinstance(value, str):
        if value == "":
            return_code = worksheet.write_blank(row, column, None, cell_format)
        else:
            _check_string_length(worksheet, row, column, value, header)
            return_code = worksheet.write_string(row, column, value, cell_format)
    elif isinstance(value, numbers.Real | decimal.Decimal) and math.isinf(value):
        text = str(float(value))  # 'inf' or '-inf'
        return_code = worksheet.write_string(row, column, text, cell_format)
    else:
        try:
            return_code = worksheet.write(row, column, value, cell_format)
        except TypeError as error:
            cell = (
                f"cell {xl_rowcol_to_cell(row, column)} of column {header!r} on "
                f"worksheet {worksheet.get_name()!r}"
            )
            if getattr(value, "tzinfo", None) is not None:
                message = (
                    f"The value in {cell} is a date or time with a timezone, which "
                    "Excel can't store. Remove the timezone from the column before "
                    "writing it, for example with `table[column] = "
                    "pd.to_datetime(table[column]).dt.tz_localize(None)`, which keeps "
                    "the local time."
                )
            else:
                message = (
                    f"The value in {cell} has the type {type(value).__name__!r}, "
                    "which can't be written to an Excel cell. Convert the column to "
                    "text or numbers before writing it."
                )
            raise TypeError(message) from error
    _check_return_code(return_code, worksheet, row, column, header)


def _check_string_length(
    worksheet: xlsxwriter.worksheet.Worksheet,
    row: int,
    column: int,
    value: str,
    header: object,
) -> None:
    """Raise a `ValueError` if a string is too long for an Excel cell.

    Excel counts the length of a string in UTF-16 code units, so a character outside
    the Basic Multilingual Plane, such as an emoji, counts twice.
    """
    if len(value) <= EXCEL_MAX_STRING_LENGTH // 2:
        return
    length = len(value.encode("utf-16-le")) // 2
    if length > EXCEL_MAX_STRING_LENGTH:
        raise ValueError(
            f"The value in cell {xl_rowcol_to_cell(row, column)} (row {row + 1:,}) "
            f"of column {header!r} on worksheet {worksheet.get_name()!r} is "
            f"{length:,} characters long, but an Excel cell holds at most "
            f"{EXCEL_MAX_STRING_LENGTH:,} characters. Shorten the values of this "
            "column, or remove the column from the report."
        )


def _check_return_code(
    return_code: int,
    worksheet: xlsxwriter.worksheet.Worksheet,
    row: int,
    column: int,
    header: object,
) -> None:
    """Raise a `ValueError` if xlsxwriter reports that it couldn't write a cell."""
    if return_code != 0:
        raise ValueError(
            f"Writing cell {xl_rowcol_to_cell(row, column)} of column {header!r} on "
            f"worksheet {worksheet.get_name()!r} failed (xlsxwriter return code "
            f"{return_code})."
        )


def _write_conditional_format(
    worksheet: xlsxwriter.worksheet.Worksheet,
    first_row: int,
    first_col: int,
    last_row: int,
    last_col: int,
    conditional_format: Mapping,
) -> None:
    """Apply a conditional format if its type is supported."""
    if conditional_format.get("type") not in SUPPORTED_CONDITIONAL_FORMAT_TYPES:
        return
    worksheet.conditional_format(
        first_row, first_col, last_row, last_col, dict(conditional_format)
    )


def _hashable_from_dict(format_description: dict[str, float | str | bool]):
    return tuple((k, format_description[k]) for k in sorted(format_description))
