from __future__ import annotations

import errno
import os
import warnings
from collections.abc import Iterator
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Protocol

import pandas as pd
import xlsxwriter  # type: ignore
import xlsxwriter.exceptions  # type: ignore
import xlsxwriter.worksheet  # type: ignore

from xlsxreport.compiler import (
    TableMatch,
    explain_empty_report,
    match_columns,
    prepare_compiled_sections,
    require_dataframe,
)
from xlsxreport.exceptions import TemplateError
from xlsxreport.template import TableTemplate
from xlsxreport.template.template import require_table_template
from xlsxreport.writer import SectionWriter


def write_report(
    table: pd.DataFrame,
    template: TableTemplate,
    path: str | os.PathLike[str],
    tab_name: str = "Report",
) -> TableMatch:
    """Write a formatted single-tab Excel report without a table of contents.

    Columns of the template that the table does not have are skipped without a warning.
    Print the returned match to see them, or call `match_columns` to see them without
    writing a report. To write a report only if no template column is missing, check
    the match first:

    ```python
    match = match_columns(table, template)
    if match.is_complete:
        write_report(table, template, "report.xlsx")
    else:
        print(match)
    ```

    The report file is written only if the whole report could be created; after an
    error, no file is written. An existing file at `path` is replaced.

    Args:
        table: The table to write to the report.
        template: The template that describes how the table is formatted. To use a
            template file or a template name, load it with
            `TableTemplate.load(get_template_path(...))`.
        path: Output path of the Excel report file.
        tab_name: Name of the Excel tab, default "Report".

    Returns:
        The same match as from `match_columns(table, template)`: the columns that each
        template section writes, the template columns that are missing, and the table
        columns that no section writes.

    Raises:
        TemplateError: If the template is invalid.
        TemplateError: If no section of the template matches a column of the table. A
            template without sections is accepted if its setting
            `append_remaining_columns` is True.
        TypeError: If `table` is not a pandas `DataFrame`, if `template` is not a
            `TableTemplate`, or if the table contains unsupported values, non-string
            column names, or timezone-aware datetimes.
        ValueError: If `tab_name` is invalid, a section selects the same column name
            more than once, or the table contains content Excel cannot hold.
        FileNotFoundError: If the parent directory of `path` does not exist.
        xlsxwriter.exceptions.FileCreateError: If the file cannot be created, for
            example because it is open in Excel.
    """
    table_match = match_columns(table, template)
    empty_report_reason = explain_empty_report(
        len(table_match.sections),
        any(section.matched for section in table_match.sections),
        table_match.unused_columns_appended,
    )
    if empty_report_reason:
        raise TemplateError(f"No report was written. {empty_report_reason}")
    with ReportBuilder(path) as builder:
        builder.add_report_table(table, template, tab_name)
    return table_match


class AbstractTabInfo(Protocol):
    """Abstract class for storing tab information."""

    tab_description: str
    tab_color: str | None
    add_to_toc: bool


@dataclass
class TabInfo:
    """Class storing tab information."""

    tab_description: str
    tab_color: str | None
    add_to_toc: bool


class AbstractTabWriter(Protocol):
    """Abstract class for writing content to a tab of an Excel file."""

    def write(
        self, workbook: xlsxwriter.Workbook, worksheet: xlsxwriter.worksheet.Worksheet
    ): ...


class AbstractTocWriter(Protocol):
    """Abstract class for writing a table of contents to a tab of an Excel file."""

    def set_tab_descriptions(
        self, tab_descriptions: dict[str, AbstractTabInfo]
    ) -> None: ...

    def write(
        self, workbook: xlsxwriter.Workbook, worksheet: xlsxwriter.worksheet.Worksheet
    ): ...


class ReportBuilder:
    """Builder of an Excel report with several tabs.

    Use it in a `with` block and add the tabs in the order in which they appear in the
    report:

    ```python
    with ReportBuilder("report.xlsx") as builder:
        builder.add_toc()
        builder.add_report_table(proteins, template, "Proteins")
        builder.add_table(samples, "Samples", tab_description="Sample names")
    ```

    The Excel file is written at the end of the `with` block. If an exception is raised
    inside the block, no file is written.

    Without a `with` block, call `build()` after adding all tabs, and then `close()` to
    write the Excel file. A builder writes one report: after `build()`, no more tabs can
    be added, and the report cannot be built again.

    Tables and templates are not copied when they are added, but used when the report is
    built. Changes made to them before that, also to the template that `add_table` and
    `add_report_table` return, therefore take effect. If the same template is added for
    two tabs, a change to it affects both tabs; add `template.copy()` to keep them
    independent.
    """

    workbook: xlsxwriter.Workbook | None
    filepath: str
    _tab_descriptions: dict[str, AbstractTabInfo]
    _tab_names: list[str]
    _tab_writers: dict[str, AbstractTabWriter]
    _toc_writers: dict[str, AbstractTocWriter]
    _report_built: bool

    def __init__(self, filepath: str | os.PathLike[str]):
        """Initialize the ReportBuilder instance.

        Args:
            filepath: The path of the Excel file where the report will be written.
        """
        self.workbook = None
        self.filepath = os.fspath(filepath)
        if not self.filepath.lower().endswith(".xlsx"):
            warnings.warn(
                f"The report path {Path(self.filepath).as_posix()!r} does not end in "
                "'.xlsx'. Excel may not open the file or recognize it as a workbook.",
                UserWarning,
                skip_file_prefixes=(os.path.dirname(__file__),),
            )
        self._tab_descriptions = {}
        self._tab_names = []
        self._tab_writers = {}
        self._toc_writers = {}
        self._report_built = False

    def __enter__(self) -> ReportBuilder:
        return self

    def __exit__(self, exc_type, exc_val, exc_tb) -> None:
        if exc_type is not None:
            return
        self.build()
        self.close()

    def build(self) -> None:
        """Open a Workbook object and write the report tabs to the Workbook.

        This method needs to be called after all tab writers have been added to the
        ReportBuilder to open a Workbook object and add the report tabs. To write the
        Excel file and close the Workbook object, the `close` method needs to be called
        after building the report.

        Raises:
            ValueError: If the report has already been built, also after `close()`.
            FileNotFoundError: If the parent directory of `filepath` does not exist.
        """
        if self._report_built:
            raise ValueError(
                "The report has already been built and cannot be built again. To write "
                "another report, create a new ReportBuilder."
            )
        parent = Path(self.filepath).parent
        if not parent.is_dir():
            raise FileNotFoundError(
                errno.ENOENT,
                "Output directory does not exist. Create it first",
                str(parent),
            )

        self.workbook = xlsxwriter.Workbook(self.filepath, {"use_zip64": True})
        worksheets = {}
        for tab_name in self._tab_names:
            worksheet = self.workbook.add_worksheet(tab_name)
            tab_info = self._tab_descriptions[tab_name]
            if tab_info.tab_color is not None:
                with _note_failing_tab(tab_name):
                    worksheet.set_tab_color(tab_info.tab_color)
            worksheets[tab_name] = worksheet

        for tab_name, toc_writer in self._toc_writers.items():
            with _note_failing_tab(tab_name):
                toc_writer.set_tab_descriptions(self._tab_descriptions)
                toc_writer.write(self.workbook, worksheets[tab_name])

        for tab_name, tab_writer in self._tab_writers.items():
            with _note_failing_tab(tab_name):
                tab_writer.write(self.workbook, worksheets[tab_name])

        self._report_built = True

    def close(self) -> None:
        """Close the report and write the Excel file.

        This method needs to be called after the report has been built to write the
        Excel file. After calling this method, the Workbook is closed and cannot be
        accessed anymore. If the file could not be written, for example because it is
        open in Excel, this method can be called again.

        Raises:
            ValueError: If the report has not been built yet.
            ValueError: If the report has already been closed.
            xlsxwriter.exceptions.FileCreateError: If the file cannot be created, for
                example because it is open in Excel.
        """
        if not self._report_built:
            raise ValueError(
                "The report has not been built yet. Call build() before close()."
            )
        if self.workbook is None:
            raise ValueError(
                "The report has already been closed, and its Excel file has been "
                "written. There is no need to call close() again."
            )
        try:
            self.workbook.close()
        except xlsxwriter.exceptions.FileCreateError as error:
            cause = error.args[0] if error.args else None
            if isinstance(cause, PermissionError) and not Path(self.filepath).is_dir():
                error.add_note(
                    "The file may be open in Excel or write access may be denied. "
                    "Close the file and call close() again (or call write_report() "
                    "again)."
                )
            raise
        self.workbook = None

    def add_report_table(
        self,
        table: pd.DataFrame,
        table_template: TableTemplate,
        tab_name: str,
        *,
        tab_description: str = "",
        tab_color: str | None = None,
        add_to_toc: bool = True,
    ) -> TableTemplate:
        """Add a tab to the Excel report containing a table formatted with xlsxreport.

        The table and the template are not copied, but used when the report is built, so
        changes made to them before that take effect. If the same template is added for
        two tabs, a change to it affects both; add `table_template.copy()` to avoid
        this.

        Args:
            table: The table to be added to the tab.
            table_template: The xlsxreport table template used for compiling the table
                sections that will be written to the tab.
            tab_name: The name of the Excel tab, must be unique and follow Excel tab
                naming rules.
            tab_description: The description of the tab that will be added to the table
                of contents, default "".
            tab_color: Optional, allows specifying a tab color for the Excel file. Must
                be a valid hex color code.
            add_to_toc: Whether to add the tab to a table of contents, default True.

        Returns:
            The table template used for compiling the table sections that will be
            written to the Excel file tab.

        Raises:
            TypeError: If `table` is not a pandas `DataFrame` or `table_template` is
                not a `TableTemplate`.
            ValueError: If `tab_name` is invalid or already used.
            ValueError: If the report has already been built.
        """
        require_table_template(table_template)
        require_dataframe(table)
        self.add_tab_writer(
            ReportTableWriter(table, table_template),
            tab_name,
            tab_description=tab_description,
            tab_color=tab_color,
            add_to_toc=add_to_toc,
        )
        return table_template

    def add_table(
        self,
        table: pd.DataFrame,
        tab_name: str,
        *,
        tab_description: str = "",
        tab_color: str | None = None,
        add_to_toc: bool = True,
    ) -> TableTemplate:
        """Add a tab to the Excel report containing a table with formatted headers.

        The table is written with a simple template that has no number formats, so
        Excel shows dates as plain numbers, such as 46023 for 2026-01-01. To show
        them as dates, add a format with a date `num_format` to the returned template
        and widen the column before the report is built, for example:
        `template.formats['date'] = {'num_format': 'yyyy-mm-dd'}`,
        `template.sections['all_columns']['column_format'] = {'Date': 'date'}`, and
        `template.sections['all_columns']['column_width'] = {'Date': 100}`. Do not add
        `'columns'` to `'all_columns'`: because it already has `'tag'`, adding
        `'columns'` turns it into a comparison section and drops the other columns.

        The header row is not frozen, so it scrolls with the table. To freeze it
        together with the first column, set `template.settings['freeze_cols'] = 1` in
        the returned template.

        The table is not copied either, but used when the report is built, so changes
        made to it before that take effect.

        Args:
            table: The table to be added to the tab.
            tab_name: The name of the Excel tab, must be unique and follow Excel tab
                naming rules.
            tab_description: The description of the tab that will be added to the table
                of contents, default "".
            tab_color: Optional, allows specifying a tab color for the Excel file. Must
                be a valid hex color code.
            add_to_toc: Whether to add the tab to a table of contents, default True.

        Returns:
            The table template used for compiling the table sections that will be
            written to the Excel file tab.

        Raises:
            TypeError: If `table` is not a pandas `DataFrame`.
            ValueError: If `tab_name` is invalid or already used.
            ValueError: If the report has already been built.
        """
        formats = {
            "header": {
                "bold": True,
                "align": "left",
                "valign": "vcenter",
                "text_wrap": True,
                "bottom": 2,
                "top": 2,
            },
        }
        sections = {"all_columns": {"tag": ""}}
        settings = {"freeze_cols": 0}
        table_template = TableTemplate.from_dict(
            {"formats": formats, "sections": sections, "settings": settings}
        )
        self.add_report_table(
            table,
            table_template,
            tab_name,
            tab_description=tab_description,
            tab_color=tab_color,
            add_to_toc=add_to_toc,
        )
        return table_template

    def add_toc(self, tab_name: str = "TOC") -> None:
        """Add a table of contents (TOC) tab to the Excel report.

        Args:
            tab_name: The name of the Excel tab, must be unique and follow Excel tab
                naming rules, default "TOC".

        Raises:
            ValueError: If `tab_name` is invalid or already used.
            ValueError: If the report has already been built.
        """
        self.add_toc_writer(TocWriter(), tab_name, add_to_toc=False)

    def add_tab_writer(
        self,
        writer: AbstractTabWriter,
        tab_name: str,
        *,
        tab_description: str = "",
        tab_color: str | None = None,
        add_to_toc: bool = True,
    ) -> None:
        """Add a tab writer instance to the ReportBuilder.

        This method adds a tab writer instance to the ReportBuilder, which is
        responsible for writing the content of a tab to the Excel file. The `write`
        method of the tab writer is called during the report building process to write
        the tab content to the specified tab of the Excel file.

        A custom tab writer can be an instance of any class that has this method:

        - `write(workbook, worksheet)`: Writes the content of the tab. Receives the
          `xlsxwriter.Workbook` of the report and the
          `xlsxwriter.worksheet.Worksheet` of the tab.

        For example, a writer for a tab with lines of text. The column is wide, and
        longer lines are wrapped, so that whole sentences can be read:

        ```python
        class TextWriter:
            def __init__(self, lines):
                self.lines = lines

            def write(self, workbook, worksheet):
                bold = workbook.add_format({"bold": True})
                wrap = workbook.add_format({"text_wrap": True})
                worksheet.set_column_pixels(0, 0, 600)
                worksheet.write_string(0, 0, "Notes", bold)
                for row, line in enumerate(self.lines, start=1):
                    worksheet.write_string(row, 0, line, wrap)

        with ReportBuilder("report.xlsx") as builder:
            builder.add_tab_writer(TextWriter(["Two samples failed."]), "Notes")
        ```

        Args:
            writer: A tab writer instance that will be used to write the tab content.
            tab_name: The name of the Excel tab, must be unique and follow Excel tab
                naming rules.
            tab_description: The description of the tab that will be added to the table
                of contents, default "".
            tab_color: Optional, allows specifying a tab color for the Excel file. Must
                be a valid hex color code.
            add_to_toc: Whether to add the tab to a table of contents, default True.

        Raises:
            ValueError: If `tab_name` is invalid or already used.
            ValueError: If the report has already been built.
        """
        self._add_tab_name(tab_name)
        self._tab_descriptions[tab_name] = TabInfo(
            tab_description, tab_color, add_to_toc
        )
        self._tab_writers[tab_name] = writer

    def add_toc_writer(
        self,
        writer: AbstractTocWriter,
        tab_name: str,
        *,
        tab_description: str = "",
        tab_color: str | None = None,
        add_to_toc: bool = True,
    ) -> None:
        """Add a table of contents (TOC) writer instance to the ReportBuilder.

        This method adds a TOC writer instance to the ReportBuilder, which is
        responsible for writing a table of contents tab in the Excel report. The
        `set_tab_descriptions` method of the TOC writer is called first during the
        report building process to pass the descriptions of the report tabs.
        Subsequently, the `write` method of the TOC writer is called to write the table
        of contents to the specified tab of the Excel file.

        A custom TOC writer can be an instance of any class that has these methods:

        - `set_tab_descriptions(tab_descriptions)`: Receives a dictionary with the names
          of all tabs of the report as keys. Each value has the attributes
          `tab_description`, `tab_color` (None if the tab has no color) and
          `add_to_toc`.
        - `write(workbook, worksheet)`: Writes the table of contents. Receives the
          `xlsxwriter.Workbook` of the report and the
          `xlsxwriter.worksheet.Worksheet` of the tab.

        Args:
            writer: A TOC writer instance that will be used to write the table of
                contents.
            tab_name: The name of the Excel tab, must be unique and follow Excel tab
                naming rules.
            tab_description: The description of the tab that will be added to the table
                of contents, default "".
            tab_color: Optional, allows specifying a tab color for the Excel file. Must
                be a valid hex color code.
            add_to_toc: Whether to add the tab to a table of contents, default True.

        Raises:
            ValueError: If `tab_name` is invalid or already used.
            ValueError: If the report has already been built.
        """
        self._add_tab_name(tab_name)
        self._tab_descriptions[tab_name] = TabInfo(
            tab_description, tab_color, add_to_toc
        )
        self._toc_writers[tab_name] = writer

    def _add_tab_name(self, tab_name: str) -> None:
        """Add a tab name after checking the name and that tabs can still be added.

        During the report build process, the added tab names are used to create the tabs
        in the Excel file.

        Args:
            tab_name: The name of the Excel tab, must be unique and follow Excel tab
                naming rules.
        """
        if self._report_built:
            raise ValueError(
                f"The tab {tab_name!r} cannot be added, because the report has already "
                "been built. Add all tabs before calling build() or leaving the with "
                "block. To write another report, create a new ReportBuilder."
            )
        _validate_tab_name(tab_name)
        for used_name in self._tab_names:
            if tab_name.lower() == used_name.lower():
                raise ValueError(
                    f"Tab name {tab_name!r} is already used by the tab {used_name!r}. "
                    "All tab names must be unique, and Excel does not distinguish "
                    "between upper and lower case."
                )
        self._tab_names.append(tab_name)


class ReportTableWriter:
    """Class for writing a table formatted with xlsxreport to an Excel tab."""

    def __init__(
        self,
        table: pd.DataFrame,
        table_template: TableTemplate,
    ):
        self._table = table
        self._table_template = table_template

    def write(
        self,
        workbook: xlsxwriter.Workbook,
        worksheet: xlsxwriter.worksheet.Worksheet,
    ) -> None:
        """Write the formatted table to the Excel file.

        The warnings of XlsxReport name the tab.

        Args:
            workbook: The xlsxwriter.Workbook instance that represents the Excel file.
            worksheet: The xlsxwriter.worksheet.Worksheet instance that represents
                the tab where the table will be written.
        """
        tab_name = str(worksheet.get_name())
        # Two blocks, so that a warning that the caller turns into an error stops the
        # report before the table is written.
        with _name_tab_in_warnings(tab_name):
            compiled_sections = prepare_compiled_sections(
                self._table_template, self._table
            )
        with _name_tab_in_warnings(tab_name):
            SectionWriter(workbook).write_sections(
                worksheet, compiled_sections, self._table_template.settings
            )


class TocWriter:
    """Class for writing a Table of Contents to an Excel tab.

    Attributes:
        tab_descriptions: A dictionary with tab names as keys and `TabInfo`
            instances as values. The `TabInfo` instances contain information about
            the tab description, and whether the tab should be added to the TOC.
    """

    def __init__(self):
        self.tab_descriptions = {}

    def set_tab_descriptions(self, tab_descriptions: dict[str, AbstractTabInfo]):
        """Set the tab descriptions that are used for writing the table of contents."""
        self.tab_descriptions = tab_descriptions

    def write(
        self,
        workbook: xlsxwriter.Workbook,
        worksheet: xlsxwriter.worksheet.Worksheet,
    ) -> None:
        """Write the table of contents (TOC) to the Excel file.

        Args:
            workbook: The xlsxwriter.Workbook instance that represents the Excel file.
            worksheet: The xlsxwriter.worksheet.Worksheet instance that represents
                the tab where the table of contents will be written.
        """
        name_column_width = 250
        description_column_width = 650

        worksheet.set_column_pixels(0, 0, name_column_width)
        worksheet.set_column_pixels(1, 1, description_column_width)
        _write_toc(workbook, worksheet, self.tab_descriptions)


def _write_toc(
    workbook: xlsxwriter.Workbook,
    worksheet: xlsxwriter.worksheet.Worksheet,
    tab_descriptions: dict[str, AbstractTabInfo],
    first_row: int = 0,
) -> None:
    """Write a table of contents to an Excel worksheet."""
    header_format = workbook.add_format(
        {
            "font_size": 14,
            "bold": True,
            "bg_color": "#d9d9d9",
            "top": 2,
            "bottom": 2,
            "left": 2,
            "right": 2,
        }
    )
    description_format = workbook.add_format({"text_wrap": True, "right": 2})
    name_format = workbook.add_format(
        {
            "text_wrap": True,
            "font_color": "#007F96",
            "underline": 1,
            "valign": "vcenter",
            "left": 2,
        }
    )
    bottom_format = workbook.add_format({"valign": "vcenter", "top": 2})

    worksheet.merge_range(
        first_row, 0, first_row, 1, "Table of contents", header_format
    )
    row = first_row + 1
    for tab_name, tab_info in tab_descriptions.items():
        if not tab_info.add_to_toc:
            continue
        # Excel escapes an apostrophe in a quoted sheet name by doubling it.
        sheet_reference = tab_name.replace("'", "''")
        worksheet.write_url(
            row, 0, f"internal:'{sheet_reference}'!A1", name_format, string=tab_name
        )
        if tab_info.tab_description:
            worksheet.write_string(row, 1, tab_info.tab_description, description_format)
        else:
            worksheet.write_blank(row, 1, None, description_format)
        row += 1
    worksheet.write_blank(row, 0, None, bottom_format)
    worksheet.write_blank(row, 1, None, bottom_format)


@contextmanager
def _note_failing_tab(tab_name: str) -> Iterator[None]:
    """Add the name of the tab being written to any exception raised in the block."""
    try:
        yield
    except Exception as error:
        error.add_note(f"The error occurred while writing the report tab {tab_name!r}.")
        raise


@contextmanager
def _name_tab_in_warnings(tab_name: str) -> Iterator[None]:
    """Add the name of the tab being written to the warnings of XlsxReport in the block.

    The warnings are emitted again at the end of the block, also after an exception, so
    that the warning filters of the caller apply to them. The warnings of other
    packages are shown without a change if the filters of the caller let them pass.
    """
    package_directory = os.path.dirname(__file__)
    caught: list[warnings.WarningMessage] = []
    try:
        with warnings.catch_warnings(record=True) as caught:
            warnings.filterwarnings("always", module=r"xlsxreport\.")
            yield
    finally:
        for warning in caught:
            if warning.filename.startswith(package_directory):
                warnings.warn(
                    f"{warning.message} The warning occurred while writing the report "
                    f"tab {tab_name!r}.",
                    warning.category,
                    stacklevel=1,
                )
            else:
                warnings.showwarning(
                    warning.message, warning.category, warning.filename, warning.lineno
                )


def _validate_tab_name(tab_name: str):
    """Validate the tab name according to Excel rules.

    Excel tab name rules:
    - The tab name cannot be empty.
    - The symbols [ ] : * ? / \\ are not allowed in tab names
    - The tab name must be less than 32 characters.
    - The tab name cannot begin or end with an apostrophe.
    - Excel reserved tab name “History” is forbidden, also case insensitive variants
      such as “history” or “HISTORY”.
    """
    if not tab_name:
        raise ValueError("The tab name is empty. Give each tab a name.")
    if len(tab_name) > 31:
        raise ValueError(
            f"Tab name '{tab_name}' is too long, must be less than 32 characters"
        )
    if any([i in tab_name for i in ["[", "]", ":", "*", "?", "/", "\\"]]):
        raise ValueError(
            f"Tab name '{tab_name}' contains invalid characters: [ ] : * ? / \\"
        )
    if tab_name.startswith("'") or tab_name.endswith("'"):
        raise ValueError(
            f"Tab name '{tab_name}' cannot begin or end with an apostrophe"
        )
    if tab_name.lower() == "history":
        raise ValueError(f"Tab name '{tab_name}' is a reserved name")
