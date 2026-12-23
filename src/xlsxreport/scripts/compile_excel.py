"""Command to compile a formatted Excel from a csv file and a formatting template."""

from __future__ import annotations

import pathlib
from typing import Annotated

import xlsxwriter.exceptions  # type: ignore
from cyclopts import Parameter, validators
from cyclopts.types import ExistingFile

from xlsxreport import TableTemplate, write_report
from xlsxreport.compiler import TableMatch, format_empty_sections
from xlsxreport.exceptions import TemplateError
from xlsxreport.scripts._app import (
    PATH_STYLE,
    CommandError,
    check_outfile_path,
    echo,
    echo_json,
    format_count,
    format_path,
    handle_template_read_errors,
    resolve_template_path,
    reveal_path,
    table_match_to_dict,
)
from xlsxreport.scripts._io import read_table

OUTPATH_DEPRECATION_NOTICE = (
    "The `--outpath` option of `xlsxreport compile` is deprecated and will be removed "
    "after version 0.2.0. Use `-o/--outfile` instead, which now takes a path."
)


def compile_excel_command(
    infile: ExistingFile,
    template: str,
    /,
    *,
    outfile: Annotated[str | None, Parameter(name=["-o", "--outfile"])] = None,
    outpath: Annotated[str | None, Parameter(name="--outpath", show=False)] = None,
    sep: Annotated[str | None, Parameter(name=["-s", "--sep"])] = None,
    nrows: Annotated[
        int | None, Parameter(name="--nrows", validator=validators.Number(gte=1))
    ] = None,
    reveal: Annotated[bool, Parameter(name=["-r", "--reveal"])] = False,
    as_json: Annotated[bool, Parameter(name="--json")] = False,
) -> None:
    """Create a formatted Excel report from a tabular INFILE and a YAML TEMPLATE.

    The TEMPLATE argument is first used to look for a file with the specified \
filepath. If no file is found, the xlsxreport appdata directory is searched, \
and finally the default templates bundled with the package.

    If no section of the template matches a column of the table, no report is \
written. A template without sections is only accepted with the setting \
'append_remaining_columns: true'.

    Columns with identifiers such as 007, 2310009E13 or whole numbers with more \
than 15 digits are read as text. Values such as NA, None, null and empty fields are \
read as missing values, also in text columns, and are empty cells in \
the report.

    With --json, the output is an object with two keys:

      report       object that describes the written report file
      table_match  how the template fits the table

    The object "report" has the keys:

      path     path of the report file
      rows     number of table rows in the report, without the header
      preview  true if only the first rows were read because of --nrows

    The object "table_match" has the same keys as in the output of 'xlsxreport \
validate --table TABLE --json', which 'xlsxreport validate --help' describes.

    Args:
        infile: Path to the input tabular file.
        template: Path or filename of the formatting template file.
        outfile: Path of the report file. A relative path is relative to the \
current directory. By default, the report is written next to `INFILE`, with \
its file extension replaced by '.report.xlsx' (or '.preview.xlsx' with --nrows).
        outpath: Deprecated, use `-o/--outfile` instead.
        sep: Delimiter to use for the input file. By default ',' for a file \
ending in '.csv', otherwise \\t.
        nrows: Compile a quick preview from only the first N rows. Without -o, \
the preview is written next to `INFILE` with its file extension replaced by \
'.preview.xlsx'. Colour scales and the check for already log-transformed values \
use only those rows, and problems in later rows stay hidden.
        reveal: Open the compiled Excel report file in the default application.
        as_json: Print the result as JSON.
    """
    if outpath:
        echo(OUTPATH_DEPRECATION_NOTICE, err=True)
    report_path = _get_report_output_path(
        infile, outfile, outpath, preview=nrows is not None
    )
    check_outfile_path(report_path, label="report", example="reports/table.report.xlsx")
    template_path = resolve_template_path(template)

    if not as_json:
        echo("Generating formatted Excel report:")
        echo("----------------------------------")
        echo("Input file:    ", (format_path(infile), PATH_STYLE))
        echo("Template file: ", (format_path(template_path), PATH_STYLE))
        echo("Report file:   ", (format_path(report_path), PATH_STYLE))

    with handle_template_read_errors(template_path):
        try:
            table_template = TableTemplate.load(template_path)
        except TemplateError as error:
            raise CommandError(str(error)) from error

    table = read_table(infile, sep, nrows=nrows)

    try:
        table_match = write_report(
            table, table_template, report_path, tab_name="Report"
        )
    except xlsxwriter.exceptions.FileCreateError as error:
        cause = error.args[0] if error.args else error
        reason = getattr(cause, "strerror", None) or str(cause)
        raise CommandError(
            f"Could not write the report file {format_path(report_path)}: {reason}. "
            "Close the file if it is open in Excel and check write permissions."
        ) from error
    except xlsxwriter.exceptions.FileSizeError as error:
        raise CommandError(
            f"The report file {format_path(report_path)} is incomplete, because the "
            "report is too large for an Excel file. Use a table with fewer rows or "
            "columns."
        ) from error
    except xlsxwriter.exceptions.XlsxFileError as error:
        raise CommandError(
            f"Could not write the report file {format_path(report_path)}: {error}"
        ) from error
    except TemplateError as error:
        message = (
            f"The template {format_path(template_path)} cannot be used with the table "
            f"{format_path(infile)}. {error}"
        )
        if table_template.sections:
            message += (
                " Use --sep if the file has another separator, or run 'xlsxreport "
                "validate TEMPLATE --table TABLE' to compare the template with the "
                "table."
            )
        raise CommandError(message) from error
    except (ValueError, TypeError) as error:
        raise CommandError(
            f"The report could not be created from {format_path(infile)} with the "
            f"template {format_path(template_path)}: {_format_error_with_notes(error)}"
        ) from error

    if as_json:
        report = {
            "path": format_path(report_path),
            "rows": len(table),
            "preview": nrows is not None,
        }
        echo_json({"report": report, "table_match": table_match_to_dict(table_match)})
    else:
        echo(_format_summary(table_match))
    if reveal:
        reveal_path(report_path, note="Report was written to")


def _get_report_output_path(
    infile: pathlib.Path,
    outfile: str | None,
    outpath: str | None,
    *,
    preview: bool = False,
) -> str:
    """Return the path for the Excel report file."""
    if outpath:
        return outpath
    if outfile:
        return outfile
    suffix = ".preview.xlsx" if preview else ".report.xlsx"
    return str(infile.with_suffix(suffix))


def _format_summary(table_match: TableMatch) -> str:
    section_count = sum(1 for section in table_match.sections if section.matched)
    column_count = sum(len(section.matched) for section in table_match.sections)
    unmatched_count = sum(len(section.unmatched) for section in table_match.sections)
    unused_count = len(table_match.unused_columns)
    usage = (
        "Appended as hidden columns"
        if table_match.unused_columns_appended
        else "Not written"
    )
    summary = (
        f"Matched {format_count(section_count, 'section')} with "
        f"{format_count(column_count, 'column')}. "
        f"Not found: {format_count(unmatched_count, 'template column')}. "
        f"{usage}: {format_count(unused_count, 'table column')}."
    )
    empty_sections = format_empty_sections(table_match)
    if empty_sections:
        summary += (
            f"\n{empty_sections}. Run 'xlsxreport validate TEMPLATE --table TABLE' to "
            "see why."
        )
    return summary


def _format_error_with_notes(error: Exception) -> str:
    return "\n".join([str(error), *getattr(error, "__notes__", ())])
