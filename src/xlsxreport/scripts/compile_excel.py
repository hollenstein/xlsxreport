"""Command to compile a formatted Excel from a csv file and a formatting template."""

from __future__ import annotations

import pathlib
import warnings
from typing import Annotated

import pandas as pd
from cyclopts import CycloptsError, Parameter
from cyclopts.types import ExistingFile

from xlsxreport import TableTemplate, TemplateError, write_report
from xlsxreport.scripts._app import (
    PATH_STYLE,
    CommandError,
    echo,
    format_path,
    resolve_template_path,
    reveal_path,
)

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
    reveal: Annotated[bool, Parameter(name=["-r", "--reveal"])] = False,
) -> None:
    """Create a formatted Excel report from a tabular INFILE and a YAML TEMPLATE.

    The TEMPLATE argument is first used to look for a file with the specified \
filepath. If no file is found, the xlsxreport appdata directory is searched, \
and finally the default templates bundled with the package.

    Args:
        infile: Path to the input tabular file.
        template: Path or filename of the formatting template file.
        outfile: Path of the report file. A relative path is relative to the \
current directory. By default, the report is written next to `INFILE`, with \
its file extension replaced by '.report.xlsx'.
        outpath: Deprecated, use `-o/--outfile` instead.
        sep: Delimiter to use for the input file. By default ',' for a file \
ending in '.csv', otherwise \\t.
        reveal: Open the compiled Excel report file in the default application.
    """
    if outpath:
        echo(OUTPATH_DEPRECATION_NOTICE, err=True)
    report_path = _get_report_output_path(infile, outfile, outpath)
    if report_path.endswith(("/", "\\")) or pathlib.Path(report_path).is_dir():
        raise CycloptsError(
            msg=(
                f"The report path {format_path(report_path)} is a directory. Give "
                "the path of the report file, for example 'reports/table.report.xlsx'."
            )
        )
    report_parent = pathlib.Path(report_path).parent
    if not report_parent.is_dir():
        raise CommandError(
            f"Output directory does not exist: {format_path(report_parent)}"
        )
    template_path = resolve_template_path(template)
    if sep is None:
        sep = "," if infile.suffix.lower() == ".csv" else "\t"

    echo("Generating formatted Excel report:")
    echo("----------------------------------")
    echo("Input file:    ", (format_path(infile), PATH_STYLE))
    echo("Template file: ", (format_path(template_path), PATH_STYLE))
    echo("Report file:   ", (format_path(report_path), PATH_STYLE))

    try:
        compile_excel(str(infile), template_path, report_path, sep)
    except TemplateError as error:
        raise CommandError(str(error)) from error
    if reveal:
        reveal_path(report_path, note="Report was written to")


def compile_excel(infile: str, template: str, outpath: str, sep: str = "\t") -> None:
    r"""Create a formatted Excel report from a csv infile and a table template file.

    The report file is written only if the whole report could be created; after an
    error, no file is written.

    Args:
        infile: Path to the input csv file.
        template: Path to the formatting template file.
        outpath: Output path of the Excel report file.
        sep: Delimiter to use for the input file, by default \t.

    Raises:
        TemplateError: If the template file has errors. The table is then not read.
    """
    table_template = TableTemplate.load(template)
    with warnings.catch_warnings():
        warnings.simplefilter(action="ignore", category=pd.errors.DtypeWarning)
        table = pd.read_csv(infile, sep=sep)

    write_report(table, table_template, outpath, tab_name="Report")


def _get_report_output_path(
    infile: pathlib.Path, outfile: str | None, outpath: str | None
) -> str:
    """Return the path for the Excel report file."""
    if outpath:
        return outpath
    if outfile:
        return outfile
    return str(infile.with_suffix(".report.xlsx"))
