"""Command to compile a formatted Excel from a csv file and a formatting template."""

from __future__ import annotations

import os
import pathlib
import warnings

import click
import pandas as pd

from xlsxreport import ReportBuilder, TableTemplate, TemplateError, get_template_path

HELP = {
    "outfile": (
        "Path of the report file. A relative path is relative to the current "
        "directory. By default, the report is written next to `INFILE`, with its file "
        "extension replaced by '.report.xlsx'."
    ),
    "outpath": "Deprecated, use `-o/--outfile` instead.",
    "sep": (
        "Delimiter to use for the input file. By default ',' for a file ending in "
        "'.csv', otherwise \\t."
    ),
    "reveal": "Open the compiled Excel report file in the default application.",
}
PATH_COLOR = "yellow"
OUTPATH_DEPRECATION_NOTICE = (
    "The `--outpath` option of `xlsxreport compile` is deprecated and will be removed "
    "after version 0.2.0. Use `-o/--outfile` instead, which now takes a path."
)


@click.command()
@click.argument("infile", type=click.Path(exists=True, readable=True))
@click.argument("template")
@click.option(
    "-o",
    "--outfile",
    type=click.Path(dir_okay=False, writable=True),
    help=HELP["outfile"],
)
@click.option(
    "--outpath", type=click.Path(dir_okay=False, writable=True), help=HELP["outpath"]
)
@click.option("-s", "--sep", help=HELP["sep"])
@click.option("-r", "--reveal", is_flag=True, default=False, help=HELP["reveal"])
def compile_excel_command(infile, template, outfile, outpath, sep, reveal) -> None:
    """Create a formatted Excel report from a csv INFILE and a formatting TEMPLATE file.

    The TEMPLATE argument is first used to look for a file with the specified filepath.
    If no file is found, the xlsxreport appdata directory is searched, and finally the
    default templates bundled with the package.
    """
    if outpath:
        click.echo(OUTPATH_DEPRECATION_NOTICE, err=True)
    report_path = _get_report_output_path(infile, outfile, outpath)
    if report_path.endswith(("/", "\\")):
        raise click.ClickException(
            f"The report path {_format_filename(report_path)} is a directory. Give "
            "the path of the report file, for example 'reports/table.report.xlsx'."
        )
    report_parent = pathlib.Path(report_path).parent
    if not report_parent.is_dir():
        raise click.ClickException(
            f"Output directory does not exist: {_format_filename(str(report_parent))}"
        )
    try:
        template_path = get_template_path(template)
    except FileNotFoundError as error:
        raise click.ClickException(
            f"Invalid value for 'TEMPLATE': {_format_filename(template)} "
            " does not exist."
        ) from error
    if sep is None:
        sep = "," if infile.lower().endswith(".csv") else "\t"

    click.echo("Generating formatted Excel report:")
    click.echo("----------------------------------")
    click.echo(f"Input file:    {_format_filename(infile)}")
    click.echo(f"Template file: {_format_filename(template_path)}")
    click.echo(f"Report file:   {_format_filename(report_path)}")

    try:
        compile_excel(infile, template_path, report_path, sep)
    except TemplateError as error:
        raise click.ClickException(str(error)) from error
    if reveal:
        click.launch(report_path)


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

    with ReportBuilder(outpath) as builder:
        builder.add_report_table(table, table_template, "Report")


def _get_report_output_path(
    infile: str, outfile: str | None, outpath: str | None
) -> str:
    """Return the path for the Excel report file."""
    if outpath:
        report_path = outpath
    elif outfile:
        report_path = outfile
    else:
        infilename = os.path.basename(infile)
        outfilename = ".".join(infilename.split(".")[:-1]) + ".report.xlsx"
        report_path = os.path.join(os.path.dirname(infile), outfilename)
    return report_path


def _format_filename(filename: str) -> str:
    return click.style(
        pathlib.Path(click.format_filename(filename)).as_posix(), fg=PATH_COLOR
    )
