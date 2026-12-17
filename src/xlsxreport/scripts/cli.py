"""Command line interface for xlsxreport."""

from __future__ import annotations

import click

from xlsxreport.scripts.appdir import appdir_command
from xlsxreport.scripts.compile_excel import compile_excel_command
from xlsxreport.scripts.templates import templates_command
from xlsxreport.scripts.validate import validate_command


@click.group()
@click.version_option(package_name="xlsxreport")
def cli():
    """Command line interface for xlsxreport."""
    pass


cli.add_command(appdir_command, name="appdir")
cli.add_command(compile_excel_command, name="compile")
cli.add_command(templates_command, name="templates")
cli.add_command(validate_command, name="validate")

if __name__ == "__main__":
    cli()
