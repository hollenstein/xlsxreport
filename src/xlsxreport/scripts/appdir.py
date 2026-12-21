"""Command to setup the xlsxreport app directory and copy default template files."""

from __future__ import annotations

import os
from typing import Annotated

from cyclopts import Parameter

import xlsxreport.appdir
from xlsxreport.scripts._app import (
    PATH_STYLE,
    CommandError,
    echo,
    format_path,
    reveal_path,
)

DEPRECATION_NOTICE = (
    "`xlsxreport appdir` is deprecated. Use `xlsxreport templates` instead: "
    "`templates dir` prints the template directory, `templates list` lists the "
    "templates and `templates add` adds one."
)


def appdir_command(
    *,
    setup: bool = False,
    overwrite: bool = False,
    reveal: Annotated[bool, Parameter(name=["-r", "--reveal"])] = False,
    templates: Annotated[bool, Parameter(name=["-t", "--templates"])] = False,
) -> None:
    """Deprecated, use `xlsxreport templates` instead.

    Locate app directory, optionally create the directory and copy default \
table template files.

    Args:
        setup: Create XlsxReport app directory and copy default table template \
files.
        overwrite: Overwrite existing table template files when creating the \
app directory with the '--setup' option.
        reveal: Reveal the app directory in the file explorer.
        templates: List the table template files in the app directory.
    """
    echo(DEPRECATION_NOTICE, err=True)
    appdir = xlsxreport.appdir.locate_appdir()
    if setup:
        if not os.path.isdir(appdir):
            echo(
                "Creating XlsxReport app directory at: ",
                (format_path(appdir), PATH_STYLE),
            )
        else:
            echo(
                "XlsxReport app directory found at: ", (format_path(appdir), PATH_STYLE)
            )

        if overwrite:
            echo(
                "Copying default table templates to the app directory, overwriting "
                "existing files"
            )
        else:
            echo("Copying missing default table templates to the app directory")
        xlsxreport.appdir.setup_appdir(overwrite_templates=overwrite)
    elif not os.path.isdir(appdir):
        if reveal:
            raise CommandError(
                f"XlsxReport app directory not found at {format_path(appdir)}. "
                "Run `xlsxreport templates dir --reveal` to create and open it."
            )
        echo(
            "XlsxReport app directory not found, run `xlsxreport appdir --setup` "
            "to create the app directory."
        )
        return

    if not any([setup, reveal, templates]):
        echo((format_path(appdir), PATH_STYLE))
    if templates:
        echo("Table template files in the app directory:")
        for template in xlsxreport.appdir.get_appdir_templates():
            echo("  ", (format_path(template), PATH_STYLE))
    if reveal:
        reveal_path(appdir)
