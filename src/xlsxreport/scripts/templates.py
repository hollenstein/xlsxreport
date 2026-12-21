"""Commands to list, copy and locate table template files."""

from __future__ import annotations

import pathlib
import shutil
from typing import Annotated

from cyclopts import App, Parameter

import xlsxreport.appdir
from xlsxreport.scripts._app import (
    PATH_STYLE,
    CommandError,
    echo,
    format_path,
    reveal_path,
)

templates_app = App(
    name="templates",
    help=(
        "List, copy and locate table template files.\n\n"
        "A template can be used by its filename if it is in the user template "
        "directory or bundled with XlsxReport. A user template replaces a bundled "
        "template with the same filename."
    ),
)


@templates_app.command(name="list")
def list_command() -> None:
    """List the templates that can be used by filename, with their source."""
    for template in xlsxreport.appdir.list_templates():
        note = " (overrides bundled)" if template.overrides_bundled else ""
        echo(f"{template.name}  {template.source}{note}")


@templates_app.command(name="copy")
def copy_command(name: str, dest: str = ".", /, *, overwrite: bool = False) -> None:
    """Copy the template NAME to DEST, to edit it or to use it as a starting point.

    Args:
        name: Filename of a template listed by `xlsxreport templates list`.
        dest: File path or directory to copy to, by default the current \
directory. A DEST that ends with a slash is a directory.
        overwrite: Overwrite an existing file.
    """
    templates = {
        template.name: template for template in xlsxreport.appdir.list_templates()
    }
    if name not in templates:
        raise CommandError(
            f"Unknown template {name!r}. Run `xlsxreport templates list` to see the "
            "available templates."
        )
    source = pathlib.Path(templates[name].path)
    is_directory = dest.endswith(("/", "\\")) or pathlib.Path(dest).is_dir()
    target = pathlib.Path(dest, name) if is_directory else pathlib.Path(dest)
    if target.exists() and target.samefile(source):
        raise CommandError(
            f"{format_path(target)} is the template itself, it cannot be copied "
            "onto itself."
        )
    if target.exists() and not overwrite:
        raise CommandError(
            f"{format_path(target)} already exists. Use --overwrite to replace it."
        )
    if not target.parent.is_dir():
        raise CommandError(f"Directory {format_path(target.parent)} does not exist.")
    shutil.copyfile(source, target)
    echo(f"Copied {name} to ", (format_path(target), PATH_STYLE))


@templates_app.command(name="dir")
def dir_command(
    *, reveal: Annotated[bool, Parameter(name=["-r", "--reveal"])] = False
) -> None:
    """Print the user template directory, and create it if it does not exist.

    Templates in this directory can be used by filename.

    Args:
        reveal: Open the directory in the file explorer.
    """
    directory = pathlib.Path(xlsxreport.appdir.locate_appdir())
    directory.mkdir(parents=True, exist_ok=True)
    echo((format_path(directory), PATH_STYLE))
    if reveal:
        reveal_path(directory)
