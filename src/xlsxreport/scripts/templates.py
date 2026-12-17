"""Commands to list, copy and locate table template files."""

from __future__ import annotations

import pathlib
import shutil

import click

import xlsxreport.appdir

PATH_COLOR = "yellow"


@click.group()
def templates_command():
    """List, copy and locate table template files.

    A template can be used by its filename if it is in the user template directory or
    bundled with XlsxReport. A user template replaces a bundled template with the same
    filename.
    """


@templates_command.command(name="list")
def list_command():
    """List the templates that can be used by filename, with their source."""
    for template in xlsxreport.appdir.list_templates():
        note = " (overrides bundled)" if template.overrides_bundled else ""
        click.echo(f"{template.name}  {template.source}{note}")


@templates_command.command(name="copy")
@click.argument("name")
@click.argument("dest", required=False, default=".", type=click.Path())
@click.option(
    "--overwrite", is_flag=True, default=False, help="Overwrite an existing file."
)
def copy_command(name: str, dest: str, overwrite: bool):
    """Copy the template NAME to DEST, to edit it or to use it as a starting point.

    NAME is the filename of a template listed by `xlsxreport templates list`. DEST is
    a file path or a directory, by default the current directory. A DEST that ends
    with a slash is a directory.
    """
    templates = {
        template.name: template for template in xlsxreport.appdir.list_templates()
    }
    if name not in templates:
        raise click.ClickException(
            f"Unknown template {name!r}. Run `xlsxreport templates list` to see the "
            "available templates."
        )
    source = pathlib.Path(templates[name].path)
    is_directory = dest.endswith(("/", "\\")) or pathlib.Path(dest).is_dir()
    target = pathlib.Path(dest, name) if is_directory else pathlib.Path(dest)
    if target.exists() and target.samefile(source):
        raise click.ClickException(
            f"{_format_filename(target)} is the template itself, it cannot be copied "
            "onto itself."
        )
    if target.exists() and not overwrite:
        raise click.ClickException(
            f"{_format_filename(target)} already exists. Use --overwrite to replace it."
        )
    if not target.parent.is_dir():
        raise click.ClickException(
            f"Directory {_format_filename(target.parent)} does not exist."
        )
    shutil.copyfile(source, target)
    click.echo(f"Copied {name} to {_format_filename(target)}")


@templates_command.command(name="dir")
@click.option(
    "-r",
    "--reveal",
    is_flag=True,
    default=False,
    help="Open the directory in the file explorer.",
)
def dir_command(reveal: bool):
    """Print the user template directory, and create it if it does not exist.

    Templates in this directory can be used by filename.
    """
    directory = pathlib.Path(xlsxreport.appdir.locate_appdir())
    directory.mkdir(parents=True, exist_ok=True)
    click.echo(_format_filename(directory))
    if reveal:
        click.launch(str(directory))


def _format_filename(filename: str | pathlib.Path) -> str:
    return click.style(
        pathlib.Path(click.format_filename(filename)).as_posix(), fg=PATH_COLOR
    )
