"""Commands to list and add table template files, and to print their directory."""

from __future__ import annotations

import pathlib
import shutil
from typing import Annotated

from cyclopts import App, CycloptsError, Parameter
from cyclopts.types import ExistingFile

import xlsxreport.appdir
from xlsxreport import check_template, list_templates
from xlsxreport.scripts._app import (
    PATH_STYLE,
    CommandError,
    echo,
    echo_json,
    echo_template_issues,
    format_count,
    format_path,
    handle_template_read_errors,
    reveal_path,
)
from xlsxreport.validate import IssueLevel

templates_app = App(
    name="templates",
    help=(
        "List and add table template files, and print their directory.\n\n"
        "A template can be used by its filename if it is in the user template "
        "directory or bundled with XlsxReport. A user template replaces a bundled "
        "template with the same filename.\n\n"
        "The user template directory belongs to one user account. Other accounts on "
        "the same computer do not see its templates, but can use a template by its "
        "file path."
    ),
)


@templates_app.command(name="list")
def list_command(*, as_json: Annotated[bool, Parameter(name="--json")] = False) -> None:
    """List the templates that can be used by filename, with their source.

    With --json, the output is an object with one key:

      templates  list of the available templates, sorted by filename

    Each object in "templates" has the keys:

      name               filename of the template
      path               path to the template file
      source             "user" or "bundled"
      overrides_bundled  true if a user template replaces a bundled one

    Args:
        as_json: Print the result as JSON.
    """
    templates = list_templates()
    if as_json:
        echo_json({"templates": templates})
        return
    for template in templates:
        note = " (overrides bundled)" if template.overrides_bundled else ""
        echo(f"{template.name}  {template.source}{note}")


@templates_app.command(name="add")
def add_command(file: ExistingFile, /, *, overwrite: bool = False) -> int:
    """Copy FILE into the user template directory so it can be used by filename.

    Validates FILE before copying. A template with errors is not added (exit code 1). \
A template with warnings is added and its warnings are printed.

    Args:
        file: Path to a `.yaml` or `.yml` template file.
        overwrite: Replace an existing template with the same filename.
    """
    if file.suffix not in {".yaml", ".yml"}:
        raise CycloptsError(
            msg=(
                f"Invalid value for 'FILE': {format_path(file)} must end in "
                "'.yaml' or '.yml' (in lowercase)."
            )
        )
    directory = pathlib.Path(xlsxreport.appdir.locate_appdir())
    target = directory / file.name
    if target.exists() and target.samefile(file):
        raise CycloptsError(
            msg=(
                f"{format_path(file)} is already in the user template directory "
                "and cannot be copied onto itself."
            )
        )
    if target.exists() and not overwrite:
        raise CycloptsError(
            msg=f"{format_path(target)} already exists. Use --overwrite to replace it."
        )
    with handle_template_read_errors(file):
        issues = check_template(file)
    errors = [issue for issue in issues if issue.level is IssueLevel.ERROR]
    if errors:
        echo(
            "Template ",
            (format_path(file), PATH_STYLE),
            f" has {format_count(len(errors), 'error')}, it was not added:",
        )
        echo_template_issues(issues)
        return 1
    if issues:
        echo(
            "Template ",
            (format_path(file), PATH_STYLE),
            f" has {format_count(len(issues), 'warning')}:",
        )
        echo_template_issues(issues)
    try:
        directory.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(file, target)
    except OSError as error:
        raise CommandError(
            f"Could not write template to {format_path(target)}: {error}"
        ) from error
    echo(f"Added {file.name} to ", (format_path(target), PATH_STYLE))
    if any(
        template.name == file.name and template.overrides_bundled
        for template in list_templates()
    ):
        echo("It is used instead of the bundled template with the same name.")
    return 0


@templates_app.command(name="dir")
def dir_command(
    *, reveal: Annotated[bool, Parameter(name=["-r", "--reveal"])] = False
) -> None:
    """Print the user template directory.

    Templates in this directory can be used by filename. The directory belongs to one \
user account, so other accounts on the same computer do not see its templates.

    The path is printed even if the directory does not exist yet. 'xlsxreport \
templates add' creates the directory when it adds a template. With --reveal, creates \
the directory if it does not exist and opens it in the file explorer.

    Args:
        reveal: Create the directory if missing and open it in the file explorer.
    """
    directory = pathlib.Path(xlsxreport.appdir.locate_appdir())
    if reveal:
        try:
            directory.mkdir(parents=True, exist_ok=True)
        except OSError as error:
            raise CommandError(
                "Could not create the user template directory "
                f"{format_path(directory)}: {error}"
            ) from error
    echo((format_path(directory), PATH_STYLE))
    if reveal:
        reveal_path(directory)
