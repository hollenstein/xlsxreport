"""Command to create a new YAML table template file to edit."""

from __future__ import annotations

import pathlib
from typing import Annotated

from cyclopts import CycloptsError, Parameter

import xlsxreport
from xlsxreport.scripts._app import (
    PATH_STYLE,
    CommandError,
    check_outfile_path,
    echo,
    format_path,
    handle_template_read_errors,
    resolve_template_path,
)

STARTER_TEMPLATE = pathlib.Path(xlsxreport.__file__).parent / "starter_template.yaml"


def init_command(
    *,
    from_: Annotated[str | None, Parameter(name="--from")] = None,
    outfile: Annotated[str, Parameter(name=["-o", "--outfile"])] = "template.yaml",
    overwrite: bool = False,
) -> None:
    """Create a new YAML template file to edit.

    Without --from, copies the starter template bundled with XlsxReport, which \
includes default settings with supheaders switched on, common formats and \
commented-out examples of the four section types. With --from, copies an \
existing template given by filename (searched in the user template directory and \
bundled templates) or file path.

    Comments and line endings of the source template are preserved.

    Args:
        from_: Path or filename of an existing template to copy instead of the \
starter template.
        outfile: Path of the file to write. Defaults to 'template.yaml' in the \
current directory.
        overwrite: Replace an existing output file.
    """
    check_outfile_path(outfile, label="output", example="template.yaml")
    target = pathlib.Path(outfile)

    source = (
        pathlib.Path(resolve_template_path(from_, param_name="--from"))
        if from_ is not None
        else STARTER_TEMPLATE
    )
    if target.exists() and target.samefile(source):
        raise CycloptsError(
            msg=(
                f"{format_path(target)} is the same file as the source template "
                "and cannot be copied onto itself."
            )
        )
    if target.exists() and not overwrite:
        raise CycloptsError(
            msg=f"{format_path(target)} already exists. Use --overwrite to replace it."
        )

    with handle_template_read_errors(source):
        content = source.read_bytes()
        content.decode("utf-8")  # Rejects a source that is not UTF-8
    try:
        target.write_bytes(content)
    except OSError as error:
        raise CommandError(
            f"Could not write template to {format_path(target)}: {error}"
        ) from error

    if from_ is None:
        echo("Created starter template ", (format_path(target), PATH_STYLE))
    else:
        echo(
            "Created ",
            (format_path(target), PATH_STYLE),
            " from ",
            (format_path(source), PATH_STYLE),
        )
