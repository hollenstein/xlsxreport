"""Command line interface for xlsxreport."""

from __future__ import annotations

import io
import sys
import warnings
from collections.abc import Sequence

from cyclopts import CycloptsError

from xlsxreport.scripts._app import (
    ERROR_STYLE,
    WARNING_STYLE,
    CommandError,
    app,
    echo,
)
from xlsxreport.scripts.appdir import appdir_command
from xlsxreport.scripts.compile_excel import compile_excel_command
from xlsxreport.scripts.init_template import init_command
from xlsxreport.scripts.inspect_table import inspect_command
from xlsxreport.scripts.reference import reference_command
from xlsxreport.scripts.templates import templates_app
from xlsxreport.scripts.validate import validate_command

app.command(appdir_command, name="appdir", show=False)
app.command(compile_excel_command, name="compile")
app.command(init_command, name="init")
app.command(inspect_command, name="inspect")
app.command(reference_command, name="reference")
app.command(templates_app, name="templates")
app.command(validate_command, name="validate")


def main(argv: Sequence[str] | None = None) -> int:
    """Run the XlsxReport command line interface.

    Args:
        argv: Command line arguments. If None (default), uses `sys.argv[1:]`.

    Returns:
        Exit code: 0 on success, 1 on a command error, 2 on a usage error.
    """
    _configure_streams()
    try:
        with warnings.catch_warnings():  # restores `showwarning` afterwards
            warnings.showwarning = _show_warning
            result = app(
                argv,
                result_action="return_value",
                exit_on_error=False,
                print_error=False,
            )
    except CycloptsError as error:
        echo(("Error:", ERROR_STYLE), f" {error}", err=True)
        return 2
    except CommandError as error:
        echo(("Error:", ERROR_STYLE), f" {error}", err=True)
        return 1
    return result if isinstance(result, int) else 0


def _show_warning(message: Warning | str, *args: object, **kwargs: object) -> None:
    """Write only the message of a Python warning to stderr, not the source line."""
    echo(("Warning:", WARNING_STYLE), f" {message}", err=True)


def _configure_streams() -> None:
    """Write UTF-8 to pipes and files, and escape what a terminal can't show."""
    for stream in (sys.stdout, sys.stderr):
        if isinstance(stream, io.TextIOWrapper):
            encoding = None if stream.isatty() else "utf-8"
            stream.reconfigure(encoding=encoding, errors="backslashreplace")


if __name__ == "__main__":
    raise SystemExit(main())
