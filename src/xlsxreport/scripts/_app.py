"""Shared CLI application, output helpers, errors and file opening."""

from __future__ import annotations

import dataclasses
import errno
import json
import os
import pathlib
import stat
import subprocess
import sys
from collections.abc import Iterator
from contextlib import contextmanager
from difflib import get_close_matches
from enum import Enum
from typing import TextIO

from cyclopts import App, CycloptsError, Parameter

from xlsxreport import __version__, get_template_path, list_templates
from xlsxreport.compiler import TableMatch, explain_empty_report
from xlsxreport.validate import IssueLevel, TemplateIssue

PATH_STYLE = "yellow"
ERROR_STYLE = "red"
WARNING_STYLE = "bright_blue"
_LEVEL_STYLES = {IssueLevel.ERROR: "bright_red", IssueLevel.WARNING: WARNING_STYLE}

app = App(
    name="xlsxreport",
    help="Command line interface for xlsxreport.",
    version=__version__,
    help_format="plaintext",
    default_parameter=Parameter(negative=(), show_default=False),
)
# By default, a console exits with 1 on a `BrokenPipeError` instead of raising it.
app.console.on_broken_pipe = lambda: _discard_output(sys.stdout)
app.error_console.on_broken_pipe = lambda: _discard_output(sys.stderr)


class CommandError(Exception):
    """A command failed after parsing the command line; exits with 1."""


def echo(*parts: str | tuple[str, str], err: bool = False) -> None:
    """Write a line of plain and styled text parts to stdout or stderr.

    If the reader of the output has closed the pipe, this and all further output to the
    stream is discarded, so that the command still finishes its work.

    Args:
        *parts: Plain strings or `(text, style)` pairs written literally without
            markup parsing, highlighting, or line wrapping.
        err: If True, write to stderr instead of stdout. Defaults to False.
    """
    console = app.error_console if err else app.console
    with _discard_output_to_closed_pipe(sys.stderr if err else sys.stdout):
        for part in parts:
            if isinstance(part, tuple):
                text, style = part
                console.out(text, style=style, highlight=False, end="")
            else:
                console.out(part, highlight=False, end="")
        console.out("", highlight=False)


def echo_json(data: object) -> None:
    """Write data as JSON to stdout.

    Dataclasses become objects with their field names as keys, and enums become their
    values. Other values that JSON has no type for, such as dates, become text. A closed
    pipe is handled as in `echo`.

    Args:
        data: The data to write, which can contain dataclasses at any level.
    """
    text = json.dumps(data, default=_to_json_type, indent=2)
    with _discard_output_to_closed_pipe(sys.stdout):
        print(text, flush=True)


def format_path(path: str | pathlib.Path) -> str:
    """Format a filesystem path with forward slashes for CLI output."""
    return pathlib.Path(path).as_posix()


def format_count(count: int, noun: str) -> str:
    """Format a non-negative integer count with a singular or plural noun."""
    return f"{count} {noun}{'' if count == 1 else 's'}"


def echo_issue(level: IssueLevel, location: str, message: str) -> None:
    """Write a formatted validation issue line to stdout."""
    echo(
        "  ",
        (level.name, _LEVEL_STYLES[level]),
        " ",
        (location, PATH_STYLE),
        f": {message}",
    )


def echo_template_issues(issues: list[TemplateIssue]) -> None:
    """Write formatted lines for template validation issues to stdout."""
    for issue in issues:
        location = ".".join(str(part) for part in issue.path) or "template"
        echo_issue(issue.level, location, issue.message)


def get_match_warnings(table_match: TableMatch) -> list[str]:
    """Return the warnings about how a template fits a table."""
    empty_report_reason = explain_empty_report(
        len(table_match.sections),
        any(section.matched for section in table_match.sections),
        table_match.unused_columns_appended,
    )
    return [empty_report_reason] if empty_report_reason else []


def table_match_to_dict(table_match: TableMatch) -> dict[str, object]:
    """Return the `table_match` object of the JSON output, including the warnings."""
    return {
        "sections": table_match.sections,
        "unused_columns": table_match.unused_columns,
        "unused_columns_appended": table_match.unused_columns_appended,
        "warnings": get_match_warnings(table_match),
    }


def resolve_template_path(template: str, *, param_name: str = "TEMPLATE") -> str:
    """Resolve a template path or filename, raising `CycloptsError` if not found.

    The error suggests the available template with the most similar name, if any.

    Args:
        template: File path or template filename to resolve.
        param_name: Parameter name shown in the error message. Defaults to
            `'TEMPLATE'`.

    Returns:
        Path to the resolved template file.

    Raises:
        CycloptsError: If the template cannot be found at the given path, in the
            user template directory, or among the bundled templates.
    """
    try:
        return get_template_path(template)
    except FileNotFoundError as error:
        # Compared without extension, which would make unrelated short names similar.
        names = {pathlib.Path(file.name).stem: file.name for file in list_templates()}
        matches = get_close_matches(pathlib.Path(template).stem, names, n=1)
        suggestion = f" Did you mean {names[matches[0]]!r}?" if matches else ""
        raise CycloptsError(
            msg=(
                f"Invalid value for '{param_name}': "
                f"{format_path(template)} does not exist.{suggestion}"
            )
        ) from error


def check_outfile_path(path: str, *, label: str, example: str) -> None:
    """Validate that an output file path is not a directory and its parent exists.

    Args:
        path: Output file path given on the command line.
        label: Noun describing the file, such as `'report'` or `'output'`.
        example: Example file path included in the directory error message.

    Raises:
        CycloptsError: If `path` is a directory or its parent directory is missing.
    """
    if path.endswith(("/", "\\")) or pathlib.Path(path).is_dir():
        raise CycloptsError(
            msg=(
                f"The {label} path {format_path(path)} is a directory. Give "
                f"the path of the {label} file, for example '{example}'."
            )
        )
    parent = pathlib.Path(path).parent
    if not parent.is_dir():
        raise CycloptsError(
            msg=f"Output directory does not exist: {format_path(parent)}"
        )


@contextmanager
def handle_template_read_errors(path: str | pathlib.Path) -> Iterator[None]:
    """Turn template file read errors into a `CommandError`.

    Args:
        path: Path to the template file being read.

    Raises:
        CommandError: If reading the template raises `UnicodeDecodeError` or `OSError`.
    """
    try:
        yield
    except UnicodeDecodeError as error:
        raise CommandError(
            f"The template {format_path(path)} is not a text file with UTF-8 "
            "encoding. Save it with UTF-8 encoding first."
        ) from error
    except OSError as error:
        raise CommandError(
            f"The template {format_path(path)} could not be read: {error}"
        ) from error


def reveal_path(path: str | pathlib.Path, *, note: str = "") -> None:
    """Open a path in the default application, raising `CommandError` on failure.

    Args:
        path: Path to the file or directory to open.
        note: Optional prefix placed before the path, for example to state that a
            report was already written.

    Raises:
        CommandError: If opening the path raises an `OSError`.
    """
    try:
        open_path(path)
    except OSError as error:
        formatted = format_path(path)
        if note:
            raise CommandError(
                f"{note} {formatted}, but it could not be opened: {error}"
            ) from error
        raise CommandError(f"Could not open {formatted}: {error}") from error


def open_path(path: str | pathlib.Path) -> None:
    """Open a file or directory in the system's default application.

    Args:
        path: Path to the file or directory to open.

    Raises:
        OSError: If the file or directory cannot be opened.
    """
    if sys.platform == "win32":
        os.startfile(path)
    elif sys.platform == "darwin":
        try:
            subprocess.run(["open", str(path)], check=True)
        except subprocess.CalledProcessError as error:
            raise OSError(f"Failed to open {format_path(path)}: {error}") from error
    else:
        subprocess.Popen(["xdg-open", str(path)])


@contextmanager
def _discard_output_to_closed_pipe(stream: TextIO) -> Iterator[None]:
    """Discard the output to a stream from now on if its pipe is closed."""
    try:
        yield
    except OSError as error:
        if not _is_closed_pipe_error(error, stream):
            raise
        _discard_output(stream)


def _is_closed_pipe_error(error: OSError, stream: TextIO) -> bool:
    if isinstance(error, BrokenPipeError):
        return True
    # Windows reports a closed pipe as `EINVAL`, which also has other causes.
    return (
        sys.platform == "win32"
        and error.errno == errno.EINVAL
        and stat.S_ISFIFO(os.fstat(stream.fileno()).st_mode)
    )


def _discard_output(stream: TextIO) -> None:
    """Redirect a stream to the null device, including text it still buffers."""
    devnull = os.open(os.devnull, os.O_WRONLY)
    os.dup2(devnull, stream.fileno())
    os.close(devnull)


def _to_json_type(value: object) -> object:
    if dataclasses.is_dataclass(value) and not isinstance(value, type):
        return dataclasses.asdict(value)
    if isinstance(value, Enum):
        return value.value
    return str(value)
