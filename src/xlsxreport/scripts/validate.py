"""Command to validate a YAML template file and check how it fits a table."""

from __future__ import annotations

import pathlib
import warnings
from typing import Annotated

from cyclopts import CycloptsError, Parameter
from cyclopts.types import ExistingFile

from xlsxreport import TableTemplate, check_template, match_columns
from xlsxreport.compiler import MAX_LISTED_NAMES, TableMatch
from xlsxreport.exceptions import TemplateWarning
from xlsxreport.scripts._app import (
    PATH_STYLE,
    CommandError,
    echo,
    echo_issue,
    echo_json,
    echo_template_issues,
    format_count,
    format_path,
    get_match_warnings,
    handle_template_read_errors,
    resolve_template_path,
    table_match_to_dict,
)
from xlsxreport.scripts._io import read_table
from xlsxreport.validate import IssueLevel, TemplateIssue


def validate_command(
    template: str,
    /,
    *,
    table: ExistingFile | None = None,
    sep: Annotated[str | None, Parameter(name=["-s", "--sep"])] = None,
    require_all: bool = False,
    strict: bool = False,
    as_json: Annotated[bool, Parameter(name="--json")] = False,
) -> int:
    """Validate a YAML template file and print detected errors and warnings.

    The TEMPLATE argument is first used to look for a file with the specified \
filepath. If no file is found, the user template directory is searched, \
and finally the default templates bundled with the package.

    With --table, also shows which columns of the table each section of the \
template writes, and with which header. Template columns that the table does not \
have and sections without columns are shown, but they are neither an error nor a \
warning. A template that matches no column at all gives a warning, except a \
template without sections that has the setting 'append_remaining_columns: true'. If \
the template has errors, the table is not read. A long list of table columns that \
no section writes is shortened, use --json to get all of them.

    Exits with 1 if the template has errors, or with --strict also if there are \
warnings. Use --strict in scripts: a template that matches no column of the table \
is only a warning here, but 'xlsxreport compile' writes no report for it.

    With --require-all, also exits with 1 if a template column or label is not in \
the table, or if a section matches no column. Columns that an earlier section \
already writes count as found. A tag section without 'labels' matches whatever is \
there, so a missing sample is only found if the template lists it in 'labels'.

    With --json, the output is an object with two keys:

      issues       list of the errors and warnings of the template
      table_match  how the template fits the table, or null

    "table_match" is null without --table and if the template has errors.

    Each object in "issues" has the keys:

      level    "error" or "warning"
      path     list of the keys that lead to the problem in the template
      message  description of the problem

    The object "table_match" has the keys:

      sections                 list with one object per template section
      unused_columns           list of the table columns that no section writes
      unused_columns_appended  true if they are appended as hidden columns, \
false if they are not written
      is_complete              true if nothing is missing that --require-all \
requires
      warnings                 list of warnings about the fit, as text

    Each object in "sections" has the keys:

      name         name of the section
      kind         kind of the section, for example "tag section"
      tag          tag of the section, or an empty text for a standard section
      matched      list of the columns that the section writes
      unmatched    list of the columns or labels not in the table
      taken        list of the columns that an earlier section already writes
      unused_keys  list of the column names in "column_format", \
"column_conditional_format" and "column_width" that are not in a tag or label \
tag section

    Each object in "matched" has the keys "name", the column name in the table, \
"header", the header in the report, and "supheader", the supheader above it or \
an empty text. Each object in "unmatched" has the keys "name", the name in the \
template, "similar_columns", a list of table columns with a similar name, and \
"comparison", the comparison that lacks the column or an empty text. Each object \
in "taken" has the keys "name", the column name in the table, and "section", the \
name of the earlier section. Each object in "unused_keys" has the keys \
"parameter", the name of the section parameter, and "name", the column name.

    Args:
        template: Path or filename of the YAML formatting template file.
        table: Path to a tabular text file to check the template against. Only \
its column names are used.
        sep: Delimiter of the table file, only allowed with --table. By default \
',' for a file ending in '.csv', otherwise \\t.
        require_all: Exit with 1 if the table lacks a column of the template, \
only allowed with --table.
        strict: Exit with 1 on warnings as well.
        as_json: Print the result as JSON.
    """
    if sep is not None and table is None:
        raise CycloptsError(msg="--sep can only be used together with --table.")
    if require_all and table is None:
        raise CycloptsError(msg="--require-all can only be used together with --table.")
    template_path = resolve_template_path(template)
    with handle_template_read_errors(template_path):
        issues = check_template(template_path)
    has_errors = any(issue.level is IssueLevel.ERROR for issue in issues)

    table_match = None
    if table is not None and not has_errors:
        table_match = _match_table(table, sep, template_path)

    is_incomplete = (
        require_all and table_match is not None and not table_match.is_complete
    )
    has_warnings = bool(issues or (table_match and get_match_warnings(table_match)))

    if as_json:
        match_data = table_match_to_dict(table_match) if table_match else None
        echo_json({"issues": issues, "table_match": match_data})
    else:
        _echo_issues(template_path, issues)
        if table is not None and table_match is not None:
            _echo_table_match(table, table_match)
        elif table is not None:
            echo("The table was not compared, because the template has errors.")
        elif not has_errors:
            echo("Use --table TABLE to check how the template fits a table.")
        if is_incomplete:
            echo(
                "The table does not have everything that --require-all demands, see "
                "the missing columns and empty sections above."
            )
        if strict and not has_errors and has_warnings:
            echo("Warnings count as errors with --strict.")
    return int(has_errors or is_incomplete or (strict and has_warnings))


def _match_table(
    table: pathlib.Path, sep: str | None, template_path: str
) -> TableMatch:
    header = read_table(table, sep, nrows=0)
    with warnings.catch_warnings():
        # `check_template` has already found the same warnings.
        warnings.simplefilter("ignore", category=TemplateWarning)
        table_template = TableTemplate.load(template_path)
    try:
        return match_columns(header, table_template)
    except ValueError as error:
        raise CommandError(
            f"The template {format_path(template_path)} cannot be used with the table "
            f"{format_path(table)}: {error}"
        ) from error


def _echo_issues(template_path: str, issues: list[TemplateIssue]) -> None:
    echo("Validating YAML template file: ", (format_path(template_path), PATH_STYLE))
    echo_template_issues(issues)

    errors = [issue for issue in issues if issue.level is IssueLevel.ERROR]
    if errors:
        echo(f"Template has {format_count(len(errors), 'error')}, it cannot be used.")
    elif issues:
        echo(f"Template has {format_count(len(issues), 'warning')}.")
    else:
        echo("Template is valid for Excel report generation.")


def _echo_table_match(table: pathlib.Path, table_match: TableMatch) -> None:
    echo()
    echo("Comparing with the columns of table file: ", (format_path(table), PATH_STYLE))
    for message in get_match_warnings(table_match):
        echo_issue(IssueLevel.WARNING, "table", message)
    echo(str(table_match))
    if len(table_match.unused_columns) > MAX_LISTED_NAMES:
        echo('Use --json to get all of them in "unused_columns".')
