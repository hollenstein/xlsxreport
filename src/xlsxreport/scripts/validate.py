"""Command to validate a YAML template file and check how it fits a table."""

from __future__ import annotations

import pathlib
import warnings
from typing import Annotated

from cyclopts import CycloptsError, Parameter
from cyclopts.types import ExistingFile

from xlsxreport import TableTemplate, check_template, match_columns
from xlsxreport.compiler import TableMatch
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
    handle_template_read_errors,
    resolve_template_path,
)
from xlsxreport.scripts._io import read_table
from xlsxreport.validate import IssueLevel, TemplateIssue


def validate_command(
    template: str,
    /,
    *,
    table: ExistingFile | None = None,
    sep: Annotated[str | None, Parameter(name=["-s", "--sep"])] = None,
    strict: bool = False,
    as_json: Annotated[bool, Parameter(name="--json")] = False,
) -> int:
    """Validate a YAML template file and print detected errors and warnings.

    The TEMPLATE argument is first used to look for a file with the specified \
filepath. If no file is found, the XlsxReport appdata directory is searched, \
and finally the default templates bundled with the package.

    With --table, also shows which columns of the table each section of the \
template writes, and with which header. Template columns that the table does not \
have are not an error, but a template that matches no column at all gives a \
warning. If the template has errors, the table is not read.

    Exits with 1 if the template has errors, or with --strict also if there are \
warnings.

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
      warnings                 list of warnings about the fit, as text

    Each object in "sections" has the keys:

      name         name of the section
      kind         kind of the section, for example "tag section"
      matched      list of the columns that the section writes
      unmatched    list of the columns or labels not in the table
      taken        list of the columns that an earlier section already writes
      unused_keys  list of the column names in "column_format" and \
"column_conditional_format" that are not in a tag or label tag section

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
        strict: Exit with 1 on warnings as well.
        as_json: Print the result as JSON.
    """
    if sep is not None and table is None:
        raise CycloptsError(msg="--sep can only be used together with --table.")
    template_path = resolve_template_path(template)
    with handle_template_read_errors(template_path):
        issues = check_template(template_path)
    has_errors = any(issue.level is IssueLevel.ERROR for issue in issues)

    table_match = None
    match_warnings: list[str] = []
    if table is not None and not has_errors:
        table_match = _match_table(table, sep, template_path)
        if not any(section.matched for section in table_match.sections):
            match_warnings.append("The template matches no column of the table.")

    if as_json:
        _echo_json_result(issues, table_match, match_warnings)
    else:
        _echo_issues(template_path, issues)
        if table is not None and table_match is not None:
            _echo_table_match(table, table_match, match_warnings)
        if strict and not has_errors and (issues or match_warnings):
            echo("Warnings count as errors with --strict.")
    return int(has_errors or (strict and bool(issues or match_warnings)))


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


def _echo_json_result(
    issues: list[TemplateIssue],
    table_match: TableMatch | None,
    match_warnings: list[str],
) -> None:
    match_data = None
    if table_match is not None:
        match_data = {
            "sections": table_match.sections,
            "unused_columns": table_match.unused_columns,
            "unused_columns_appended": table_match.unused_columns_appended,
            "warnings": match_warnings,
        }
    echo_json({"issues": issues, "table_match": match_data})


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


def _echo_table_match(
    table: pathlib.Path, table_match: TableMatch, match_warnings: list[str]
) -> None:
    echo()
    echo("Comparing with the columns of table file: ", (format_path(table), PATH_STYLE))
    for message in match_warnings:
        echo_issue(IssueLevel.WARNING, "table", message)
    for section in table_match.sections:
        echo(f"Section {section.name}: {format_count(len(section.matched), 'column')}")
        for column in section.matched:
            echo(f"  {column.name} -> {column.header}")
        for column in section.unmatched:
            similar = ", ".join(repr(name) for name in column.similar_columns)
            suggestion = f" (did you mean {similar}?)" if similar else ""
            comparison = f" ({column.comparison})" if column.comparison else ""
            echo(f"  Not in the table: {column.name}{comparison}{suggestion}")
    unused_columns = table_match.unused_columns
    echo(f"Not in any section: {format_count(len(unused_columns), 'table column')}")
    for name in unused_columns:
        echo(f"  {name}")
