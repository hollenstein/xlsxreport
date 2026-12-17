"""Command to validate a YAML template file."""

from __future__ import annotations

import pathlib

import click

from xlsxreport import get_template_path
from xlsxreport.validate import IssueLevel, TemplateIssue, check_template

PATH_COLOR = "yellow"
LEVEL_COLORS = {IssueLevel.ERROR: "bright_red", IssueLevel.WARNING: "bright_blue"}


@click.command()
@click.argument("template")
@click.option(
    "--strict", is_flag=True, default=False, help="Exit with 1 on warnings as well."
)
def validate_command(template: str, strict: bool):
    """Validate a YAML template file and print detected errors and warnings.

    The TEMPLATE argument is first used to look for a file with the specified filepath.
    If no file is found, the XlsxReport appdata directory is searched, and finally the
    default templates bundled with the package.

    Exits with 1 if the template has errors, or warnings with --strict.
    """
    try:
        template_path = get_template_path(template)
    except FileNotFoundError as error:
        raise click.ClickException(
            f"Invalid value for 'TEMPLATE': {_format_filename(template)}"
            " does not exist."
        ) from error

    click.echo(f"Validating YAML template file: {_format_filename(template_path)}")

    issues = check_template(template_path)
    for issue in issues:
        click.echo(_format_issue(issue))

    errors = [issue for issue in issues if issue.level is IssueLevel.ERROR]
    warnings = [issue for issue in issues if issue.level is IssueLevel.WARNING]
    if errors:
        click.echo(f"Template has {_count(errors, 'error')}, it cannot be used.")
        click.get_current_context().exit(1)
    if warnings:
        click.echo(f"Template has {_count(warnings, 'warning')}.")
        if strict:
            click.echo("Warnings count as errors with --strict.")
            click.get_current_context().exit(1)
        return
    click.echo("Template is valid for Excel report generation.")


def _format_issue(issue: TemplateIssue) -> str:
    location = ".".join(str(part) for part in issue.path) or "template"
    return (
        f"  {click.style(issue.level.name, fg=LEVEL_COLORS[issue.level])} "
        f"{click.style(location, fg=PATH_COLOR)}: {issue.message}"
    )


def _count(issues: list[TemplateIssue], noun: str) -> str:
    return f"{len(issues)} {noun}{'' if len(issues) == 1 else 's'}"


def _format_filename(filename: str) -> str:
    return click.style(
        pathlib.Path(click.format_filename(filename)).as_posix(), fg=PATH_COLOR
    )
