"""Command to validate a YAML template file."""

from __future__ import annotations

from xlsxreport.scripts._app import PATH_STYLE, echo, format_path, resolve_template_path
from xlsxreport.validate import IssueLevel, TemplateIssue, check_template

LEVEL_STYLES = {IssueLevel.ERROR: "bright_red", IssueLevel.WARNING: "bright_blue"}


def validate_command(template: str, /, *, strict: bool = False) -> int:
    """Validate a YAML template file and print detected errors and warnings.

    The TEMPLATE argument is first used to look for a file with the specified \
filepath. If no file is found, the XlsxReport appdata directory is searched, \
and finally the default templates bundled with the package.

    Exits with 1 if the template has errors, or warnings with --strict.

    Args:
        template: Path or filename of the YAML formatting template file.
        strict: Exit with 1 on warnings as well.
    """
    template_path = resolve_template_path(template)

    echo("Validating YAML template file: ", (format_path(template_path), PATH_STYLE))

    issues = check_template(template_path)
    for issue in issues:
        _echo_issue(issue)

    errors = [issue for issue in issues if issue.level is IssueLevel.ERROR]
    warnings = [issue for issue in issues if issue.level is IssueLevel.WARNING]
    if errors:
        echo(f"Template has {_count(errors, 'error')}, it cannot be used.")
        return 1
    if warnings:
        echo(f"Template has {_count(warnings, 'warning')}.")
        if strict:
            echo("Warnings count as errors with --strict.")
            return 1
        return 0
    echo("Template is valid for Excel report generation.")
    return 0


def _echo_issue(issue: TemplateIssue) -> None:
    location = ".".join(str(part) for part in issue.path) or "template"
    echo(
        "  ",
        (issue.level.name, LEVEL_STYLES[issue.level]),
        " ",
        (location, PATH_STYLE),
        f": {issue.message}",
    )


def _count(issues: list[TemplateIssue], noun: str) -> str:
    return f"{len(issues)} {noun}{'' if len(issues) == 1 else 's'}"
