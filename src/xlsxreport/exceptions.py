"""Exceptions and warnings raised by XlsxReport.

`XlsxReportError` is the base of the library's own errors. The classes also keep the
built-in base classes that earlier versions raised, so existing `except` clauses keep
working.
"""

from __future__ import annotations

from collections.abc import Iterable
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from xlsxreport.validate import TemplateIssue

__all__ = ["TemplateError", "TemplateWarning", "XlsxReportError"]


class XlsxReportError(Exception):
    """Base class of the error classes that XlsxReport defines.

    At the moment, this is only `TemplateError`, so it covers problems with a template.
    Other problems raise built-in errors, for example a `TypeError` for a wrong
    argument, a `ValueError` for table content that Excel can't store, or a
    `FileNotFoundError`.
    If the report file can't be written, for example because it is open in Excel,
    xlsxwriter raises a `FileCreateError`.
    """


class TemplateError(XlsxReportError, ValueError):
    """A template is invalid, for example a parameter has the wrong type.

    Args:
        *args: The error message.
        issues: The errors that the template check found. Defaults to `()`.

    Attributes:
        issues: The errors that the message lists, as `TemplateIssue`s. Empty if the
            error does not come from the template check, for example because no section
            of the template matches the table. After an invalid change of a
            `TemplateSection`, the paths are relative to this section.
    """

    issues: tuple[TemplateIssue, ...]

    def __init__(self, *args: object, issues: Iterable[TemplateIssue] = ()):
        super().__init__(*args)
        self.issues = tuple(issues)


class TemplateWarning(UserWarning):
    """A template, or how it matches a table, is probably not what the author meant."""
