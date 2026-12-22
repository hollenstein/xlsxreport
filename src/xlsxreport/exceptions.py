"""Exceptions and warnings raised by XlsxReport.

`XlsxReportError` is the base of the library's own errors. The classes also keep the
built-in base classes that earlier versions raised, so existing `except` clauses keep
working.
"""

__all__ = ["TemplateError", "TemplateWarning", "XlsxReportError"]


class XlsxReportError(Exception):
    """Base class of the errors raised by XlsxReport."""


class TemplateError(XlsxReportError, ValueError):
    """A template is invalid, for example a parameter has the wrong type."""


class TemplateWarning(UserWarning):
    """A template, or how it matches a table, is probably not what the author meant."""
