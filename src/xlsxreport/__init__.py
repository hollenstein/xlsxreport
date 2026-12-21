"""
XlsxReport is a Python package to automatically generate formatted Excel reports
from tabular data. YAML template files are used to describe how the content of a
table should be formatted in the Excel report.

Exposes the following functions and classes:
    - get_template_path (function): Returns the path to a template file. Returns the
        specified path if the file exists, otherwise looks for the file in the
        XlsxReport app directory.
    - prepare_compiled_sections (function): Generate a list of `CompiledSection`s from a
        table (pandas.DataFrame) and a `TableTemplate`.
    - match_columns (function): Returns which columns of a table each section of a
        template writes to a report, which template columns the table doesn't have, and
        which table columns no section uses.
    - TableMatch, SectionMatch, MatchedColumn and UnmatchedColumn (classes): The result
        of `match_columns`.
    - TableTemplate (class): Python representation of a YAML template file. Can be
        used to load, edit, and save table template files.
    - ReportBuilder (class): Provides an interface for building multi-tab Excel reports.
    - write_report (function): Writes a formatted single-tab Excel report from a
        table and a template (or template path/name) without a table of contents.
    - SectionWriter (class): Provides an interface for writing a list of
        `CompiledSection`s to an Excel file by using the `xlsxwriter` package.
    - XlsxReportError (class): Base class of the errors raised by XlsxReport.
    - TemplateError (class): Raised for an invalid template. Subclasses ValueError.
    - TemplateWarning (class): Warning about a template or how it matches a table.
    - check_template (function): Returns the errors and warnings of a template file or
        mapping, the same check as `xlsxreport validate`.
    - TemplateIssue (class) and IssueLevel (enum): The errors and warnings that
        `check_template` returns.
    - template_reference (function): Returns all settings and section parameters that a
        template can have, with their types, defaults and descriptions.
    - TemplateParameter (class): A parameter that `template_reference` returns.
"""

from importlib.metadata import PackageNotFoundError, version

from xlsxreport.appdir import get_template_path
from xlsxreport.builder import ReportBuilder, write_report
from xlsxreport.compiler import (
    MatchedColumn,
    SectionMatch,
    TableMatch,
    UnmatchedColumn,
    match_columns,
    prepare_compiled_sections,
)
from xlsxreport.exceptions import TemplateError, TemplateWarning, XlsxReportError
from xlsxreport.reference import TemplateParameter, template_reference
from xlsxreport.template import TableTemplate
from xlsxreport.validate import IssueLevel, TemplateIssue, check_template
from xlsxreport.writer import SectionWriter

__all__ = [
    "IssueLevel",
    "MatchedColumn",
    "ReportBuilder",
    "SectionMatch",
    "SectionWriter",
    "TableMatch",
    "TableTemplate",
    "TemplateError",
    "TemplateIssue",
    "TemplateParameter",
    "TemplateWarning",
    "UnmatchedColumn",
    "XlsxReportError",
    "check_template",
    "get_template_path",
    "match_columns",
    "prepare_compiled_sections",
    "template_reference",
    "write_report",
]

__author__ = "David M. Hollenstein"
__license__ = "Apache 2.0"

try:
    __version__ = version("xlsxreport")
except PackageNotFoundError:
    __version__ = "0+unknown"
