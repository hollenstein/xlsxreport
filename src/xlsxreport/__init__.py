"""
XlsxReport is a Python package to automatically generate formatted Excel reports
from tabular data. YAML template files are used to describe how the content of a
table should be formatted in the Excel report.

Functions and classes for everyday use:

- `TableTemplate`: Template that can be loaded from a YAML file, edited and saved.
- `ReportBuilder`: Builder of Excel reports with several tabs.
- `write_report`: Write a table to an Excel report with a single tab.
- `get_template_path`: Return the path of a template from its name or file path.
- `list_templates`: Return the templates that can be used by name.
- `check_template`: Return the errors and warnings of a template.
- `match_columns`: Return how the columns of a table match a template.
- `template_reference`: Return the parameters that a template can have.

Public modules with further classes:

- `xlsxreport.exceptions`: The errors and warnings of XlsxReport.
- `xlsxreport.template`: `TableTemplate` and the classes of its parts.
- `xlsxreport.validate`: The classes of the result of `check_template`.
- `xlsxreport.compiler`: The classes of the result of `match_columns`.
- `xlsxreport.appdir`: The class of the entries that `list_templates` returns.
- `xlsxreport.reference`: The class of the entries that `template_reference` returns.

A name is public if it is listed in `__all__` of `xlsxreport` or of one of these
modules. Everything else is internal and can change in any release.
"""

from importlib.metadata import PackageNotFoundError, version

from xlsxreport.appdir import get_template_path, list_templates
from xlsxreport.builder import ReportBuilder, write_report
from xlsxreport.compiler import match_columns
from xlsxreport.reference import template_reference
from xlsxreport.template import TableTemplate
from xlsxreport.validate import check_template

__all__ = [
    "ReportBuilder",
    "TableTemplate",
    "check_template",
    "get_template_path",
    "list_templates",
    "match_columns",
    "template_reference",
    "write_report",
]

__author__ = "David M. Hollenstein"
__license__ = "Apache 2.0"

try:
    __version__ = version("xlsxreport")
except PackageNotFoundError:
    __version__ = "0+unknown"
