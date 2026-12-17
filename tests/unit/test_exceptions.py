import pytest

import xlsxreport
from xlsxreport.exceptions import TemplateError, TemplateWarning, XlsxReportError


@pytest.mark.parametrize("name", ["XlsxReportError", "TemplateError", "TemplateWarning"])
def test_classes_are_exported_from_the_package(name):
    assert name in xlsxreport.__all__
    assert getattr(xlsxreport, name) is getattr(xlsxreport.exceptions, name)


def test_exception_and_warning_hierarchy():
    assert issubclass(TemplateError, XlsxReportError)
    assert issubclass(TemplateError, ValueError)
    assert issubclass(TemplateWarning, UserWarning)
