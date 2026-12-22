from xlsxreport.exceptions import TemplateError, TemplateWarning, XlsxReportError


def test_exception_and_warning_hierarchy():
    assert issubclass(TemplateError, XlsxReportError)
    assert issubclass(TemplateError, ValueError)
    assert issubclass(TemplateWarning, UserWarning)
