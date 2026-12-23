from xlsxreport.exceptions import TemplateError, TemplateWarning, XlsxReportError


def test_exception_and_warning_hierarchy():
    assert issubclass(TemplateError, XlsxReportError)
    assert issubclass(TemplateError, ValueError)
    assert issubclass(TemplateWarning, UserWarning)


def test_template_error_has_no_issues_by_default():
    assert TemplateError("message").issues == ()
