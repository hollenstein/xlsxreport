from __future__ import annotations

import importlib

import pytest

PUBLIC_NAMES = {
    "xlsxreport": {
        "ReportBuilder",
        "TableTemplate",
        "check_template",
        "get_template_path",
        "list_templates",
        "match_columns",
        "template_reference",
        "write_report",
    },
    "xlsxreport.appdir": {"TemplateFile"},
    "xlsxreport.compiler": {
        "MatchedColumn",
        "SectionMatch",
        "TableMatch",
        "TakenColumn",
        "UnmatchedColumn",
        "UnusedKey",
    },
    "xlsxreport.exceptions": {"TemplateError", "TemplateWarning", "XlsxReportError"},
    "xlsxreport.reference": {"TemplateParameter"},
    "xlsxreport.template": {
        "SectionCategory",
        "TableTemplate",
        "TableTemplateConditionalFormats",
        "TableTemplateFormats",
        "TableTemplateSections",
        "TableTemplateSettings",
        "TemplateSection",
    },
    "xlsxreport.validate": {"IssueLevel", "TemplateIssue"},
}


@pytest.mark.parametrize("module_name", PUBLIC_NAMES)
def test_all_lists_exactly_the_public_names_and_each_exists(module_name):
    module = importlib.import_module(module_name)
    assert sorted(module.__all__) == sorted(PUBLIC_NAMES[module_name])
    assert all(hasattr(module, name) for name in module.__all__)
