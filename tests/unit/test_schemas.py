from __future__ import annotations

from pathlib import Path
from unittest.mock import MagicMock

import pytest

import xlsxreport.compiler as compiler
from xlsxreport.schemas import (
    DEFAULT_SETTINGS,
    SECTION_CATEGORY_SCHEMAS,
    SETTINGS_SCHEMA,
    SectionCategory,
    identify_section_category,
)
from xlsxreport.template.settings import TableTemplateSettings
from xlsxreport.writer import SectionWriter

DOCUMENTATION_PATH = Path(__file__).resolve().parents[2] / "DOCUMENTATION.md"


class TestIdentifySectionCategory:
    @pytest.mark.parametrize(
        "selecting_params, expected_category",
        [
            ((), SectionCategory.UNKNOWN),
            (("columns",), SectionCategory.STANDARD),
            (("tag",), SectionCategory.TAG),
            (("labels",), SectionCategory.UNKNOWN),
            (("columns", "tag"), SectionCategory.COMPARISON),
            (("columns", "labels"), SectionCategory.UNKNOWN),
            (("tag", "labels"), SectionCategory.LABEL_TAG),
            (("columns", "tag", "labels"), SectionCategory.UNKNOWN),
        ],
    )
    def test_selecting_params_identify_the_category(self, selecting_params, expected_category):
        section = {"width": 50, "unknown": True, **dict.fromkeys(selecting_params, "value")}
        assert identify_section_category(section) == expected_category


class TestDefaultsConsistency:
    def test_settings_return_the_defaults_of_the_schema(self):
        settings = TableTemplateSettings({})
        assert {name: settings[name] for name in SETTINGS_SCHEMA} == DEFAULT_SETTINGS

    def test_eval_column_widths_uses_the_default_column_width(self):
        assert compiler.eval_column_widths(["A"], {}) == {"A": DEFAULT_SETTINGS["column_width"]}

    def test_writer_without_settings_uses_the_default_header_height_and_freeze_panes(self):
        worksheet = MagicMock()
        SectionWriter(workbook=MagicMock()).write_sections(worksheet, [])
        worksheet.set_row_pixels.assert_called_once_with(0, DEFAULT_SETTINGS["header_height"])
        worksheet.freeze_panes.assert_called_once_with(1, DEFAULT_SETTINGS["freeze_cols"])


class TestDocumentation:
    def test_documentation_names_every_setting_and_section_parameter(self):
        text = DOCUMENTATION_PATH.read_text(encoding="utf-8")
        section_params = {name for schema in SECTION_CATEGORY_SCHEMAS.values() for name in schema}
        missing = sorted(name for name in {*SETTINGS_SCHEMA, *section_params} if f"`{name}`" not in text)
        assert missing == []
