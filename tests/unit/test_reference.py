from __future__ import annotations

from xlsxreport import template_reference
from xlsxreport.schemas import DEFAULT_SETTINGS, SECTION_CATEGORY_SCHEMAS, SECTION_KIND_NAMES


class TestTemplateReference:
    def test_covers_every_setting_and_section_parameter_once(self):
        expected = [(name, None) for name in DEFAULT_SETTINGS]
        expected += [
            (name, SECTION_KIND_NAMES[category])
            for category, schema in SECTION_CATEGORY_SCHEMAS.items()
            for name in schema
        ]
        covered = [(param.name, kind) for param in template_reference() for kind in param.section_kinds or (None,)]
        assert sorted(covered, key=str) == sorted(expected, key=str)

    def test_every_parameter_has_a_description(self):
        assert [param.name for param in template_reference() if not param.description.strip()] == []

    def test_settings_have_the_defaults_of_the_schema(self):
        settings = {param.name: param.default for param in template_reference() if param.area == "settings"}
        assert settings == DEFAULT_SETTINGS

    def test_required_parameters_are_marked(self):
        required = {(param.name, param.section_kinds) for param in template_reference() if param.required}
        assert required == {
            ("columns", ("standard section",)),
            ("tag", ("tag section",)),
            ("tag", ("label tag section",)),
            ("labels", ("label tag section",)),
            ("tag", ("comparison section",)),
            ("columns", ("comparison section",)),
        }
