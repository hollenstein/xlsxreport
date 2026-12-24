from __future__ import annotations

import pytest
import yaml

from xlsxreport import template_reference
from xlsxreport.reference import TemplateParameter
from xlsxreport.schemas import (
    CONDITIONAL_FORMAT_PARAMETERS,
    CONDITIONAL_FORMAT_TYPES,
    DEFAULT_SETTINGS,
    FORMAT_PROPERTIES,
    SECTION_CATEGORY_SCHEMAS,
    SECTION_KIND_NAMES,
    SPECIAL_FORMATS,
)


class TestTemplateParameter:
    def test_str_shows_scope_type_usage_and_description(self):
        param = TemplateParameter("width", "settings", (), "number", False, 64, "Width in pixels.")
        assert str(param) == "width (setting)\n  number, default: 64\n  Width in pixels."


class TestTemplateReference:
    def test_covers_every_parameter_once(self):
        schemas = [
            DEFAULT_SETTINGS,
            SPECIAL_FORMATS,
            FORMAT_PROPERTIES,
            CONDITIONAL_FORMAT_TYPES,
            CONDITIONAL_FORMAT_PARAMETERS,
        ]
        expected = [(name, None) for schema in schemas for name in schema]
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
            ("type", ()),
        }

    @pytest.mark.parametrize(
        "name, rules",
        [("num_format", FORMAT_PROPERTIES["num_format"]), ("mid_type", CONDITIONAL_FORMAT_PARAMETERS["mid_type"])],
    )
    def test_description_of_a_format_property_ends_with_its_example_as_yaml(self, name, rules):
        (param,) = [param for param in template_reference() if param.name == name]
        assert yaml.safe_load(param.description.split("Example: ")[1]) == rules["meta"]["example"]

    def test_description_has_the_rule_types_and_allowed_values(self):
        (param,) = [param for param in template_reference() if param.name == "mid_type"]
        assert "Only for '3_color_scale'." in param.description
        assert "Allowed values: 'num', 'percent', 'percentile', 'formula'." in param.description
