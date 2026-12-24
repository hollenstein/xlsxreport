"""Reference of the parameters that a table template can have.

`xlsxreport.template_reference` returns the parameters as `TemplateParameter`s.
"""

from __future__ import annotations

import json
from collections.abc import Mapping
from dataclasses import dataclass, replace
from typing import Any

from xlsxreport.schemas import (
    CONDITIONAL_FORMAT_PARAMETERS,
    CONDITIONAL_FORMAT_TYPES,
    FORMAT_PROPERTIES,
    SECTION_CATEGORY_SCHEMAS,
    SECTION_KIND_NAMES,
    SETTINGS_SCHEMA,
    SPECIAL_FORMATS,
)

__all__ = ["TemplateParameter"]


@dataclass(frozen=True)
class TemplateParameter:
    """Description of one parameter of a table template.

    `print()` shows the parameter as readable text, and so does a notebook.

    Attributes:
        name: Name of the parameter. In the area `'formats'`, also a format name with a
            special meaning, such as `'header'`. In the area `'conditional_formats'`,
            also a value of `type`, such as `'data_bar'`.
        area: Area of the template that contains the parameter: `'sections'`,
            `'settings'`, `'formats'` or `'conditional_formats'`.
        section_kinds: The kinds of sections that the entry applies to, for example
            `('tag section', 'label tag section')`. Empty in the other areas.
        type: Type of the value: `'string'`, `'number'`, `'integer'`, `'boolean'`,
            `'mapping'` or `'list of strings'`.
        required: True if a section of these kinds, or a conditional format, must have
            the parameter.
        default: Value that is used if the parameter is not given. None if there is no
            default value.
        description: What the parameter does. For formats and conditional formats, also
            the allowed values and an example.
    """

    name: str
    area: str
    section_kinds: tuple[str, ...]
    type: str
    required: bool
    default: str | float | bool | None
    description: str

    def __str__(self) -> str:
        """Return the text that `xlsxreport reference` shows for the parameter."""
        if self.required:
            usage = "required"
        elif self.default is None:
            usage = "optional"
        else:
            usage = f"default: {json.dumps(self.default)}"
        return "\n".join(
            [
                f"{self.name} ({self._describe_scope()})",
                f"  {self.type}, {usage}",
                f"  {self.description}",
            ]
        )

    def _describe_scope(self) -> str:
        if self.area == "settings":
            return "setting"
        if self.area == "formats":
            is_special = self.name in SPECIAL_FORMATS
            return "special format name" if is_special else "format property"
        if self.area == "conditional_formats":
            is_type = self.name in CONDITIONAL_FORMAT_TYPES
            return f"conditional format {'type' if is_type else 'parameter'}"
        if len(self.section_kinds) == len(SECTION_KIND_NAMES):
            return "all sections"
        return ", ".join(self.section_kinds)

    def _repr_pretty_(self, printer, cycle: bool) -> None:
        """Show the readable text in IPython and Jupyter notebooks."""
        printer.text(str(self))


def template_reference() -> list[TemplateParameter]:
    """Return the parameters that the installed version allows in a table template.

    The list of the section parameters and settings is complete. For `formats` and
    `conditional_formats`, it holds the common properties, the format names `header` and
    `supheader`, and the supported types of conditional formats. XlsxWriter defines
    these properties and describes all of them:

    - https://xlsxwriter.readthedocs.io/format.html
    - https://xlsxwriter.readthedocs.io/working_with_conditional_formats.html

    A name that has several meanings has one entry for each meaning. For example, `tag`
    differs between the kinds of sections, and `border` is a section parameter and a
    format property.

    Returns:
        The section parameters, followed by the settings, the formats and the
        conditional formats. The section parameters that all kinds of sections share
        come after the others.
    """
    section_params: list[TemplateParameter] = []
    for category, schema in SECTION_CATEGORY_SCHEMAS.items():
        kind = SECTION_KIND_NAMES[category]
        for name, rules in schema.items():
            _add_section_param(section_params, _describe(name, "sections", rules), kind)
    section_params.sort(
        key=lambda param: len(param.section_kinds) == len(SECTION_KIND_NAMES)
    )
    other_params = [
        _describe(name, area, rules)
        for area, schema in (
            ("settings", SETTINGS_SCHEMA),
            ("formats", SPECIAL_FORMATS),
            ("formats", FORMAT_PROPERTIES),
            ("conditional_formats", CONDITIONAL_FORMAT_TYPES),
            ("conditional_formats", CONDITIONAL_FORMAT_PARAMETERS),
        )
        for name, rules in schema.items()
    ]
    return section_params + other_params


def _add_section_param(
    params: list[TemplateParameter], new: TemplateParameter, kind: str
) -> None:
    """Add a parameter, or add the kind to an entry that is otherwise the same."""
    for index, param in enumerate(params):
        if replace(param, section_kinds=()) == new:
            params[index] = replace(param, section_kinds=(*param.section_kinds, kind))
            return
    params.append(replace(new, section_kinds=(kind,)))


_TYPE_NAMES = {
    "string": "string",
    "float": "number",
    "integer": "integer",
    "boolean": "boolean",
    "dict": "mapping",
    "list": "list of strings",
}


def _describe(name: str, area: str, rules: Mapping[str, Any]) -> TemplateParameter:
    return TemplateParameter(
        name=name,
        area=area,
        section_kinds=(),
        type=_TYPE_NAMES[rules["type"]],
        required=rules.get("required", False),
        default=rules.get("default"),
        description=_describe_usage(rules),
    )


def _describe_usage(rules: Mapping[str, Any]) -> str:
    """Return the description with the rule types, allowed values and example."""
    meta = rules["meta"]
    parts = [meta["description"]]
    if "rule_types" in meta:
        parts.append(f"Only for {' and '.join(map(repr, meta['rule_types']))}.")
    if "allowed" in rules:
        parts.append(f"Allowed values: {', '.join(map(repr, rules['allowed']))}.")
    if "example" in meta:
        # JSON values are also valid YAML.
        entries = [f"{key}: {json.dumps(val)}" for key, val in meta["example"].items()]
        example = ", ".join(entries)
        parts.append(f"Example: {example if len(entries) == 1 else f'{{{example}}}'}")
    return " ".join(parts)
