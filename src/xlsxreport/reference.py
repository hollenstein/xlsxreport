"""Reference of the parameters that a table template can have.

Main API functions:
- template_reference() -> list[TemplateParameter]
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass, replace
from typing import Any

from xlsxreport.schemas import (
    SECTION_CATEGORY_SCHEMAS,
    SECTION_KIND_NAMES,
    SETTINGS_SCHEMA,
)

__all__ = ["TemplateParameter"]


@dataclass(frozen=True)
class TemplateParameter:
    """Description of a setting or a section parameter of a table template.

    Attributes:
        name: Name of the parameter.
        area: Area of the template that contains the parameter, either `'sections'` or
            `'settings'`.
        section_kinds: The kinds of sections that the entry applies to, for example
            `('tag section', 'label tag section')`. Empty for a setting.
        type: Type of the value: `'string'`, `'number'`, `'integer'`, `'boolean'`,
            `'mapping'` or `'list of strings'`.
        required: True if a section of these kinds must have the parameter.
        default: Value that is used if the parameter is not given. None if there is no
            default value.
        description: What the parameter does.
    """

    name: str
    area: str
    section_kinds: tuple[str, ...]
    type: str
    required: bool
    default: str | float | bool | None
    description: str


def template_reference() -> list[TemplateParameter]:
    """Return all parameters that the installed version allows in a table template.

    Covers the `sections` and `settings` areas of a template. The properties of the
    entries in `formats` and `conditional_formats` are defined by XlsxWriter.

    A parameter that has a different meaning in different kinds of sections, for example
    `tag`, has one entry for each meaning.

    Returns:
        The section parameters, followed by the settings. The section parameters that
        all kinds of sections share come after the others.
    """
    section_params: list[TemplateParameter] = []
    for category, schema in SECTION_CATEGORY_SCHEMAS.items():
        kind = SECTION_KIND_NAMES[category]
        for name, rules in schema.items():
            _add_section_param(section_params, _describe(name, "sections", rules), kind)
    section_params.sort(
        key=lambda param: len(param.section_kinds) == len(SECTION_KIND_NAMES)
    )
    settings = [
        _describe(name, "settings", rules) for name, rules in SETTINGS_SCHEMA.items()
    ]
    return section_params + settings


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
        description=rules["meta"]["description"],
    )
