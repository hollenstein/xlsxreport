"""Schemas defining the layout and structure of the YAML template file.

This module is the single source of truth for the template parameters:

- `TEMPLATE_SCHEMA`: Defines which main sections are allowed in the template and which
  types of entries are allowed within each section.
- `SETTINGS_SCHEMA`: Defines the allowed parameters in the settings section, including
  parameter types and their default values. `DEFAULT_SETTINGS` holds the defaults.
- `SectionCategory` and `SECTION_CATEGORY_SCHEMAS`: Define the kinds of entries within
  the "sections" main section and the parameters each kind allows.
  `identify_section_category` finds the kind of an entry from its selecting parameters.
"""

from __future__ import annotations

from collections.abc import Mapping
from enum import Enum
from typing import Any

SETTINGS_SCHEMA: dict[str, dict[str, str | float | bool]] = {
    "supheader_height": {"type": "float", "min": 0, "default": 20},
    "header_height": {"type": "float", "min": 0, "default": 20},
    "column_width": {"type": "float", "min": 0, "default": 64},
    "log2_tag": {"type": "string", "default": ""},
    "append_remaining_columns": {"type": "boolean", "default": False},
    "write_supheader": {"type": "boolean", "default": False},
    "evaluate_log2_transformation": {"type": "boolean", "default": False},
    "remove_duplicate_columns": {"type": "boolean", "default": True},
    "add_autofilter": {"type": "boolean", "default": True},
    "freeze_cols": {"type": "integer", "min": 0, "default": 1},
}

DEFAULT_SETTINGS: dict[str, Any] = {
    name: rules["default"] for name, rules in SETTINGS_SCHEMA.items()
}


OPTIONAL_SECTION_PARAMS: dict[str, dict] = {
    "format": {"type": "string"},
    "column_format": {"type": "dict"},
    "conditional_format": {"type": "string"},
    "column_conditional_format": {"type": "dict"},
    "header_format": {"type": "dict"},
    "supheader": {"type": "string"},
    "supheader_format": {"type": "dict"},
    "width": {"type": "float"},
    "border": {"type": "boolean", "default": False},
}


STANDARD_SECTION_SCHEMA: dict[str, dict] = {
    "columns": {"required": True, "type": "list", "schema": {"type": "string"}},
    **OPTIONAL_SECTION_PARAMS,
}


TAG_SECTION_SCHEMA: dict[str, dict] = {
    "tag": {"required": True, "type": "string"},
    "remove_tag": {"type": "boolean", "default": False},
    "log2": {"type": "boolean", "default": False},
    **OPTIONAL_SECTION_PARAMS,
}

LABEL_TAG_SECTION_SCHEMA: dict[str, dict] = {
    "tag": {"required": True, "type": "string"},
    "labels": {"required": True, "type": "list", "schema": {"type": "string"}},
    "remove_tag": {"type": "boolean", "default": False},
    "log2": {"type": "boolean", "default": False},
    **OPTIONAL_SECTION_PARAMS,
}


COMPARISON_SECTION_SCHEMA: dict[str, dict] = {
    "tag": {"required": True, "type": "string"},
    "columns": {"required": True, "type": "list", "schema": {"type": "string"}},
    "replace_comparison_tag": {"type": "string"},
    "remove_tag": {"type": "boolean", "default": False},
    **OPTIONAL_SECTION_PARAMS,
}


class SectionCategory(Enum):
    """Enum for section categories."""

    UNKNOWN = -1
    STANDARD = 1
    TAG = 2
    LABEL_TAG = 3
    COMPARISON = 4


SECTION_CATEGORY_SCHEMAS: dict[SectionCategory, dict[str, dict]] = {
    SectionCategory.STANDARD: STANDARD_SECTION_SCHEMA,
    SectionCategory.TAG: TAG_SECTION_SCHEMA,
    SectionCategory.LABEL_TAG: LABEL_TAG_SECTION_SCHEMA,
    SectionCategory.COMPARISON: COMPARISON_SECTION_SCHEMA,
}

_CATEGORY_BY_SELECTING_PARAMS: dict[frozenset[str], SectionCategory] = {
    frozenset({"columns"}): SectionCategory.STANDARD,
    frozenset({"tag"}): SectionCategory.TAG,
    frozenset({"tag", "labels"}): SectionCategory.LABEL_TAG,
    frozenset({"tag", "columns"}): SectionCategory.COMPARISON,
}

_SELECTING_PARAMS = ("columns", "tag", "labels")

# At the level of the whole template document, only the types and defaults of the
# section parameters are checked. The parameters of each section are validated against
# its category schema. A default also makes an empty value (None) acceptable, as in
# 0.1.2, so `log2:` without a value keeps loading.
_SECTION_PARAM_TYPES: dict[str, dict[str, Any]] = {
    name: {key: rules[key] for key in ("type", "default") if key in rules}
    for schema in SECTION_CATEGORY_SCHEMAS.values()
    for name, rules in schema.items()
}

TEMPLATE_SCHEMA: dict[str, dict[str, Any]] = {
    "sections": {
        "type": "dict",
        "keysrules": {"type": "string"},
        "valuesrules": {"type": "dict", "schema": _SECTION_PARAM_TYPES},
    },
    "formats": {
        "type": "dict",
        "keysrules": {"type": "string"},
        "valuesrules": {"type": "dict"},
    },
    "conditional_formats": {
        "type": "dict",
        "keysrules": {"type": "string"},
        "valuesrules": {"type": "dict"},
    },
    "settings": {
        "type": "dict",
        "keysrules": {"type": "string"},
        "schema": SETTINGS_SCHEMA,
    },
}


def identify_section_category(section: Mapping) -> SectionCategory:
    """Identify the category of a template section from its selecting parameters.

    The selecting parameters are `columns`, `tag` and `labels`. The other parameters of
    the section are not checked here; see `SECTION_CATEGORY_SCHEMAS`.

    Args:
        section: The parameters of a template section.

    Returns:
        The `SectionCategory` of the section. `SectionCategory.UNKNOWN` if the selecting
        parameters do not match any category.
    """
    selecting_params = frozenset(name for name in _SELECTING_PARAMS if name in section)
    return _CATEGORY_BY_SELECTING_PARAMS.get(selecting_params, SectionCategory.UNKNOWN)
