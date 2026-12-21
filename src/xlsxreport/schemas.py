"""Schemas defining the layout and structure of the YAML template file.

This module is the single source of truth for the template parameters:

- `MAIN_SECTIONS`: The top-level keys of a template.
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

MAIN_SECTIONS: tuple[str, ...] = (
    "sections",
    "formats",
    "conditional_formats",
    "settings",
)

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
    "min_section_width": {"type": "float", "min": 0},
    "border": {"type": "boolean", "default": False},
    "hidden": {"type": "boolean", "default": False},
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
