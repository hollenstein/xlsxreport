"""Schemas defining the layout and structure of the YAML template file.

This module is the single source of truth for the template parameters:

- `MAIN_SECTIONS`: The top-level keys of a template.
- `SETTINGS_SCHEMA`: Defines the allowed parameters in the settings section, including
  parameter types and their default values. `DEFAULT_SETTINGS` holds the defaults.
- `SectionCategory` and `SECTION_CATEGORY_SCHEMAS`: Define the kinds of entries within
  the "sections" main section and the parameters each kind allows.
  `identify_section_category` finds the kind of an entry from its selecting parameters.
  `SECTION_KIND_NAMES` holds the names of the kinds for users.

Each parameter has a description for users under the rule `meta`, which cerberus
ignores. `xlsxreport.template_reference` returns the parameters with their descriptions.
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

SUPPORTED_CONDITIONAL_FORMAT_TYPES: tuple[str, ...] = (
    "2_color_scale",
    "3_color_scale",
    "data_bar",
    "icon_set",
)

_MIN_SCALE_TYPES: tuple[str, ...] = ("min", "num", "percent", "percentile", "formula")
_MID_SCALE_TYPES: tuple[str, ...] = ("num", "percent", "percentile", "formula")
_MAX_SCALE_TYPES: tuple[str, ...] = ("max", "num", "percent", "percentile", "formula")

# Maps rule type -> {parameter: (allowed_values, allow_none)}.
CONDITIONAL_FORMAT_SCALE_TYPES: dict[str, dict[str, tuple[tuple[str, ...], bool]]] = {
    "2_color_scale": {
        "min_type": (_MIN_SCALE_TYPES, False),
        "max_type": (_MAX_SCALE_TYPES, False),
    },
    "3_color_scale": {
        "min_type": (_MIN_SCALE_TYPES, False),
        "mid_type": (_MID_SCALE_TYPES, False),
        "max_type": (_MAX_SCALE_TYPES, False),
    },
    "data_bar": {
        "min_type": (_MIN_SCALE_TYPES, True),
        "max_type": (_MAX_SCALE_TYPES, True),
    },
}

SETTINGS_SCHEMA: dict[str, dict[str, Any]] = {
    "supheader_height": {
        "type": "float",
        "min": 0,
        "default": 20,
        "meta": {"description": "Height of the supheader row in pixels."},
    },
    "header_height": {
        "type": "float",
        "min": 0,
        "default": 20,
        "meta": {"description": "Height of the header row in pixels."},
    },
    "column_width": {
        "type": "float",
        "min": 0,
        "default": 64,
        "meta": {
            "description": (
                "Default width of each column in pixels. The section parameter 'width' "
                "overrides it."
            )
        },
    },
    "log2_tag": {
        "type": "string",
        "default": "",
        "meta": {
            "description": (
                "Text added to the end of the headers and the supheader of sections "
                "with 'log2: true'. If the section also has 'remove_tag: true', it is "
                "added only to the supheader."
            )
        },
    },
    "append_remaining_columns": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the table columns that no section selects are written as a "
                "hidden group at the end of the sheet."
            )
        },
    },
    "write_supheader": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, a row with the supheaders of the sections is written above "
                "the header row."
            )
        },
    },
    "evaluate_log2_transformation": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, 'log2' does not transform a section whose values are all 64 "
                "or smaller, because they are assumed to be log-transformed already. "
                "Use with caution."
            )
        },
    },
    "remove_duplicate_columns": {
        "type": "boolean",
        "default": True,
        "meta": {
            "description": (
                "If true, a column that several sections select is written only in the "
                "first of them."
            )
        },
    },
    "add_autofilter": {
        "type": "boolean",
        "default": True,
        "meta": {
            "description": ("If true, an Excel autofilter is added to the header row.")
        },
    },
    "freeze_cols": {
        "type": "integer",
        "min": 0,
        "default": 1,
        "meta": {
            "description": (
                "Number of columns at the left that stay visible when scrolling, "
                "together with the header rows. With 0, nothing is frozen."
            )
        },
    },
}

DEFAULT_SETTINGS: dict[str, Any] = {
    name: rules["default"] for name, rules in SETTINGS_SCHEMA.items()
}


OPTIONAL_SECTION_PARAMS: dict[str, dict] = {
    "format": {
        "type": "string",
        "meta": {
            "description": (
                "Name of the format for all columns of the section, defined in "
                "'formats'."
            )
        },
    },
    "column_format": {
        "type": "dict",
        "meta": {
            "description": (
                "Formats of individual columns, as column names with format names "
                "defined in 'formats'. Overrides 'format'. In a comparison section, "
                "use the entries of 'columns' instead of column names."
            )
        },
    },
    "conditional_format": {
        "type": "string",
        "meta": {
            "description": (
                "Name of the conditional format applied to all values of the section "
                "together, defined in 'conditional_formats'. In a comparison section, "
                "it applies to each comparison group."
            )
        },
    },
    "column_conditional_format": {
        "type": "dict",
        "meta": {
            "description": (
                "Conditional formats of individual columns, as column names with names "
                "defined in 'conditional_formats'. In a comparison section, use the "
                "entries of 'columns' instead of column names."
            )
        },
    },
    "header_format": {
        "type": "dict",
        "meta": {
            "description": (
                "Format properties for the headers of the section, added to the format "
                "named 'header'."
            )
        },
    },
    "supheader": {
        "type": "string",
        "meta": {
            "description": (
                "Text in a merged cell above the headers of the section. Written only "
                "with the setting 'write_supheader: true'. Has no effect in a "
                "comparison section, which uses the compared conditions."
            )
        },
    },
    "supheader_format": {
        "type": "dict",
        "meta": {
            "description": (
                "Format properties for the supheader of the section, added to the "
                "format named 'supheader'."
            )
        },
    },
    "width": {
        "type": "float",
        "meta": {
            "description": (
                "Width of each column of the section in pixels. Without it, the "
                "setting 'column_width' is used."
            )
        },
    },
    "min_section_width": {
        "type": "float",
        "min": 0,
        "meta": {
            "description": (
                "Minimum total width of the section in pixels. The columns of a "
                "narrower section are all set to the same, larger width. In a "
                "comparison section, it applies to each comparison group."
            )
        },
    },
    "border": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, a thick border is drawn at the left and right side of the "
                "section. In a comparison section, it applies to each comparison group."
            )
        },
    },
    "hidden": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the columns are written but grouped and hidden. They can be "
                "expanded in Excel."
            )
        },
    },
}


STANDARD_SECTION_SCHEMA: dict[str, dict] = {
    "columns": {
        "required": True,
        "type": "list",
        "schema": {"type": "string"},
        "meta": {
            "description": (
                "Names of the columns to write, in this order. Names that the table "
                "does not have are skipped."
            )
        },
    },
    **OPTIONAL_SECTION_PARAMS,
}


TAG_SECTION_SCHEMA: dict[str, dict] = {
    "tag": {
        "required": True,
        "type": "string",
        "meta": {
            "description": (
                "Regular expression that selects the columns whose name contains a "
                "match. They are written in the order of the table."
            )
        },
    },
    "remove_tag": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the text that matches 'tag' is removed from the headers."
            )
        },
    },
    "log2": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the values are log2-transformed. All selected columns must "
                "be numeric, and values of 0 or less become empty cells."
            )
        },
    },
    **OPTIONAL_SECTION_PARAMS,
}


LABEL_TAG_SECTION_SCHEMA: dict[str, dict] = {
    "tag": {
        "required": True,
        "type": "string",
        "meta": {
            "description": (
                "Regular expression for the constant part of the column names. A "
                "column is selected if the rest of its name, without surrounding "
                "spaces and dots, is one of the 'labels'."
            )
        },
    },
    "labels": {
        "required": True,
        "type": "list",
        "schema": {"type": "string"},
        "meta": {
            "description": (
                "Variable parts of the column names to select, for example sample "
                "names. The columns are written in the order of the labels."
            )
        },
    },
    "remove_tag": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the text that matches 'tag' is removed from the headers."
            )
        },
    },
    "log2": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the values are log2-transformed. All selected columns must "
                "be numeric, and values of 0 or less become empty cells."
            )
        },
    },
    **OPTIONAL_SECTION_PARAMS,
}


COMPARISON_SECTION_SCHEMA: dict[str, dict] = {
    "tag": {
        "required": True,
        "type": "string",
        "meta": {
            "description": (
                "Literal text between the two compared conditions in the column names, "
                "for example ' vs '. It is not a regular expression."
            )
        },
    },
    "columns": {
        "required": True,
        "type": "list",
        "schema": {"type": "string"},
        "meta": {
            "description": (
                "Comparison types: the parts of the column names other than the "
                "compared conditions, for example 'P-value'. Each comparison is "
                "written as its own group, with its columns in this order."
            )
        },
    },
    "replace_comparison_tag": {
        "type": "string",
        "meta": {
            "description": ("Text that replaces 'tag' in the headers and supheaders.")
        },
    },
    "remove_tag": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the compared conditions are removed from the headers, which "
                "leaves only the comparison type."
            )
        },
    },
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

SECTION_KIND_NAMES: dict[SectionCategory, str] = {
    SectionCategory.STANDARD: "standard section",
    SectionCategory.TAG: "tag section",
    SectionCategory.LABEL_TAG: "label tag section",
    SectionCategory.COMPARISON: "comparison section",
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
