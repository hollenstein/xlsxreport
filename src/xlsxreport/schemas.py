"""Schemas defining the layout and structure of the YAML template file.

This module is the single source of truth for the template parameters:

- `MAIN_SECTIONS`: The top-level keys of a template.
- `SETTINGS_SCHEMA`: Defines the allowed parameters in the settings section, including
  parameter types and their default values. `DEFAULT_SETTINGS` holds the defaults.
  `DEPRECATED_SETTINGS` names settings that no longer have an effect. They are not part
  of the schema, and a template with the value false still loads with a warning.
- `SectionCategory` and `SECTION_CATEGORY_SCHEMAS`: Define the kinds of entries within
  the "sections" main section and the parameters each kind allows.
  `identify_section_category` finds the kind of an entry from its selecting parameters.
  `SECTION_KIND_NAMES` holds the names of the kinds for users.
- `FORMAT_PROPERTIES` and `CONDITIONAL_FORMAT_PARAMETERS`: Define the common properties
  of the entries in "formats" and "conditional_formats". XlsxWriter accepts more, so a
  property that is missing here is not wrong. `SPECIAL_FORMATS` and
  `CONDITIONAL_FORMAT_TYPES` describe the format names with a special meaning and the
  supported types of conditional formats.

Each parameter has a description for users under the rule `meta`, which cerberus
ignores. `xlsxreport.template_reference` returns the parameters with their descriptions.
The formats also have an `example` there: entries of a template that show the parameter.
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

_COLOR_TEXT = "as '#RRGGBB' in quotes, or a name such as 'red'"
_BORDER_STYLES: tuple[int, ...] = tuple(range(14))


def _border_side(side: str) -> dict[str, Any]:
    return {
        "type": "integer",
        "allowed": _BORDER_STYLES,
        "default": 0,
        "meta": {
            "description": (
                f"Line style of the {side} border, for example 1 (thin), 2 (medium) or "
                "5 (thick). 'border' lists all styles."
            ),
            "example": {side: 2},
        },
    }


def _border_side_color(side: str) -> dict[str, Any]:
    return {
        "type": "string",
        "meta": {
            "description": (
                f"Color of the {side} border, {_COLOR_TEXT}. Has no effect without a "
                "border line."
            ),
            "example": {side: 1, f"{side}_color": "#808080"},
        },
    }


# The rule `allowed` lists the values to show to users. XlsxWriter also accepts the
# values in `OTHER_FORMAT_VALUES`.
FORMAT_PROPERTIES: dict[str, dict[str, Any]] = {
    "num_format": {
        "type": "string",
        "default": "General",
        "meta": {
            "description": (
                "Excel number format in quotes, for example '0' (no decimals), '0.00', "
                "'0.00E+00' (scientific) or 'yyyy-mm-dd' (date). It changes how a "
                "number is shown, not its value, and has no effect on text. The "
                "command line tool reads dates and numbers with a decimal comma as "
                "text."
            ),
            "example": {"num_format": "0.00"},
        },
    },
    "align": {
        "type": "string",
        "allowed": (
            "left",
            "center",
            "right",
            "fill",
            "justify",
            "center_across",
            "distributed",
        ),
        "meta": {
            "description": (
                "Horizontal alignment. Without it, Excel aligns text left and numbers "
                "right."
            ),
            "example": {"align": "center"},
        },
    },
    "valign": {
        "type": "string",
        "allowed": ("top", "vcenter", "bottom", "vjustify", "vdistributed"),
        "default": "bottom",
        "meta": {
            "description": (
                "Vertical alignment. The value for the middle is 'vcenter', not "
                "'center' or 'middle'."
            ),
            "example": {"valign": "vcenter"},
        },
    },
    "text_wrap": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, long text is wrapped into several lines within the cell. The "
                "header rows do not get higher by themselves; set 'header_height' or "
                "'supheader_height'."
            ),
            "example": {"text_wrap": True},
        },
    },
    "rotation": {
        "type": "integer",
        "default": 0,
        "meta": {
            "description": (
                "Rotation of the text in degrees, from -90 to 90, or 270 for letters "
                "below each other. Rotated headers need a larger 'header_height'."
            ),
            "example": {"rotation": 90},
        },
    },
    "indent": {
        "type": "integer",
        "default": 0,
        "meta": {
            "description": "Number of steps by which the text is indented.",
            "example": {"indent": 1},
        },
    },
    "shrink": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the text is shown smaller so that it fits into the cell. Has "
                "no effect together with 'text_wrap'."
            ),
            "example": {"shrink": True},
        },
    },
    "bold": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": "If true, the text is bold.",
            "example": {"bold": True},
        },
    },
    "italic": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": "If true, the text is italic.",
            "example": {"italic": True},
        },
    },
    "underline": {
        "type": "integer",
        "allowed": (0, 1, 2, 33, 34),
        "default": 0,
        "meta": {
            "description": (
                "Underline of the text: 0 (none), 1 (single), 2 (double), 33 (single, "
                "accounting) or 34 (double, accounting)."
            ),
            "example": {"underline": 1},
        },
    },
    "font_strikeout": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": "If true, the text is struck through.",
            "example": {"font_strikeout": True},
        },
    },
    "font_script": {
        "type": "integer",
        "allowed": (0, 1, 2),
        "default": 0,
        "meta": {
            "description": (
                "Position of the text: 0 (normal), 1 (superscript) or 2 (subscript)."
            ),
            "example": {"font_script": 1},
        },
    },
    "font_name": {
        "type": "string",
        "default": "Calibri",
        "meta": {
            "description": (
                "Name of the font. It must be installed on the computer that opens the "
                "report."
            ),
            "example": {"font_name": "Arial"},
        },
    },
    "font_size": {
        "type": "float",
        "default": 11,
        "meta": {
            "description": "Size of the font in points.",
            "example": {"font_size": 9},
        },
    },
    "font_color": {
        "type": "string",
        "meta": {
            "description": f"Color of the text, {_COLOR_TEXT}.",
            "example": {"font_color": "#c00000"},
        },
    },
    "bg_color": {
        "type": "string",
        "meta": {
            "description": (
                f"Fill color of the cell, {_COLOR_TEXT}. 'fg_color' does the same. Use "
                "the same one in 'header' and 'header_format', because a cell with "
                "both and no 'pattern' has no fill."
            ),
            "example": {"bg_color": "#d9e2f3"},
        },
    },
    "fg_color": {
        "type": "string",
        "meta": {
            "description": (
                f"Fill color of the cell, {_COLOR_TEXT}. 'bg_color' does the same. Use "
                "the same one in 'header' and 'header_format', because a cell with "
                "both and no 'pattern' has no fill."
            ),
            "example": {"fg_color": "#d9e2f3"},
        },
    },
    "border": {
        "type": "integer",
        "allowed": _BORDER_STYLES,
        "default": 0,
        "meta": {
            "description": (
                "Line style of all four borders of the cell: 0 (none), 1 (thin), 2 "
                "(medium), 3 (dashed), 4 (dotted), 5 (thick), 6 (double), 7 (hair), 8 "
                "(medium dashed), 9 (dash-dot), 10 (medium dash-dot), 11 "
                "(dash-dot-dot), 12 (medium dash-dot-dot) or 13 (slanted dash-dot)."
            ),
            "example": {"border": 1},
        },
    },
    **{side: _border_side(side) for side in ("top", "bottom", "left", "right")},
    "border_color": {
        "type": "string",
        "meta": {
            "description": (
                f"Color of all four borders of the cell, {_COLOR_TEXT}. Has no effect "
                "without a border line."
            ),
            "example": {"border": 1, "border_color": "#808080"},
        },
    },
    **{
        f"{side}_color": _border_side_color(side)
        for side in ("top", "bottom", "left", "right")
    },
}

OTHER_FORMAT_VALUES: dict[str, tuple[str, ...]] = {
    "align": (
        "centre",
        "centre_across",
        "justify_distributed",
        "top",
        "vcenter",
        "vcentre",
        "bottom",
        "vjustify",
        "vdistributed",
    ),
    "valign": ("vcentre",),
}

# Other names that XlsxWriter accepts for `font_color`, `font_name` and `font_size`.
FORMAT_PROPERTY_ALIASES: tuple[str, ...] = ("color", "font", "size")

SPECIAL_FORMATS: dict[str, dict[str, Any]] = {
    "header": {
        "type": "dict",
        "meta": {
            "description": (
                "A format with this name is applied to the headers of all sections. "
                "The section parameter 'header_format' changes it for one section."
            ),
            "example": {"header": {"bold": True, "align": "center", "bottom": 2}},
        },
    },
    "supheader": {
        "type": "dict",
        "meta": {
            "description": (
                "A format with this name is applied to the supheaders of all sections. "
                "The section parameter 'supheader_format' changes it for one section."
            ),
            "example": {"supheader": {"bold": True, "align": "center", "bottom": 2}},
        },
    },
}

_COLOR_SCALES: tuple[str, ...] = ("2_color_scale", "3_color_scale")

CONDITIONAL_FORMAT_TYPES: dict[str, dict[str, Any]] = {
    "2_color_scale": {
        "type": "dict",
        "meta": {
            "description": (
                "A conditional format with this 'type' colors each cell by its value, "
                "on a scale from 'min_color' to 'max_color'."
            ),
            "example": {
                "scale": {
                    "type": "2_color_scale",
                    "min_color": "#ffffbf",
                    "max_color": "#f25540",
                }
            },
        },
    },
    "3_color_scale": {
        "type": "dict",
        "meta": {
            "description": (
                "A conditional format with this 'type' colors each cell by its value, "
                "on a scale from 'min_color' over 'mid_color' to 'max_color'."
            ),
            "example": {
                "heatmap": {
                    "type": "3_color_scale",
                    "min_color": "#2c7bb6",
                    "mid_color": "#ffffbf",
                    "max_color": "#f25540",
                }
            },
        },
    },
    "data_bar": {
        "type": "dict",
        "meta": {
            "description": (
                "A conditional format with this 'type' draws a bar in each cell, whose "
                "length shows the value."
            ),
            "example": {
                "bar": {"type": "data_bar", "bar_color": "#abd9e9", "bar_solid": True}
            },
        },
    },
}

# The rule `rule_types` under `meta` names the types that use the parameter. A parameter
# without it applies to all types.
CONDITIONAL_FORMAT_PARAMETERS: dict[str, dict[str, Any]] = {
    "type": {
        "required": True,
        "type": "string",
        "allowed": tuple(CONDITIONAL_FORMAT_TYPES),
        "meta": {
            "description": (
                "Kind of the conditional format. Rules that format the cells above or "
                "below a threshold, such as 'cell', are not supported."
            ),
            "example": {"type": "data_bar"},
        },
    },
    "min_type": {
        "type": "string",
        "allowed": _MIN_SCALE_TYPES,
        "meta": {
            "description": (
                "How the lower end of the scale is found: the lowest value ('min'), or "
                "'min_value' as a number, percent, percentile or formula. Without it, "
                "color scales use the lowest value, and Excel can choose the lower end "
                "of a data bar."
            ),
            "example": {"min_type": "num", "min_value": 5},
        },
    },
    "min_value": {
        "type": "float",
        "default": 0,
        "meta": {
            "description": (
                "Lower end of the scale. Used only if 'min_type' is given and is not "
                "'min'. With 'min_type: formula', it is a text such as '=$B$1'. In a "
                "section with 'log2: true', it applies to the transformed values."
            ),
            "example": {"min_type": "num", "min_value": 5},
        },
    },
    "min_color": {
        "type": "string",
        "meta": {
            "rule_types": _COLOR_SCALES,
            "description": f"Color at the lower end of the scale, {_COLOR_TEXT}.",
            "example": {"min_color": "#ffffbf"},
        },
    },
    "mid_type": {
        "type": "string",
        "allowed": _MID_SCALE_TYPES,
        "default": "percentile",
        "meta": {
            "rule_types": ("3_color_scale",),
            "description": (
                "How the middle of the scale is found: 'mid_value' as a number, "
                "percent, percentile or formula."
            ),
            "example": {"mid_type": "num", "mid_value": 0},
        },
    },
    "mid_value": {
        "type": "float",
        "default": 50,
        "meta": {
            "rule_types": ("3_color_scale",),
            "description": (
                "Middle of the scale. With 'mid_type: formula', it is a text such as "
                "'=$B$1'. In a section with 'log2: true', it applies to the "
                "transformed values."
            ),
            "example": {"mid_type": "num", "mid_value": 0},
        },
    },
    "mid_color": {
        "type": "string",
        "default": "#FFEB84",
        "meta": {
            "rule_types": ("3_color_scale",),
            "description": f"Color in the middle of the scale, {_COLOR_TEXT}.",
            "example": {"mid_color": "#ffffff"},
        },
    },
    "max_type": {
        "type": "string",
        "allowed": _MAX_SCALE_TYPES,
        "meta": {
            "description": (
                "How the upper end of the scale is found: the highest value ('max'), "
                "or 'max_value' as a number, percent, percentile or formula. Without "
                "it, color scales use the highest value, and Excel can choose the "
                "upper end of a data bar."
            ),
            "example": {"max_type": "percentile", "max_value": 99},
        },
    },
    "max_value": {
        "type": "float",
        "default": 0,
        "meta": {
            "description": (
                "Upper end of the scale. Used only if 'max_type' is given and is not "
                "'max'; always set it then. With 'max_type: formula', it is a text "
                "such as '=$B$1'. In a section with 'log2: true', it applies to the "
                "transformed values."
            ),
            "example": {"max_type": "percentile", "max_value": 99},
        },
    },
    "max_color": {
        "type": "string",
        "meta": {
            "rule_types": _COLOR_SCALES,
            "description": f"Color at the upper end of the scale, {_COLOR_TEXT}.",
            "example": {"max_color": "#f25540"},
        },
    },
    "bar_color": {
        "type": "string",
        "default": "#638EC6",
        "meta": {
            "rule_types": ("data_bar",),
            "description": f"Color of the bars, {_COLOR_TEXT}.",
            "example": {"bar_color": "#abd9e9"},
        },
    },
    "bar_solid": {
        "type": "boolean",
        "default": False,
        "meta": {
            "rule_types": ("data_bar",),
            "description": "If true, the bars have a solid fill instead of a gradient.",
            "example": {"bar_solid": True},
        },
    },
    "bar_only": {
        "type": "boolean",
        "default": False,
        "meta": {
            "rule_types": ("data_bar",),
            "description": "If true, the cells show the bars without the values.",
            "example": {"bar_only": True},
        },
    },
    "bar_direction": {
        "type": "string",
        "allowed": ("left", "right"),
        "meta": {
            "rule_types": ("data_bar",),
            "description": (
                "Side of the cell where the bars start: 'left' draws them from left to "
                "right, 'right' from right to left. Without it, Excel chooses."
            ),
            "example": {"bar_direction": "left"},
        },
    },
    "bar_border_color": {
        "type": "string",
        "meta": {
            "rule_types": ("data_bar",),
            "description": (
                f"Color of the border of the bars, {_COLOR_TEXT}. Turns on "
                "'data_bar_2010'. Without it, bars in that style have a border in the "
                "color of the bars, and other bars have none."
            ),
            "example": {"bar_border_color": "#2c7bb6"},
        },
    },
    "bar_no_border": {
        "type": "boolean",
        "default": False,
        "meta": {
            "rule_types": ("data_bar",),
            "description": (
                "If true, bars in the style of 'data_bar_2010' have no border. Other "
                "bars never have one."
            ),
            "example": {"bar_solid": True, "bar_no_border": True},
        },
    },
    "bar_negative_color": {
        "type": "string",
        "default": "#FF0000",
        "meta": {
            "rule_types": ("data_bar",),
            "description": (
                f"Color of the bars of negative values, {_COLOR_TEXT}. Turns on "
                "'data_bar_2010'; only bars in that style have a separate color for "
                "negative values."
            ),
            "example": {"bar_negative_color": "#f25540"},
        },
    },
    "data_bar_2010": {
        "type": "boolean",
        "default": False,
        "meta": {
            "rule_types": ("data_bar",),
            "description": (
                "If true, the bars have the style of Excel 2010 and later, in which "
                "negative values have their own color and direction. Parameters that "
                "need this style, such as 'bar_solid', turn it on."
            ),
            "example": {"data_bar_2010": True},
        },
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
                "Default width of each column in pixels. The section parameters "
                "'width' and 'column_width' override it."
            )
        },
    },
    "log2_tag": {
        "type": "string",
        "default": "",
        "meta": {
            "description": (
                "Text added to the end of the headers and the supheader of sections "
                "with 'log2: true', after a space. If the section also has "
                "'remove_tag: true', it is added only to the supheader."
            )
        },
    },
    "append_remaining_columns": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the table columns that no section selects are written as a "
                "hidden group at the end of the sheet. They keep their names as "
                "headers and get the format named 'header' and the width of the "
                "setting 'column_width', but no number format and no supheader."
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

DEPRECATED_SETTINGS: tuple[str, ...] = ("evaluate_log2_transformation",)

# Section parameters that map column names, or the comparison types of a comparison
# section, to a value for the column.
COLUMN_MAPPING_PARAMS: tuple[str, ...] = (
    "column_format",
    "column_conditional_format",
    "column_width",
)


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
    "column_width": {
        "type": "dict",
        "valuesrules": {"type": "float", "min": 0},
        "meta": {
            "description": (
                "Widths of individual columns in pixels, as column names with numbers. "
                "Overrides 'width'. In a comparison section, use the entries of "
                "'columns' instead of column names."
            )
        },
    },
    "min_section_width": {
        "type": "float",
        "min": 0,
        "meta": {
            "description": (
                "Minimum total width of the section in pixels. The columns of a "
                "narrower section are widened in proportion to their widths. In a "
                "comparison section, it applies to each comparison group."
            )
        },
    },
    "border": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, a medium border is drawn at the left and right side of the "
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
                "expanded in Excel. Adjacent hidden sections form one group, so they "
                "can only be expanded together."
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
                "If true, exactly the text that matches 'tag' is removed from the "
                "headers, then surrounding spaces. To select by the rest of the name "
                "without removing it, use a lookahead, for example "
                r"'^Expression (?=.+_\d+$)' for samples that end with a number, or "
                "list the names in 'labels'."
            )
        },
    },
    "log2": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the values are log2-transformed. All selected columns must "
                "be numeric, and values of 0 or less become empty cells. Writing a "
                "report with negative values gives a warning, because they are "
                "probably already log-transformed."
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
                "spaces and dots, is one of the 'labels'. A lookahead still "
                "excludes columns: '^Events.(?!total)' never finds the label 'total "
                "lysate'."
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
                "If true, exactly the text that matches 'tag' is removed from the "
                "headers, then surrounding spaces. To select by the rest of the name "
                "without removing it, use a lookahead, for example "
                r"'^Expression (?=.+_\d+$)' for samples that end with a number, or "
                "list the names in 'labels'."
            )
        },
    },
    "log2": {
        "type": "boolean",
        "default": False,
        "meta": {
            "description": (
                "If true, the values are log2-transformed. All selected columns must "
                "be numeric, and values of 0 or less become empty cells. Writing a "
                "report with negative values gives a warning, because they are "
                "probably already log-transformed."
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
                "written as its own group, with its columns in this order. "
                "Groups that have the first type come first, in the order of the "
                "table, then those that only have a later one. If all have every "
                "type, they are in the order of the table."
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
