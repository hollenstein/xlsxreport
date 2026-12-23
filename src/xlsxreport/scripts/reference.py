"""Command to show the parameters that a template can have."""

from __future__ import annotations

import json
from difflib import get_close_matches
from typing import Annotated

from cyclopts import CycloptsError, Parameter

from xlsxreport import template_reference
from xlsxreport.reference import TemplateParameter
from xlsxreport.schemas import (
    CONDITIONAL_FORMAT_TYPES,
    SECTION_KIND_NAMES,
    SPECIAL_FORMATS,
)
from xlsxreport.scripts._app import echo, echo_json

_AREA_TITLES = {
    "sections": "Section parameters",
    "settings": "Settings",
    "formats": "Common format properties",
    "conditional_formats": "Common conditional format parameters",
}
_AREA_DOCS = {
    "formats": "https://xlsxwriter.readthedocs.io/format.html",
    "conditional_formats": (
        "https://xlsxwriter.readthedocs.io/working_with_conditional_formats.html"
    ),
}


def reference_command(
    parameter: str | None = None,
    /,
    *,
    as_json: Annotated[bool, Parameter(name="--json")] = False,
) -> None:
    """Show the section parameters, settings and format properties of a template.

    With PARAMETER, shows only the parameter with this name. A name that has several \
meanings, such as "tag" in different kinds of sections or "border" in sections and \
formats, is shown once for each meaning.

    For formats and conditional formats, only the common properties are shown, with \
the special format names "header" and "supheader" and the supported types of \
conditional formats, such as "data_bar". XlsxWriter describes all properties:

      https://xlsxwriter.readthedocs.io/format.html
      https://xlsxwriter.readthedocs.io/working_with_conditional_formats.html

    With --json, the output is an object with the key "parameters", a list with one \
object per parameter:

      name           name of the parameter
      area           "sections", "settings", "formats" or "conditional_formats"
      section_kinds  list of the kinds of sections, empty in the other areas
      type           type of the value, for example "string" or "number"
      required       true if the section or conditional format must have it
      default        value used if the parameter is not given, or null
      description    what it does, for formats with allowed values and an example

    Args:
        parameter: Name of a parameter, setting or format property. By default, \
all are shown.
        as_json: Print the result as JSON.
    """
    params = template_reference()
    if parameter is not None:
        params = _select_params(params, parameter)
    if as_json:
        echo_json({"parameters": params})
        return

    for area, title in _AREA_TITLES.items():
        area_params = [param for param in params if param.area == area]
        if not area_params:
            continue
        if parameter is None:
            echo(f"{title} (in '{area}'):")
            if area in _AREA_DOCS:
                echo(f"For all others, see {_AREA_DOCS[area]}")
            echo()
        for param in area_params:
            _echo_param(param)


def _select_params(
    params: list[TemplateParameter], name: str
) -> list[TemplateParameter]:
    selected = [param for param in params if param.name == name]
    if not selected:
        matches = get_close_matches(name, {param.name for param in params}, n=1)
        suggestion = f" Did you mean {matches[0]!r}?" if matches else ""
        raise CycloptsError(
            msg=(
                f"Unknown template parameter {name!r}.{suggestion} Run "
                "'xlsxreport reference' to see all parameters."
            )
        )
    return selected


def _echo_param(param: TemplateParameter) -> None:
    if param.area == "settings":
        scope = "setting"
    elif param.area == "formats":
        is_special = param.name in SPECIAL_FORMATS
        scope = "special format name" if is_special else "format property"
    elif param.area == "conditional_formats":
        is_type = param.name in CONDITIONAL_FORMAT_TYPES
        scope = f"conditional format {'type' if is_type else 'parameter'}"
    elif len(param.section_kinds) == len(SECTION_KIND_NAMES):
        scope = "all sections"
    else:
        scope = ", ".join(param.section_kinds)
    if param.required:
        usage = "required"
    elif param.default is None:
        usage = "optional"
    else:
        usage = f"default: {json.dumps(param.default)}"
    echo(f"{param.name} ({scope})")
    echo(f"  {param.type}, {usage}")
    echo(f"  {param.description}")
    echo()
