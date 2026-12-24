"""Command to show the parameters that a template can have."""

from __future__ import annotations

from difflib import get_close_matches
from typing import Annotated

from cyclopts import CycloptsError, Parameter

from xlsxreport import template_reference
from xlsxreport.reference import TemplateParameter
from xlsxreport.scripts._app import echo, echo_json

_AREA_TITLES = {
    "sections": "Section parameters",
    "settings": "Settings",
    "formats": "Common format properties",
    "conditional_formats": "Common conditional format parameters",
}
_AREA_NOTES = {
    "sections": """\
The kind of a section follows from the parameters that select its columns:
  columns          standard section: columns with these names
  tag              tag section: columns that match a regular expression
  tag and labels   label tag section: as a tag section, but only these labels
  tag and columns  comparison section: one group of columns per comparison""",
    "formats": "For all others, see https://xlsxwriter.readthedocs.io/format.html",
    "conditional_formats": (
        "For all others, see "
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
            if area in _AREA_NOTES:
                echo(_AREA_NOTES[area])
            echo()
        for param in area_params:
            echo(str(param))
            echo()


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
