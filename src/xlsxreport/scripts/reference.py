"""Command to show the parameters that a template can have."""

from __future__ import annotations

import json
from difflib import get_close_matches
from typing import Annotated

from cyclopts import CycloptsError, Parameter

from xlsxreport import template_reference
from xlsxreport.reference import TemplateParameter
from xlsxreport.schemas import SECTION_KIND_NAMES
from xlsxreport.scripts._app import echo, echo_json

_AREA_TITLES = {"sections": "Section parameters", "settings": "Settings"}


def reference_command(
    parameter: str | None = None,
    /,
    *,
    as_json: Annotated[bool, Parameter(name="--json")] = False,
) -> None:
    """Show the settings and section parameters that a template can have.

    With PARAMETER, shows only the parameter with this name. A parameter that has a \
different meaning in different kinds of sections, such as "tag", is shown once for \
each meaning.

    With --json, the output is an object with the key "parameters", a list with one \
object per parameter:

      name           name of the parameter
      area           "sections" or "settings", the template area it belongs to
      section_kinds  list of the kinds of sections, empty for a setting
      type           type of the value, for example "string" or "number"
      required       true if these kinds of sections must have the parameter
      default        value used if the parameter is not given, or null
      description    what the parameter does

    Args:
        parameter: Name of a setting or section parameter. By default, all \
parameters are shown.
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
