from __future__ import annotations

from collections import UserDict
from collections.abc import Mapping
from copy import deepcopy
from typing import Any, Self

from xlsxreport.template._repr import dict_to_string
from xlsxreport.validate import (
    check_conditional_formats,
    check_formats,
    raise_template_issues,
)


class TableTemplateFormats(UserDict):
    """Container for table template format descriptions.

    The container stores a copy of each format description that it is given. Changes
    inside a stored description, for example `formats["header"]["bold"] = True`, are not
    checked.
    """

    _check = staticmethod(check_formats)
    _label = "format"

    def __init__(self, data: dict[str, dict]):
        all_keys_are_strings = all([isinstance(key, str) for key in data])
        all_values_are_dicts = all([isinstance(value, dict) for value in data.values()])
        if not all_keys_are_strings or not all_values_are_dicts:
            raise TypeError(
                "All format keys must be strings and all values must be dictionaries."
            )
        self.data: dict = {name: deepcopy(value) for name, value in data.items()}

    def __setitem__(self, key: str, item: Mapping) -> None:
        """Add or replace a format description.

        Raises:
            TemplateError: If the name is not text, the description is not a mapping,
                or xlsxwriter rejects the description. The formats are then left
                unchanged.

        Warns:
            TemplateWarning: For unknown format properties, values that a property does
                not have, or unsupported conditional format types without a nested
                `format`.
        """
        raise_template_issues(self._check({key: item}), f"The {self._label} {key!r}")
        self.data[key] = deepcopy(dict(item))

    def update(self, other: Any = (), /, **kwargs: Any) -> None:
        """Add or replace several format descriptions at once.

        Args:
            other: The format descriptions by name, as a mapping or as key-value pairs.
            **kwargs: Further format descriptions.

        Raises:
            TemplateError: If any name is not text, any description is not a mapping,
                or xlsxwriter rejects any description. The formats are then left
                unchanged.

        Warns:
            TemplateWarning: For unknown format properties, values that a property does
                not have, or unsupported conditional format types without a nested
                `format`.
        """
        changes = dict(other, **kwargs)
        raise_template_issues(self._check(changes), f"The {self._label} update")
        self.data.update({key: deepcopy(dict(item)) for key, item in changes.items()})

    def __ior__(self, other):
        self.update(other)
        return self

    def __repr__(self):
        return _format_formats(self.data, double_quotes=True)

    def setdefault(self, key: str, default: Any = None) -> Any:
        """Return a format description, and set it to `default` first if it is missing.

        Returns:
            The description that the container stores, so that it can be edited.
        """
        if key not in self:
            self[key] = default
        return self[key]

    def copy(self) -> Self:
        """Return a copy that shares no format descriptions with the original."""
        return deepcopy(self)

    def to_dict(self) -> dict:
        """Return a copy of the formats as a dictionary."""
        return deepcopy(self.data)


class TableTemplateConditionalFormats(TableTemplateFormats):
    """Container for table template conditional format descriptions."""

    _check = staticmethod(check_conditional_formats)
    _label = "conditional format"


def _format_formats(
    formats: dict, indent: int = 4, line_length: int = 80, double_quotes: bool = False
) -> str:
    item_strings = []
    for key, value in formats.items():
        prefix = f"{key}: "
        lines = dict_to_string(value, indent, line_length, double_quotes, prefix)
        item_strings.append("\n".join(lines))
    return "\n".join(item_strings)
