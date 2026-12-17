from __future__ import annotations

from copy import deepcopy
from typing import Any

import cerberus  # type: ignore

from xlsxreport.schemas import (
    SECTION_CATEGORY_SCHEMAS,
    SectionCategory,
    identify_section_category,
)
from xlsxreport.template._repr import dict_to_string


class TemplateSection:
    """Representation of a table section.

    Attributes:
        category: The section category of the template section.
        data: A dictionary containing the template section parameters.
        schema: A dictionary containing the template section schema.
    """

    def __init__(self, data: dict):
        if not isinstance(data, dict):
            raise TypeError("'data' must be a dictionary")
        self._validator = cerberus.Validator(require_all=False, allow_unknown=False)
        category = identify_section_category(data)
        if not self._matches_category(category, data):
            raise ValueError(
                "The specified parameters do not comply with any section schema."
            )

        self._set_section_attributes(category, data)

    def __contains__(self, key: str) -> bool:
        return key in self.data

    def __getitem__(self, key: str) -> str | float | bool | list | dict:
        if key not in self.schema:
            raise KeyError(f"Invalid {self.category.name} section parameter '{key}'")
        if key not in self.data:
            raise KeyError(f"Section parameter '{key}' not defined")
        return self.data[key]

    def __setitem__(self, key: str, value: str | float | bool | list | dict) -> None:
        updated_data = self.to_dict()
        updated_data.update({key: value})

        if key in self.schema:
            if not self._validator.validate(updated_data, self.schema):
                raise ValueError(f"Invalid parameter value: {self._validator.errors}")
            self.data[key] = value
            return

        category = identify_section_category(updated_data)
        if not self._matches_category(category, updated_data):
            raise ValueError(
                f"Setting '{key}' to {value} results in an invalid template section."
            )
        self._set_section_attributes(category, updated_data)

    def __repr__(self) -> str:
        prefix = f"{self.category.name} section: "
        lines = dict_to_string(
            self.data,
            indent=4,
            line_length=80,
            double_quotes=True,
            prefix=prefix,
        )
        return "\n".join(lines)

    def get(self, key: str, default: Any = None) -> Any:
        """Get a section parameter or return a default value if not found."""
        try:
            return self.__getitem__(key)
        except KeyError:
            return default

    def to_dict(self) -> dict:
        """Return a copy of the section as a dictionary."""
        return deepcopy(self.data)

    def _matches_category(self, category: SectionCategory, data: dict) -> bool:
        """Check that the parameters in `data` are valid for the `category`."""
        if category == SectionCategory.UNKNOWN:
            return False
        return self._validator.validate(data, SECTION_CATEGORY_SCHEMAS[category])

    def _set_section_attributes(self, category: SectionCategory, data: dict) -> None:
        """Set data, section category, and category schema."""
        self.category = category
        self.data = deepcopy(data)
        self.schema = deepcopy(SECTION_CATEGORY_SCHEMAS[self.category])
