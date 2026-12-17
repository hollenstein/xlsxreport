from __future__ import annotations

from copy import deepcopy
from typing import Any

from xlsxreport.schemas import (
    SECTION_CATEGORY_SCHEMAS,
    SectionCategory,
    identify_section_category,
)
from xlsxreport.template._repr import dict_to_string
from xlsxreport.validate import check_section, raise_template_issues

__all__ = ["SectionCategory", "TemplateSection"]


class TemplateSection:
    """Representation of a table section.

    Args:
        data: The parameters of the section.

    Raises:
        TemplateError: If the parameters are not a valid section. The message lists
            every invalid parameter.

    Attributes:
        category: The section category of the template section.
        data: A dictionary containing the template section parameters.
        schema: A dictionary containing the template section schema.
    """

    def __init__(self, data: dict):
        self._set_checked_data(data)

    def __contains__(self, key: str) -> bool:
        return key in self.data

    def __getitem__(self, key: str) -> str | float | bool | list | dict:
        if key not in self.schema:
            raise KeyError(f"Invalid {self.category.name} section parameter '{key}'")
        if key not in self.data:
            raise KeyError(f"Section parameter '{key}' not defined")
        return self.data[key]

    def __setitem__(self, key: str, value: str | float | bool | list | dict) -> None:
        """Set a section parameter.

        Setting one of the selecting parameters `columns`, `tag` or `labels` can change
        the section category.

        Raises:
            TemplateError: If the section would become invalid. The section is then
                left unchanged.
        """
        updated_data = self.to_dict()
        updated_data.update({key: value})
        self._set_checked_data(updated_data)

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

    def _set_checked_data(self, data: dict) -> None:
        """Check the section parameters, then set data, category, and schema."""
        raise_template_issues(check_section(data), "The section")
        self.category = identify_section_category(data)
        self.data = deepcopy(dict(data))
        self.schema = deepcopy(SECTION_CATEGORY_SCHEMAS[self.category])
