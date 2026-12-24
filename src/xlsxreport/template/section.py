from __future__ import annotations

from collections.abc import Iterator, MutableMapping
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


class TemplateSection(MutableMapping[str, Any]):
    """Representation of a table section.

    The kind of a section, its `category`, follows from its selecting parameters:

    - `columns`: a standard section, which selects columns by name.
    - `tag`: a tag section, which selects columns with a regular expression.
    - `tag` and `labels`: a label tag section, which selects like a tag section, but
      only the columns whose remaining name is one of the labels.
    - `tag` and `columns`: a comparison section, which writes one group of columns for
      each comparison of two conditions.

    A section can be edited like a dictionary. Each change is checked, and a change that
    would make the section invalid raises a `TemplateError` and leaves the section
    unchanged. Changing the selecting parameters `columns`, `tag` or `labels` can change
    the section category. Changes inside a nested value, for example
    `section["supheader_format"]["bold"] = True`, are not checked.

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

    def __contains__(self, key: object) -> bool:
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
        self.update({key: value})

    def __delitem__(self, key: str) -> None:
        """Remove a section parameter.

        Raises:
            KeyError: If the section does not have the parameter.
            TemplateError: If the section would become invalid. The section is then
                left unchanged.
        """
        updated_data = self.to_dict()
        del updated_data[key]
        self._set_checked_data(updated_data)

    def __iter__(self) -> Iterator[str]:
        return iter(self.data)

    def __len__(self) -> int:
        return len(self.data)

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

    def update(self, other: Any = (), /, **kwargs: Any) -> None:
        """Set several section parameters at once.

        The section is checked once, after all changes. Therefore, one call can change
        the section category even if a single change would make the section invalid.

        Args:
            other: The parameters to set, as a mapping or as key-value pairs.
            **kwargs: Further parameters to set.

        Raises:
            TemplateError: If the section would become invalid. The section is then
                left unchanged.
        """
        updated_data = self.to_dict()
        updated_data.update(other, **kwargs)
        self._set_checked_data(updated_data)

    def setdefault(self, key: str, default: Any = None) -> Any:
        """Return a section parameter, and set it to `default` first if it is missing.

        Returns:
            The value that the section stores, so that a nested value can be edited.

        Raises:
            TemplateError: If the section would become invalid. The section is then
                left unchanged.
        """
        if key not in self:
            self[key] = default
        return self[key]

    def clear(self) -> None:
        """Raise a `TemplateError`, because a section without parameters is invalid."""
        self._set_checked_data({})

    def copy(self) -> TemplateSection:
        """Return a copy that shares no nested values with the section."""
        return deepcopy(self)

    def to_dict(self) -> dict:
        """Return a copy of the section as a dictionary."""
        return deepcopy(self.data)

    def _set_checked_data(self, data: dict) -> None:
        """Check the section parameters, then set data, category, and schema."""
        raise_template_issues(check_section(data), "The section")
        self.category = identify_section_category(data)
        self.data = deepcopy(dict(data))
        self.schema = deepcopy(SECTION_CATEGORY_SCHEMAS[self.category])
