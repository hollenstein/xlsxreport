from __future__ import annotations

from collections import UserDict
from collections.abc import Iterable
from copy import deepcopy
from typing import Any

from xlsxreport.template.section import TemplateSection
from xlsxreport.validate import (
    check_named_section,
    check_section,
    raise_template_issues,
    suggest_name,
)


class TableTemplateSections(UserDict):
    """Container for table template section descriptions.

    A section is selected by its name or by its index, which is its position in the
    template. A negative index is counted from the end. `in` accepts only names.

    Every method that selects a section raises a `KeyError` for a name and an
    `IndexError` for an index that does not exist, and a `TypeError` if the key is
    neither text nor a whole number.
    """

    __marker = object()

    def __init__(self, sections: dict[str, dict] | None = None):
        sections = sections if sections is not None else {}
        self.data: dict[str, TemplateSection] = {}

        for section_name, section_params in sections.items():
            self.data[section_name] = _to_template_section(section_name, section_params)

    def __getitem__(self, key: str | int) -> TemplateSection:
        return self.data[_find_section_name(self.data, key)]

    def __setitem__(self, key: str | int, item: dict | TemplateSection) -> None:
        """Add or replace a section.

        A name that does not exist adds a new section. An index replaces the section at
        this position, which keeps its name.

        Raises:
            IndexError: If there is no section at the index.
            TypeError: If the key is neither a name nor an index.
            TemplateError: If the parameters are not a valid section. The sections are
                then left unchanged.
        """
        name = key if isinstance(key, str) else _find_section_name(self.data, key)
        self.add(name, item)

    def __delitem__(self, key: str | int) -> None:
        del self.data[_find_section_name(self.data, key)]

    def __ior__(self, other):
        self.update(other)
        return self

    def __repr__(self):
        if not self.data:
            return "Empty TableTemplateSections"

        length = max([len(key) for key in self.data])
        section_count = len(self.data)
        num_digits = len(str(section_count - 1))

        section_strings = []
        for i, (name, section) in enumerate(self.data.items(), 0):
            trailing_name_spaces = " " * (length - len(name))
            section_strings.append(
                f"[{i:{num_digits}}] "
                f"{name}:{trailing_name_spaces} "
                f"{section.category.name} section"
            )
        return "\n".join(section_strings)

    def reposition(self, section: str | int, to: str | int) -> None:
        """Move the indicated section to the specified position.

        Args:
            section: The name or index of the section to move.
            to: The name of the section to move the `section` before, or the index that
                the `section` has afterwards. A negative index is counted from the end,
                so -1 makes it the last section.

        Raises:
            KeyError: If there is no section called `section` or `to`.
            IndexError: If `section` or `to` is an index that is out of range.
        """
        section_name = _find_section_name(self.data, section)
        if to == section_name:
            return
        names = [name for name in self.data if name != section_name]
        names.insert(_find_insert_position(names, to), section_name)
        self.data = {name: self.data[name] for name in names}

    def get(self, key: str | int, default: Any = None) -> TemplateSection | Any:
        """Return the indicated section, or `default` if there is no such section.

        Args:
            key: The name or index of the section.
            default: The value to return if the section is not found. Defaults to None.
        """
        try:
            return self[key]
        except (KeyError, IndexError):
            return default

    def update(self, other: Any = (), /, **kwargs: Any) -> None:
        """Add or replace several sections at once.

        Args:
            other: The sections by name, as a mapping or as key-value pairs.
            **kwargs: Further sections.

        Raises:
            TemplateError: If any name is not text or any section is invalid. The
                sections are then left unchanged.
        """
        changes = dict(other, **kwargs)
        self.data.update(_to_checked_sections(changes, "The sections update"))

    def add(self, section_name: str, section: dict | TemplateSection) -> None:
        """Add a new section to the template or overwrite an existing section.

        Args:
            section_name: The name of the new section.
            section: The parameters of the new section or a `TemplateSection`. The
                template stores a copy of it.

        Raises:
            TemplateError: If the name is not text, or the parameters are not a valid
                section. The sections are then left unchanged.
        """
        self.data.update(
            _to_checked_sections(
                {section_name: section}, f"The section {section_name!r}"
            )
        )

    def insert(
        self, section_name: str, section: dict | TemplateSection, to: str | int
    ) -> None:
        """Insert a new section into the template at the specified position.

        Args:
            section_name: The name of the new section.
            section: The parameters of the new section or a `TemplateSection`. The
                template stores a copy of it.
            to: The name of the section to insert the new section before, or the index
                that the new section has afterwards. A negative index is counted from
                the end, so -1 makes it the last section.

        Raises:
            ValueError: If a section called `section_name` already exists.
            KeyError: If `to` is a name and there is no section with this name.
            IndexError: If `to` is an index that is out of range.
            TemplateError: If the name is not text, or the parameters are not a valid
                section. No section is added.
        """
        if section_name in self.data:
            raise ValueError(
                f"A section named {section_name!r} already exists. Choose another name "
                "for the new section, or remove the existing section first."
            )
        new_section = _to_checked_sections(
            {section_name: section}, f"The section {section_name!r}"
        )
        names = list(self.data)
        names.insert(_find_insert_position(names, to), section_name)
        sections = {**self.data, **new_section}
        self.data = {name: sections[name] for name in names}

    def duplicate(
        self,
        name: str | int,
        new_name: str,
        to: str | int | None = None,
        **changes: Any,
    ) -> None:
        """Add a copy of a section under a new name, optionally with changes.

        Args:
            name: The name or index of the section to copy.
            new_name: The name of the new section.
            to: The name of the section to insert the copy before, or the index that the
                copy has afterwards. A negative index is counted from the end, so -1
                makes it the last section. If None (default), adds the copy at the end.
            **changes: Section parameters to set in the copy. They are checked together,
                so they can change the section category, for example `labels=['A']`.

        Raises:
            KeyError: If there is no section called `name` or `to`.
            IndexError: If `name` or `to` is an index that is out of range.
            ValueError: If a section called `new_name` already exists.
            TemplateError: If the new name is not text, or the changes would make the
                copy invalid. No section is added.
        """
        if new_name in self.data:
            raise ValueError(
                f"A section named {new_name!r} already exists. Choose another name for "
                "the copy, or remove the existing section first."
            )
        section = {**self[name].to_dict(), **changes}
        if to is None:
            self.add(new_name, section)
        else:
            self.insert(new_name, section, to)

    def pop(self, section: str | int, default: Any = __marker) -> TemplateSection | Any:
        """Remove the indicated section from the template and return it.

        Args:
            section: The name or index of the section to remove.
            default: The value to return if the section is not found.

        Returns:
            The removed section, or `default`.

        Raises:
            KeyError: If there is no section with this name and no `default` is given.
            IndexError: If the index is out of range and no `default` is given.
        """
        try:
            section_name = _find_section_name(self.data, section)
        except (KeyError, IndexError):
            if default is self.__marker:
                raise
            return default
        return self.data.pop(section_name)

    def remove(self, section: str | int) -> None:
        """Remove the indicated section from the template.

        Args:
            section: The name or index of the section to remove.

        Raises:
            KeyError: If there is no section with this name.
            IndexError: If the index is out of range.
        """
        del self[section]

    def copy(self) -> TableTemplateSections:
        """Return a copy that shares no sections with the original."""
        return deepcopy(self)

    def to_dict(self) -> dict[str, dict]:
        """Return a copy of the sections as dictionaries."""
        return {k: v.to_dict() for k, v in self.data.items()}


def _to_template_section(name: str, section: dict | TemplateSection) -> TemplateSection:
    """Return a new `TemplateSection` from `section`, naming the section in errors.

    A `TemplateSection` is copied, so that the container never shares a section, or
    one of its nested parameters, with the caller.
    """
    if isinstance(section, TemplateSection):
        section = section.to_dict()
    raise_template_issues(check_section(section), f"The section {name!r}")
    return TemplateSection(section)


def _to_checked_sections(sections: dict, subject: str) -> dict[str, TemplateSection]:
    """Return copies of `sections`, or raise one `TemplateError` for all errors."""
    issues = [
        issue
        for name, section in sections.items()
        for issue in check_named_section(name, section)
    ]
    raise_template_issues(issues, subject)
    return {
        name: _to_template_section(name, section) for name, section in sections.items()
    }


def _find_section_name(names: Iterable[str], key: str | int) -> str:
    """Return the name of the section that a name or an index selects.

    Args:
        names: The names of the existing sections, in their order.
        key: The name or index of a section.

    Raises:
        KeyError: If `key` is a name that does not exist.
        IndexError: If `key` is an index that is out of range.
        TypeError: If `key` is neither text nor a whole number.
    """
    names = list(names)
    if isinstance(key, str):
        if key not in names:
            raise KeyError(
                f"The template has no section {key!r}.{suggest_name(key, names)}"
            )
        return key
    return names[_check_index(key, len(names))]


def _find_insert_position(names: list[str], to: str | int) -> int:
    """Return where to insert a section into `names` so that it ends up at `to`.

    Args:
        names: The names of the other sections, in their order.
        to: The name of the section to insert before, or the index that the inserted
            section has afterwards. The index -1 makes it the last section.
    """
    if isinstance(to, str):
        return names.index(_find_section_name(names, to))
    new_length = len(names) + 1
    return _check_index(to, new_length) % new_length


def _check_index(index: Any, length: int) -> int:
    """Return `index` if it is a whole number that is valid for `length` sections."""
    # True and False are integers in Python, but not meant as an index.
    if isinstance(index, bool) or not isinstance(index, int):
        raise TypeError(
            f"Invalid section {index!r}. Use the name (text) or the index (a whole "
            f"number) of a section, not {type(index).__name__}."
        )
    if not -length <= index < length:
        valid = f"Use an index from {-length} to {length - 1}."
        raise IndexError(
            f"The section index {index} is out of range. "
            f"{valid if length else 'The template has no sections.'}"
        )
    return index
