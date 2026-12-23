"""Module for storing, loading and manipulating table templates.

The `TableTemplate` class is a Python representation of a YAML table template file and
contains the configuration instructions for compiling a table into a formatted Excel.
The `TableTemplate` class provides methods for loading a table template from a YAML
file, and saving the template to a YAML file.
"""

from __future__ import annotations

import os
from collections.abc import Mapping
from copy import deepcopy

import yaml

from xlsxreport.appdir import read_template_text
from xlsxreport.schemas import MAIN_SECTIONS
from xlsxreport.template.formats import (
    TableTemplateConditionalFormats,
    TableTemplateFormats,
)
from xlsxreport.template.sections import TableTemplateSections
from xlsxreport.template.settings import TableTemplateSettings
from xlsxreport.validate import (
    check_template_document,
    check_template_text,
    raise_template_issues,
)


class TableTemplate:
    """Representation of a table template and its configuration.

    The template is checked like `xlsxreport validate` checks it, by all constructors
    (`TableTemplate`, `from_dict`, `from_yaml` and `load`). Two warnings are left
    to the compiler, which gives them when a table is compiled: format names that are
    used but not defined, and a `supheader` while the setting `write_supheader` is not
    set.

    Args:
        sections: A dictionary containing template section descriptions.
        formats: A dictionary containing format descriptions.
        conditional_formats: A dictionary containing conditional format descriptions.
        settings: A dictionary containing table template settings.

    Raises:
        TemplateError: If the template has errors. The message lists all of them.

    Warns:
        TemplateWarning: For each warning of the template check, for example an unknown
            setting.

    Attributes:
        sections: A mapping representing the sections of the table template. Each
            key-value pair corresponds to a template section, where the key is the
            section's name and the value is a `TemplateSection` containing the section
            parameters.
        formats: A mapping representing the formats of the table template. Each
            key-value pair corresponds to a format, where the key is the format's name
            and the value is dictionary containing the parameters for that format.
        conditional_formats: A mapping representing the conditional formats of the table
            template. Each key-value pair corresponds to a conditional format, where the
            key is the format's name and the value is dictionary containing the
            parameters for that format.
        settings: A mapping that contains settings for the table template. Each
            key-value pair represents a setting and its value.
    """

    sections: TableTemplateSections
    formats: TableTemplateFormats
    conditional_formats: TableTemplateConditionalFormats
    settings: TableTemplateSettings

    def __init__(
        self,
        sections: dict | None = None,
        formats: dict | None = None,
        conditional_formats: dict | None = None,
        settings: dict | None = None,
    ):
        document = {
            "sections": sections,
            "formats": formats,
            "conditional_formats": conditional_formats,
            "settings": settings,
        }
        issues = check_template_document(document, section_references=False)
        raise_template_issues(issues, "The template")
        self._set_main_sections(document)

    def __repr__(self):
        sections = ", ".join(self.sections.keys())
        formats = ", ".join(self.formats.keys())
        conditional_formats = ", ".join(self.conditional_formats.keys())
        return (
            f"TableTemplate(\n"
            f"    sections=[{sections}],\n"
            f"    formats=[{formats}],\n"
            f"    conditional_formats=[{conditional_formats}]\n"
            f")"
        )

    def copy(self) -> TableTemplate:
        """Return a copy that shares nothing with the template.

        The copy is not checked again, so it raises no errors and emits no warnings.
        """
        return deepcopy(self)

    def to_dict(self) -> dict[str, dict]:
        """Return a dictionary representation of the `TableTemplate`."""
        return {
            "sections": self.sections.to_dict(),
            "formats": self.formats.to_dict(),
            "conditional_formats": self.conditional_formats.to_dict(),
            "settings": self.settings.to_dict(),
        }

    @classmethod
    def from_dict(cls, template_document: dict) -> TableTemplate:
        """Create a `TableTemplate` instance from a dictionary.

        Args:
            template_document: A dictionary representation of a `TableTemplate`. The
                keys "sections", "formats", "conditional_formats", and "settings" are
                used to initialize the `TableTemplate` instance. Other keys are
                ignored.

        Returns:
            A `TableTemplate` instance.

        Raises:
            TemplateError: If the template has errors. The message lists all of them.

        Warns:
            TemplateWarning: For each warning of the template check, for example an
                unknown setting or an unknown top-level key.
        """
        issues = check_template_document(template_document, section_references=False)
        raise_template_issues(issues, "The template")
        return cls._from_checked_document(template_document)

    @classmethod
    def from_yaml(cls, text: str) -> TableTemplate:
        """Create a `TableTemplate` instance from the text of a YAML template.

        The text is checked like `load` checks a template file.

        Args:
            text: The content of a table template YAML file.

        Returns:
            A `TableTemplate` instance.

        Raises:
            TypeError: If `text` is not a string, for example a file path.
            TemplateError: If the template has errors, for example a YAML syntax error
                or a key that is defined twice. The message lists all of them.

        Warns:
            TemplateWarning: For each warning of the template check, for example an
                unknown setting or an unknown top-level key.
        """
        if not isinstance(text, str):
            raise TypeError(
                "TableTemplate.from_yaml expects the text of a template, not a "
                f"{type(text).__name__}. To read a template file, use "
                "TableTemplate.load(path)."
            )
        document, issues = check_template_text(text, section_references=False)
        raise_template_issues(issues, "The template")
        return cls._from_checked_document(document)

    @classmethod
    def load(cls, filepath: str | os.PathLike[str]) -> TableTemplate:
        """Load a table template YAML file and return a `TableTemplate` instance.

        The file is checked like `xlsxreport validate` checks it, except that two
        warnings are left to the compiler: format names that are used but not defined,
        and a `supheader` while the setting `write_supheader` is not set.

        Raises:
            FileNotFoundError: If the file does not exist. To load a template by its
                name, use `get_template_path(name)` as the path.
            TemplateError: If the template has errors, for example a YAML syntax error
                or a key that is defined twice. The message lists all of them.

        Warns:
            TemplateWarning: For each warning of the template check, for example an
                unknown setting or an unknown top-level key.
        """
        document, issues = check_template_text(
            read_template_text(filepath), section_references=False
        )
        raise_template_issues(issues, f"The template file {os.fspath(filepath)!r}")
        return cls._from_checked_document(document)

    @classmethod
    def _from_checked_document(cls, document: Mapping) -> TableTemplate:
        template = cls.__new__(cls)
        template._set_main_sections(document)
        return template

    def _set_main_sections(self, document: Mapping) -> None:
        """Fill the template from a document that passed the template check."""
        main_sections = {name: document.get(name) or {} for name in MAIN_SECTIONS}
        self.sections = TableTemplateSections(main_sections["sections"])
        self.formats = TableTemplateFormats(main_sections["formats"])
        self.conditional_formats = TableTemplateConditionalFormats(
            main_sections["conditional_formats"]
        )
        self.settings = TableTemplateSettings(main_sections["settings"])

    def save(self, filepath: str | os.PathLike[str]) -> None:
        """Save the `TableTemplate` to a YAML file."""
        with open(filepath, "w", encoding="utf-8") as file:
            yaml.dump(
                self.to_dict(),
                file,
                version=(1, 2),
                sort_keys=False,
                Dumper=IndentDumper,
            )


def require_table_template(template: object) -> None:
    """Raise a `TypeError` if `template` is not a `TableTemplate`.

    Used by the functions that take a table and a template, so that a template name, a
    path or swapped arguments give an error that shows the correct call.

    Args:
        template: The object that was passed as the template.

    Raises:
        TypeError: If `template` is not a `TableTemplate`.
    """
    if not isinstance(template, TableTemplate):
        raise TypeError(
            f"The template must be a TableTemplate, not a {type(template).__name__}. "
            "To use a template file or a template name, load it with "
            "TableTemplate.load(get_template_path(...)). The table is the first "
            "argument and the template the second."
        )


class IndentDumper(yaml.SafeDumper):
    """Custom YAML dumper to preserve indentation."""

    def increase_indent(self, flow=False, indentless=False):
        return super().increase_indent(flow, False)
