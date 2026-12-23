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
from xlsxreport.schemas import MAIN_SECTIONS, SETTINGS_SCHEMA
from xlsxreport.template._repr import dict_to_string
from xlsxreport.template.formats import (
    TableTemplateConditionalFormats,
    TableTemplateFormats,
)
from xlsxreport.template.sections import TableTemplateSections
from xlsxreport.template.settings import (
    TableTemplateSettings,
    restore_ignored_settings,
)
from xlsxreport.validate import (
    check_template_document,
    check_template_text,
    raise_template_issues,
)


class TableTemplate:
    """Representation of a table template and its configuration.

    Create a template from dictionaries as in the example below, or load a template
    file with `TableTemplate.load(get_template_path(name))`. The function
    `xlsxreport.template_reference()` returns all settings and section parameters, and
    the common properties of formats and conditional formats, with their descriptions.

    The template is checked like `xlsxreport validate` checks it, by all constructors
    (`TableTemplate`, `from_dict`, `from_yaml` and `load`). Two warnings are left
    to the compiler, which gives them when a table is compiled: format names that are
    used but not defined, and a `supheader` while the setting `write_supheader` is not
    set.

    The attributes `sections`, `formats`, `conditional_formats` and `settings` can be
    replaced by assigning a dictionary, for example `template.formats = {}`. The
    dictionary is checked like the constructor checks it. The template stores a copy. An
    invalid assignment raises a `TemplateError` and leaves the template unchanged.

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

    Examples:
        Create a template with one section, and then edit it:

        >>> from xlsxreport import TableTemplate
        >>> template = TableTemplate(
        ...     sections={"Proteins": {"columns": ["Protein", "Gene"], "width": 90}},
        ...     formats={"int": {"num_format": "0"}},
        ... )
        >>> template.sections["Proteins"]["width"] = 120
        >>> template.sections["Counts"] = {"tag": "Spectral count", "format": "int"}
        >>> template.sections.duplicate("Counts", "Intensity", tag="Intensity")
        >>> template.formats["int"]["align"] = "center"
        >>> template.settings["header_height"] = 60
        >>> template.sections
        [0] Proteins:  STANDARD section
        [1] Counts:    TAG section
        [2] Intensity: TAG section
    """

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
            "settings": restore_ignored_settings(settings),
        }
        issues = check_template_document(document, section_references=False)
        raise_template_issues(issues, "The template")
        self._set_main_sections(document)

    def __repr__(self):
        sections = ", ".join(self.sections.keys())
        formats = ", ".join(self.formats.keys())
        conditional_formats = ", ".join(self.conditional_formats.keys())
        settings = "\n    ".join(
            dict_to_string(
                self.settings.data,
                indent=4,
                line_length=80,
                double_quotes=True,
                prefix="settings=",
            )
        )
        return (
            f"TableTemplate(\n"
            f"    sections=[{sections}],\n"
            f"    formats=[{formats}],\n"
            f"    conditional_formats=[{conditional_formats}],\n"
            f"    {settings}\n"
            f")"
        )

    # `template.formats |= {...}` updates the container, which checks the changes, and
    # then assigns the same container. The setters therefore skip their own container.

    @property
    def sections(self) -> TableTemplateSections:
        return self._sections

    @sections.setter
    def sections(self, sections: Mapping | None) -> None:
        if sections is not self._sections:
            self._sections = TableTemplateSections(
                _check_main_section("sections", sections)
            )

    @property
    def formats(self) -> TableTemplateFormats:
        return self._formats

    @formats.setter
    def formats(self, formats: Mapping | None) -> None:
        if formats is not self._formats:
            self._formats = TableTemplateFormats(
                _check_main_section("formats", formats)
            )

    @property
    def conditional_formats(self) -> TableTemplateConditionalFormats:
        return self._conditional_formats

    @conditional_formats.setter
    def conditional_formats(self, conditional_formats: Mapping | None) -> None:
        if conditional_formats is not self._conditional_formats:
            self._conditional_formats = TableTemplateConditionalFormats(
                _check_main_section("conditional_formats", conditional_formats)
            )

    @property
    def settings(self) -> TableTemplateSettings:
        return self._settings

    @settings.setter
    def settings(self, settings: Mapping | None) -> None:
        if settings is not self._settings:
            self._settings = _to_checked_settings(
                _check_main_section("settings", restore_ignored_settings(settings))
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
        self._sections = TableTemplateSections(main_sections["sections"])
        self._formats = TableTemplateFormats(main_sections["formats"])
        self._conditional_formats = TableTemplateConditionalFormats(
            main_sections["conditional_formats"]
        )
        self._settings = _to_checked_settings(main_sections["settings"])

    def save(self, filepath: str | os.PathLike[str]) -> None:
        """Save the `TableTemplate` to a YAML file.

        Writes only the content of the template. If the template was loaded from a
        file, the comments and the layout of that file are lost. Unknown settings and
        unknown top-level keys, which give a warning on loading, are lost too.

        Warning:
            Replaces an existing file without asking. To keep the comments of a
            template file, save to another path or edit the file by hand.

        Args:
            filepath: Path of the YAML file to write.
        """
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


def _check_main_section(name: str, content: Mapping | None) -> dict:
    """Check the content that is assigned to a main section and return it as a dict.

    None counts as empty, like in the constructor.
    """
    issues = check_template_document({name: content}, section_references=False)
    # Level 4 points at the assignment, which calls this function through a property.
    raise_template_issues(issues, f"The new value of {name!r}", stacklevel=4)
    return {} if content is None else dict(content)


def _to_checked_settings(settings: Mapping) -> TableTemplateSettings:
    """Create the settings without the unknown ones, which the check has reported."""
    return TableTemplateSettings(
        {name: value for name, value in settings.items() if name in SETTINGS_SCHEMA}
    )


class IndentDumper(yaml.SafeDumper):
    """Custom YAML dumper to preserve indentation."""

    def increase_indent(self, flow=False, indentless=False):
        return super().increase_indent(flow, False)
