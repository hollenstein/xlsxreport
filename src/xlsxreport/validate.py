"""Module for validation of table templates and their YAML file representation.

Main API functions:
- check_template(template: str | os.PathLike | Mapping) -> list[TemplateIssue]
- validate_template_file_integrity(filepath: str)  (used by `TableTemplate`)
- validate_document_entry_types(template_document: dict)  (used by `TableTemplate`)
- validate_template_content(template_document: dict)
"""

from __future__ import annotations

import logging
import os
import re
import warnings
from collections.abc import Callable, Container, Hashable, Mapping
from dataclasses import dataclass
from difflib import get_close_matches
from enum import Enum, IntEnum
from typing import Any

import cerberus  # type: ignore
import xlsxwriter  # type: ignore
import yaml

from xlsxreport.schemas import (
    SECTION_CATEGORY_SCHEMAS,
    SETTINGS_SCHEMA,
    TEMPLATE_SCHEMA,
    SectionCategory,
    identify_section_category,
)


class MainSections(Enum):
    SECTIONS = "sections"
    FORMATS = "formats"
    CONDITIONAL_FORMATS = "conditional_formats"
    SETTINGS = "settings"


SPECIAL_FORMATS = ["header", "supheader"]


class ErrorLevel(IntEnum):
    INFO = logging.INFO
    WARNING = logging.WARNING
    ERROR = logging.ERROR
    CRITICAL = logging.CRITICAL


class ValidationErrorType(Enum):
    UNKNOWN_PARAMTER = "unknown parameter"
    MISSING_PARAMETER = "missing parameter"
    INVALID_VALUE_TYPE = "invalid value type"
    INVALID_FORMAT = "invalid format description"
    UNDEFINED_FORMAT = "format not defined"
    UNUSED_FORMAT = "format not used"
    TYPE_ERROR = "type error"
    FILE_ERROR = "file error"


@dataclass
class ValidationError:
    error_type: ValidationErrorType
    error_level: ErrorLevel
    field: tuple[Hashable, ...]
    description: str

    def __post_init__(self):
        if isinstance(self.field, str):
            raise Exception()

    @property
    def message(self) -> str:
        field_string = ".".join([str(f) for f in self.field])
        return f"[{self.error_level.name}] {field_string}: {self.description}"

    def __repr__(self) -> str:
        return self.message


class IssueLevel(Enum):
    """Severity of a `TemplateIssue`."""

    ERROR = "error"
    WARNING = "warning"


@dataclass(frozen=True)
class TemplateIssue:
    """A problem found in a table template.

    Attributes:
        level: `IssueLevel.ERROR` for a problem that makes the template invalid,
            `IssueLevel.WARNING` for a problem that is probably not what the author
            meant.
        path: The keys that lead to the problem, for example
            `("sections", "Intensity", "columns", 0)`. Empty for problems of the whole
            file.
        message: What is wrong, and which parameter it concerns.
    """

    level: IssueLevel
    path: tuple[Hashable, ...]
    message: str


# MAIN API FUNCTIONS
def check_template(template: str | os.PathLike | Mapping) -> list[TemplateIssue]:
    """Check a table template and return all its errors and warnings.

    This is the validation behind `xlsxreport validate`. A template with errors cannot
    be used for Excel report generation. Warnings point at problems that do not stop the
    report from being written.

    Args:
        template: The path to a template YAML file, or a mapping with the parsed
            template document. Duplicate keys are only found in a file, because a
            mapping has already lost them.

    Returns:
        A list of `TemplateIssue`s. The list is empty if the template has no errors and
        no warnings.

    Raises:
        FileNotFoundError: If `template` is a path to a file that does not exist.
        TypeError: If `template` is neither a path nor a mapping.
    """
    if isinstance(template, Mapping):
        return _check_document(template)
    if not isinstance(template, str | os.PathLike):
        raise TypeError(
            "'template' must be a file path or a mapping, "
            f"not {type(template).__name__}"
        )
    with open(template, encoding="utf-8") as file:
        _, issues = check_template_text(file.read())
    return issues


def check_template_text(text: str) -> tuple[Any, list[TemplateIssue]]:
    """Parse the YAML text of a table template and check it.

    `check_template` uses this for files. It is also the reading step of
    `TableTemplate`, so that files are read and checked in one way.

    Args:
        text: The content of a template YAML file.

    Returns:
        The parsed document, or None if the text is not valid YAML, and the list of
        issues found.
    """
    loader = yaml.SafeLoader(text)
    try:
        node = loader.get_single_node()
        issues = _duplicate_key_issues(node, loader)
        document = loader.construct_document(node) if node is not None else None
    except yaml.YAMLError as error:
        return None, [_syntax_error_issue(error)]
    finally:
        loader.dispose()
    return document, issues + _check_document(document)


def validate_template_file_integrity(filepath: str) -> list[ValidationError]:
    """Validate the integrity of a table template YAML file.

    All reported errors are of level CRITICAL, since a YAML template containing file
    integrity errors cannot be imported as a `xlsxreport.TableTemplate`.

    This function checks if the specified filepath can be loaded as a YAML file and if
    the root of the YAML document is a dictionary. It does currently not check for
    duplicated keys in the YAML document.

    Args:
        filepath: The path to a YAML file.

    Returns:
        A list of `ValidationError`s of type FILE_ERROR and level CRITICAL. Each entry
        corresponds to a problem with the specified filepath. If the list is empty, the
        filepath can be loaded as a YAML file and the root of the YAML document is a
        dictionary.
    """
    if errors := validate_template_file_loading(filepath):
        return errors

    with open(filepath, encoding="utf-8") as file:
        template_document = yaml.safe_load(file)
    if errors := validate_template_document_root_type(template_document):
        return errors

    return []


def validate_document_entry_types(template_document: dict) -> list[ValidationError]:
    """Check if the types of the values in the YAML document are correct.

    All reported type errors are of level CRITICAL, since a table template containing
    type errors will result in the Excel table generation to fail.

    Args:
        template_document: A dictionary representation of a `TableTemplate`. The values
            of the keys "sections", "formats", "conditional_formats", and "settings" are
            validated according to the `TEMPLATE_SCHEMA`.

    Returns:
        A list of `ValidationError`s of type TYPE_ERROR and level CRITICAL. Each entry
        corresponds to a value in the YAML document that has an incorrect type. If the
        list is empty, the types of the values in the YAML document are correct.
    """
    validator = cerberus.Validator()
    validator.allow_unknown = True
    validator.require_all = False
    validator.validate(template_document, TEMPLATE_SCHEMA)

    errors = []
    for field, description in _flatten_cerberus_errors(validator.errors):
        error = ValidationError(
            ValidationErrorType.TYPE_ERROR, ErrorLevel.CRITICAL, field, description
        )
        errors.append(error)
    return errors


def validate_template_content(template_document: dict) -> list[ValidationError]:
    """Validate the content of a table template YAML file.

    Reported `ValidationError`s are of level INFO, WARNING or ERROR, depending on the
    severity of the problem. INFO level errors do not indicate any problems but are only
    reported for information. WARNING level errors indicate that the template content is
    not optimal. ERROR level errors indicate that the template content is not valid. A
    table template containing ERROR level errors can still be imported as a
    `TableTemplate` and be used to generate an Excel table, however, the Excel table
    generation will not work as expected.

    Args:
        template_document: A dictionary representation of a `TableTemplate`. The keys
            "sections", "formats", "conditional_formats", and "settings" are used to
            validate the template content.

    Returns:
        A list of `ValidationError`s. Each entry corresponds to a problem with the
        template content. If the list is empty, no problems were found.
    """
    formats_section = template_document.get(MainSections.FORMATS.value, {})
    conditional_formats_section = template_document.get(
        MainSections.CONDITIONAL_FORMATS.value, {}
    )
    settings_section = template_document.get(MainSections.SETTINGS.value, {})

    error_lists = [
        # main sections
        validate_expected_main_sections(template_document),
        validate_unexpected_main_sections(template_document),
        # individual sections
        validate_format_descriptions(formats_section),
        validate_conditional_format_descriptions(conditional_formats_section),
        validate_expected_settings_parameters(settings_section),
        validate_unexpected_settings_parameters(settings_section),
        # Todo - validation of section entries is missing
        # 1) check if all sections contain only known parameters (WARNING)
        # 2) check if all sections can be assigned a known category (ERROR)
        # Could also get a "formats" and a "sections" dictionary instead of a
        # template_document
        validate_unused_formats(template_document),
        validate_undefined_formats(template_document),
        validate_special_formats_defined(template_document),
        validate_unused_conditional_formats(template_document),
        validate_undefined_conditional_formats(template_document),
    ]
    errors = [item for error_list in error_lists for item in error_list]
    return errors


# YAML INTEGRITY VALIDATION
def validate_template_file_loading(filepath: str) -> list[ValidationError]:
    """Check if the specified filepath can be loaded as a YAML file

    Args:
        filepath: The path to a YAML file.

    Returns:
        A list of `ValidationError`s of type FILE_ERROR and level CRITICAL. Each entry
        corresponds to a problem with the specified file. If the list is empty, the
        filepath can be loaded as a YAML file.
    """
    try:
        with open(filepath, encoding="utf-8") as file:
            _ = yaml.safe_load(file)
    except yaml.YAMLError as err:
        description = f"invalid syntax, cannot parse file '{filepath}':\n{err}"
        error = ValidationError(
            ValidationErrorType.FILE_ERROR,
            ErrorLevel.CRITICAL,
            ("yaml file",),
            description,
        )
        return [error]

    return []


def validate_template_document_root_type(
    template_document: dict | Any,
) -> list[ValidationError]:
    """Check if the root of the YAML document is a dictionary.

    Args:
        template_document: An imported YAML document.

    Returns:
        If the template document is not a dictionary, a list containing a single
        `ValidationError` is returned. The error type is TYPE_ERROR and the error level
        is CRITICAL. An empty list is returned if the template document is a dictionary.
    """
    if not isinstance(template_document, dict):
        field = ("root",)
        description = (
            f"The YAML document must be a dictionary at its root, not a "
            f"'{type(template_document).__name__}'"
        )
        error = ValidationError(
            ValidationErrorType.TYPE_ERROR, ErrorLevel.CRITICAL, field, description
        )
        return [error]
    return []


# VALIDATE WHICH MAIN SECTIONS ARE PRESENT
def validate_expected_main_sections(template_document: dict) -> list[ValidationError]:
    """Check if all expected main sections are present."""
    errors = []
    for main_section in [e.value for e in MainSections]:
        if main_section not in template_document:
            error = ValidationError(
                ValidationErrorType.MISSING_PARAMETER,
                ErrorLevel.WARNING,
                (main_section,),
                "Expected main section missing",
            )
            errors.append(error)
    return errors


def validate_unexpected_main_sections(template_document: dict) -> list[ValidationError]:
    """Check if only allowed main sections are present."""
    errors = []
    for main_section in template_document:
        if main_section not in [e.value for e in MainSections]:
            error = ValidationError(
                ValidationErrorType.UNKNOWN_PARAMTER,
                ErrorLevel.WARNING,
                (main_section,),
                "Unexpected main section",
            )
            errors.append(error)
    return errors


# FORMAT VALIDATION
def validate_unused_formats(template_document: dict) -> list[ValidationError]:
    """Check if all defined formats, except special ones, are used in the template."""

    used_formats = _retrieve_used_formats(
        template_document.get(MainSections.SECTIONS.value, {})
    )
    defined_formats = set(template_document.get(MainSections.FORMATS.value, {}))
    unused_formats = defined_formats.difference(used_formats)
    unused_formats = unused_formats.difference(SPECIAL_FORMATS)

    errors = []
    for unused_format in unused_formats:
        error = ValidationError(
            ValidationErrorType.UNUSED_FORMAT,
            ErrorLevel.INFO,
            (MainSections.FORMATS.value, unused_format),
            "Format defined but not used",
        )
        errors.append(error)
    return errors


def validate_undefined_formats(template_document: dict) -> list[ValidationError]:
    """Check if all used formats are defined in the template."""
    used_formats = _retrieve_used_formats(
        template_document.get(MainSections.SECTIONS.value, {})
    )
    defined_formats = set(template_document.get(MainSections.FORMATS.value, {}))
    undefined_formats = used_formats.difference(defined_formats)

    errors = []
    for undefined_format in undefined_formats:
        error = ValidationError(
            ValidationErrorType.UNDEFINED_FORMAT,
            ErrorLevel.ERROR,
            (MainSections.FORMATS.value, undefined_format),
            "Format referenced but not defined, falling back to the default format",
        )
        errors.append(error)
    return errors


def validate_special_formats_defined(template_document: dict) -> list[ValidationError]:
    """Check if the special formats are defined in the template."""
    defined_formats = set(template_document.get(MainSections.FORMATS.value, {}))
    undefined_special_formats = set(SPECIAL_FORMATS).difference(defined_formats)

    errors = []
    for undefined_format in undefined_special_formats:
        error = ValidationError(
            ValidationErrorType.UNDEFINED_FORMAT,
            ErrorLevel.INFO,
            (MainSections.FORMATS.value, undefined_format),
            "Format not defined, falling back to the default format",
        )
        errors.append(error)
    return errors


def validate_unused_conditional_formats(
    template_document: dict,
) -> list[ValidationError]:
    """Check if all defined conditional formats are used in the template."""
    used_formats = _retrieve_used_conditional_formats(
        template_document.get(MainSections.SECTIONS.value, {})
    )
    defined_formats = set(
        template_document.get(MainSections.CONDITIONAL_FORMATS.value, {})
    )
    unused_formats = defined_formats.difference(used_formats)

    errors = []
    for unused_format in unused_formats:
        error = ValidationError(
            ValidationErrorType.UNUSED_FORMAT,
            ErrorLevel.INFO,
            (MainSections.CONDITIONAL_FORMATS.value, unused_format),
            "Conditional format defined but not used",
        )
        errors.append(error)
    return errors


def validate_undefined_conditional_formats(
    template_document: dict,
) -> list[ValidationError]:
    """Check if all used conditional formats are defined in the template."""
    used_formats = _retrieve_used_conditional_formats(
        template_document.get(MainSections.SECTIONS.value, {})
    )
    defined_formats = set(
        template_document.get(MainSections.CONDITIONAL_FORMATS.value, {})
    )
    undefined_formats = used_formats.difference(defined_formats)

    errors = []
    for undefined_format in undefined_formats:
        error = ValidationError(
            ValidationErrorType.UNDEFINED_FORMAT,
            ErrorLevel.ERROR,
            (MainSections.CONDITIONAL_FORMATS.value, undefined_format),
            "Conditional format referenced but not defined, format will not be applied",
        )
        errors.append(error)
    return errors


def validate_format_descriptions(formats_section: dict) -> list[ValidationError]:
    """Check if all format descriptions match valid Excel formats."""
    workbook = xlsxwriter.Workbook()
    errors = []
    for format_name, format_description in formats_section.items():
        try:
            workbook.add_format(format_description)
        except (AttributeError, TypeError, ValueError):
            error = ValidationError(
                ValidationErrorType.INVALID_FORMAT,
                ErrorLevel.ERROR,
                (MainSections.FORMATS.value, format_name),
                "Invalid format description",
            )
            errors.append(error)
    return errors


def validate_conditional_format_descriptions(
    formats_section: dict,
) -> list[ValidationError]:
    """Check if all conditional format descriptions match valid Excel formats."""
    workbook = xlsxwriter.Workbook()
    worksheet = workbook.add_worksheet()
    errors = []
    for format_name, format_description in formats_section.items():
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("error")
                worksheet.conditional_format("A1:B2", format_description)
        except (AttributeError, KeyError, TypeError, ValueError, Warning):
            error = ValidationError(
                ValidationErrorType.INVALID_FORMAT,
                ErrorLevel.ERROR,
                (MainSections.CONDITIONAL_FORMATS.value, format_name),
                "Invalid format description",
            )
            errors.append(error)
    return errors


# SETTINGS VALIDATION
def validate_expected_settings_parameters(
    settings_section: dict,
) -> list[ValidationError]:
    """Check if only allowed settings parameters are present."""
    errors = []
    for field_name, description in SETTINGS_SCHEMA.items():
        if field_name not in settings_section:
            message = (
                "Missing parameter, falling back to the default value "
                f"`{description['default']}`"
            )
            error = ValidationError(
                ValidationErrorType.MISSING_PARAMETER,
                ErrorLevel.INFO,
                (MainSections.SETTINGS.value, field_name),
                message,
            )
            errors.append(error)
    return errors


def validate_unexpected_settings_parameters(
    settings_section: dict,
) -> list[ValidationError]:
    """Check if all settings parameters are allowed."""
    errors = []
    for field_name in settings_section:
        if field_name not in SETTINGS_SCHEMA:
            error = ValidationError(
                ValidationErrorType.UNKNOWN_PARAMTER,
                ErrorLevel.WARNING,
                (MainSections.SETTINGS.value, field_name),
                "Unknown parameter",
            )
            errors.append(error)
    return errors


def undefined_format_names(section: Mapping, formats: Container) -> list:
    """Return the format names a section uses that are not in `formats`.

    Looks at the `format` parameter and the values of `column_format`. Each name is
    listed once, in the order of the section.
    """
    return _undefined_names(section, "format", "column_format", formats)


def undefined_conditional_format_names(section: Mapping, formats: Container) -> list:
    """Return the conditional format names a section uses that are not in `formats`.

    Looks at the `conditional_format` parameter and the values of
    `column_conditional_format`. Each name is listed once, in the order of the section.
    """
    return _undefined_names(
        section, "conditional_format", "column_conditional_format", formats
    )


def _flatten_cerberus_errors(errors: dict, field: tuple = ()):
    """Flatten the error dictionary returned by cerberus into a list of tuples.

    Args:
        errors: The error dictionary returned by cerberus.
        field: The field that is currently being validated.

    Returns:
        A list of tuples. Each tuple contains the field that is being validated and the
        error message for that field. A field is a tuple of keys, each key
        corresponding to a level in the dictionary hierarchy to the entry that is being
        validated. Keys are usually strings, but can also be integers, for example list
        indices.
    """
    error_fields = []
    for key, value in errors.items():
        if isinstance(value, list):
            for item in value:
                if isinstance(item, dict):
                    error_fields.extend(_flatten_cerberus_errors(item, field + (key,)))
                else:
                    error_fields.append((field + (key,), item))
        elif isinstance(value, dict):
            error_fields.extend(_flatten_cerberus_errors(value, field + (key,)))
    return error_fields


def _retrieve_used_formats(sections_section: dict) -> set[str]:
    used_formats = set()
    for section in sections_section.values():
        if "format" in section:
            used_formats.add(section["format"])
        if "column_format" in section:
            used_formats.update(section["column_format"].values())
    return used_formats


def _retrieve_used_conditional_formats(sections_section: dict) -> set[str]:
    used_formats = set()
    for section in sections_section.values():
        if "conditional_format" in section:
            used_formats.add(section["conditional_format"])
        if "column_conditional_format" in section:
            used_formats.update(section["column_conditional_format"].values())
    return used_formats


_MERGE_KEY_TAG = "tag:yaml.org,2002:merge"
_SELECTING_PARAMS = ("columns", "tag", "labels")
_RENAMED_MAIN_SECTIONS = {"groups": "sections", "args": "settings"}
_ALL_SECTION_PARAMS = {
    name for schema in SECTION_CATEGORY_SCHEMAS.values() for name in schema
}
_SECTION_KIND_DESCRIPTIONS = {
    SectionCategory.STANDARD: "a standard section (with 'columns')",
    SectionCategory.TAG: "a tag section (with 'tag')",
    SectionCategory.LABEL_TAG: "a label tag section (with 'tag' and 'labels')",
    SectionCategory.COMPARISON: "a comparison section (with 'tag' and 'columns')",
}


_VALUE_DESCRIPTIONS = {
    type(None): "empty",
    str: "text",
    int: "a number",
    float: "a number",
    bool: "a yes or no value",
    list: "a list",
}


def _describe_value(value: Any) -> str:
    """Describe the type of a YAML value in words for users, for example 'a list'."""
    return _VALUE_DESCRIPTIONS.get(type(value), "a value of another type")


def _syntax_error_issue(error: yaml.YAMLError) -> TemplateIssue:
    if not isinstance(error, yaml.MarkedYAMLError):
        return TemplateIssue(IssueLevel.ERROR, (), f"Invalid YAML: {error}")
    mark = error.problem_mark
    location = f" at line {mark.line + 1}, column {mark.column + 1}" if mark else ""
    reason = " ".join(part for part in (error.context, error.problem) if part)
    return TemplateIssue(
        IssueLevel.ERROR, (), f"Invalid YAML{location}: {reason or str(error)}"
    )


def _duplicate_key_issues(
    node: yaml.Node | None,
    loader: yaml.SafeLoader,
    path: tuple[Hashable, ...] = (),
    visited: set[int] | None = None,
) -> list[TemplateIssue]:
    """Find keys that a mapping defines more than once, walking the YAML node tree.

    PyYAML silently keeps the last of two equal keys, so the duplicates are only visible
    before the document is constructed.
    """
    if visited is None:
        visited = set()
    if node is None or id(node) in visited:
        return []
    visited.add(id(node))

    issues: list[TemplateIssue] = []
    if isinstance(node, yaml.SequenceNode):
        for index, item in enumerate(node.value):
            issues.extend(_duplicate_key_issues(item, loader, path + (index,), visited))
    elif isinstance(node, yaml.MappingNode):
        lines_by_key: dict[Hashable, list[int]] = {}
        for key_node, value_node in node.value:
            if key_node.tag == _MERGE_KEY_TAG or not isinstance(
                key_node, yaml.ScalarNode
            ):
                issues.extend(_duplicate_key_issues(value_node, loader, path, visited))
                continue
            key = loader.construct_object(key_node, deep=True)
            lines_by_key.setdefault(key, []).append(key_node.start_mark.line + 1)
            issues.extend(
                _duplicate_key_issues(value_node, loader, path + (key,), visited)
            )
        for key, lines in lines_by_key.items():
            if len(lines) > 1:
                line_text = ", ".join(str(line) for line in lines)
                issues.append(
                    TemplateIssue(
                        IssueLevel.ERROR,
                        path + (key,),
                        f"Key {key!r} is defined more than once, in lines {line_text}. "
                        "Only one value can be used; delete or rename the other keys.",
                    )
                )
    return issues


def _check_document(document: Any) -> list[TemplateIssue]:
    if not isinstance(document, Mapping):
        found = "an empty file" if document is None else _describe_value(document)
        return [
            TemplateIssue(
                IssueLevel.ERROR,
                (),
                "The template must be a mapping with the keys 'sections', 'formats', "
                f"'conditional_formats' and 'settings', but it is {found}.",
            )
        ]

    main_section_names = [e.value for e in MainSections]
    issues: list[TemplateIssue] = []
    for key in document:
        if key not in main_section_names:
            issues.append(_unknown_main_section_issue(key))

    main_sections: dict[str, Mapping] = {}
    for name in main_section_names:
        value = document.get(name)
        # An empty main section counts as a missing one, as it did before.
        if value is None:
            continue
        if not isinstance(value, Mapping):
            issues.append(
                TemplateIssue(
                    IssueLevel.ERROR,
                    (name,),
                    f"'{name}' must be a mapping, but it is {_describe_value(value)}.",
                )
            )
            continue
        main_sections[name] = value

    formats = main_sections.get("formats", {})
    conditional_formats = main_sections.get("conditional_formats", {})
    issues.extend(_check_settings(main_sections.get("settings", {})))
    issues.extend(
        _check_format_descriptions(
            formats, "formats", "format", validate_format_descriptions
        )
    )
    issues.extend(
        _check_format_descriptions(
            conditional_formats,
            "conditional_formats",
            "conditional format",
            validate_conditional_format_descriptions,
        )
    )
    issues.extend(
        _check_sections(main_sections.get("sections", {}), formats, conditional_formats)
    )
    return issues


def _unknown_main_section_issue(key: Hashable) -> TemplateIssue:
    message = (
        f"Unknown top-level key {key!r} is ignored. The top-level keys are 'sections', "
        "'formats', 'conditional_formats' and 'settings'."
    )
    if key in _RENAMED_MAIN_SECTIONS:
        new_key = _RENAMED_MAIN_SECTIONS[key]
        message += (
            f" Templates from before 0.1.0 used {key!r} for {new_key!r}; "
            "rename the key."
        )
    return TemplateIssue(IssueLevel.WARNING, (key,), message)


def _check_settings(settings: Mapping) -> list[TemplateIssue]:
    issues: list[TemplateIssue] = []
    known_settings = {}
    for name, value in settings.items():
        path = ("settings", name)
        if not isinstance(name, str):
            issues.append(
                TemplateIssue(
                    IssueLevel.ERROR,
                    path,
                    f"Setting names must be text, but {name!r} is not.",
                )
            )
        elif name not in SETTINGS_SCHEMA:
            issues.append(
                TemplateIssue(
                    IssueLevel.WARNING,
                    path,
                    f"Unknown setting {name!r} is ignored. The known settings are "
                    f"{', '.join(SETTINGS_SCHEMA)}.",
                )
            )
        else:
            known_settings[name] = value

    validator = cerberus.Validator(require_all=False, allow_unknown=False)
    if not validator.validate(known_settings, SETTINGS_SCHEMA):
        issues.extend(_cerberus_issues(validator, ("settings",), "setting"))
    return issues


def _check_format_descriptions(
    formats: Mapping,
    main_section: str,
    label: str,
    xlsxwriter_check: Callable[[dict], list[ValidationError]],
) -> list[TemplateIssue]:
    issues: list[TemplateIssue] = []
    valid_formats = {}
    for name, description in formats.items():
        path = (main_section, name)
        if not isinstance(name, str):
            issues.append(
                TemplateIssue(
                    IssueLevel.ERROR,
                    path,
                    f"{label.capitalize()} names must be text, but {name!r} is not.",
                )
            )
        if not isinstance(description, Mapping):
            issues.append(
                TemplateIssue(
                    IssueLevel.ERROR,
                    path,
                    f"The {label} {name!r} must be a mapping of format properties, "
                    f"but it is {_describe_value(description)}.",
                )
            )
        else:
            valid_formats[name] = description

    for error in xlsxwriter_check(valid_formats):
        name = error.field[-1]
        issues.append(
            TemplateIssue(
                IssueLevel.WARNING,
                error.field,
                f"The {label} {name!r} is not accepted by xlsxwriter, so it may not be "
                "applied as written.",
            )
        )
    return issues


def _check_sections(
    sections: Mapping, formats: Mapping, conditional_formats: Mapping
) -> list[TemplateIssue]:
    issues: list[TemplateIssue] = []
    for name, section in sections.items():
        path = ("sections", name)
        if not isinstance(name, str):
            issues.append(
                TemplateIssue(
                    IssueLevel.ERROR,
                    path,
                    f"Section names must be text, but {name!r} is not.",
                )
            )
        if not isinstance(section, Mapping):
            issues.append(
                TemplateIssue(
                    IssueLevel.ERROR,
                    path,
                    f"The section {name!r} must be a mapping of section parameters, "
                    f"but it is {_describe_value(section)}.",
                )
            )
            continue
        issues.extend(_check_section(name, section, formats, conditional_formats))
    return issues


def _check_section(
    name: Hashable, section: Mapping, formats: Mapping, conditional_formats: Mapping
) -> list[TemplateIssue]:
    path = ("sections", name)
    category = identify_section_category(section)
    if category is SectionCategory.UNKNOWN:
        found = [param for param in _SELECTING_PARAMS if param in section]
        found_text = ", ".join(repr(param) for param in found) or "none of them"
        return [
            TemplateIssue(
                IssueLevel.ERROR,
                path,
                "The section needs 'columns' (standard section), 'tag' (tag section), "
                "'tag' and 'labels' (label tag section) or 'tag' and 'columns' "
                f"(comparison section), but it has {found_text}.",
            )
        ]

    schema = SECTION_CATEGORY_SCHEMAS[category]
    kind = _SECTION_KIND_DESCRIPTIONS[category]
    issues: list[TemplateIssue] = []
    for param in section:
        if param in schema:
            continue
        if param in _ALL_SECTION_PARAMS:
            message = f"Parameter {param!r} is not allowed in {kind}."
        else:
            message = f"Unknown parameter {param!r}."
            if matches := get_close_matches(str(param), sorted(schema), n=1):
                message += f" Did you mean {matches[0]!r}?"
        issues.append(TemplateIssue(IssueLevel.ERROR, path + (param,), message))

    validator = cerberus.Validator(require_all=False, allow_unknown=False)
    allowed = {param: value for param, value in section.items() if param in schema}
    if not validator.validate(allowed, schema):
        issues.extend(_cerberus_issues(validator, path, "parameter"))

    if category in (SectionCategory.TAG, SectionCategory.LABEL_TAG) and isinstance(
        section["tag"], str
    ):
        try:
            re.compile(section["tag"])
        except re.error as error:
            issues.append(
                TemplateIssue(
                    IssueLevel.ERROR,
                    path + ("tag",),
                    f"Parameter 'tag' is not a valid regular expression: {error}. Tag "
                    "sections read 'tag' as a regular expression, so escape special "
                    "characters such as '(' with a backslash.",
                )
            )

    for format_name in undefined_format_names(section, formats):
        issues.append(
            TemplateIssue(
                IssueLevel.WARNING,
                path,
                f"The section uses the format {format_name!r}, which is not defined in "
                "'formats'. The default format is used instead.",
            )
        )
    for format_name in undefined_conditional_format_names(section, conditional_formats):
        issues.append(
            TemplateIssue(
                IssueLevel.WARNING,
                path,
                f"The section uses the conditional format {format_name!r}, which is "
                "not defined in 'conditional_formats'. No conditional format is "
                "applied.",
            )
        )
    return issues


def _cerberus_issues(
    validator: Any, path: tuple[Hashable, ...], what: str
) -> list[TemplateIssue]:
    return [
        TemplateIssue(
            IssueLevel.ERROR,
            path + field,
            f"The {what} {_dotted(field)!r} is invalid: {description}.",
        )
        for field, description in _flatten_cerberus_errors(validator.errors)
    ]


def _dotted(field: tuple[Hashable, ...]) -> str:
    return ".".join(str(part) for part in field)


def _undefined_names(
    section: Mapping, single_key: str, column_key: str, defined: Container
) -> list:
    used: list = []
    if (name := section.get(single_key)) is not None:
        used.append(name)
    column_names = section.get(column_key)
    if isinstance(column_names, Mapping):
        used.extend(column_names.values())

    undefined: list = []
    for name in used:
        is_defined = isinstance(name, Hashable) and name in defined
        if not is_defined and name not in undefined:
            undefined.append(name)
    return undefined
