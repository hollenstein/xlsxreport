"""Check of table templates and the classes of its result.

`xlsxreport.check_template` returns the errors and warnings of a template file, a
mapping or a `TableTemplate` as a list of `TemplateIssue`s. The `IssueLevel` of an issue
says whether it is an error or a warning.
"""

from __future__ import annotations

import os
import re
import warnings
from collections.abc import Container, Hashable, Iterable, Mapping
from dataclasses import dataclass
from difflib import get_close_matches
from enum import Enum
from io import BytesIO
from typing import TYPE_CHECKING, Any

import cerberus  # type: ignore
import xlsxwriter  # type: ignore
import yaml
from xlsxwriter.format import Format  # type: ignore

from xlsxreport.appdir import read_template_text
from xlsxreport.exceptions import TemplateError, TemplateWarning
from xlsxreport.schemas import (
    COLUMN_MAPPING_PARAMS,
    CONDITIONAL_FORMAT_SCALE_TYPES,
    DEPRECATED_SETTINGS,
    FORMAT_PROPERTIES,
    FORMAT_PROPERTY_ALIASES,
    MAIN_SECTIONS,
    OTHER_FORMAT_VALUES,
    SECTION_CATEGORY_SCHEMAS,
    SECTION_KIND_NAMES,
    SETTINGS_SCHEMA,
    SUPPORTED_CONDITIONAL_FORMAT_TYPES,
    SectionCategory,
    identify_section_category,
)

if TYPE_CHECKING:
    from xlsxreport.template import TableTemplate

__all__ = ["IssueLevel", "TemplateIssue"]


class IssueLevel(Enum):
    """Severity of a `TemplateIssue`."""

    ERROR = "error"
    WARNING = "warning"


@dataclass(frozen=True)
class TemplateIssue:
    """A problem found in a table template.

    `print()` shows the issue as readable text, and so does a notebook.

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

    def __str__(self) -> str:
        """Return the level, the path and the message in one line."""
        return f"{self.level.name} {_describe_issue(self)}"

    def _repr_pretty_(self, printer, cycle: bool) -> None:
        """Show the readable text in IPython and Jupyter notebooks."""
        printer.text(str(self))


# MAIN API FUNCTIONS
def check_template(
    template: str | os.PathLike | Mapping | TableTemplate,
) -> list[TemplateIssue]:
    """Check a table template and return all its errors and warnings.

    This is the validation behind `xlsxreport validate`. A template with errors cannot
    be used for Excel report generation. Warnings point at problems that do not stop the
    report from being written.

    Args:
        template: The path to a template YAML file, a mapping with the parsed template
            document, or a `TableTemplate`, for example after editing it. Duplicate
            keys are only found in a file, because a mapping or a `TableTemplate` has
            already lost them.

    Returns:
        A list of `TemplateIssue`s. The list is empty if the template has no errors and
        no warnings.

    Raises:
        FileNotFoundError: If `template` is a path to a file that does not exist. To
            check a template by its name, use `get_template_path(name)` as the path.
        TypeError: If `template` is not a path, a mapping or a `TableTemplate`.
    """
    # Imported here, because the template classes import this module.
    from xlsxreport.template import TableTemplate

    if isinstance(template, TableTemplate):
        return check_template_document(template.to_dict())
    if isinstance(template, Mapping):
        return check_template_document(template)
    if not isinstance(template, str | os.PathLike):
        raise TypeError(
            "'template' must be a file path, a mapping or a TableTemplate, "
            f"not {type(template).__name__}"
        )
    _, issues = check_template_text(read_template_text(template))
    return issues


def check_template_text(
    text: str, *, section_references: bool = True
) -> tuple[Any, list[TemplateIssue]]:
    """Parse the YAML text of a table template and check it.

    `check_template` uses this for files. It is also the reading step of
    `TableTemplate.load` and `TableTemplate.from_yaml`, so that YAML templates are
    read and checked in one way.

    Args:
        text: The content of a template YAML file.
        section_references: If True, includes the warnings of
            `check_section_references`. `TableTemplate` leaves them to the compiler.
            Defaults to True.

    Returns:
        The parsed document, or None if the text is not valid YAML, and the list of
        issues found.
    """
    loader: yaml.SafeLoader | None = None
    try:
        loader = yaml.SafeLoader(text)
        node = loader.get_single_node()
        issues = _duplicate_key_issues(node, loader)
        document = loader.construct_document(node) if node is not None else None
    except yaml.YAMLError as error:
        return None, [_syntax_error_issue(error, text)]
    except ValueError as error:
        return None, [_value_error_issue(error)]
    finally:
        if loader is not None:
            loader.dispose()
    return document, issues + check_template_document(
        document, section_references=section_references
    )


def check_template_document(
    document: Any, *, section_references: bool = True
) -> list[TemplateIssue]:
    """Check a parsed template document and return all its errors and warnings.

    Args:
        document: The parsed template document, usually a mapping.
        section_references: If True, includes the warnings of
            `check_section_references`. Defaults to True.

    Returns:
        A list of `TemplateIssue`s, empty if the document has no problems.
    """
    if not isinstance(document, Mapping):
        return [
            TemplateIssue(
                IssueLevel.ERROR,
                (),
                "The template must be a mapping with the keys 'sections', 'formats', "
                "'conditional_formats' and 'settings', but it is "
                f"{_describe_value(document)}.",
            )
        ]

    issues: list[TemplateIssue] = []
    for key in document:
        if key not in MAIN_SECTIONS:
            issues.append(_unknown_main_section_issue(key))

    main_sections: dict[str, Mapping] = {}
    for name in MAIN_SECTIONS:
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

    sections = main_sections.get("sections", {})
    formats = main_sections.get("formats", {})
    conditional_formats = main_sections.get("conditional_formats", {})
    settings = main_sections.get("settings", {})
    issues.extend(_check_settings(settings))
    issues.extend(check_formats(formats))
    issues.extend(check_conditional_formats(conditional_formats))
    for name, section in sections.items():
        issues.extend(check_named_section(name, section))
    issues.extend(_section_header_format_issues(sections))
    issues.extend(_section_options_without_effect(sections))
    if section_references:
        issues.extend(
            check_section_references(sections, formats, conditional_formats, settings)
        )
    return issues


def check_section_references(
    sections: Mapping, formats: Mapping, conditional_formats: Mapping, settings: Mapping
) -> list[TemplateIssue]:
    """Warn about section parameters that need a missing part of the template.

    These are format names that are not defined, and a `supheader` while the setting
    `write_supheader` is not set. The constructors of `TableTemplate` don't give these
    warnings, because code may add the formats and settings later. The compiler gives
    them when a report is written.

    Args:
        sections: The template sections by name.
        formats: The format descriptions by name.
        conditional_formats: The conditional format descriptions by name.
        settings: The settings that the template sets, without defaults.

    Returns:
        A list of warnings, empty if nothing is missing.
    """
    issues: list[TemplateIssue] = []
    for name, section in sections.items():
        if not isinstance(section, Mapping):
            continue
        issues.extend(
            _undefined_format_issues(name, section, formats, conditional_formats)
        )
        if (
            section.get("supheader")
            and "write_supheader" not in settings
            and identify_section_category(section)
            not in (SectionCategory.COMPARISON, SectionCategory.UNKNOWN)
        ):
            issues.append(
                TemplateIssue(
                    IssueLevel.WARNING,
                    ("sections", name, "supheader"),
                    "The supheader is not written, because the setting "
                    "'write_supheader' is not set. Set it to true to write the "
                    "supheaders, or to false to leave them out without this warning.",
                )
            )
    return issues


def check_named_section(name: Hashable, section: Any) -> list[TemplateIssue]:
    """Check the name and the parameters of one section of a template.

    Args:
        name: The name of the section, which must be text.
        section: The parameters of the section, usually a mapping.

    Returns:
        A list of `TemplateIssue`s with paths that start with `"sections"` and the
        name, empty if the section is valid.
    """
    path = ("sections", name)
    issues: list[TemplateIssue] = []
    if not isinstance(name, str):
        issues.append(
            TemplateIssue(
                IssueLevel.ERROR,
                path,
                f"Section names must be text, but {name!r} is not.",
            )
        )
    for issue in check_section(section):
        issues.append(TemplateIssue(issue.level, path + issue.path, issue.message))
    return issues


def check_section(section: Any) -> list[TemplateIssue]:
    """Check the parameters of one template section.

    Format names are not checked, because a section alone has no formats. Whether
    xlsxwriter accepts `header_format` and `supheader_format` is only checked by
    `check_template_document`, so that editing a section does not repeat the warning.

    Args:
        section: The parameters of a template section, usually a mapping.

    Returns:
        A list of `TemplateIssue`s with paths relative to the section, empty if the
        section is valid.
    """
    if not isinstance(section, Mapping):
        return [
            TemplateIssue(
                IssueLevel.ERROR,
                (),
                "A section must be a mapping of section parameters, but it is "
                f"{_describe_value(section)}.",
            )
        ]

    category = identify_section_category(section)
    if category is SectionCategory.UNKNOWN:
        found = [param for param in _SELECTING_PARAMS if param in section]
        found_text = ", ".join(repr(param) for param in found) or "none of them"
        return [
            TemplateIssue(
                IssueLevel.ERROR,
                (),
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
        elif param in _RENAMED_SECTION_PARAMS:
            new_param = _RENAMED_SECTION_PARAMS[param]
            message = f"Unknown parameter {param!r}. Use {new_param!r} instead."
        else:
            message = f"Unknown parameter {param!r}.{suggest_name(param, schema)}"
        issues.append(TemplateIssue(IssueLevel.ERROR, (param,), message))

    validator = cerberus.Validator(require_all=False, allow_unknown=False)
    allowed = {param: value for param, value in section.items() if param in schema}
    if not validator.validate(allowed, schema):
        for issue in _cerberus_issues(validator, (), "parameter"):
            message = issue.message
            # A numpy array or a pandas Index or Series, recognized by its method.
            if issue.path in (("columns",), ("labels",)) and hasattr(
                section[issue.path[0]], "tolist"
            ):
                message += " Convert the values with `list(...)`."
            issues.append(TemplateIssue(issue.level, issue.path, message))

    if category in (SectionCategory.TAG, SectionCategory.LABEL_TAG) and isinstance(
        section["tag"], str
    ):
        try:
            re.compile(section["tag"])
        except re.error as error:
            issues.append(
                TemplateIssue(
                    IssueLevel.ERROR,
                    ("tag",),
                    f"Parameter 'tag' is not a valid regular expression: {error}. Tag "
                    "sections read 'tag' as a regular expression, so escape special "
                    "characters such as '(' with a backslash.",
                )
            )
    return issues


def check_setting(name: Any, value: Any) -> list[TemplateIssue]:
    """Check one setting that is assigned in code.

    An unknown setting is an error here, but only a warning in a template file, because
    a template file with an unknown setting must still load.

    Args:
        name: The name of the setting.
        value: The value of the setting.

    Returns:
        A list of `TemplateIssue`s, empty if the setting is valid.
    """
    if isinstance(name, str) and name not in {*SETTINGS_SCHEMA, *DEPRECATED_SETTINGS}:
        return [
            TemplateIssue(
                IssueLevel.ERROR,
                ("settings", name),
                f"Unknown setting {name!r}.{suggest_name(name, SETTINGS_SCHEMA)} The "
                f"known settings are {', '.join(SETTINGS_SCHEMA)}.",
            )
        ]
    return _check_settings({name: value})


def check_formats(formats: Mapping) -> list[TemplateIssue]:
    """Check the names and descriptions of formats.

    Each description is written to a small in-memory workbook that is then closed.
    Unknown properties and values that a property does not have are warnings; an error
    from xlsxwriter that prevents writing the report is an error.

    Args:
        formats: The format descriptions by name.

    Returns:
        A list of `TemplateIssue`s, empty if all formats are valid.
    """
    issues, valid = _check_mapping_entries(formats, "formats", "format")
    for name, description in valid.items():
        for level, detail in _test_format_description(description):
            issues.append(
                TemplateIssue(level, ("formats", name), f"The format {name!r}{detail}")
            )
    return issues


def check_conditional_formats(formats: Mapping) -> list[TemplateIssue]:
    """Check the names and descriptions of conditional formats.

    Supported types are tested in a small in-memory workbook that is then closed. Rules
    with their own cell `format` and invalid threshold types are errors; unsupported
    types without `format` and unknown types or parameters are warnings.

    Args:
        formats: The conditional format descriptions by name.

    Returns:
        A list of `TemplateIssue`s, empty if all conditional formats are valid.
    """
    issues, valid = _check_mapping_entries(
        formats, "conditional_formats", "conditional format"
    )
    for name, description in valid.items():
        for level, message in _check_conditional_format_description(name, description):
            issues.append(TemplateIssue(level, ("conditional_formats", name), message))
    return issues


def raise_template_issues(
    issues: list[TemplateIssue], subject: str, stacklevel: int = 3
) -> None:
    """Raise one `TemplateError` for all errors, or emit the warnings.

    Args:
        issues: The issues of a template or section check.
        subject: What was checked, for the error message, for example "The template".
        stacklevel: The stack level of the warnings. Defaults to 3, which points at the
            code that called the function or method that calls this function.

    Raises:
        TemplateError: If any issue is an error. The message and `issues` list all
            errors.
    """
    errors = [issue for issue in issues if issue.level is IssueLevel.ERROR]
    if errors:
        count = f"{len(errors)} error{'' if len(errors) == 1 else 's'}"
        lines = [f"{subject} has {count}:"]
        lines.extend(f"- {_describe_issue(issue)}" for issue in errors)
        raise TemplateError("\n".join(lines), issues=errors)
    for issue in issues:
        warnings.warn(_describe_issue(issue), TemplateWarning, stacklevel=stacklevel)


def suggest_name(name: Any, known_names: Iterable) -> str:
    """Return a sentence that suggests the most similar known name, or an empty text."""
    candidates = sorted(known for known in known_names if isinstance(known, str))
    matches = get_close_matches(str(name), candidates, n=1)
    return f" Did you mean {matches[0]!r}?" if matches else ""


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


_MERGE_KEY_TAG = "tag:yaml.org,2002:merge"
_MAX_QUOTED_LINE_LENGTH = 80
_REST_NOT_CHECKED = (
    "The rest of the template was not checked, so more errors may appear after "
    "this one is fixed."
)
_SELECTING_PARAMS = ("columns", "tag", "labels")
_RENAMEDMAIN_SECTIONS = {"groups": "sections", "args": "settings"}
_RENAMED_SECTION_PARAMS = {"hide_section": "hidden"}
_ALL_SECTION_PARAMS = {
    name for schema in SECTION_CATEGORY_SCHEMAS.values() for name in schema
}
_SELECTING_PARAMS_TEXT = {
    SectionCategory.STANDARD: "'columns'",
    SectionCategory.TAG: "'tag'",
    SectionCategory.LABEL_TAG: "'tag' and 'labels'",
    SectionCategory.COMPARISON: "'tag' and 'columns'",
}
_SECTION_KIND_DESCRIPTIONS = {
    category: f"a {name} (with {_SELECTING_PARAMS_TEXT[category]})"
    for category, name in SECTION_KIND_NAMES.items()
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


def _syntax_error_issue(error: yaml.YAMLError, text: str) -> TemplateIssue:
    if isinstance(error, yaml.reader.ReaderError):
        before = text[: error.position]
        line = before.count("\n") + 1
        column = len(before) - before.rfind("\n")
        message = (
            f"Invalid YAML at line {line}, column {column}: the character "
            f"U+{error.character:04X} is not allowed. It is usually invisible; "
            "delete it or retype the line. If there are many, the file may not be a "
            f"text file. {_REST_NOT_CHECKED}"
        )
        return TemplateIssue(IssueLevel.ERROR, (), message)
    if not isinstance(error, yaml.MarkedYAMLError):
        return TemplateIssue(IssueLevel.ERROR, (), f"Invalid YAML: {error}")
    mark = error.problem_mark
    location = f" at line {mark.line + 1}, column {mark.column + 1}" if mark else ""
    reason = " ".join(part for part in (error.context, error.problem) if part)
    details = reason or str(error)
    if isinstance(error, yaml.scanner.ScannerError | yaml.parser.ParserError):
        lines = text.splitlines()
        line = lines[mark.line].strip() if mark and mark.line < len(lines) else ""
        if len(line) > _MAX_QUOTED_LINE_LENGTH:
            line = f"{line[:_MAX_QUOTED_LINE_LENGTH]}..."
        details = (
            "The usual cause is a wrong indentation or a missing bracket or quote, "
            f"in this line or in a line above{f': `{line}`' if line else ''}. "
            f"Message of the YAML parser: {details}"
        )
    message = f"Invalid YAML{location}: {details}. {_REST_NOT_CHECKED}"
    return TemplateIssue(IssueLevel.ERROR, (), message)


def _value_error_issue(error: ValueError) -> TemplateIssue:
    return TemplateIssue(
        IssueLevel.ERROR,
        (),
        f"Invalid YAML: a value looks like a date or a number, but is not a valid "
        f"one ({error}). Put quotes around values that should be text. "
        f"{_REST_NOT_CHECKED}",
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


def _unknown_main_section_issue(key: Hashable) -> TemplateIssue:
    message = (
        f"Unknown top-level key {key!r} is ignored. The top-level keys are 'sections', "
        "'formats', 'conditional_formats' and 'settings'."
    )
    if key in _RENAMEDMAIN_SECTIONS:
        new_key = _RENAMEDMAIN_SECTIONS[key]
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
        elif name in DEPRECATED_SETTINGS:
            issues.append(_deprecated_setting_issue(name, value))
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


def _deprecated_setting_issue(name: str, value: Any) -> TemplateIssue:
    """Return a warning if the setting is off, otherwise an error.

    The rule and the messages are specific to `evaluate_log2_transformation`, the only
    deprecated setting. Ignoring it when it is on would transform values that are
    already log2 a second time.
    """
    if value is False:
        return TemplateIssue(
            IssueLevel.WARNING,
            ("settings", name),
            f"The setting {name!r} is deprecated and has no effect. Remove it from "
            "the template.",
        )
    return TemplateIssue(
        IssueLevel.ERROR,
        ("settings", name),
        f"The setting {name!r} is no longer supported, because it guessed from the "
        "values whether they are already log2-transformed. Remove it from the "
        "template and check each section with 'log2: true': if its values are "
        "already log2, set 'log2: false' and write the log2 label into its "
        "'supheader', for example 'Intensity [log2]'. Otherwise, keep 'log2: true'.",
    )


def _check_mapping_entries(
    formats: Mapping, main_section: str, label: str
) -> tuple[list[TemplateIssue], dict[Hashable, Mapping]]:
    issues: list[TemplateIssue] = []
    valid_formats: dict[Hashable, Mapping] = {}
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
    return issues, valid_formats


def _undefined_format_issues(
    name: Hashable, section: Mapping, formats: Mapping, conditional_formats: Mapping
) -> list[TemplateIssue]:
    issues: list[TemplateIssue] = []
    for path, format_name in _undefined_names(
        section, "format", "column_format", formats
    ):
        issues.append(
            TemplateIssue(
                IssueLevel.WARNING,
                ("sections", name, *path),
                f"The format {format_name!r} is not defined in 'formats'."
                f"{suggest_name(format_name, formats)} The default format is used "
                "instead.",
            )
        )
    for path, format_name in _undefined_names(
        section, "conditional_format", "column_conditional_format", conditional_formats
    ):
        suggestion = suggest_name(format_name, conditional_formats)
        issues.append(
            TemplateIssue(
                IssueLevel.WARNING,
                ("sections", name, *path),
                f"The conditional format {format_name!r} is not defined in "
                f"'conditional_formats'.{suggestion} No conditional format is applied.",
            )
        )
    return issues


def _section_options_without_effect(sections: Mapping) -> list[TemplateIssue]:
    """Warn about section parameters that never have an effect in their section.

    The columns of tag and label tag sections are only known with a table, so
    `match_columns` reports the keys that they don't use.
    """
    issues: list[TemplateIssue] = []
    for name, section in sections.items():
        if not isinstance(section, Mapping):
            continue
        category = identify_section_category(section)
        if category is SectionCategory.COMPARISON and section.get("supheader"):
            issues.append(
                TemplateIssue(
                    IssueLevel.WARNING,
                    ("sections", name, "supheader"),
                    "'supheader' has no effect in a comparison section. The supheaders "
                    "are the compared conditions from the column names.",
                )
            )
        columns = section.get("columns")
        if category not in (
            SectionCategory.STANDARD,
            SectionCategory.COMPARISON,
        ) or not isinstance(columns, list | tuple):
            continue
        for param in COLUMN_MAPPING_PARAMS:
            column_values = section.get(param)
            if not isinstance(column_values, Mapping):
                continue
            for column in column_values:
                if column not in columns:
                    issues.append(
                        TemplateIssue(
                            IssueLevel.WARNING,
                            ("sections", name, param, column),
                            f"{column!r} is not in the 'columns' of the section, so "
                            f"its entry has no effect.{suggest_name(column, columns)}",
                        )
                    )
    return issues


def _section_header_format_issues(sections: Mapping) -> list[TemplateIssue]:
    """Check header and supheader formats of sections with xlsxwriter."""
    issues: list[TemplateIssue] = []
    for name, section in sections.items():
        if not isinstance(section, Mapping):
            continue
        for param in ("header_format", "supheader_format"):
            description = section.get(param)
            if not isinstance(description, Mapping):
                continue
            for level, detail in _test_format_description(description):
                issues.append(
                    TemplateIssue(
                        level,
                        ("sections", name, param),
                        f"Parameter {param!r}{detail}",
                    )
                )
    return issues


def _test_format_description(description: Mapping) -> list[tuple[IssueLevel, str]]:
    """Check the properties and write the description to an in-memory workbook."""
    unhashable_issues: list[tuple[IssueLevel, str]] = []
    for prop, value in description.items():
        if not isinstance(value, Hashable):
            unhashable_issues.append(
                (
                    IssueLevel.ERROR,
                    f" has an invalid value {value!r} for property {prop!r}: format "
                    "values cannot be lists or mappings.",
                )
            )
    if unhashable_issues:
        return unhashable_issues

    property_issues = [
        (IssueLevel.WARNING, f": {message}")
        for message in _describe_wrong_properties(description)
    ]
    workbook = xlsxwriter.Workbook(BytesIO(), {"in_memory": True})
    worksheet = workbook.add_worksheet()
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        try:
            try:
                cell_format = workbook.add_format(description)
            except AttributeError as error:
                workbook.close()
                return property_issues or [
                    (
                        IssueLevel.WARNING,
                        f" is not accepted by xlsxwriter ({error}), so the whole "
                        "format is ignored.",
                    )
                ]
            worksheet.write(0, 0, 1, cell_format)
            workbook.close()
        except Exception as error:
            return [
                (
                    IssueLevel.ERROR,
                    f" is not accepted by xlsxwriter and prevents writing the report: "
                    f"{error}",
                )
            ]
    return property_issues + [
        (IssueLevel.WARNING, f": {warning.message}")
        for warning in caught
        if issubclass(warning.category, UserWarning)
    ]


def _describe_wrong_properties(description: Mapping) -> list[str]:
    """Describe unknown format properties and values that a property does not have.

    Only properties with a fixed list of values and yes or no properties are checked. A
    property that xlsxwriter accepts but `FORMAT_PROPERTIES` lacks is not wrong. An
    empty value leaves a property unset, except `align` and `valign`, for which
    xlsxwriter accepts only text.
    """
    messages: list[str] = []
    for prop, value in description.items():
        if not isinstance(prop, str):
            continue
        if not hasattr(Format, f"set_{prop}"):
            known_names = (*FORMAT_PROPERTIES, *FORMAT_PROPERTY_ALIASES)
            messages.append(
                f"Unknown property {prop!r}.{suggest_name(prop, known_names)} The "
                "whole format is ignored."
            )
            continue

        rules = FORMAT_PROPERTIES.get(prop, {})
        is_boolean = rules.get("type") == "boolean"
        allowed = (True, False) if is_boolean else rules.get("allowed")
        needs_text = rules.get("type") == "string"
        if allowed is None or (value is None and not needs_text):
            continue
        is_text = isinstance(value, str)
        accepted = (*allowed, *OTHER_FORMAT_VALUES.get(prop, ()))
        if (value.lower() if is_text else value) in accepted:
            continue
        suggestion = ""
        if is_text and needs_text:
            suggestion = suggest_name(value.lower(), rules["allowed"])
        if is_boolean:
            allowed_text = "true or false, without quotes"
        else:
            allowed_text = f"one of {', '.join(repr(item) for item in allowed)}"
        messages.append(
            f"Invalid value {value!r} for property {prop!r}.{suggestion} Must be "
            f"{allowed_text}."
            f"{'' if is_text or not needs_text else ' The whole format is ignored.'}"
        )
    return messages


def _check_conditional_format_description(
    name: Hashable, description: Mapping
) -> list[tuple[IssueLevel, str]]:
    """Validate one conditional format description."""
    cf_type = description.get("type")
    if description.get("format"):
        issues = [
            (
                IssueLevel.ERROR,
                f"The conditional format {name!r} uses a nested 'format'. Conditional "
                "format rules with their own cell format are not supported yet.",
            )
        ]
        if (
            isinstance(cf_type, str)
            and cf_type not in SUPPORTED_CONDITIONAL_FORMAT_TYPES
        ):
            issues.extend(
                _test_conditional_format(name, {"type": cf_type}, close=False)
            )
        return issues

    if not isinstance(cf_type, str):
        return _test_conditional_format(name, description)

    if cf_type not in SUPPORTED_CONDITIONAL_FORMAT_TYPES:
        probe_issues = _test_conditional_format(name, {"type": cf_type}, close=False)
        if probe_issues:
            return probe_issues
        return [
            (
                IssueLevel.WARNING,
                f"The conditional format {name!r} has type {cf_type!r}, which is not "
                "supported and will be ignored. Supported types are '2_color_scale', "
                "'3_color_scale' and 'data_bar'.",
            )
        ]

    issues = []
    scale_rules = CONDITIONAL_FORMAT_SCALE_TYPES.get(cf_type, {})
    for param, (allowed, allow_none) in scale_rules.items():
        if param not in description:
            continue
        value = description[param]
        if value is None and allow_none:
            continue
        if value not in allowed:
            allowed_text = ", ".join(repr(item) for item in allowed)
            issues.append(
                (
                    IssueLevel.ERROR,
                    f"The conditional format {name!r} has invalid {param} "
                    f"{value!r}. Must be one of {allowed_text}.",
                )
            )
    if issues:
        return issues
    return _test_conditional_format(name, description)


def _test_conditional_format(
    name: Hashable, description: Mapping, *, close: bool = True
) -> list[tuple[IssueLevel, str]]:
    """Write a conditional format to an in-memory workbook and optionally close it."""
    workbook = xlsxwriter.Workbook(BytesIO(), {"in_memory": True})
    worksheet = workbook.add_worksheet()
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        try:
            worksheet.conditional_format("A1:B2", dict(description))
            if close:
                workbook.close()
        except Exception as error:
            return [
                (
                    IssueLevel.ERROR,
                    f"The conditional format {name!r} is not accepted by xlsxwriter "
                    f"and prevents writing the report: {error}",
                )
            ]
    # The name of the xlsxwriter method means nothing to the author of a template.
    return [
        (
            IssueLevel.WARNING,
            f"The conditional format {name!r}: "
            + str(warning.message).replace(" in conditional_format()", ""),
        )
        for warning in caught
        if issubclass(warning.category, UserWarning)
    ]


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


def _describe_issue(issue: TemplateIssue) -> str:
    if not issue.path:
        return issue.message
    return f"{_dotted(issue.path)}: {issue.message}"


def _undefined_names(
    section: Mapping, single_key: str, column_key: str, defined: Container
) -> list[tuple[tuple[Hashable, ...], Any]]:
    """Return the names that a section uses but `defined` lacks, with their path.

    Each name is listed once, with the path of its first use in the section.
    """
    used: list[tuple[tuple[Hashable, ...], Any]] = []
    if (name := section.get(single_key)) is not None:
        used.append(((single_key,), name))
    column_names = section.get(column_key)
    if isinstance(column_names, Mapping):
        used.extend(((column_key, key), name) for key, name in column_names.items())

    undefined: list[tuple[tuple[Hashable, ...], Any]] = []
    for path, name in used:
        is_defined = isinstance(name, Hashable) and name in defined
        if not is_defined and all(name != other for _, other in undefined):
            undefined.append((path, name))
    return undefined
