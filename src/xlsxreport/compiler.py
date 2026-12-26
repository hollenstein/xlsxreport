"""Match of a template with a table, and the classes that describe it.

`xlsxreport.match_columns` returns a `TableMatch`, which contains one `SectionMatch` for
each section of the template. The other public classes describe the entries of a
`SectionMatch`: single columns, and column names in a parameter that have no effect. The
functions that compile the sections for a report are internal.
"""

from __future__ import annotations

import re
import warnings
from collections import Counter
from collections.abc import Collection, Hashable, Iterable, Mapping, Sequence
from copy import deepcopy
from dataclasses import dataclass, field
from difflib import get_close_matches
from itertools import groupby
from typing import Any, Protocol, cast

import numpy as np
import pandas as pd

from xlsxreport.exceptions import TemplateWarning
from xlsxreport.schemas import (
    COLUMN_MAPPING_PARAMS,
    DEFAULT_SETTINGS,
    SECTION_KIND_NAMES,
    SUPPORTED_CONDITIONAL_FORMAT_TYPES,
)
from xlsxreport.template import SectionCategory, TableTemplate
from xlsxreport.template.template import require_table_template
from xlsxreport.validate import (
    IssueLevel,
    check_section_references,
    check_template_document,
    raise_template_issues,
)

__all__ = [
    "MatchedColumn",
    "SectionMatch",
    "TableMatch",
    "TakenColumn",
    "UnmatchedColumn",
    "UnusedKey",
]

BORDER_TYPE: int = 2  # 2 = medium line, see xlsxwriter.format.Format().set_border()
DEFAULT_FORMAT = {"num_format": "General"}
REMAINING_COL_FORMAT = {"num_format": "General"}
NAN_REPLACEMENT_SYMBOL = ""
WHITESPACE_CHARS = " ."
# High enough that "Protein name" is not suggested for "Protein Length".
SIMILAR_COLUMN_CUTOFF = 0.75
MAX_LISTED_NAMES = 5


class AbstractTableTemplate(Protocol):
    """Abstract class representing a table template."""

    @property
    def sections(self) -> Mapping[str, TemplateSection]: ...

    @property
    def formats(self) -> Mapping[str, Mapping]: ...

    @property
    def conditional_formats(self) -> Mapping[str, Mapping]: ...

    @property
    def settings(self) -> Mapping: ...


class TemplateSection(Protocol):
    """Abstract class representing a section of a table template."""

    category: SectionCategory

    def to_dict(self) -> dict: ...


class SectionCompiler(Protocol):
    """Protocol for section compilers."""

    def __init__(self, table_template: AbstractTableTemplate): ...

    def compile(
        self, section_template: dict, table: pd.DataFrame
    ) -> list[CompiledSection]:
        """Compile a table section from a section template and a table."""
        ...


@dataclass
class CompiledSection:
    """Contains information for writing and formatting a section of a table.

    Note that the `data` DataFrame must not contain any NaN values. If `border` is True,
    `prepare_compiled_sections` adds a border to the left of the first and to the right
    of the last column, to their formats and header formats. If the columns together are
    narrower than `min_section_width` (in pixels), `prepare_compiled_sections` widens
    them. `template_section` is the name of the template section that the section was
    compiled from, or None for the section with the remaining columns.
    `removed_columns` maps each column that `prune_compiled_sections` removed to the
    `template_section` of the earlier section that keeps the column.
    """

    data: pd.DataFrame
    column_formats: dict = field(default_factory=dict)
    column_conditional_formats: dict = field(default_factory=dict)
    column_widths: dict = field(default_factory=dict)
    headers: dict = field(default_factory=dict)
    header_formats: dict = field(default_factory=dict)
    supheader: str = ""
    supheader_format: dict = field(default_factory=dict)
    section_conditional_format: dict = field(default_factory=dict)
    hide_section: bool = False
    border: bool = False
    min_section_width: float = 0
    template_section: str | None = None
    removed_columns: dict[str, str | None] = field(default_factory=dict)

    def __post_init__(self):
        nan_columns = self.data.columns[self.data.isnull().any()].tolist()
        if nan_columns:
            raise ValueError(
                f"Compiled section contains NaN values in columns: {nan_columns}"
            )
        if self.data.columns.size != self.data.columns.nunique():
            duplicates = self.data.columns[self.data.columns.duplicated()].unique()
            duplicate_message = ", ".join([f"'{c}'" for c in duplicates])
            raise ValueError(
                f"Compiled section contains duplicate columns: {duplicate_message}"
            )

        for col in self.data.columns:
            if col not in self.column_formats:
                self.column_formats[col] = {}
            if col not in self.column_conditional_formats:
                self.column_conditional_formats[col] = {}
            if col not in self.column_widths:
                self.column_widths[col] = DEFAULT_SETTINGS["column_width"]
            if col not in self.headers:
                self.headers[col] = col
            if col not in self.header_formats:
                self.header_formats[col] = {}


@dataclass(frozen=True)
class MatchedColumn:
    """Table column that a template section writes to the report.

    Attributes:
        name: Name of the column in the table.
        header: Header of the column in the report.
        supheader: Supheader above the column in the report. Empty if none is written,
            for example because the setting `write_supheader` is False.
    """

    name: str
    header: str
    supheader: str = ""


@dataclass(frozen=True)
class UnmatchedColumn:
    """Entry of a template section for which the table has no column.

    Attributes:
        name: Entry of `columns`, or of `labels` in a label tag section.
        similar_columns: Table columns with a similar name, the most similar first.
            Always empty for label tag and comparison sections, because their entries
            are only parts of column names.
        comparison: Name of the comparison that lacks the column, as it is written in
            the table. Empty if the table has no comparison for the section, and for
            other kinds of sections.
    """

    name: str
    similar_columns: tuple[str, ...] = ()
    comparison: str = ""


@dataclass(frozen=True)
class TakenColumn:
    """Column that a template section leaves out because an earlier one writes it.

    Attributes:
        name: Name of the column in the table.
        section: Name of the earlier section that writes the column.
    """

    name: str
    section: str


@dataclass(frozen=True)
class UnusedKey:
    """Column name in a parameter of a template section that has no effect.

    Attributes:
        parameter: Name of the section parameter, for example `'column_format'`.
        name: Key of the parameter that is not the name of a column of the section.
    """

    parameter: str
    name: str


@dataclass(frozen=True)
class SectionMatch:
    """Description of how one template section matches the columns of a table.

    `print()` shows the match as readable text, and so does a notebook.

    Attributes:
        name: Name of the template section.
        kind: Kind of the section, either `'standard section'`, `'tag section'`,
            `'label tag section'` or `'comparison section'`.
        tag: The `tag` of the section. Empty for a standard section, which has none.
        matched: Columns that the section writes, in the order of the report. The
            columns of all groups of a comparison section are listed together.
        unmatched: Entries of the section for which the table has no column. A
            comparison section has one entry for each comparison that lacks a column.
            Always empty for a tag section, because it lists no columns. `is_complete`
            is False if a section of any kind has missing columns or no columns at all.
        taken: Columns that the section selects but does not write, because an earlier
            section already writes them. Always empty if the setting
            `remove_duplicate_columns` is False.
        unused_keys: Keys of `column_format`, `column_conditional_format` and
            `column_width` that are not the name of a column that the section selects.
            Always empty for standard and comparison sections.
    """

    name: str
    kind: str
    tag: str
    matched: tuple[MatchedColumn, ...]
    unmatched: tuple[UnmatchedColumn, ...]
    taken: tuple[TakenColumn, ...]
    unused_keys: tuple[UnusedKey, ...]

    @property
    def is_complete(self) -> bool:
        """True if the section has columns in the table and none is missing.

        The section is complete if `unmatched` is empty and at least one column is in
        `matched` or `taken`.

        A tag section selects all columns that its `tag` matches. A missing sample is
        therefore found only if the section lists the samples in `labels`.
        """
        return not self.unmatched and bool(self.matched or self.taken)

    def __str__(self) -> str:
        noun = "column" if len(self.matched) == 1 else "columns"
        title = f"Section {self.name} ({self.kind}): {len(self.matched)} {noun}"
        if not self.matched:
            title += f" ({self._explain_empty()})"
        lines = [title]
        for supheader, columns in groupby(self.matched, lambda c: c.supheader):
            indent = "  "
            if supheader:
                lines.append(f"  Supheader {supheader!r}:")
                indent = "    "
            lines.extend(f"{indent}{c.name} -> {c.header}" for c in columns)
        for column in self.unmatched:
            details = _format_similar_columns(column)
            if column.comparison:
                details = f" (comparison {column.comparison!r})"
            lines.append(f"  Not in the table: {column.name}{details}")
        for column in self.taken:
            lines.append(f"  Already in section {column.section}: {column.name}")
        for key in self.unused_keys:
            lines.append(
                f"  No effect: {key.parameter} of {key.name!r}, which is not a column "
                "of the section"
            )
        return "\n".join(lines)

    def _explain_empty(self) -> str:
        """Return the reason why the section writes no columns."""
        if self.taken and self.unmatched:
            return "its columns are not in the table or already in an earlier section"
        if self.taken:
            return "its columns are already in an earlier section"
        # Not the repr, which would double each backslash of a regular expression.
        tag = f"the tag '{self.tag}'"
        if self.kind == SECTION_KIND_NAMES[SectionCategory.TAG]:
            return f"no column matches {tag}"
        if self.kind == SECTION_KIND_NAMES[SectionCategory.LABEL_TAG]:
            return f"no column matches {tag} and one of the labels"
        if self.kind == SECTION_KIND_NAMES[SectionCategory.COMPARISON]:
            return (
                f"no column consists of a comparison with {tag} and one of the "
                "entries of 'columns'"
            )
        if self.unmatched:
            return "none of its columns is in the table"
        return "its list of columns is empty"

    def _repr_pretty_(self, printer, cycle: bool) -> None:
        """Show the readable text in IPython and Jupyter notebooks."""
        printer.text(str(self))


@dataclass(frozen=True)
class TableMatch:
    """Description of how a template matches the columns of a table.

    `print()` shows the match as readable text, and so does a notebook.

    Attributes:
        sections: One entry for each template section, in the order of the template.
        unused_columns: Table columns that no template section writes, in the order of
            the table.
        unused_columns_appended: True if the unused columns are added to the end of the
            report as hidden columns, because the setting `append_remaining_columns` is
            True. Otherwise, they are not written.
    """

    sections: tuple[SectionMatch, ...]
    unused_columns: tuple[str, ...]
    unused_columns_appended: bool

    @property
    def is_complete(self) -> bool:
        """True if the table has everything that the template lists.

        The match is complete if no section has an entry in `unmatched`, and if every
        section has at least one column in `matched` or `taken`. Table columns that no
        section writes do not count.

        A tag section selects all columns that its `tag` matches. A missing sample is
        therefore found only if the section lists the samples in `labels`.
        """
        return all(section.is_complete for section in self.sections)

    def section(self, name: str) -> SectionMatch:
        """Return the match of the template section with the given name.

        Args:
            name: Name of the template section.

        Returns:
            The entry of `sections` for this section.

        Raises:
            KeyError: If the template has no section with this name.
        """
        for section in self.sections:
            if section.name == name:
                return section
        names = _join_names([section.name for section in self.sections])
        raise KeyError(
            f"The template has no section {name!r}. Its sections are: {names or 'none'}"
        )

    def __str__(self) -> str:
        count = len(self.unused_columns)
        noun = "column" if count == 1 else "columns"
        unused = f"Not in any section: {count} table {noun}"
        if self.unused_columns:
            usage = (
                "appended as hidden columns"
                if self.unused_columns_appended
                else "not written"
            )
            unused += f", {usage}: {_join_names(self.unused_columns)}"
        if count > MAX_LISTED_NAMES:
            unused += " (all in `unused_columns`)"
        lines = [str(section) for section in self.sections]
        summaries = [format_missing_columns(self), format_empty_sections(self), unused]
        return "\n".join([*lines, *filter(None, summaries)])

    def _repr_pretty_(self, printer, cycle: bool) -> None:
        """Show the readable text in IPython and Jupyter notebooks."""
        printer.text(str(self))


class StandardSectionCompiler:
    """Compiler for standard table sections."""

    def __init__(self, table_template: AbstractTableTemplate):
        self.formats = table_template.formats
        self.conditional_formats = table_template.conditional_formats
        self.settings = table_template.settings

    def compile(
        self, section_template: Mapping, table: pd.DataFrame
    ) -> list[CompiledSection]:
        """Compile a table section from a standard section template and a table."""
        selected_cols = eval_standard_section_columns(table.columns, section_template)
        data = eval_data(table, selected_cols)
        col_formats = eval_column_formats(
            selected_cols, section_template, self.formats, DEFAULT_FORMAT
        )
        col_conditionals = eval_column_conditional_formats(
            selected_cols, section_template, self.conditional_formats
        )
        default_width = self.settings["column_width"]
        col_widths = eval_column_widths(selected_cols, section_template, default_width)
        headers = {c: c for c in selected_cols}
        header_formats = eval_header_formats(
            selected_cols, section_template, self.formats
        )
        supheader = section_template.get("supheader", "")
        supheader_format = eval_supheader_format(section_template, self.formats)
        section_conditional_format = eval_section_conditional_format(
            section_template, self.conditional_formats
        )
        hide_section = section_template.get("hidden", False)
        compiled_section = CompiledSection(
            data=data,
            column_formats=col_formats,
            column_conditional_formats=col_conditionals,
            column_widths=col_widths,
            headers=headers,
            header_formats=header_formats,
            supheader=supheader,
            supheader_format=supheader_format,
            section_conditional_format=section_conditional_format,
            hide_section=hide_section,
            border=section_template.get("border", False),
            min_section_width=section_template.get("min_section_width", 0),
        )
        return [compiled_section]


class TagSectionCompiler:
    """Compiler for tag table sections."""

    def __init__(self, table_template: AbstractTableTemplate):
        self.formats = table_template.formats
        self.conditional_formats = table_template.conditional_formats
        self.settings = table_template.settings

    def compile(
        self, section_template: Mapping, table: pd.DataFrame
    ) -> list[CompiledSection]:
        """Compile a table section from a standard section template and a table."""
        selected_cols = eval_tag_section_columns(table.columns, section_template)
        data = eval_data_with_log2_transformation(
            table, selected_cols, section_template
        )
        col_formats = eval_column_formats(
            selected_cols, section_template, self.formats, DEFAULT_FORMAT
        )
        col_conditionals = eval_column_conditional_formats(
            selected_cols, section_template, self.conditional_formats
        )
        default_width = self.settings["column_width"]
        col_widths = eval_column_widths(selected_cols, section_template, default_width)
        headers = eval_tag_sample_headers(
            selected_cols, section_template, self.settings["log2_tag"]
        )
        header_formats = eval_header_formats(
            selected_cols, section_template, self.formats
        )
        supheader = eval_tag_sample_supheader(
            section_template, self.settings["log2_tag"]
        )
        supheader_format = eval_supheader_format(section_template, self.formats)
        section_conditional_format = eval_section_conditional_format(
            section_template, self.conditional_formats
        )
        hide_section = section_template.get("hidden", False)
        compiled_section = CompiledSection(
            data=data,
            column_formats=col_formats,
            column_conditional_formats=col_conditionals,
            column_widths=col_widths,
            headers=headers,
            header_formats=header_formats,
            supheader=supheader,
            supheader_format=supheader_format,
            section_conditional_format=section_conditional_format,
            hide_section=hide_section,
            border=section_template.get("border", False),
            min_section_width=section_template.get("min_section_width", 0),
        )
        return [compiled_section]


class LabelTagSectionCompiler:
    """Compiler for tag table sections."""

    def __init__(self, table_template: AbstractTableTemplate):
        self.formats = table_template.formats
        self.conditional_formats = table_template.conditional_formats
        self.settings = table_template.settings

    def compile(
        self, section_template: Mapping, table: pd.DataFrame
    ) -> list[CompiledSection]:
        """Compile a table section from a standard section template and a table."""
        selected_cols = eval_label_tag_section_columns(table.columns, section_template)
        data = eval_data_with_log2_transformation(
            table, selected_cols, section_template
        )
        col_formats = eval_column_formats(
            selected_cols, section_template, self.formats, DEFAULT_FORMAT
        )
        col_conditionals = eval_column_conditional_formats(
            selected_cols, section_template, self.conditional_formats
        )
        default_width = self.settings["column_width"]
        col_widths = eval_column_widths(selected_cols, section_template, default_width)
        headers = eval_tag_sample_headers(
            selected_cols, section_template, self.settings["log2_tag"]
        )
        header_formats = eval_header_formats(
            selected_cols, section_template, self.formats
        )
        supheader = eval_tag_sample_supheader(
            section_template, self.settings["log2_tag"]
        )
        supheader_format = eval_supheader_format(section_template, self.formats)
        section_conditional_format = eval_section_conditional_format(
            section_template, self.conditional_formats
        )
        hide_section = section_template.get("hidden", False)
        compiled_section = CompiledSection(
            data=data,
            column_formats=col_formats,
            column_conditional_formats=col_conditionals,
            column_widths=col_widths,
            headers=headers,
            header_formats=header_formats,
            supheader=supheader,
            supheader_format=supheader_format,
            section_conditional_format=section_conditional_format,
            hide_section=hide_section,
            border=section_template.get("border", False),
            min_section_width=section_template.get("min_section_width", 0),
        )
        return [compiled_section]


class ComparisonSectionCompiler:
    """Compiler for comparison table sections."""

    def __init__(self, table_template: AbstractTableTemplate):
        self.std_compiler = StandardSectionCompiler(table_template)

    def compile(
        self, section_template: Mapping, table: pd.DataFrame
    ) -> list[CompiledSection]:
        """Compile table sections from a comparison section template and a table."""

        comparison_groups = eval_comparison_groups(table.columns, section_template)
        compiled_sections = []
        for comparison_group in comparison_groups:
            column_tags = eval_comparison_group_column_tags(
                table.columns, section_template, comparison_group
            )
            selected_cols = list(column_tags)
            supheader = eval_comparison_group_supheader(
                section_template, comparison_group
            )

            std_section_template = deepcopy(dict(section_template))
            std_section_template["columns"] = selected_cols
            for parameter in COLUMN_MAPPING_PARAMS:
                std_section_template[parameter] = eval_comparison_group_column_values(
                    column_tags, section_template, parameter
                )
            std_section_template["supheader"] = supheader

            compiled_section = self.std_compiler.compile(std_section_template, table)[0]
            compiled_section.headers = eval_comparison_group_headers(
                selected_cols, section_template, comparison_group
            )
            compiled_sections.append(compiled_section)

        return compiled_sections


def get_section_compiler(section_category: SectionCategory) -> type[SectionCompiler]:
    """Get the appropriate section compiler for a section category."""
    if section_category not in _CATEGORY_COMPILER_MAP:
        raise NotImplementedError(
            f"Section compiler not implemented for category {section_category}."
        )
    return _CATEGORY_COMPILER_MAP[section_category]


def prepare_compiled_sections(
    table_template: AbstractTableTemplate,
    table: pd.DataFrame,
) -> list[CompiledSection]:
    """Compile table sections from a table template and a table.

    First the whole template is checked, because changes inside a nested value, such as
    `section["columns"].append(1)`, are not checked when they are made. Then the table
    sections are compiled from the template and the table. If the
    "append_remaining_columns" setting is True, the remaining columns are compiled into
    a section that is appended to the list of compiled table sections. Duplicate columns
    are removed from the table sections if the "remove_duplicate_columns" setting is
    True. Then, table sections without columns are removed from the list of table
    sections. Sections with columns but without rows are kept. Finally, the remaining
    columns of sections that are narrower than their "min_section_width" are widened,
    and the borders of sections with "border" are added to their first and last
    remaining column.

    Emits a `TemplateWarning` for each undefined format or conditional format name
    referenced by a template section, for each "supheader" of a template that does not
    set "write_supheader", if the template selects no columns for the report (see
    `explain_empty_report`), and if a compiled section has an empty header or the
    same header for several of its columns, for example after `remove_tag`. Also emits
    one for each section with "log2" that writes columns with negative values, because
    these values are empty in the report, and for each section that applies a
    conditional format to columns with only text, because it has no effect there. For a
    standard section, only "column_conditional_format" is checked, because the columns
    of such a section often mix names and numbers. Emits a `UserWarning` if the table
    has an index with information that is not written, such as a named index or a
    `MultiIndex`.

    Args:
        table_template: The template describing how table sections should be generated.
        table: The table to compile the sections from.

    Returns:
        A list of compiled table sections that contain at least one column.

    Raises:
        TemplateError: If the template has errors. The message lists all of them.
        TypeError: If a column name of the table is not a string.
        TypeError: If a selected column contains datetimes with a timezone, which
            Excel can't store. Columns that no section selects are not checked.
    """
    _raise_template_errors(table_template)
    _check_column_names(table)
    _warn_unwritten_index(table)
    raise_template_issues(
        check_section_references(
            table_template.sections,
            table_template.formats,
            table_template.conditional_formats,
            table_template.settings,
        ),
        "The template",
    )
    compiled_sections = remove_empty_compiled_sections(
        _compile_written_sections(table_template, table)
    )
    empty_report_reason = explain_empty_report(
        len(table_template.sections),
        any(section.template_section is not None for section in compiled_sections),
        table_template.settings["append_remaining_columns"],
    )
    if empty_report_reason:
        warnings.warn(empty_report_reason, TemplateWarning, stacklevel=2)
    _check_timezones(table, compiled_sections)
    _warn_unclear_headers(compiled_sections)
    _warn_negative_log2_values(table_template, compiled_sections, table)
    _warn_conditional_formats_on_text(table_template, compiled_sections)
    widen_narrow_sections(compiled_sections)
    add_section_borders(compiled_sections)
    return compiled_sections


def match_columns(table: pd.DataFrame, template: TableTemplate) -> TableMatch:
    """Return which columns of a table each section of a template writes to a report.

    The columns are selected in the same way as when a report is written, but the values
    of the table are not used. A table without rows therefore gives the same result.
    Emits no warnings.

    Args:
        table: The table to match, with text as column names.
        template: The template with the sections to match.

    Returns:
        The columns that each template section writes, with their headers in the report,
        and the reason for each column that is missing: it is not in the table, or an
        earlier section already writes it. Also contains the table columns that no
        template section writes. Print the result to read it as text.

    Raises:
        TemplateError: If the template has errors. The message lists all of them.
        TypeError: If `template` is not a `TableTemplate`, or if a column name of the
            table is not a string.
        ValueError: If a section selects the same column name more than once.

    Examples:
        >>> import pandas as pd
        >>> import xlsxreport
        >>> template = xlsxreport.TableTemplate(
        ...     sections={"Intensities": {"tag": "^Intensity", "remove_tag": True}}
        ... )
        >>> table = pd.DataFrame(columns=["Protein", "Intensity A"])
        >>> match = xlsxreport.match_columns(table, template)
        >>> print(match)
        Section Intensities (tag section): 1 column
          Intensity A -> A
        Not in any section: 1 table column, not written: 'Protein'
        >>> match.section("Intensities").matched
        (MatchedColumn(name='Intensity A', header='A', supheader=''),)
        >>> match.unused_columns
        ('Protein',)
    """
    require_table_template(template)
    require_dataframe(table)
    _raise_template_errors(template)
    _check_column_names(table)
    # Numeric columns, because a section with `log2` rejects any other data type.
    header_table = pd.DataFrame(columns=table.columns, dtype=float)
    matched: dict[str, list[MatchedColumn]] = {name: [] for name in template.sections}
    taken: dict[str, list[TakenColumn]] = {name: [] for name in template.sections}
    for section in _compile_written_sections(template, header_table):
        name = section.template_section
        if name is None:
            continue
        supheader = section.supheader if template.settings["write_supheader"] else ""
        matched[name].extend(
            MatchedColumn(column, section.headers[column], supheader)
            for column in section.data.columns
        )
        # Two groups of one comparison section can select the same column.
        taken[name].extend(
            TakenColumn(column, owner)
            for column, owner in section.removed_columns.items()
            if owner is not None and owner != name
        )
    used_columns = {column.name for columns in matched.values() for column in columns}
    return TableMatch(
        sections=tuple(
            SectionMatch(
                name=name,
                kind=SECTION_KIND_NAMES[section.category],
                tag=section.to_dict().get("tag", ""),
                matched=tuple(matched[name]),
                unmatched=tuple(_find_unmatched_columns(table.columns, section)),
                taken=tuple(dict.fromkeys(taken[name])),
                unused_keys=tuple(
                    _find_unused_keys(
                        {column.name for column in (*matched[name], *taken[name])},
                        section,
                    )
                ),
            )
            for name, section in template.sections.items()
        ),
        unused_columns=tuple(c for c in table.columns if c not in used_columns),
        unused_columns_appended=bool(template.settings["append_remaining_columns"]),
    )


def format_missing_columns(table_match: TableMatch) -> str:
    """Return lines that name all template columns that are not in the table.

    Args:
        table_match: The match of a template with a table.

    Returns:
        A line with the number of missing columns and labels, followed by one line with
        their names for each section, or for each comparison of a comparison section.
        Table columns with a similar name are suggested after a name. An empty text if
        none is missing.
    """
    count = 0
    lines = []
    for section in table_match.sections:
        for comparison, group in groupby(section.unmatched, lambda c: c.comparison):
            names = [f"{c.name!r}{_format_similar_columns(c)}" for c in group]
            count += len(names)
            origin = f"Section {section.name}"
            if comparison:
                origin += f", comparison {comparison!r}"
            lines.append(f"  {origin}: {', '.join(names)}")
    if not lines:
        return ""
    return "\n".join([f"Template columns not in the table: {count}", *lines])


def format_empty_sections(table_match: TableMatch) -> str:
    """Return a line that names the sections without columns.

    Args:
        table_match: The match of a template with a table.

    Returns:
        The number and the names of the sections that write no columns, or an empty text
        if every section writes at least one column.
    """
    sections = table_match.sections
    empty = [section.name for section in sections if not section.matched]
    if not empty:
        return ""
    names = _join_names(empty, limit=len(empty))
    return f"Empty sections: {len(empty)} of {len(sections)}: {names}"


def format_incomplete_match(table_match: TableMatch) -> str:
    """Return lines that name everything that makes a match incomplete.

    Args:
        table_match: The match of a template with a table.

    Returns:
        The lines of `format_missing_columns`, followed by the sections that select no
        column and the reason for each. In contrast to `format_empty_sections`, does not
        name sections whose columns are already in an earlier section. An empty text if
        `table_match.is_complete` is True.
    """
    lines = []
    missing_columns = format_missing_columns(table_match)
    if missing_columns:
        lines.append(missing_columns)
    sections = [s for s in table_match.sections if not s.matched and not s.taken]
    if sections:
        lines.append(f"Sections without a column in the table: {len(sections)}")
        lines.extend(f"  Section {s.name}: {s._explain_empty()}" for s in sections)
    return "\n".join(lines)


def explain_empty_report(
    section_count: int, any_section_matched: bool, append_remaining_columns: bool
) -> str:
    """Return the reason why a template selects no columns of a table for a report.

    A template without sections is accepted if it appends the remaining columns. If a
    template has sections and none of them matches, the remaining columns do not count,
    because the template probably belongs to another table.

    Args:
        section_count: Number of sections of the template.
        any_section_matched: True if at least one section writes a column.
        append_remaining_columns: The setting `append_remaining_columns` of the
            template.

    Returns:
        A message with the reason, or an empty text if the report has content.
    """
    if any_section_matched:
        return ""
    if section_count == 0:
        if append_remaining_columns:
            return ""
        return (
            "The template defines no sections, so no columns were matched. "
            "Add at least one section to the template."
        )
    section_word = "section" if section_count == 1 else "sections"
    return (
        f"None of the template's {section_count} {section_word} matched any "
        "column in the table. Check that the template matches the table's "
        "column names."
    )


def compile_sections(
    table_template: AbstractTableTemplate, table: pd.DataFrame
) -> list[CompiledSection]:
    """Compile table sections from a table template and a table.

    Args:
        table_template: The template describing how table sections should be generated.
        table: The table to compile the sections from.

    Returns:
        A list of compiled table sections.

    Raises:
        ValueError: If a section selects the same column name more than once.
        ValueError: If a section with `log2` selects a column that is not numeric.
    """
    all_compiled_sections = []
    for name, section in table_template.sections.items():
        section_template = section.to_dict()
        if section.category == SectionCategory.UNKNOWN:
            continue

        _check_selected_columns(name, section, table)
        _SectionCompiler = get_section_compiler(section.category)
        section_compiler = _SectionCompiler(table_template)
        compiled_sections = section_compiler.compile(section_template, table)
        for compiled_section in compiled_sections:
            compiled_section.template_section = name
        all_compiled_sections.extend(compiled_sections)

    return all_compiled_sections


def compile_remaining_column_section(
    table_template: AbstractTableTemplate,
    compiled_sections: Iterable[CompiledSection],
    table: pd.DataFrame,
) -> CompiledSection:
    """Compile a table section containing all columns not present in other sections.

    Args:
        table_template: The template describing how table sections should be generated.
        compiled_sections: The table sections that have already been compiled.
        table: The table to compile the remaining column section from.

    Returns:
        A compiled table section containing all columns not present in other sections.

    Raises:
        ValueError: If the table has several remaining columns with the same name.
    """
    observed_columns: set = set()
    for section in compiled_sections:
        observed_columns.update(section.data.columns)
    selected_cols = [column for column in table if column not in observed_columns]
    _check_repeated_table_columns(table, selected_cols)

    section_compiler = StandardSectionCompiler(table_template)
    section_template = {
        "columns": selected_cols,
        "hidden": True,
    }
    section = section_compiler.compile(section_template, table)[0]
    section.column_formats = {
        col: dict(REMAINING_COL_FORMAT) for col in section.data.columns
    }
    return section


def prune_compiled_sections(compiled_sections: Iterable[CompiledSection]) -> None:
    """Remove duplicate columns from table sections, keeping the first occurrence.

    The `removed_columns` of a section record which earlier section keeps each column.
    """
    owners: dict[str, str | None] = {}
    for section in compiled_sections:
        to_remove = [col for col in section.data.columns if col in owners]
        section.data = section.data.drop(columns=to_remove)
        for col in to_remove:
            del section.column_formats[col]
            del section.column_conditional_formats[col]
            del section.column_widths[col]
            del section.headers[col]
            del section.header_formats[col]
            section.removed_columns[col] = owners[col]
        owners.update(dict.fromkeys(section.data.columns, section.template_section))


def remove_empty_compiled_sections(
    compiled_sections: Iterable[CompiledSection],
) -> list[CompiledSection]:
    """Returns a list of the table sections that contain at least one column.

    Sections with columns but without rows are kept, so that their headers are written.
    """
    return [section for section in compiled_sections if section.data.shape[1] > 0]


def widen_narrow_sections(compiled_sections: Iterable[CompiledSection]) -> None:
    """Widen the columns of table sections narrower than their `min_section_width`.

    The columns of such a section keep their proportions, and their total is the
    minimum. If they have no width in total, all get the same width. Sections that are
    wide enough and sections without columns are not changed.
    """
    for section in compiled_sections:
        columns = section.data.columns
        total_width = sum(section.column_widths[col] for col in columns)
        if len(columns) == 0 or total_width >= section.min_section_width:
            continue
        if total_width <= 0:
            width = section.min_section_width / len(columns)
            section.column_widths = dict.fromkeys(columns, width)
            continue
        section.column_widths = {
            col: section.column_widths[col] * section.min_section_width / total_width
            for col in columns
        }


def add_section_borders(compiled_sections: Iterable[CompiledSection]) -> None:
    """Add borders to the first and last column of table sections with `border`.

    The left border is added to the format and header format of the first column, the
    right border to those of the last column. Sections without columns are skipped.
    """
    for section in compiled_sections:
        if not section.border or section.data.shape[1] == 0:
            continue
        first, last = section.data.columns[0], section.data.columns[-1]
        for formats in (section.column_formats, section.header_formats):
            formats[first] = dict(formats[first], left=BORDER_TYPE)
            formats[last] = dict(formats[last], right=BORDER_TYPE)


def eval_data(table: pd.DataFrame, columns: Iterable[str]) -> pd.DataFrame:
    """Returns a copy of the table with only the selected columns and no NaN values.

    Args:
        table: The table to select columns from.
        columns: The columns to select from the table.

    Returns:
        A copy of the table with only the selected columns NaN values replaced.
    """
    data = table[columns]
    nan_values = data.isna()
    data = data.astype("object")
    data[nan_values] = NAN_REPLACEMENT_SYMBOL
    return data


def eval_data_with_log2_transformation(
    table: pd.DataFrame,
    columns: Iterable[str],
    section_template: Mapping,
) -> pd.DataFrame:
    """Selects columns from the table and applies a log2 transformation if specified.

    Args:
        table: The table to select columns from.
        columns: The columns to select from the table. If "log2" is True, they must be
            numeric, which `compile_sections` checks.
        section_template: A dictionary containing the key "log2" (bool), which
            determines whether to apply a log2 transformation.

    Returns:
        A copy of the table with only the selected columns and NaN vaues replaced,
        optionally values are log2 transformed.
    """
    data = table[columns].copy()
    if section_template.get("log2", False):
        data = data.mask(data <= 0, np.nan)
        data = cast(pd.DataFrame, np.log2(data))

    nan_values = data.isna()
    data = data.astype("object")
    data[nan_values] = NAN_REPLACEMENT_SYMBOL
    return data


def eval_standard_section_columns(
    columns: Iterable[str], section_template: Mapping
) -> list[str]:
    """Select columns from the template that are present in the table.

    Args:
        columns: A list of column names to select from.
        section_template: A dictionary containing the columns to be selected as the
            values of the "columns" key.

    Returns:
        A list of column names that are present in both the template and the table.
    """
    selected_columns = [col for col in section_template["columns"] if col in columns]
    return selected_columns


def eval_tag_section_columns(
    columns: Iterable[str], section_template: Mapping
) -> list[str]:
    """Extract columns using a regex pattern.

    Args:
        columns: A list of column names to select from.
        section_template: A dictionary containing the key "tag", which is a regular
            expression pattern used to select the section columns.

    Returns:
        A list of sample columns matching the pattern in `section_template["tag"]`.
    """
    selected_columns = [c for c in columns if re.search(section_template["tag"], c)]
    return selected_columns


def eval_label_tag_section_columns(
    columns: Iterable[str], section_template: Mapping
) -> list[str]:
    """Extract columns using a regex pattern and labels.

    Args:
        columns: A list of column names to select from.
        section_template: A dictionary containing the key "tag" and the key "labels".
            The "tag" is a regular expression pattern that is matched against the column
            names to preselect columns. A preselected column is kept when removing the
            "tag" match and stripping whitespace gives a string equal to one of the
            "labels".

    Returns:
        A list of column names selected from `columns` by matching the "tag" and one of
        the "labels". Columns are ordered by the order of "labels", and then by their
        order in `columns`.
    """
    tag = section_template["tag"]
    selected_columns = []
    tag_columns = [c for c in columns if re.search(tag, c)]
    labels_query = [re.sub(tag, "", c).strip(WHITESPACE_CHARS) for c in tag_columns]
    for label in section_template["labels"]:
        for column, label_query in zip(tag_columns, labels_query, strict=True):
            if label_query == label and column not in selected_columns:
                selected_columns.append(column)
    return selected_columns


def eval_comparison_groups(
    columns: Iterable[str], section_template: Mapping
) -> list[str]:
    """Extract comparison groups from the columns of a table.

    Args:
        columns: A list of column names used for extracting comparison group names.
        section_template: A dictionary containing the keys "tag" (a string) and
            "columns" (a list of strings).

    Returns:
        A list of unique comparison group names. Comparison group names are extracted
        from the `columns` that contain the substring specified in the
        `section_template` by "tag" and one of the substrings specified by "columns".
        Comparison groups are extracted by removing the `section_template["columns"]`
        substrings from the column name and stripping whitespace characters from the
        result. A substring that is part of a longer one is not removed from a column
        name that contains the longer one, for example `'P-value'` from
        `'a vs b Adj. P-value'`. Each comparison group name is extracted only once.
    """
    comparison_tag = section_template["tag"]
    comparison_columns = [col for col in columns if comparison_tag in col]

    comparison_groups = []
    for column_tag in section_template["columns"]:
        longer_tags = [
            tag
            for tag in section_template["columns"]
            if column_tag in tag and column_tag != tag
        ]
        for column in comparison_columns:
            if column_tag not in column or any(tag in column for tag in longer_tags):
                continue
            putative_group = column.replace(column_tag, "").strip(WHITESPACE_CHARS)
            if putative_group and putative_group not in comparison_groups:
                comparison_groups.append(putative_group)
    return comparison_groups


def eval_comparison_group_columns(
    columns: Iterable[str], section_template: Mapping, comparison_group: str
) -> list[str]:
    """Extract columns from a table that belong to a comparison group.

    Args:
        columns: A list of column names to select from.
        section_template: A dictionary containing the key "columns" with its value
            being a list of strings.
        comparison_group: The name of the comparison group to extract columns for.

    Returns:
        A list of column names that consist of the `comparison_group` and one of the
        substrings specified by `section_template["columns"]`.
    """
    return list(
        eval_comparison_group_column_tags(columns, section_template, comparison_group)
    )


def eval_comparison_group_column_tags(
    columns: Iterable[str], section_template: Mapping, comparison_group: str
) -> dict[str, str]:
    """Extract the columns of a comparison group together with their comparison type.

    Args:
        columns: A list of column names to select from.
        section_template: A dictionary containing the key "columns" with its value
            being a list of strings, the comparison types.
        comparison_group: The name of the comparison group to extract columns for.

    Returns:
        A dictionary mapping each column that consists of the `comparison_group` and
        one of the `section_template["columns"]` entries to this entry. The columns are
        ordered as the entries in `section_template["columns"]`.
    """
    column_tags: dict[str, str] = {}
    comparison_group_cols = [col for col in columns if comparison_group in col]
    for column_tag in section_template["columns"]:
        for column in comparison_group_cols:
            leftover = column.replace(comparison_group, "").replace(column_tag, "")
            if leftover.strip(WHITESPACE_CHARS) == "" and column not in column_tags:
                column_tags[column] = column_tag
                break
    return column_tags


def eval_comparison_group_headers(
    columns: Iterable[str], section_template: Mapping, comparison_group: str
) -> dict[str, str]:
    """Returns header names for each column.

    Args:
        columns: A list of column names to select from.
        section_template: A dictionary with keys "remove_tag" (bool), "tag" (str), and
            "replace_comparison_tag" (str). If "remove_tag" is True, the
            `comparison_group` will be removed from the headers. If the
            "replace_comparison_tag" is specified, the "tag" value will be replaced with
            the value of "replace_comparison_tag" in the headers.
        comparison_group: The name of the comparison group.

    Returns:
        A dictionary containing the header names for each column.
    """
    remove_comparison_group = section_template.get("remove_tag", False)
    old_comparison_tag = section_template["tag"]
    new_comparison_tag = section_template.get("replace_comparison_tag", None)
    replace_comparison_tag = True if new_comparison_tag is not None else False

    headers = {}
    for col in columns:
        header = col
        if remove_comparison_group:
            header = header.replace(comparison_group, "").strip(WHITESPACE_CHARS)
        if replace_comparison_tag:
            header = header.replace(old_comparison_tag, new_comparison_tag)
        headers[col] = header
    return headers


def eval_comparison_group_supheader(
    section_template: Mapping, comparison_group: str
) -> str:
    """Returns the supheader name for a comparison group.

    Args:
        section_template: A dictionary with keys "tag" (str) and
            "replace_comparison_tag" (str). If the "replace_comparison_tag" is
            specified, the "tag" value will be replaced with the value of
            "replace_comparison_tag" in the supheader.
        comparison_group: The name used for the supheader.

    Returns:
        The supheader name for the comparison group section.
    """
    old_comparison_tag = section_template["tag"]
    new_comparison_tag = section_template.get("replace_comparison_tag", None)
    replace_comparison_tag = True if new_comparison_tag is not None else False

    supheader = comparison_group
    if replace_comparison_tag:
        supheader = supheader.replace(old_comparison_tag, new_comparison_tag)
    return supheader


def eval_comparison_group_column_values(
    column_tags: Mapping[str, str], section_template: Mapping, parameter: str
) -> dict[str, Any]:
    """Returns the values of a section parameter for the columns of a comparison group.

    A column gets the value that the `parameter` of the `section_template` has for its
    comparison type.

    Args:
        column_tags: A dictionary mapping column names to their comparison type, as
            returned by `eval_comparison_group_column_tags`.
        section_template: A dictionary with an optional `parameter` key containing a
            dictionary with comparison types as keys.
        parameter: Name of the section parameter, for example `'column_format'`.

    Returns:
        A dictionary with the values for the columns whose comparison type has a value.
    """
    values = section_template.get(parameter, {})
    return {c: values[t] for c, t in column_tags.items() if t in values}


def eval_tag_sample_headers(
    columns: Iterable[str],
    section_template: Mapping,
    log2_tag: str = DEFAULT_SETTINGS["log2_tag"],
) -> dict[str, str]:
    """Returns header names for each column.

    Args:
        columns: A list of column names to select from.
        section_template: A dictionary with "tag" containing the regex pattern that will
            be removed from the headers if "remove_tag" is True. The "log2" key
            determines whether to add the `log2_tag` to the headers, however, if
            "remove_tag" is True the `log2_tag` will never be added. The "remove_tag"
            and "log" keys are optional and by default False.
        log2_tag: The substring that will be added to the column names if `log2` is
            True.

    Returns:
        A dictionary containing the header names for each column.
    """
    tag = section_template["tag"]
    remove_tag = section_template.get("remove_tag", False)
    add_log2_tag = section_template.get("log2", False) and not remove_tag and log2_tag
    if remove_tag:
        headers = {col: re.sub(tag, "", col).strip() for col in columns}
    else:
        headers = {col: col for col in columns}

    if add_log2_tag and log2_tag:
        headers = {c: f"{h} {log2_tag}" for c, h in headers.items()}
    return headers


def eval_tag_sample_supheader(
    section_template: Mapping,
    log2_tag: str,
) -> str:
    """Returns the supheader name for a tag sample section.

    Args:
        section_template: A dictionary with "supheader" containing the supheader name,
            if "supheader" is not present an empty string is used. The "log2" key
            determines whether to add the `log2_tag` to the supheader name. The "log"
            key is optional and by default False.
        log2_tag: The substring that will be added to the column names if
            `section_template["log"]` is True.

    Returns:
        The supheader name for the section.
    """
    add_log2_tag = section_template.get("log2", False) and log2_tag
    supheader = section_template.get("supheader", "")
    if add_log2_tag and supheader:
        supheader = f"{supheader} {log2_tag}"
    return supheader


def eval_column_formats(
    columns: Sequence[str],
    section_template: Mapping,
    format_templates: Mapping[str, Mapping],
    default_format: dict | None = None,
) -> dict[str, dict]:
    """Returns format descriptions for each column in the section.

    Args:
        columns: A list of column names.
        section_template: A dictionary containing the format names for columns.
        format_templates: A dictionary containing the format descriptions for each
            format name.
        default_format: Optional, the format description to use if no general format and
            no column format is specified in the `format_templates`.

    Returns:
        A dictionary containing format descriptions for each column.
    """
    default_format = {} if default_format is None else default_format
    section_format = section_template.get("format", None)
    column_formats = {}
    for col in columns:
        format_name = section_format
        if "column_format" in section_template:
            format_name = section_template["column_format"].get(col, section_format)

        column_formats[col] = dict(format_templates.get(format_name, default_format))
    return column_formats


def eval_column_conditional_formats(
    columns: Iterable[str],
    section_template: Mapping,
    format_templates: Mapping[str, Mapping],
) -> dict[str, dict]:
    """Returns conditional format descriptions for each column in the section.

    Args:
        columns: A list of column names.
        section_template: A dictionary containing the conditional format names for
            columns.
        format_templates: A dictionary containing the conditional format descriptions
            for each format name. If a format name is not present in the
            `format_templates`, an empty dictionary is used instead.

    Returns:
        A dictionary containing conditional format descriptions for each column.
    """
    column_formats: dict = {}
    for col in columns:
        col_format: dict = {}
        if "column_conditional_format" in section_template:
            if col in section_template["column_conditional_format"]:
                format_name = section_template["column_conditional_format"][col]
                col_format = dict(format_templates.get(format_name, col_format))
        column_formats[col] = col_format
    return column_formats


def eval_column_widths(
    columns: Iterable[str],
    section_template: Mapping,
    default_width: float = DEFAULT_SETTINGS["column_width"],
) -> dict[str, float]:
    """Returns column widths for each column in the section.

    Args:
        columns: A list of column names.
        section_template: A dictionary with an optional "column_width" key containing
            the widths of individual columns, and an optional "width" key containing the
            width of all other columns.
        default_width: The width of the columns for which the `section_template` has no
            width.

    Returns:
        A dictionary containing column widths for each column.
    """
    section_width = section_template.get("width", default_width)
    column_widths = section_template.get("column_width", {})
    return {col: column_widths.get(col, section_width) for col in columns}


def eval_header_formats(
    columns: Sequence[str],
    section_template: Mapping,
    format_templates: Mapping[str, Mapping],
) -> dict[str, dict]:
    """Returns format descriptions for each column header in the section.

    Header format descriptions defined in the `section_template` update the one from the
    `format_templates`.

    Args:
        columns: A list of column names.
        section_template: A dictionary that can contain a "header_format" description.
        format_templates: A dictionary that can contain a "header" format description.

    Returns:
        A dictionary containing header format descriptions for each column.
    """
    template_format = format_templates.get("header", {})
    section_format = section_template.get("header_format", {})
    header_format = dict(template_format, **section_format)
    column_header_formats = {col: header_format.copy() for col in columns}
    return column_header_formats


def eval_supheader_format(
    section_template: Mapping, format_templates: Mapping[str, Mapping]
) -> dict:
    """Returns a format descriptions for the supheader.

    Supheader format description defined in the `section_template` updates the one from
    the `format_templates`. If "border" is set to True in the `section_template`, the
    supheader format description is updated to include borders.

    Args:
        columns: A list of column names.
        section_template: A dictionary that can contain a "supheader_format"
            description.
        format_templates: A dictionary that can contain a "supheader" format
            description.

    Returns:
        A dictionary describing the supheader format.
    """
    template_format = format_templates.get("supheader", {})
    section_format = section_template.get("supheader_format", {})
    supheader_format = dict(template_format, **section_format)
    if section_template.get("border", False):
        supheader_format.update({"left": BORDER_TYPE, "right": BORDER_TYPE})

    return supheader_format


def eval_section_conditional_format(
    section_template: Mapping, format_templates: Mapping[str, Mapping]
) -> dict:
    """Returns a conditional format description of a section.

    Args:
        section_template: A dictionary that can contain a conditional format name with
            the key "conditional_format".
        format_templates: A dictionary containing the conditional format descriptions
            for each conditional format name. If a format name is not present in the
            `format_templates`, an empty dictionary is used instead.

    Returns:
        A dictionary containing a conditional format description.
    """
    section_format_name = section_template.get("conditional_format", None)
    section_conditional_format = dict(format_templates.get(section_format_name, {}))
    return section_conditional_format


def _compile_written_sections(
    table_template: AbstractTableTemplate, table: pd.DataFrame
) -> list[CompiledSection]:
    """Compile the sections with the columns that are written to the report.

    Adds the section with the remaining columns and removes duplicate columns, both if
    the settings say so. Sections without columns are kept.
    """
    compiled_sections = compile_sections(table_template, table)
    if table_template.settings["append_remaining_columns"]:
        remaining_section = compile_remaining_column_section(
            table_template, compiled_sections, table
        )
        compiled_sections.append(remaining_section)
    if table_template.settings["remove_duplicate_columns"]:
        prune_compiled_sections(compiled_sections)
    return compiled_sections


def _check_selected_columns(
    name: str, section: TemplateSection, table: pd.DataFrame
) -> None:
    """Raise a `ValueError` if a section selects columns that it can't write."""
    section_template = section.to_dict()
    selected = _select_section_columns(section, table.columns)
    # A tag section with an empty tag, as `ReportBuilder.add_table` creates it, selects
    # the whole table. Its name would not help to find the columns.
    selects_all = (
        section.category == SectionCategory.TAG and section_template["tag"] == ""
    )
    _check_repeated_table_columns(table, selected, None if selects_all else name)

    repeated = [column for column, count in Counter(selected).items() if count > 1]
    if repeated:
        raise ValueError(
            f"The section {name!r} lists columns more than once in 'columns': "
            f"{_join_names(repeated)}. Remove the repeated entries."
        )
    if section_template.get("log2", False):
        not_numeric = table[selected].select_dtypes(exclude="number").columns
        if not not_numeric.empty:
            raise ValueError(
                f"The section {name!r} uses 'log2', but some of its columns are not "
                f"numeric: {_join_names(list(not_numeric))}. Convert them to numbers "
                "or remove 'log2' from the section."
            )


def _check_repeated_table_columns(
    table: pd.DataFrame, selected: Iterable[Hashable], section_name: str | None = None
) -> None:
    """Raise a `ValueError` if the table has several columns with a selected name.

    The message names the section only if `section_name` is given.
    """
    repeated_in_table = set(table.columns[table.columns.duplicated()])
    repeated = [name for name in dict.fromkeys(selected) if name in repeated_in_table]
    if repeated:
        selection = (
            ""
            if section_name is None
            else f" that the section {section_name!r} selects"
        )
        raise ValueError(
            f"The table has several columns with the same name{selection}: "
            f"{_join_names(repeated)}. Rename or remove the repeated columns."
        )


def _select_section_columns(
    section: TemplateSection, columns: Collection[str]
) -> list[str]:
    """Return the columns that a section selects, with repeated names."""
    section_template = section.to_dict()
    if section.category == SectionCategory.STANDARD:
        return eval_standard_section_columns(columns, section_template)
    if section.category == SectionCategory.TAG:
        return eval_tag_section_columns(columns, section_template)
    if section.category == SectionCategory.LABEL_TAG:
        return eval_label_tag_section_columns(columns, section_template)
    # Several comparisons can share a column, which is not a repeated name.
    return list(
        dict.fromkeys(
            column
            for group in eval_comparison_groups(columns, section_template)
            for column in eval_comparison_group_columns(
                columns, section_template, group
            )
        )
    )


def _find_unmatched_columns(
    columns: Collection[str], section: TemplateSection
) -> list[UnmatchedColumn]:
    """Return the `columns` or `labels` of a section that match no table column."""
    section_template = section.to_dict()
    if section.category == SectionCategory.STANDARD:
        found = set(eval_standard_section_columns(columns, section_template))
        return [
            UnmatchedColumn(
                name,
                tuple(get_close_matches(name, columns, cutoff=SIMILAR_COLUMN_CUTOFF)),
            )
            for name in dict.fromkeys(section_template["columns"])
            if name not in found
        ]
    if section.category == SectionCategory.LABEL_TAG:
        return [
            UnmatchedColumn(label)
            for label in dict.fromkeys(section_template["labels"])
            if not eval_label_tag_section_columns(
                columns, {**section_template, "labels": [label]}
            )
        ]
    if section.category == SectionCategory.COMPARISON:
        entries = dict.fromkeys(section_template["columns"])
        found_by_group: dict[str, set[str]] = {}
        seen_columns: set[str] = set()
        for group in eval_comparison_groups(columns, section_template):
            column_tags = eval_comparison_group_column_tags(
                columns, section_template, group
            )
            # An entry that is also part of a condition, such as "P" in "FC PTEN vs WT",
            # gives wrong group names. These have no columns, or only columns of an
            # earlier group.
            if not seen_columns.issuperset(column_tags):
                found_by_group[group] = set(column_tags.values())
                seen_columns.update(column_tags)
        if not found_by_group:
            return [UnmatchedColumn(name) for name in entries]
        return [
            UnmatchedColumn(name, comparison=group)
            for group, found in found_by_group.items()
            for name in entries
            if name not in found
        ]
    return []


def _find_unused_keys(
    selected_columns: Collection[str], section: TemplateSection
) -> list[UnusedKey]:
    """Return the keys of a tag or label tag section that name no column of it.

    The keys of other kinds of sections can be checked without a table.
    """
    if section.category not in (SectionCategory.TAG, SectionCategory.LABEL_TAG):
        return []
    section_template = section.to_dict()
    return [
        UnusedKey(parameter, name)
        for parameter in COLUMN_MAPPING_PARAMS
        for name in section_template.get(parameter, {})
        if name not in selected_columns
    ]


def require_dataframe(table: object) -> None:
    """Raise a `TypeError` if `table` is not a pandas `DataFrame`.

    Used by functions that take a table so that a wrong type fails immediately with a
    clear message.

    Args:
        table: The object that was passed as the table.

    Raises:
        TypeError: If `table` is not a pandas `DataFrame`.
    """
    if not isinstance(table, pd.DataFrame):
        raise TypeError(
            f"The table must be a pandas DataFrame, not a {type(table).__name__}. "
            "The table is the first argument."
        )


def _check_column_names(table: pd.DataFrame) -> None:
    """Raise a `TypeError` if a column name of the table is not a string."""
    names = [column for column in table.columns if not isinstance(column, str)]
    if names:
        subject = "A column name" if len(names) == 1 else "Column names"
        verb = "is" if len(names) == 1 else "are"
        raise TypeError(
            f"{subject} of the table {verb} not text: {_join_names(names)}. Convert "
            "the column names to text before writing the table, for example with "
            "`table.columns = table.columns.astype(str)`."
        )


def _check_timezones(
    table: pd.DataFrame, compiled_sections: Iterable[CompiledSection]
) -> None:
    """Raise a `TypeError` if a selected column has datetimes with a timezone."""
    selected: set = set()
    for section in compiled_sections:
        selected.update(section.data.columns)
    columns = list(
        dict.fromkeys(
            column
            for column, dtype in table.dtypes.items()
            if column in selected and isinstance(dtype, pd.DatetimeTZDtype)
        )
    )
    if columns:
        subject = "column" if len(columns) == 1 else "columns"
        verb = "has" if len(columns) == 1 else "have"
        raise TypeError(
            f"The {subject} {_join_names(columns)} {verb} dates with a timezone, "
            "which Excel can't store. Remove the timezone before writing the "
            "table, for example with "
            "`table[column] = table[column].dt.tz_localize(None)`, which keeps the "
            "local time."
        )


def _format_similar_columns(column: UnmatchedColumn) -> str:
    """Return the suggested table columns to append to a name, or an empty text."""
    if not column.similar_columns:
        return ""
    similar = ", ".join(repr(name) for name in column.similar_columns)
    return f" (did you mean {similar}?)"


def _join_names(names: Sequence, limit: int = MAX_LISTED_NAMES) -> str:
    """Join the reprs of the first `limit` names, followed by the number of others."""
    joined = ", ".join(repr(name) for name in names[:limit])
    if len(names) > limit:
        joined += f" and {len(names) - limit:,} more"
    return joined


def _raise_template_errors(table_template: AbstractTableTemplate) -> None:
    """Raise one `TemplateError` for all errors of the template.

    Warnings are left out, because they were emitted when the template was created.
    """
    document = {
        "sections": {
            name: section.to_dict() for name, section in table_template.sections.items()
        },
        "formats": table_template.formats,
        "conditional_formats": table_template.conditional_formats,
        "settings": table_template.settings,
    }
    issues = check_template_document(document, section_references=False)
    errors = [issue for issue in issues if issue.level is IssueLevel.ERROR]
    raise_template_issues(errors, "The template")


def _warn_unwritten_index(table: pd.DataFrame) -> None:
    """Warn if the index of the table holds information that is not written.

    An unnamed integer index, such as the default index or the index of a filtered
    table, is not reported.
    """
    index = table.index
    if isinstance(index, pd.MultiIndex):
        names = [name for name in index.names if name is not None]
        description = (
            f"a MultiIndex ({_join_names(names)})" if names else "a MultiIndex"
        )
    elif index.name is not None:
        description = f"the index {index.name!r}"
    elif len(index) > 0 and not pd.api.types.is_integer_dtype(index):
        description = "an index of values that are not integers"
    else:
        return
    warnings.warn(
        f"The table has {description}, which is not written to the report. To keep "
        "it, turn it into columns with `table.reset_index()` before adding the table.",
        UserWarning,
        stacklevel=3,
    )


def _warn_unclear_headers(compiled_sections: Iterable[CompiledSection]) -> None:
    """Warn about empty headers and headers repeated within one compiled section.

    The same header in different sections is common, for example `'P-value'` in each
    comparison group, and is not reported.
    """
    for section in compiled_sections:
        location = (
            f" under the supheader {section.supheader!r}" if section.supheader else ""
        )
        headers = {column: section.headers[column] for column in section.data.columns}
        empty = [column for column, header in headers.items() if header == ""]
        if empty:
            subject = "column" if len(empty) == 1 else "columns"
            verb = "has" if len(empty) == 1 else "have"
            warnings.warn(
                f"The {subject} {_join_names(empty)}{location} {verb} an empty header "
                "in the report. If the section uses `remove_tag`, check that the tag "
                "leaves a part of each column name.",
                TemplateWarning,
                stacklevel=3,
            )
        counts = Counter(headers.values())
        for header, count in counts.items():
            if header == "" or count == 1:
                continue
            columns = [column for column, value in headers.items() if value == header]
            warnings.warn(
                f"The columns {_join_names(columns)}{location} all have the header "
                f"{header!r} in the report, so they can't be told apart. If the "
                "section uses `remove_tag`, keep the tag in the headers or split the "
                "columns into separate sections.",
                TemplateWarning,
                stacklevel=3,
            )


def _warn_negative_log2_values(
    table_template: AbstractTableTemplate,
    compiled_sections: Iterable[CompiledSection],
    table: pd.DataFrame,
) -> None:
    """Warn about negative values that are empty in the report because of `log2`.

    Raw intensities are never negative, so the values are probably log-transformed
    already. Zeros are not reported, because they are common for missing intensities.
    """
    for section in compiled_sections:
        name = section.template_section
        if name is None or not table_template.sections[name].to_dict().get("log2"):
            continue
        negative = [column for column in section.data if (table[column] < 0).any()]
        if negative:
            subject = "column" if len(negative) == 1 else "columns"
            warnings.warn(
                f"The section {name!r} uses `log2`, but there are negative values in "
                f"the {subject} {_join_names(negative)}. These values are empty in the "
                "report. If the values are already log-transformed, set `log2: false` "
                "in the section.",
                TemplateWarning,
                stacklevel=3,
            )


def _warn_conditional_formats_on_text(
    table_template: AbstractTableTemplate, compiled_sections: Iterable[CompiledSection]
) -> None:
    """Warn about columns with a conditional format whose values are all text.

    The supported conditional formats only have an effect on numbers. The
    `conditional_format` of a standard section is not considered, because such a
    section often mixes names and numbers.
    """
    # The groups of a comparison section share one warning and can share columns.
    text_columns: dict[str, dict[Hashable, None]] = {}
    for section in compiled_sections:
        name = section.template_section
        if name is None:
            continue
        is_standard = table_template.sections[name].category == SectionCategory.STANDARD
        section_format = {} if is_standard else section.section_conditional_format
        for column in section.data:
            formats = (section.column_conditional_formats[column], section_format)
            if any(
                conditional_format.get("type") in SUPPORTED_CONDITIONAL_FORMAT_TYPES
                for conditional_format in formats
            ) and _has_only_text(section.data[column]):
                text_columns.setdefault(name, {})[column] = None
    for name, columns in text_columns.items():
        subject = "column" if len(columns) == 1 else "columns"
        warnings.warn(
            f"The section {name!r} applies a conditional format to the {subject} "
            f"{_join_names(list(columns))}, but all values are text, so it has no "
            "effect. Typical causes are numbers with a decimal comma, such as '1,5', "
            "or an entry such as 'n.d.' among the numbers. Convert the values to "
            "numbers before writing the report.",
            TemplateWarning,
            stacklevel=3,
        )


def _has_only_text(values: Iterable) -> bool:
    """Return True if there are non-empty values and all of them are text."""
    has_text = False
    for value in values:
        if not isinstance(value, str):
            return False
        has_text = has_text or value != NAN_REPLACEMENT_SYMBOL
    return has_text


_CATEGORY_COMPILER_MAP: dict[SectionCategory, type[SectionCompiler]] = {
    SectionCategory.STANDARD: StandardSectionCompiler,
    SectionCategory.TAG: TagSectionCompiler,
    SectionCategory.LABEL_TAG: LabelTagSectionCompiler,
    SectionCategory.COMPARISON: ComparisonSectionCompiler,
}
