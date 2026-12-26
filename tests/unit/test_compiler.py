import warnings

import numpy as np
import pandas as pd
import pytest

import xlsxreport.compiler as compiler
from xlsxreport.exceptions import TemplateError, TemplateWarning
from xlsxreport.template import TableTemplate, TemplateSection


@pytest.fixture()
def table_template() -> TableTemplate:
    standard_section_template = {
        "format": "str",
        "columns": ["Column 1", "Column 2", "Column 3"],
        "column_format": {"Column 1": "float"},
        "column_conditional_format": {"Column 1": "cond_1"},
        "supheader": "Supheader",
        "conditional_format": "cond_2",
    }

    tag_sample_section_template = {
        "tag": "Tag",
        "format": "float",
        "supheader": "Supheader",
        "conditional_format": "cond_1",
        "remove_tag": True,
        "log2": True,
    }

    label_tag_sample_section_template = {
        "tag": "Tag",
        "labels": ["Sample 1"],
        "format": "float",
        "supheader": "Supheader",
        "conditional_format": "cond_1",
        "remove_tag": True,
        "log2": True,
    }

    table_template = TableTemplate(
        sections={
            "Standard section 1": standard_section_template,
            "Tag section 1": tag_sample_section_template,
            "Label tag section 1": label_tag_sample_section_template,
        },
        formats={
            "header": {"bold": True, "align": "center"},
            "supheader": {"bold": True, "align": "center", "text_wrap": True},
            "str": {"align": "left", "num_format": "@"},
            "float": {"align": "center", "num_format": "0.00"},
        },
        conditional_formats={
            "cond_1": {"type": "2_color_scale"},
            "cond_2": {"type": "3_color_scale"},
        },
        settings={
            "column_width": 10,
            "write_supheader": True,
            "log2_tag": "[log2]",
            "remove_duplicate_columns": True,
        },
    )
    return table_template


@pytest.fixture()
def example_table() -> pd.DataFrame:
    example_table = pd.DataFrame(
        {
            "Column 1": [1, 2, 3],
            "Column 2": ["A", "B", "C"],
            "Column 4": ["A", "B", "C"],
            "Tag Sample 1": [1, 2, 3],
            "Tag Sample 2": [1, 2, 3],
        }
    )
    return example_table


@pytest.fixture()
def compiled_standard_section(table_template, example_table) -> compiler.CompiledSection:  # fmt: skip
    compiled_section = compiler.CompiledSection(
        data=example_table[["Column 1", "Column 2"]].copy(),
        column_formats={
            "Column 1": table_template.formats["float"],
            "Column 2": table_template.formats["str"],
        },
        column_conditional_formats={
            "Column 1": table_template.conditional_formats["cond_1"],
            "Column 2": {},
        },
        column_widths={
            "Column 1": 10,
            "Column 2": 10,
        },
        headers={"Column 1": "Column 1", "Column 2": "Column 2"},
        header_formats={
            "Column 1": table_template.formats["header"],
            "Column 2": table_template.formats["header"],
        },
        supheader=table_template.sections["Standard section 1"]["supheader"],
        supheader_format=table_template.formats["supheader"],
        section_conditional_format=table_template.conditional_formats["cond_2"],
    )
    return compiled_section


@pytest.fixture()
def compiled_label_tag_sample_section(table_template, example_table) -> compiler.CompiledSection:  # fmt: skip
    compiled_section = compiler.CompiledSection(
        data=np.log2(example_table[["Tag Sample 1"]].copy()),
        column_formats={
            "Tag Sample 1": table_template.formats["float"],
        },
        column_conditional_formats={
            "Tag Sample 1": {},
        },
        column_widths={
            "Tag Sample 1": 10,
        },
        header_formats={
            "Tag Sample 1": table_template.formats["header"],
        },
        headers={"Tag Sample 1": "Sample 1"},
        supheader="Supheader [log2]",
        supheader_format=table_template.formats["supheader"],
        section_conditional_format=table_template.conditional_formats["cond_1"],
    )
    return compiled_section


@pytest.fixture()
def compiled_tag_section(table_template, example_table) -> compiler.CompiledSection:
    compiled_section = compiler.CompiledSection(
        data=np.log2(example_table[["Tag Sample 1", "Tag Sample 2"]].copy()),
        column_formats={
            "Tag Sample 1": table_template.formats["float"],
            "Tag Sample 2": table_template.formats["float"],
        },
        column_conditional_formats={
            "Tag Sample 1": {},
            "Tag Sample 2": {},
        },
        column_widths={
            "Tag Sample 1": 10,
            "Tag Sample 2": 10,
        },
        header_formats={
            "Tag Sample 1": table_template.formats["header"],
            "Tag Sample 2": table_template.formats["header"],
        },
        headers={"Tag Sample 1": "Sample 1", "Tag Sample 2": "Sample 2"},
        supheader="Supheader [log2]",
        supheader_format=table_template.formats["supheader"],
        section_conditional_format=table_template.conditional_formats["cond_1"],
    )
    return compiled_section


class TestEvalData:
    def test_data_frame_contains_only_selected_columns(self):
        table = pd.DataFrame({"Column 1": [1, 2, None], "Column 2": ["A", "B", "C"]})
        evaluated_data = compiler.eval_data(table, ["Column 1"])
        assert list(evaluated_data.columns) == ["Column 1"]

    def test_nan_values_in_dataframe_replaced(self):
        table = pd.DataFrame({"Column 1": [1, 2, None], "Column 2": ["A", "B", "C"]})
        evaluated_data = compiler.eval_data(table, ["Column 1"])
        assert not evaluated_data.isna().values.any()
        assert evaluated_data["Column 1"][2] == compiler.NAN_REPLACEMENT_SYMBOL


class TestEvalDataWithLog2Transformation:
    def test_log2_transformation_applied_when_specified(self):
        table = pd.DataFrame({"Column 1": [1, 2, 3], "Column 2": ["A", "B", "C"]})
        evaluated_data = compiler.eval_data_with_log2_transformation(table, ["Column 1"], {"log2": True})
        assert evaluated_data["Column 1"].tolist() == np.log2(table["Column 1"]).tolist()  # fmt: skip

    def test_log2_transformation_replaces_values_smaller_or_equal_to_zero_with_nan(self):  # fmt: skip
        table = pd.DataFrame({"Column 1": [-1, 0, 1], "Column 2": ["A", "B", "C"]})
        evaluated_data = compiler.eval_data_with_log2_transformation(table, ["Column 1"], {"log2": True})
        assert evaluated_data["Column 1"].tolist() == ["", "", 0]


def test_eval_standard_section_columns_selects_correct_columns():
    section_template = {"columns": ["Column 1", "Column 2", "Column 3"]}
    columns = ["Column 1", "Column 2", "Column 4"]
    selected_columns = compiler.eval_standard_section_columns(columns, section_template)
    assert selected_columns == ["Column 1", "Column 2"]


@pytest.mark.parametrize(
    "tag, expected_selection",
    [
        ("Tag", ["Tag S1", "Tag S2", "S3 Tag", "Tag"]),
        ("^Tag", ["Tag S1", "Tag S2", "Tag"]),
        ("^Tag.", ["Tag S1", "Tag S2"]),
        (".Tag$", ["S3 Tag"]),
        ("^Tag.|.Tag$", ["Tag S1", "Tag S2", "S3 Tag"]),
    ],
)
def test_eval_tag_section_columns(tag, expected_selection):
    columns = ["Tag S1", "Tag S2", "S3 Tag", "Tag", "Col1", "Col2"]
    section_template = {"tag": tag}
    selected_columns = compiler.eval_tag_section_columns(columns, section_template)
    assert selected_columns == expected_selection


class TestEvalLabelTagSectionColumns:
    @pytest.mark.parametrize(
        "tag, labels, expected_selection",
        [
            ("Tag", ["S1", "S2", "S3"], ["Tag S1", "Tag S2", "S3 Tag"]),
            ("^Tag", ["S1", "S2", "S3"], ["Tag S1", "Tag S2"]),
            ("Tag", ["S2"], ["Tag S2"]),
            (".Tag$", ["S1", "S2", "S3"], ["S3 Tag"]),
            (".Tag$", ["S1", "S2"], []),
        ],
    )
    def test_correct_columns_are_selected(self, tag, labels, expected_selection):
        columns = ["Tag S1", "Tag S2", "S3 Tag", "Tag", "Col1", "Col2"]
        section_template = {"tag": tag, "labels": labels}
        selected_columns = compiler.eval_label_tag_section_columns(columns, section_template)  # fmt: skip
        assert selected_columns == expected_selection

    def test_that_labels_determine_column_order(self):
        columns = ["Tag S1", "Tag S2", "Tag S3", "Tag", "Col1", "Col2"]
        labels = ["S3", "S1", "S2"]
        section_template = {"tag": "Tag", "labels": labels}
        selected_columns = compiler.eval_label_tag_section_columns(columns, section_template)  # fmt: skip
        assert selected_columns == ["Tag S3", "Tag S1", "Tag S2"]

    @pytest.mark.parametrize(
        "columns, labels, expected",
        [
            (["Tag A", "A Tag", "Tag B"], ["A", "B"], ["Tag A", "A Tag", "Tag B"]),
            (["Tag A", "Tag B", "A Tag", "B Tag"], ["A", "B"], ["Tag A", "A Tag", "Tag B", "B Tag"]),
            (["Tag A", "Tag B"], ["A", "A", "B"], ["Tag A", "Tag B"]),
        ],
        ids=["adjacent", "interleaved", "repeated label"],
    )
    def test_duplicate_or_repeated_labels(self, columns, labels, expected):
        section_template = {"tag": "Tag", "labels": labels}
        assert compiler.eval_label_tag_section_columns(columns, section_template) == expected


def test_eval_comparison_groups_extracts_correct_values():
    section_template = {
        "comparison_group": True,
        "tag": " vs ",
        "columns": ["P", "A"],
    }
    columns = ["P", "A", "P ex1 vs ex2", "A ex1 vs ex2", "P ex1 vs EX3", "A ex1 vs EX3"]
    comparison_groups = compiler.eval_comparison_groups(columns, section_template)
    assert comparison_groups == ["ex1 vs ex2", "ex1 vs EX3"]


@pytest.mark.parametrize("entries", [["P-value", "Adj. P-value"], ["Adj. P-value", "P-value"]])
@pytest.mark.parametrize(
    "columns",
    [
        ["a vs b P-value", "a vs b Adj. P-value", "a vs c P-value", "a vs c Adj. P-value"],
        ["a vs b Adj. P-value", "a vs b P-value", "a vs c Adj. P-value", "a vs c P-value"],
        ["P-value a vs b", "Adj. P-value a vs b", "P-value a vs c", "Adj. P-value a vs c"],
        ["Adj. P-value a vs b", "P-value a vs b", "Adj. P-value a vs c", "P-value a vs c"],
    ],
)
def test_eval_comparison_groups_with_overlapping_comparison_types(entries, columns):
    section_template = {"tag": " vs ", "columns": entries}
    assert compiler.eval_comparison_groups(columns, section_template) == ["a vs b", "a vs c"]


def test_eval_comparison_groups_with_comparison_type_in_condition():
    section_template = {"tag": " vs ", "columns": ["P", "Ctrl"]}
    assert "Ctrl vs B" in compiler.eval_comparison_groups(["P Ctrl vs B"], section_template)


class TestEvalComparisonGroupColumns:
    def test_correct_columns_are_selected(self):
        section_template = {
            "comparison_group": True,
            "tag": " vs ",
            "columns": ["P", "A"],
        }
        columns = ["P", "A", "P ex1 vs ex2", "A ex1 vs ex2", "P ex1 vs EX3", "A ex1 vs EX3"]  # fmt: skip
        selected_columns = compiler.eval_comparison_group_columns(columns, section_template, "ex1 vs EX3")  # fmt: skip
        expected_columns = ["P ex1 vs EX3", "A ex1 vs EX3"]
        assert selected_columns == expected_columns

    def test_column_order_of_section_template_is_used(self):
        section_template = {
            "comparison_group": True,
            "tag": " vs ",
            "columns": ["P", "A"],
        }
        columns = ["A ex1 vs ex2", "P ex1 vs ex2"]  # fmt: skip
        selected_columns = compiler.eval_comparison_group_columns(columns, section_template, "ex1 vs ex2")  # fmt: skip
        expected_columns = ["P ex1 vs ex2", "A ex1 vs ex2"]
        assert selected_columns == expected_columns


class TestEvalComparisonGroupHeaders:
    @pytest.fixture(autouse=True)
    def _init_inputs(self):
        self.columns = ["P ex1 vs ex2", "A ex1 vs ex2", "C ex1 vs ex2"]
        self.comparison_group = "ex1 vs ex2"
        self.section_template = {"tag": " vs "}

    def test_by_default_columns_are_headers(self):
        headers = compiler.eval_comparison_group_headers(self.columns, self.section_template, self.comparison_group)
        assert headers == {c: c for c in self.columns}

    def test_that_remove_tag_removes_the_comparison_group(self):
        self.section_template["remove_tag"] = True
        headers = compiler.eval_comparison_group_headers(self.columns, self.section_template, self.comparison_group)
        expected_headers = {"P ex1 vs ex2": "P", "A ex1 vs ex2": "A", "C ex1 vs ex2": "C"}  # fmt: skip
        assert headers == expected_headers

    def test_that_replace_comparison_tag_modifies_the_header(self):
        self.section_template["replace_comparison_tag"] = " / "
        headers = compiler.eval_comparison_group_headers(self.columns, self.section_template, self.comparison_group)
        expected_headers = {
            "P ex1 vs ex2": "P ex1 / ex2",
            "A ex1 vs ex2": "A ex1 / ex2",
            "C ex1 vs ex2": "C ex1 / ex2",
        }
        assert headers == expected_headers


@pytest.mark.parametrize(
    "replace_comparison_tag, expected_supheader",
    [(None, "A vs B"), (True, "A / B")],
)
def test_eval_comparison_group_supheader(replace_comparison_tag, expected_supheader):
    section_template = {"tag": " vs "}
    if replace_comparison_tag is not None:
        section_template["replace_comparison_tag"] = " / "
    supheader = compiler.eval_comparison_group_supheader(section_template, "A vs B")
    assert supheader == expected_supheader


class TestEvalTagSampleHeaders:
    def test_with_remove_tag(self):
        section_template = {"tag": "Tag", "remove_tag": True}
        columns = ["Tag Sample 1", "Tag Sample 2"]
        expected = {"Tag Sample 1": "Sample 1", "Tag Sample 2": "Sample 2"}
        headers = compiler.eval_tag_sample_headers(columns, section_template)
        assert headers == expected

    def test_without_remove_tag(self):
        section_template = {"tag": "Tag", "remove_tag": False}
        columns = ["Tag Sample 1", "Tag Sample 2"]
        expected = {"Tag Sample 1": "Tag Sample 1", "Tag Sample 2": "Tag Sample 2"}
        headers = compiler.eval_tag_sample_headers(columns, section_template)
        assert headers == expected

    def test_without_remove_tag_and_log2_tag(self):
        section_template = {"tag": "Tag", "remove_tag": False, "log2": True}
        columns = ["Tag Sample 1", "Tag Sample 2"]
        expected = {
            "Tag Sample 1": "Tag Sample 1 [log2]",
            "Tag Sample 2": "Tag Sample 2 [log2]",
        }
        headers = compiler.eval_tag_sample_headers(columns, section_template, log2_tag="[log2]")  # fmt: skip
        assert headers == expected

    def test_with_remove_tag_and_log2_tag(self):
        section_template = {"tag": "Tag", "remove_tag": True, "log2": True}
        columns = ["Tag Sample 1", "Tag Sample 2"]
        expected = {
            "Tag Sample 1": "Sample 1",
            "Tag Sample 2": "Sample 2",
        }
        headers = compiler.eval_tag_sample_headers(columns, section_template, log2_tag="[log2]")  # fmt: skip
        assert headers == expected

    def test_empty_log2_tag_does_not_modify_header(self):
        section_template = {"tag": "Tag", "remove_tag": False, "log2": True}
        columns = ["Tag Sample 1", "Tag Sample 2"]
        expected = {
            "Tag Sample 1": "Tag Sample 1",
            "Tag Sample 2": "Tag Sample 2",
        }
        headers = compiler.eval_tag_sample_headers(columns, section_template, log2_tag="")  # fmt: skip
        assert headers == expected


class TestEvalTagSampleSupheader:
    def test_with_log2_tag(self):
        section_template = {"supheader": "Supheader", "log2": True}
        supheader = compiler.eval_tag_sample_supheader(section_template, log2_tag="[log2]")  # fmt: skip
        assert supheader == "Supheader [log2]"

    def test_without_log2_tag(self):
        section_template = {"supheader": "Supheader", "log2": False}
        supheader = compiler.eval_tag_sample_supheader(section_template, log2_tag="[log2]")  # fmt: skip
        assert supheader == "Supheader"

    def test_empty_log2_tag_does_not_modify_supheader(self):
        section_template = {"supheader": "Supheader", "log2": True}
        supheader = compiler.eval_tag_sample_supheader(section_template, log2_tag="")  # fmt: skip
        assert supheader == "Supheader"


class TestEvalColumnFormats:
    @pytest.fixture(autouse=True)
    def _init_inputs(self):
        self.columns = ["Column 1", "Column 2"]
        self.section_template = {"format": "str", "column_format": {"Column 1": "float"}}  # fmt: skip
        self.format_templates = {"str": {"align": "left"}, "float": {"align": "center"}}

    def test_with_only_section_format_specified(self):
        column_formats = compiler.eval_column_formats(self.columns, {"format": "str"}, self.format_templates)
        expected_formats = {
            "Column 1": self.format_templates["str"],
            "Column 2": self.format_templates["str"],
        }
        assert column_formats == expected_formats

    def test_with_section_and_column_format_specified(self):
        column_formats = compiler.eval_column_formats(self.columns, self.section_template, self.format_templates)
        expected_formats = {
            "Column 1": self.format_templates["float"],
            "Column 2": self.format_templates["str"],
        }
        assert column_formats == expected_formats

    def test_with_no_section_or_column_format_specified(self):
        column_formats = compiler.eval_column_formats(
            self.columns, {}, self.format_templates, default_format={"test": "test"}
        )
        expected_formats = {
            "Column 1": {"test": "test"},
            "Column 2": {"test": "test"},
        }
        assert column_formats == expected_formats

    def test_that_each_returned_format_is_a_unique_instance(self):
        column_formats = compiler.eval_column_formats(self.columns, {"format": "str"}, self.format_templates)
        assert column_formats["Column 1"] is not column_formats["Column 2"]
        assert column_formats["Column 1"] == column_formats["Column 2"]


class TestEvalColumnConditionalFormats:
    @pytest.fixture(autouse=True)
    def _init_inputs(self):
        self.columns = ["Column 1", "Column 2"]
        self.section_template = {"column_conditional_format": {"Column 1": "cond_1"}}
        self.conditional_format_templates = {"cond_1": {"type": "2_color_scale"}}

    def test_with_no_column_conditional_format_defined_in_the_section_template(self):
        column_formats = compiler.eval_column_conditional_formats(self.columns, {}, self.conditional_format_templates)
        expected_formats = {"Column 1": {}, "Column 2": {}}
        assert column_formats == expected_formats

    def test_with_column_conditional_format_defined_in_the_section_template(self):
        column_formats = compiler.eval_column_conditional_formats(
            self.columns, self.section_template, self.conditional_format_templates
        )
        expected_formats = {
            "Column 1": self.conditional_format_templates["cond_1"],
            "Column 2": {},
        }
        assert column_formats == expected_formats

    def test_with_no_conditional_defined_in_conditional_format_templates(self):
        column_formats = compiler.eval_column_conditional_formats(self.columns, self.section_template, {})  # fmt: skip
        expected_formats = {"Column 1": {}, "Column 2": {}}
        assert column_formats == expected_formats

    def test_that_each_returned_format_is_a_unique_instance(self):
        self.section_template["column_conditional_format"] = {"Column 1": "cond_1", "Column 2": "cond_1"}  # fmt: skip
        column_formats = compiler.eval_column_conditional_formats(
            self.columns, self.section_template, self.conditional_format_templates
        )
        assert column_formats["Column 1"] is not column_formats["Column 2"]
        assert column_formats["Column 1"] == column_formats["Column 2"]


class TestEvalColumnWidths:
    @pytest.fixture(autouse=True)
    def _init_inputs(self):
        self.columns = ["Column 1", "Column 2"]
        self.section_template = {"width": 70}

    def test_with_section_width_set(self):
        column_widths = compiler.eval_column_widths(self.columns, self.section_template)
        expected_widths = {"Column 1": 70, "Column 2": 70}
        assert column_widths == expected_widths

    def test_with_no_section_width_set(self):
        column_widths = compiler.eval_column_widths(self.columns, {}, default_width=0)
        expected_widths = {"Column 1": 0, "Column 2": 0}
        assert column_widths == expected_widths


class TestEvalHeaderFormats:
    @pytest.fixture(autouse=True)
    def _init_inputs(self):
        self.columns = ["Column 1", "Column 2"]
        self.section_template = {"header_format": {"bold": True}}
        self.format_templates = {"header": {"align": "center"}}

    def test_with_header_format_specified_in_section_and_format_template(self):
        header_formats = compiler.eval_header_formats(self.columns, self.section_template, self.format_templates)
        assert header_formats == {col: {"align": "center", "bold": True} for col in self.columns}  # fmt: skip

    def test_with_header_format_specified_in_section_but_not_in_format_template(self):
        header_formats = compiler.eval_header_formats(self.columns, self.section_template, {})  # fmt: skip
        assert header_formats == {col: {"bold": True} for col in self.columns}

    def test_with_header_format_not_specified_in_section_but_in_format_template(self):
        header_formats = compiler.eval_header_formats(self.columns, {}, self.format_templates)  # fmt: skip
        assert header_formats == {col: {"align": "center"} for col in self.columns}

    def test_with_header_format_not_specified_in_section_and_not_in_format_template(self):  # fmt: skip
        header_formats = compiler.eval_header_formats(self.columns, {}, {})
        assert header_formats == {col: {} for col in self.columns}

    def test_that_header_format_in_section_overwrites_the_header_format_template(self):
        header_formats = compiler.eval_header_formats(self.columns, {"header_format": {"a": 1}}, {"header": {"a": 2}})
        assert header_formats == {col: {"a": 1} for col in self.columns}

    def test_that_each_returned_header_format_is_a_unique_instance(self):
        column_formats = compiler.eval_header_formats(self.columns, self.section_template, self.format_templates)
        assert column_formats["Column 1"] is not column_formats["Column 2"]
        assert column_formats["Column 1"] == column_formats["Column 2"]

    def test_that_original_formats_are_not_overwritten(self):
        original_template_format = self.format_templates["header"].copy()
        original_section_format = self.section_template["header_format"].copy()
        _ = compiler.eval_header_formats(self.columns, self.section_template, self.format_templates)
        assert original_template_format == self.format_templates["header"]
        assert original_section_format == self.section_template["header_format"]


class TestEvalSupHeaderFormat:
    @pytest.fixture(autouse=True)
    def _init_inputs(self):
        self.section_template = {"supheader_format": {"bold": True}}
        self.format_templates = {"supheader": {"align": "center"}}

    def test_with_format_specified_in_section_and_format_template(self):
        sup_format = compiler.eval_supheader_format(self.section_template, self.format_templates)  # fmt: skip
        assert sup_format == {"align": "center", "bold": True}

    def test_with_format_specified_in_section_but_not_in_format_template(self):
        sup_format = compiler.eval_supheader_format(self.section_template, {})
        assert sup_format == {"bold": True}

    def test_with_format_not_specified_in_section_but_in_format_template(self):
        sup_format = compiler.eval_supheader_format({}, self.format_templates)
        assert sup_format == {"align": "center"}

    def test_with_format_not_specified_in_section_and_not_in_format_template(self):
        sup_format = compiler.eval_supheader_format({}, {})
        assert sup_format == {}

    def test_that_format_in_section_overwrites_the_header_format_template(self):
        sup_format = compiler.eval_supheader_format({"supheader_format": {"a": 1}}, {"supheader": {"a": 2}})
        assert sup_format == {"a": 1}

    def test_that_original_formats_are_not_overwritten(self):
        original_template_format = self.format_templates["supheader"].copy()
        original_section_format = self.section_template["supheader_format"].copy()
        _ = compiler.eval_supheader_format(self.section_template, self.format_templates)
        assert original_template_format == self.format_templates["supheader"]
        assert original_section_format == self.section_template["supheader_format"]

    def test_border_true(self):
        sup_format = compiler.eval_supheader_format({"border": True}, {})
        assert sup_format == {"left": compiler.BORDER_TYPE, "right": compiler.BORDER_TYPE}  # fmt: skip


class TestEvalSectionConditionalFormats:
    @pytest.fixture(autouse=True)
    def _init_inputs(self):
        self.section_template = {"conditional_format": "cond_1"}
        self.conditional_format_templates = {"cond_1": {"type": "2_color_scale"}}

    def test_with_no_column_conditional_format_defined_in_the_section_template(self):
        column_formats = compiler.eval_section_conditional_format({}, self.conditional_format_templates)  # fmt: skip
        expected_formats = {}
        assert column_formats == expected_formats

    def test_with_column_conditional_format_defined_in_the_section_template(self):
        column_formats = compiler.eval_section_conditional_format(
            self.section_template, self.conditional_format_templates
        )
        expected_formats = self.conditional_format_templates["cond_1"]
        assert column_formats == expected_formats

    def test_with_no_conditional_defined_in_conditional_format_templates(self):
        column_formats = compiler.eval_section_conditional_format(self.section_template, {})  # fmt: skip
        expected_formats = {}
        assert column_formats == expected_formats


def test_StandardSectionCompiler(table_template, example_table, compiled_standard_section):  # fmt: skip
    section_compiler = compiler.StandardSectionCompiler(table_template)
    section_template = table_template.sections["Standard section 1"].to_dict()
    compiled_section = section_compiler.compile(section_template, example_table)[0]
    for attr in compiled_standard_section.__dataclass_fields__:
        if attr == "data":
            pd.testing.assert_frame_equal(compiled_section.data, compiled_standard_section.data, check_dtype=False)
        else:
            # Include attribute name in a dictionary to get nicer error messages
            compiled_attr = {attr: getattr(compiled_section, attr)}
            expected_section_attr = {attr: getattr(compiled_standard_section, attr)}
            assert compiled_attr == expected_section_attr


def test_TagSectionCompiler(table_template, example_table, compiled_tag_section):
    section_compiler = compiler.TagSectionCompiler(table_template)
    section_template = table_template.sections["Tag section 1"].to_dict()
    compiled_section = section_compiler.compile(section_template, example_table)[0]
    for attr in compiled_tag_section.__dataclass_fields__:
        if attr == "data":
            pd.testing.assert_frame_equal(compiled_section.data, compiled_tag_section.data, check_dtype=False)
        else:
            # Include attribute name in a dictionary to get nicer error messages
            compiled_attr = {attr: getattr(compiled_section, attr)}
            expected_section_attr = {attr: getattr(compiled_tag_section, attr)}
            assert compiled_attr == expected_section_attr


def test_LabelTagSectionCompiler(table_template, example_table, compiled_label_tag_sample_section):  # fmt: skip
    section_compiler = compiler.LabelTagSectionCompiler(table_template)
    section_template = table_template.sections["Label tag section 1"].to_dict()
    compiled_section = section_compiler.compile(section_template, example_table)[0]
    for attr in compiled_label_tag_sample_section.__dataclass_fields__:
        if attr == "data":
            pd.testing.assert_frame_equal(
                compiled_section.data, compiled_label_tag_sample_section.data, check_dtype=False
            )
        else:
            # Include attribute name in a dictionary to get nicer error messages
            compiled_attr = {attr: getattr(compiled_section, attr)}
            expected_section_attr = {attr: getattr(compiled_label_tag_sample_section, attr)}
            assert compiled_attr == expected_section_attr


class TestComparisonSectionCompiler:
    @pytest.fixture(autouse=True)
    def _init_inputs(self, table_template):
        self.table = pd.DataFrame(
            {
                "A column": [],
                "P ex1 vs ex2": [],
                "A ex1 vs ex2": [],
                "P ex1 vs EX3": [],
                "A ex1 vs EX3": [],
            }
        )
        self.section_template = {
            "comparison_group": True,
            "tag": " vs ",
            "columns": ["P", "A"],
            "column_conditional_format": {
                "P": "cond_1",
                "A": "cond_2",
            },
            "remove_tag": True,
            "replace_comparison_tag": " / ",
        }
        self.section_compiler = compiler.ComparisonSectionCompiler(table_template)

    def test_that_two_sections_with_correct_columns_are_generated(self):
        compiled_sections = self.section_compiler.compile(self.section_template, self.table)  # fmt: skip
        assert len(compiled_sections) == 2

        section_1, section_2 = compiled_sections
        assert section_1.data.columns.tolist() == ["P ex1 vs ex2", "A ex1 vs ex2"]
        assert section_2.data.columns.tolist() == ["P ex1 vs EX3", "A ex1 vs EX3"]

    def test_correct_application_of_conditional_formats(self):
        compiled_sections = self.section_compiler.compile(self.section_template, self.table)  # fmt: skip
        expected_column_conditional_formats = {
            "P ex1 vs ex2": {"type": "2_color_scale"},
            "A ex1 vs ex2": {"type": "3_color_scale"},
        }
        observed_column_conditional_formats = compiled_sections[0].column_conditional_formats  # fmt: skip
        assert observed_column_conditional_formats == expected_column_conditional_formats  # fmt: skip

    def test_column_formats_are_applied_by_comparison_type(self, table_template):
        table = pd.DataFrame(columns=["P-value ex1 vs ex2", "Adjusted P-value ex1 vs ex2"])
        section_template = {
            "tag": " vs ",
            "columns": ["P-value", "Adjusted P-value"],
            "column_format": {"Adjusted P-value": "str", "P-value": "float"},
            "column_conditional_format": {"Adjusted P-value": "cond_2", "P-value": "cond_1"},
        }
        compiled_section = self.section_compiler.compile(section_template, table)[0]
        assert compiled_section.column_formats == {
            "P-value ex1 vs ex2": table_template.formats["float"],
            "Adjusted P-value ex1 vs ex2": table_template.formats["str"],
        }
        assert compiled_section.column_conditional_formats == {
            "P-value ex1 vs ex2": table_template.conditional_formats["cond_1"],
            "Adjusted P-value ex1 vs ex2": table_template.conditional_formats["cond_2"],
        }

    def test_without_column_formats_every_column_gets_the_section_format(self, table_template):
        section_template = {"tag": " vs ", "columns": ["P", "A"], "format": "float"}
        compiled_section = self.section_compiler.compile(section_template, self.table)[0]
        assert compiled_section.column_formats == {
            "P ex1 vs ex2": table_template.formats["float"],
            "A ex1 vs ex2": table_template.formats["float"],
        }
        assert compiled_section.column_conditional_formats == {"P ex1 vs ex2": {}, "A ex1 vs ex2": {}}

    def test_compiled_sections_have_correct_headers(self):
        compiled_sections = self.section_compiler.compile(self.section_template, self.table)  # fmt: skip
        expected_headers = {"P ex1 vs ex2": "P", "A ex1 vs ex2": "A"}
        assert compiled_sections[0].headers == expected_headers

    def test_compiled_sections_have_correct_supheader(self):
        compiled_sections = self.section_compiler.compile(self.section_template, self.table)  # fmt: skip
        assert compiled_sections[0].supheader == "ex1 / ex2"
        assert compiled_sections[1].supheader == "ex1 / EX3"


class TestPrepareCompiledSections:
    def test_only_non_empty_sections_are_returned(self, table_template):
        table = pd.DataFrame({"Tag Sample 1": [1], "Tag Sample 2": [1]})
        compiled_sections = compiler.prepare_compiled_sections(table_template, table)
        assert all([not s.data.empty for s in compiled_sections])

    def test_duplicate_columns_are_removed(self, table_template, example_table):
        table_template.sections["Another section"] = TemplateSection({"columns": ["Column 1"]})  # fmt: skip
        compiled_sections = compiler.prepare_compiled_sections(table_template, example_table)  # fmt: skip
        observed_columns = []
        for section in compiled_sections:
            observed_columns.extend(section.data.columns)
        assert len(set(observed_columns)) == len(observed_columns)

    def test_duplicate_columns_are_kept_when_setting_is_false(self, table_template, example_table):  # fmt: skip
        table_template.sections["Another section"] = TemplateSection({"columns": ["Column 1"]})  # fmt: skip
        table_template.settings["remove_duplicate_columns"] = False
        compiled_sections = compiler.prepare_compiled_sections(table_template, example_table)  # fmt: skip
        assert compiled_sections[-1].data.columns.tolist() == ["Column 1"]

    def test_empty_sections_caused_by_removal_of_duplicate_columns_are_not_returned(
        self, table_template, example_table
    ):
        table_template.sections["Another section"] = TemplateSection({"columns": ["Column 1"]})  # fmt: skip
        compiled_sections = compiler.prepare_compiled_sections(table_template, example_table)  # fmt: skip
        assert all([not s.data.empty for s in compiled_sections])

    def test_addition_of_section_with_remaining_columns(self, table_template):
        table = pd.DataFrame({"Column 1": [1], "Another column": [1]})
        table_template.settings["append_remaining_columns"] = True
        compiled_sections = compiler.prepare_compiled_sections(table_template, table)
        assert len(compiled_sections) == 2

    def test_remaining_columns_compile_without_formats_defined_in_template(self):
        template = TableTemplate(
            sections={"S1": {"columns": ["Column 1"]}},
            formats={},
            settings={"append_remaining_columns": True},
        )
        table = pd.DataFrame({"Column 1": [1], "Column 2": [2]})
        compiled_sections = compiler.prepare_compiled_sections(template, table)
        assert len(compiled_sections) == 2
        assert compiled_sections[1].data.columns.tolist() == ["Column 2"]
        assert compiled_sections[1].column_formats == {"Column 2": compiler.REMAINING_COL_FORMAT}
        assert template.formats == {}

    @pytest.mark.parametrize(
        "section, expected",
        [
            ({"columns": ["P a vs b"]}, [False]),
            ({"columns": ["P a vs b"], "hidden": True}, [True]),
            ({"tag": "^P", "hidden": True}, [True]),
            ({"tag": "^P", "labels": ["a vs b"], "hidden": True}, [True]),
            ({"tag": " vs ", "columns": ["P"], "hidden": True}, [True, True]),
        ],
    )
    def test_hidden_hides_every_compiled_section(self, section, expected):
        table = pd.DataFrame(columns=["P a vs b", "P a vs c"])
        compiled_sections = compiler.prepare_compiled_sections(TableTemplate(sections={"S": section}), table)
        assert [s.hide_section for s in compiled_sections] == expected

    @pytest.mark.parametrize(
        "section, expected",
        [
            ({"columns": ["P a vs b", "Q a vs b"]}, [[50, 50]]),
            ({"columns": ["P a vs b", "Q a vs b"], "min_section_width": 150}, [[75, 75]]),
            ({"columns": ["P a vs b", "Q a vs b"], "min_section_width": 80}, [[50, 50]]),
            ({"columns": ["Earlier", "P a vs b"], "min_section_width": 150}, [[150]]),
            ({"tag": "^P", "min_section_width": 150}, [[75, 75]]),
            ({"tag": "^P", "labels": ["a vs b"], "min_section_width": 150}, [[150]]),
            ({"tag": " vs ", "columns": ["P", "Q"], "min_section_width": 90}, [[50, 50], [90]]),
            ({"tag": "", "column_width": {"P a vs b": 100}, "min_section_width": 400}, [[200, 100, 100]]),
            ({"tag": "^[PQ]", "width": 0, "min_section_width": 150}, [[50, 50, 50]]),
        ],
    )
    def test_min_section_width_widens_the_remaining_columns_in_proportion(self, section, expected):
        template = TableTemplate(
            sections={"First": {"columns": ["Earlier"]}, "S": section}, settings={"column_width": 50}
        )
        table = pd.DataFrame(columns=["Earlier", "P a vs b", "Q a vs b", "P a vs c"])
        compiled_sections = compiler.prepare_compiled_sections(template, table)
        assert [list(s.column_widths.values()) for s in compiled_sections] == [[50], *expected]

    @pytest.mark.parametrize(
        "section, expected",
        [
            ({"columns": ["P a vs b", "Q a vs b"], "column_width": {"Q a vs b": 0}}, [[70, 0]]),
            ({"tag": "a vs b", "column_width": {"Q a vs b": 90}}, [[70, 90]]),
            ({"tag": "^P", "labels": ["a vs b", "a vs c"], "column_width": {"P a vs c": 90}}, [[70, 90]]),
            ({"tag": " vs ", "columns": ["P", "Q"], "column_width": {"P": 90}}, [[90, 70], [90]]),
        ],
    )
    def test_column_width_overrides_the_section_width(self, section, expected):
        template = TableTemplate(sections={"S": {**section, "width": 70}})
        table = pd.DataFrame(columns=["P a vs b", "Q a vs b", "P a vs c"])
        compiled_sections = compiler.prepare_compiled_sections(template, table)
        assert [list(s.column_widths.values()) for s in compiled_sections] == expected

    @pytest.mark.parametrize(
        "border, remove_duplicates, earlier_columns, expected_borders",
        [
            (True, True, ["A", "D"], {"B": (2, None), "C": (None, 2)}),
            (True, True, ["A", "B", "D"], {"C": (2, 2)}),
            (True, False, ["A", "D"], {"A": (2, None), "B": (None, None), "C": (None, None), "D": (None, 2)}),
            (False, True, ["A", "D"], {"B": (None, None), "C": (None, None)}),
        ],
    )
    def test_borders_are_added_to_the_first_and_last_remaining_column(
        self, border, remove_duplicates, earlier_columns, expected_borders
    ):
        table_template = TableTemplate(
            sections={
                "Earlier section": {"columns": earlier_columns},
                "Border section": {"columns": ["A", "B", "C", "D"]} | ({"border": True} if border else {}),
            },
            settings={"remove_duplicate_columns": remove_duplicates},
        )
        table = pd.DataFrame(columns=["A", "B", "C", "D"])
        section = compiler.prepare_compiled_sections(table_template, table)[1]
        for formats in (section.column_formats, section.header_formats):
            assert {c: (f.get("left"), f.get("right")) for c, f in formats.items()} == expected_borders

    @pytest.mark.parametrize(
        "section_params, format_name",
        [
            ({"columns": ["Column 1"], "format": "missing_fmt"}, "missing_fmt"),
            ({"columns": ["Column 1"], "column_format": {"Column 1": "missing_fmt"}}, "missing_fmt"),
            ({"columns": ["Column 1"], "conditional_format": "missing_cond"}, "missing_cond"),
            ({"columns": ["Column 1"], "column_conditional_format": {"Column 1": "missing_cond"}}, "missing_cond"),
            ({"tag": " vs ", "columns": ["P"], "column_format": {"P": "missing_fmt"}}, "missing_fmt"),
        ],
    )
    def test_warns_about_undefined_format_names(self, section_params, format_name):
        template = TableTemplate(sections={"My section": section_params})
        table = pd.DataFrame({"Column 1": [1], "P ex1 vs ex2": [1], "P ex1 vs ex3": [2]})
        with pytest.warns(TemplateWarning, match="My section") as record:
            compiler.prepare_compiled_sections(template, table)
        assert len(record) == 1
        assert format_name in str(record[0].message)

    @pytest.mark.parametrize("settings, num_warnings", [({}, 1), ({"write_supheader": False}, 0)])
    def test_warns_about_a_supheader_only_if_write_supheader_is_not_set(self, settings, num_warnings):
        with warnings.catch_warnings(record=True) as record:
            warnings.simplefilter("always")
            template = TableTemplate(sections={"S": {"columns": ["A"], "supheader": "Title"}}, settings=settings)
            assert not record
            compiler.prepare_compiled_sections(template, pd.DataFrame({"A": [1]}))
        assert ["sections.S.supheader" in str(warning.message) for warning in record] == [True] * num_warnings

    def test_warns_once_per_section_and_undefined_format_even_if_section_matches_no_columns(self):
        template = TableTemplate(
            sections={
                "Matched": {"columns": ["Column 1"]},
                "Unmatched": {
                    "columns": ["Missing"],
                    "format": "missing_fmt",
                    "column_format": {"Missing": "missing_fmt"},
                },
            }
        )
        table = pd.DataFrame({"Column 1": [1]})
        with pytest.warns(TemplateWarning, match="Unmatched") as record:
            compiler.prepare_compiled_sections(template, table)
        assert len(record) == 1
        assert "missing_fmt" in str(record[0].message)

    @pytest.mark.parametrize(
        "sections, append_remaining, expected_match",
        [
            ({"S1": {"columns": ["Missing 1"]}, "S2": {"tag": "^Missing"}}, False, "2 sections"),
            ({"S1": {"columns": ["Missing 1"]}, "S2": {"tag": "^Missing"}}, True, "2 sections"),
            ({}, False, "no sections"),
        ],
    )
    def test_warns_when_no_template_section_matches_any_column(self, sections, append_remaining, expected_match):
        template = TableTemplate(
            sections=sections,
            settings={"append_remaining_columns": append_remaining},
        )
        table = pd.DataFrame({"Other": [1]})
        with pytest.warns(TemplateWarning, match=expected_match) as record:
            compiled = compiler.prepare_compiled_sections(template, table)
        assert len(record) == 1
        assert len(compiled) == (1 if append_remaining else 0)

    def test_template_without_sections_that_appends_all_columns_does_not_warn(self):
        template = TableTemplate(settings={"append_remaining_columns": True})
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            compiled = compiler.prepare_compiled_sections(template, pd.DataFrame({"Other": [1]}))
        assert len(compiled) == 1

    def test_non_string_column_names_raise_type_error_naming_them(self):
        template = TableTemplate(sections={"All": {"tag": "^."}})
        table = pd.DataFrame({"A": [1], 1: [2], 2.5: [3]})
        with pytest.raises(TypeError, match=r"1, 2\.5.*astype\(str\)"):
            compiler.prepare_compiled_sections(template, table)

    @pytest.mark.parametrize("append_remaining, raises", [(True, True), (False, False)])
    def test_timezone_aware_datetimes_raise_type_error_only_in_selected_columns(self, append_remaining, raises):
        template = TableTemplate(
            sections={"S1": {"columns": ["A"]}}, settings={"append_remaining_columns": append_remaining}
        )
        table = pd.DataFrame({"A": [1], "Date": pd.to_datetime(["2026-01-01"]).tz_localize("UTC")})
        if not raises:
            assert compiler.prepare_compiled_sections(template, table)[0].data.columns.tolist() == ["A"]
            return
        with pytest.raises(TypeError, match=r"'Date'.*tz_localize\(None\)"):
            compiler.prepare_compiled_sections(template, table)

    @pytest.mark.parametrize(
        "section, columns, match",
        [
            ({"tag": "^Intensity", "remove_tag": True}, ["Intensity", "Intensity A"], "empty header"),
            ({"tag": "(LFQ )?Intensity", "remove_tag": True}, ["Intensity A", "LFQ Intensity A"], "header 'A'"),
            (
                {"tag": " vs ", "columns": ["P-value", ""], "remove_tag": True},
                ["P-value x vs y", "x vs y"],
                "empty header",
            ),
            (
                {"tag": " vs ", "columns": ["P-value", "P-value."], "remove_tag": True},
                ["P-value x vs y", "P-value. x vs y"],
                "header 'P-value'",
            ),
        ],
    )
    def test_warns_about_empty_or_duplicate_headers_within_a_section(self, section, columns, match):
        template = TableTemplate(sections={"S1": section})
        table = pd.DataFrame({column: [1] for column in columns})
        with pytest.warns(TemplateWarning, match=match) as record:
            compiler.prepare_compiled_sections(template, table)
        assert len(record) == 1

    @pytest.mark.parametrize(
        "sections, columns",
        [
            ({"S1": {"tag": " vs ", "columns": ["P-value"], "remove_tag": True}}, ["P-value x vs y", "P-value x vs z"]),
            (
                {
                    "S1": {"tag": "^Intensity", "remove_tag": True, "supheader": "Intensity"},
                    "S2": {"tag": "^LFQ", "remove_tag": True, "supheader": "LFQ"},
                },
                ["Intensity A", "LFQ A"],
            ),
        ],
    )
    def test_identical_headers_in_separate_sections_do_not_warn(self, sections, columns):
        template = TableTemplate(sections=sections, settings={"write_supheader": True})
        table = pd.DataFrame({column: [1] for column in columns})
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            compiled_sections = compiler.prepare_compiled_sections(template, table)
        assert len(compiled_sections) == 2

    def test_warns_once_per_section_about_negative_values_with_log2(self):
        template = TableTemplate(
            sections={
                "First": {"tag": "^A", "log2": True},
                "Second": {"tag": "^(A|B)", "labels": ["", "1", "2"], "log2": True},
            }
        )
        table = pd.DataFrame({"A": [-1.0, 2.0], "B1": [-2, 1], "B2": [np.nan, -np.inf]})
        with pytest.warns(TemplateWarning, match="negative") as record:
            compiler.prepare_compiled_sections(template, table)
        first, second = [str(warning.message) for warning in record]
        assert "'First'" in first and "'A'" in first
        assert "'Second'" in second and "'B1', 'B2'" in second and "'A'" not in second

    @pytest.mark.parametrize("log2, values", [(True, [0.0, np.nan, 4.0]), (False, [-1.0, -np.inf, 4.0])])
    def test_zeros_and_values_without_log2_do_not_warn(self, log2, values):
        template = TableTemplate(sections={"S1": {"tag": "^A", "log2": log2}})
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            compiler.prepare_compiled_sections(template, pd.DataFrame({"A": values}))

    @pytest.mark.parametrize(
        "section, text_columns",
        [
            ({"tag": "^A", "conditional_format": "scale"}, ["A x vs y", "A x vs z"]),
            ({"tag": "^A", "column_conditional_format": {"A x vs y": "scale"}}, ["A x vs y"]),
            ({"tag": "^A", "labels": ["x vs y"], "conditional_format": "scale"}, ["A x vs y"]),
            ({"columns": ["A x vs y"], "column_conditional_format": {"A x vs y": "scale"}}, ["A x vs y"]),
            ({"tag": " vs ", "columns": ["A", "B"], "conditional_format": "scale"}, ["A x vs y", "A x vs z"]),
            ({"tag": " vs ", "columns": ["A"], "column_conditional_format": {"A": "scale"}}, ["A x vs y", "A x vs z"]),
        ],
    )
    def test_warns_once_per_section_about_conditional_formats_on_text(self, section, text_columns):
        template = TableTemplate(sections={"S1": section}, conditional_formats={"scale": {"type": "2_color_scale"}})
        table = pd.DataFrame(
            {"A x vs y": ["1,5", None], "A x vs z": ["n.d.", "2"], "B x vs y": [1, 2], "B x vs z": [1, 2]}
        )
        with pytest.warns(TemplateWarning, match="'S1'.*text") as record:
            compiler.prepare_compiled_sections(template, table)
        assert len(record) == 1
        assert f" {', '.join(map(repr, text_columns))}, but" in str(record[0].message)

    @pytest.mark.parametrize(
        "section, values",
        [
            ({"columns": ["A"], "conditional_format": "scale"}, ["Name", "Name"]),
            ({"tag": "^A"}, ["1,5", "2,5"]),
            ({"tag": "^A", "conditional_format": "scale"}, ["n.d.", 1.5]),
            ({"tag": "^A", "conditional_format": "scale"}, pd.to_datetime(["2026-01-01", None])),
            ({"tag": "^A", "conditional_format": "scale"}, [True, False]),
            ({"tag": "^A", "conditional_format": "scale"}, [None, ""]),
        ],
        ids=["standard section", "no conditional format", "mixed", "dates", "booleans", "empty"],
    )
    def test_conditional_formats_that_can_have_an_effect_do_not_warn(self, section, values):
        template = TableTemplate(sections={"S1": section}, conditional_formats={"scale": {"type": "2_color_scale"}})
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            compiler.prepare_compiled_sections(template, pd.DataFrame({"A": values}))

    def test_unsupported_conditional_format_on_text_does_not_warn_again(self):
        with pytest.warns(TemplateWarning):
            template = TableTemplate(
                sections={"S1": {"tag": "^A", "conditional_format": "rule"}},
                conditional_formats={"rule": {"type": "duplicate"}},
            )
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            compiler.prepare_compiled_sections(template, pd.DataFrame({"A": ["x", "y"]}))

    @pytest.mark.parametrize(
        "index",
        [
            pd.Index([1, 2], name="ID"),
            pd.MultiIndex.from_tuples([("a", 1), ("b", 2)]),
            pd.Index(["a", "b"]),
        ],
        ids=["named", "MultiIndex", "string"],
    )
    def test_warns_about_an_index_that_is_not_written(self, index):
        template = TableTemplate(sections={"S1": {"columns": ["A"]}})
        with pytest.warns(UserWarning, match=r"reset_index\(\)"):
            compiler.prepare_compiled_sections(template, pd.DataFrame({"A": [1, 2]}, index=index))

    @pytest.mark.parametrize("mask", [None, [True, False, True]], ids=["RangeIndex", "filtered"])
    def test_unnamed_integer_index_does_not_warn(self, mask):
        template = TableTemplate(sections={"S1": {"columns": ["A"]}})
        table = pd.DataFrame({"A": [1, 2, 3]})
        if mask is not None:
            table = table[mask]
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            compiler.prepare_compiled_sections(template, table)

    def test_invalid_nested_edits_raise_one_template_error_naming_each_path(self, table_template, example_table):
        table_template.sections["Standard section 1"]["columns"].append(1)
        table_template.sections["Label tag section 1"]["labels"].append(2)
        with pytest.raises(TemplateError) as excinfo:
            compiler.prepare_compiled_sections(table_template, example_table)
        assert "sections.Standard section 1.columns.3" in str(excinfo.value)
        assert "sections.Label tag section 1.labels.1" in str(excinfo.value)

    def test_warnings_of_the_template_check_are_not_repeated(self):
        with pytest.warns(TemplateWarning):
            template = TableTemplate(
                sections={"S1": {"columns": ["A"], "header_format": {"not_a_property": 1}}},
                formats={"unused": {"not_a_property": 1}},
            )
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            compiler.prepare_compiled_sections(template, pd.DataFrame({"A": [1]}))


class TestMatchColumns:
    @pytest.mark.parametrize(
        "section, columns, expected_matched, expected_unmatched",
        [
            ({"columns": ["B", "Missing", "A"]}, ["A", "B"], [("B", "B"), ("A", "A")], ["Missing"]),
            ({"tag": "^Int", "remove_tag": True}, ["Int A", "Int B"], [("Int A", "A"), ("Int B", "B")], []),
            ({"tag": "^Int", "log2": True}, ["Int A"], [("Int A", "Int A [log2]")], []),
            ({"tag": "^Int"}, ["LFQ A"], [], []),
            (
                {"tag": "Int|LFQ", "labels": ["B", "C", "A"], "remove_tag": True},
                ["Int A", "LFQ A", "Int B"],
                [("Int B", "B"), ("Int A", "A"), ("LFQ A", "A")],
                ["C"],
            ),
            (
                {"tag": " vs ", "columns": ["P", "Q", "FC"], "remove_tag": True},
                ["P a vs b", "P a vs c", "FC a vs c"],
                [("P a vs b", "P"), ("P a vs c", "P"), ("FC a vs c", "FC")],
                ["Q", "FC", "Q"],
            ),
            (
                {"tag": " vs ", "columns": ["P"], "replace_comparison_tag": " / "},
                ["P a vs b"],
                [("P a vs b", "P a / b")],
                [],
            ),
        ],
    )
    def test_matches_columns_of_each_section_kind(self, section, columns, expected_matched, expected_unmatched):
        settings = {"log2_tag": "[log2]"}
        template = TableTemplate(sections={"S": section}, settings=settings)
        # The columns of a table without rows have the data type object.
        match = compiler.match_columns(pd.DataFrame(columns=columns), template).sections[0]
        assert [(column.name, column.header) for column in match.matched] == expected_matched
        assert [column.name for column in match.unmatched] == expected_unmatched

    def test_section_kind_is_named(self):
        sections = {
            "S": {"columns": ["A"]},
            "T": {"tag": "A"},
            "L": {"tag": "A", "labels": ["B"]},
            "C": {"tag": "A", "columns": ["B"]},
        }
        match = compiler.match_columns(pd.DataFrame(columns=["A"]), TableTemplate(sections=sections))
        kinds = ["standard section", "tag section", "label tag section", "comparison section"]
        assert [section.kind for section in match.sections] == kinds

    @pytest.mark.parametrize(
        "columns, expected",
        [
            (["P-value a vs b", "Adj. P-value a vs b", "P-value a vs c"], [("Adj. P-value", "a vs c")]),
            (["P-value a vs b", "Adj. P-value a vs b"], []),
            (["a vs b Adj. P-value", "a vs b P-value"], []),
            (["P-value"], [("P-value", ""), ("Adj. P-value", "")]),
        ],
    )
    def test_unmatched_columns_name_the_comparison(self, columns, expected):
        section = {"tag": " vs ", "columns": ["P-value", "Adj. P-value"]}
        match = compiler.match_columns(pd.DataFrame(columns=columns), TableTemplate(sections={"S": section}))
        assert [(column.name, column.comparison) for column in match.sections[0].unmatched] == expected

    @pytest.mark.parametrize(
        "remove_duplicates, expected_matched, expected_taken",
        [(True, [], [compiler.TakenColumn("Int A", "First")]), (False, ["Int A"], [])],
    )
    @pytest.mark.parametrize("section", [{"columns": ["Int A"]}, {"tag": "^Int", "column_format": {"Int A": "int"}}])
    def test_column_of_an_earlier_section_is_taken(self, section, remove_duplicates, expected_matched, expected_taken):
        template = TableTemplate(
            sections={"First": {"columns": ["Int A"]}, "Second": section},
            settings={"remove_duplicate_columns": remove_duplicates},
        )
        second = compiler.match_columns(pd.DataFrame(columns=["Int A"]), template).section("Second")
        assert [column.name for column in second.matched] == expected_matched
        assert list(second.taken) == expected_taken
        assert second.unmatched == ()
        assert second.unused_keys == ()

    @pytest.mark.parametrize("write_supheader", [True, False])
    @pytest.mark.parametrize(
        "section, expected",
        [
            ({"tag": "^P", "log2": True, "supheader": "Values"}, ["Values [log2]", "Values [log2]"]),
            ({"tag": " vs ", "columns": ["P"], "replace_comparison_tag": " / "}, ["a / b", "a / c"]),
        ],
    )
    def test_supheader_is_the_written_one(self, section, expected, write_supheader):
        settings = {"write_supheader": write_supheader, "log2_tag": "[log2]"}
        template = TableTemplate(sections={"S": section}, settings=settings)
        match = compiler.match_columns(pd.DataFrame(columns=["P a vs b", "P a vs c"]), template)
        supheaders = [column.supheader for column in match.sections[0].matched]
        assert supheaders == (expected if write_supheader else ["", ""])

    @pytest.mark.parametrize(
        "selection, expected",
        [
            ({"tag": "^Int"}, [("column_format", "B"), ("column_conditional_format", "Int C"), ("column_width", "D")]),
            (
                {"tag": "^Int", "labels": ["A"]},
                [("column_format", "B"), ("column_conditional_format", "Int C"), ("column_width", "D")],
            ),
            ({"columns": ["Int A", "B", "Int C", "D"]}, []),
        ],
    )
    def test_unused_keys_are_listed_for_tag_and_label_tag_sections(self, selection, expected):
        parameters = {
            "column_format": {"Int A": "x", "B": "x"},
            "column_conditional_format": {"Int C": "y"},
            "column_width": {"D": 90},
        }
        template = TableTemplate(sections={"S": {**selection, **parameters}})
        match = compiler.match_columns(pd.DataFrame(columns=["Int A", "B"]), template)
        assert [(key.parameter, key.name) for key in match.sections[0].unused_keys] == expected

    @pytest.mark.parametrize("append", [True, False])
    def test_remaining_columns_are_unused(self, append):
        template = TableTemplate(sections={"S": {"columns": ["B"]}}, settings={"append_remaining_columns": append})
        match = compiler.match_columns(pd.DataFrame(columns=["C", "B", "A"]), template)
        assert match.unused_columns == ("C", "A")
        assert match.unused_columns_appended is append
        assert len(match.sections) == 1

    def test_unknown_section_name_raises_key_error_with_the_known_names(self):
        match = compiler.match_columns(pd.DataFrame(columns=["A"]), TableTemplate(sections={"Known": {"tag": "A"}}))
        with pytest.raises(KeyError, match="Known"):
            match.section("Unknown")

    def test_text_explains_each_missing_column(self):
        template = TableTemplate(
            sections={
                "ids": {"columns": ["Protein ID", "Gene"]},
                "typo": {"tag": "^Itensity"},
                "taken": {"tag": "^Gene", "column_format": {"Gen": "str"}},
                "samples": {"tag": "^Int", "labels": ["A", "B"], "supheader": "Intensity"},
                "stats": {"tag": " vs ", "columns": ["P", "FC"], "remove_tag": True},
            },
            settings={"write_supheader": True, "append_remaining_columns": True},
        )
        table = pd.DataFrame(columns=["Protein IDs", "Gene", "Int A", "P a vs b", "FC a vs c", "P a vs c", "Extra"])
        assert str(compiler.match_columns(table, template)).splitlines() == [
            "Section ids (standard section): 1 column",
            "  Gene -> Gene",
            "  Not in the table: Protein ID (did you mean 'Protein IDs'?)",
            "Section typo (tag section): 0 columns (no column matches the tag '^Itensity')",
            "Section taken (tag section): 0 columns (its columns are already in an earlier section)",
            "  Already in section ids: Gene",
            "  No effect: column_format of 'Gen', which is not a column of the section",
            "Section samples (label tag section): 1 column",
            "  Supheader 'Intensity':",
            "    Int A -> Int A",
            "  Not in the table: B",
            "Section stats (comparison section): 3 columns",
            "  Supheader 'a vs b':",
            "    P a vs b -> P",
            "  Supheader 'a vs c':",
            "    P a vs c -> P",
            "    FC a vs c -> FC",
            "  Not in the table: FC (comparison 'a vs b')",
            "Template columns not in the table: 3",
            "  Section ids: 'Protein ID' (did you mean 'Protein IDs'?)",
            "  Section samples: 'B'",
            "  Section stats, comparison 'a vs b': 'FC'",
            "Empty sections: 2 of 5: 'typo', 'taken'",
            "Not in any section: 2 table columns, appended as hidden columns: 'Protein IDs', 'Extra'",
        ]

    def test_text_has_no_line_for_missing_columns_if_none_is_missing(self):
        match = compiler.match_columns(pd.DataFrame(columns=["A"]), TableTemplate(sections={"S": {"columns": ["A"]}}))
        assert "not in the table" not in str(match)

    @pytest.mark.parametrize(
        "section, columns, missing",
        [
            ({"columns": ["ID", "Gone"]}, [], "'Gone'"),
            ({"tag": "^Int", "labels": ["A", "B"]}, ["Int A"], "'B'"),
            ({"tag": " vs ", "columns": ["P", "FC"]}, ["P a vs b", "FC a vs b", "P a vs c"], "'a vs c': 'FC'"),
            ({"tag": "^Gone"}, [], "'^Gone'"),
            ({"columns": ["ID"]}, ["Unused"], None),
            ({"tag": "^ID"}, [], None),
        ],
    )
    def test_match_is_complete_if_every_section_finds_all_its_columns(self, section, columns, missing):
        template = TableTemplate(sections={"First": {"columns": ["ID"]}, "Second": section, "Last": {"tag": "^ID"}})
        match = compiler.match_columns(pd.DataFrame(columns=["ID", *columns]), template)
        assert match.is_complete is (missing is None)
        assert match.section("First").is_complete is True
        assert match.section("Second").is_complete is (missing is None)
        assert match.section("Last").is_complete is True
        text = compiler.format_incomplete_match(match)
        assert (missing or "") in text
        assert ("Second" in text) is (missing is not None)
        assert "Last" not in text

    def test_incomplete_match_names_missing_columns_and_empty_sections(self):
        template = TableTemplate(sections={"ids": {"columns": ["ID", "Gone"]}, "typo": {"tag": "^Itensity"}})
        match = compiler.match_columns(pd.DataFrame(columns=["ID"]), template)
        text = compiler.format_incomplete_match(match)
        assert "'Gone'" in text
        assert "'^Itensity'" in text

    def test_missing_columns_are_all_named(self):
        names = [f"Missing {i}" for i in range(6)]
        match = compiler.match_columns(pd.DataFrame(columns=["A"]), TableTemplate(sections={"S": {"columns": names}}))
        text = compiler.format_missing_columns(match)
        assert all(repr(name) in text for name in names)

    @pytest.mark.parametrize("count, is_shortened", [(5, False), (6, True)])
    def test_text_says_where_the_shortened_unused_columns_are(self, count, is_shortened):
        table = pd.DataFrame(columns=["A", *(f"Extra {i}" for i in range(count))])
        match = compiler.match_columns(table, TableTemplate(sections={"S": {"columns": ["A"]}}))
        text = str(match)
        assert ("`unused_columns`" in text) is is_shortened
        assert "--json" not in text

    @pytest.mark.parametrize(
        "section, reason",
        [
            ({"columns": ["Gone"]}, "none of its columns is in the table"),
            ({"columns": []}, "its list of columns is empty"),
            ({"columns": ["ID", "Gone"]}, "not in the table or already in an earlier section"),
            ({"tag": r"^\d+ Int"}, r"the tag '^\d+ Int'"),
            ({"tag": "^Int", "labels": ["A"]}, "the tag '^Int' and one of the labels"),
            ({"tag": " vs ", "columns": ["P"]}, "the tag ' vs ' and one of the entries"),
        ],
    )
    def test_text_explains_each_empty_section(self, section, reason):
        template = TableTemplate(sections={"First": {"columns": ["ID"]}, "Empty": section})
        match = compiler.match_columns(pd.DataFrame(columns=["ID"]), template)
        assert reason in str(match.section("Empty")).splitlines()[0]

    @pytest.mark.parametrize(
        "section, expected",
        [
            ({"columns": ["Protein ID"]}, ("Protein IDs",)),
            ({"tag": "^Prot", "labels": ["Protein ID"]}, ()),
            ({"tag": " vs ", "columns": ["Protein ID"]}, ()),
        ],
    )
    def test_similar_columns_are_suggested_only_for_standard_sections(self, section, expected):
        table = pd.DataFrame(columns=["Protein IDs", "Unrelated"])
        match = compiler.match_columns(table, TableTemplate(sections={"S": section}))
        assert match.sections[0].unmatched == (compiler.UnmatchedColumn("Protein ID", expected),)

    def test_poor_suggestions_are_left_out(self):
        table = pd.DataFrame(columns=["Protein name", "Length"])
        match = compiler.match_columns(table, TableTemplate(sections={"S": {"columns": ["Protein Length"]}}))
        assert match.sections[0].unmatched == (compiler.UnmatchedColumn("Protein Length"),)

    def test_agrees_with_the_compiled_sections(self, table_template, example_table):
        compiled_sections = compiler.prepare_compiled_sections(table_template, example_table)
        match = compiler.match_columns(example_table, table_template)
        assert [(c.name, c.header) for s in match.sections for c in s.matched] == [
            (column, s.headers[column]) for s in compiled_sections for column in s.data.columns
        ]

    def test_emits_no_warnings_where_compiling_warns(self):
        template = TableTemplate(sections={"S": {"columns": ["Missing"], "format": "undefined"}})
        table = pd.DataFrame({"A": [1]}, index=pd.Index([1], name="ID"))
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            compiler.match_columns(table, template)

    def test_invalid_nested_edit_raises_template_error(self, table_template, example_table):
        table_template.sections["Standard section 1"]["columns"].append(1)
        with pytest.raises(TemplateError, match=r"sections\.Standard section 1\.columns\.3"):
            compiler.match_columns(example_table, table_template)

    def test_non_string_column_names_raise_type_error(self, table_template):
        with pytest.raises(TypeError, match=r"astype\(str\)"):
            compiler.match_columns(pd.DataFrame({1: [1]}), table_template)


class TestCompileSection:
    def test_correctly_compiled_sections(
        self,
        table_template,
        example_table,
        compiled_standard_section,
        compiled_tag_section,
        compiled_label_tag_sample_section,
    ):
        compiled_sections = compiler.compile_sections(table_template, example_table)
        expected_sections = [
            compiled_standard_section,
            compiled_tag_section,
            compiled_label_tag_sample_section,
        ]
        for name, expected_section in zip(table_template.sections, expected_sections, strict=True):
            expected_section.template_section = name
        for compiled_section, expected_section in zip(compiled_sections, expected_sections, strict=True):  # fmt: skip
            for attr in expected_section.__dataclass_fields__:
                if attr == "data":
                    pd.testing.assert_frame_equal(compiled_section.data, expected_section.data, check_dtype=False)
                else:
                    # Include attribute name in a dictionary to get nicer error messages
                    compiled_attr = {attr: getattr(compiled_section, attr)}
                    expected_section_attr = {attr: getattr(expected_section, attr)}
                    assert compiled_attr == expected_section_attr

    def test_invalid_sections_are_not_compiled(self, table_template, example_table):
        table_template.sections = {"invalid": {"columns": ["Column 1", "Column 2"]}}
        table_template.sections["invalid"].category = compiler.SectionCategory.UNKNOWN
        compiled_sections = compiler.compile_sections(table_template, example_table)
        assert len(compiled_sections) == 0

    @pytest.mark.parametrize(
        "section, columns, match",
        [
            ({"columns": ["A", "B", "A"]}, ["A", "B"], "section 'S' lists columns more than once.*: 'A'"),
            ({"columns": ["A"]}, ["A", "A"], "table has several columns.*section 'S' selects: 'A'"),
            ({"tag": "^A"}, ["A", "A"], "table has several columns.*section 'S' selects: 'A'"),
            ({"tag": "^A", "labels": ["1"]}, ["A 1", "A 1"], "table has several columns.*section 'S' selects: 'A 1'"),
            (
                {"tag": " vs ", "columns": ["FC"]},
                ["FC a vs b", "FC a vs b"],
                "table has several columns.*section 'S' selects: 'FC a vs b'",
            ),
        ],
        ids=["section list", "standard", "tag", "label tag", "comparison"],
    )
    def test_repeated_columns_raise_value_error_that_names_their_origin(self, section, columns, match):
        table = pd.DataFrame([range(len(columns))], columns=columns)
        with pytest.raises(ValueError, match=match):
            compiler.compile_sections(TableTemplate(sections={"S": section}), table)

    def test_repeated_table_columns_that_no_section_selects_are_accepted(self):
        table = pd.DataFrame([[1, 2, 3]], columns=["A", "B", "B"])
        sections = compiler.compile_sections(TableTemplate(sections={"S": {"columns": ["A"]}}), table)
        assert sections[0].data.columns.tolist() == ["A"]

    @pytest.mark.parametrize("labels", [{}, {"labels": ["1", "2", "3"]}], ids=["tag", "label tag"])
    def test_log2_on_text_raises_value_error_that_names_section_and_columns(self, labels):
        table = pd.DataFrame({"A 1": ["x"], "A 2": [1.0], "A 3": ["y"]})
        template = TableTemplate(sections={"S": {"tag": "^A", "log2": True, **labels}})
        with pytest.raises(ValueError, match="section 'S' uses 'log2'.*: 'A 1', 'A 3'"):
            compiler.compile_sections(template, table)


class TestCompileRemaininColumnSection:
    def test_correct_columns_selected_for_section(self, table_template, example_table, compiled_standard_section):
        compiled_section = compiler.compile_remaining_column_section(
            table_template, [compiled_standard_section], example_table
        )
        expected_columns = [c for c in example_table if c not in compiled_standard_section.data]
        assert not compiled_standard_section.data.columns.empty
        assert compiled_section.data.columns.tolist() == expected_columns

    def test_empty_section_returned_when_no_remaining_columns(
        self, table_template, example_table, compiled_standard_section
    ):
        example_table = example_table[compiled_standard_section.data.columns]
        compiled_section = compiler.compile_remaining_column_section(
            table_template, [compiled_standard_section], example_table
        )
        assert compiled_section.data.empty

    def test_uses_template_column_width_setting(self, table_template, example_table):
        table_template.settings["column_width"] = 42
        compiled_section = compiler.compile_remaining_column_section(table_template, [], example_table)
        assert compiled_section.column_widths == dict.fromkeys(example_table, 42)

    def test_template_formats_unchanged_when_compile_raises(self, table_template):
        original_formats = dict(table_template.formats)
        table = pd.DataFrame([[1, 2]], columns=["Dup", "Dup"])
        with pytest.raises(ValueError, match="table has several columns.*'Dup'"):
            compiler.compile_remaining_column_section(table_template, [], table)
        assert dict(table_template.formats) == original_formats


class TestPruneCompiledSections:
    def test_duplicate_columns_removed_from_latter_sections(self):
        sections = [
            compiler.CompiledSection(data=pd.DataFrame(columns=["C1", "C2"])),
            compiler.CompiledSection(data=pd.DataFrame(columns=["C1", "C3"])),
            compiler.CompiledSection(data=pd.DataFrame(columns=["C1", "C4"])),
        ]
        compiler.prune_compiled_sections(sections)
        assert sections[0].data.columns.tolist() == ["C1", "C2"]
        assert sections[1].data.columns.tolist() == ["C3"]
        assert sections[2].data.columns.tolist() == ["C4"]

    def test_removal_of_all_columns_from_a_section_returns_an_empty_section(self):
        sections = [
            compiler.CompiledSection(data=pd.DataFrame(columns=["C1", "C2"])),
            compiler.CompiledSection(data=pd.DataFrame(columns=["C1", "C2"])),
        ]
        compiler.prune_compiled_sections(sections)
        assert sections[0].data.columns.tolist() == ["C1", "C2"]
        assert sections[1].data.columns.tolist() == []

    def test_unique_columns_not_removed(self):
        sections = [
            compiler.CompiledSection(data=pd.DataFrame(columns=["C1", "C2"])),
            compiler.CompiledSection(data=pd.DataFrame(columns=["C3", "C4"])),
        ]
        compiler.prune_compiled_sections(sections)
        for section in sections:
            assert len(section.data.columns) == 2
            assert len(sections[1].column_formats) == 2
            assert len(sections[1].column_conditional_formats) == 2
            assert len(sections[1].column_widths) == 2
            assert len(sections[1].headers) == 2
            assert len(sections[1].header_formats) == 2

    def test_column_removed_from_all_section_parameters(self):
        sections = [
            compiler.CompiledSection(data=pd.DataFrame(columns=["C1", "C2"])),
            compiler.CompiledSection(data=pd.DataFrame(columns=["C1", "C3"])),
        ]
        compiler.prune_compiled_sections(sections)
        assert sections[1].data.columns.tolist() == ["C3"]
        assert list(sections[1].column_formats) == ["C3"]
        assert list(sections[1].column_conditional_formats) == ["C3"]
        assert list(sections[1].column_widths) == ["C3"]
        assert list(sections[1].headers) == ["C3"]
        assert list(sections[1].header_formats) == ["C3"]


def test_remove_empty_compiled_sections():
    sections = [
        compiler.CompiledSection(data=pd.DataFrame({"C1": [1]})),
        compiler.CompiledSection(data=pd.DataFrame({})),
        compiler.CompiledSection(data=pd.DataFrame({"C2": [1]})),
    ]
    filtered_sections = compiler.remove_empty_compiled_sections(sections)
    assert all([not s.data.empty for s in filtered_sections])


def test_remove_empty_compiled_sections_keeps_sections_without_rows():
    sections = [
        compiler.CompiledSection(data=pd.DataFrame({"C1": []})),
        compiler.CompiledSection(data=pd.DataFrame({})),
    ]
    filtered_sections = compiler.remove_empty_compiled_sections(sections)
    assert [list(s.data.columns) for s in filtered_sections] == [["C1"]]
