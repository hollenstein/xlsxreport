import zipfile
from decimal import Decimal
from io import BytesIO

import openpyxl
import pandas as pd
import pytest
from xlsxwriter import Workbook as Workbook

import xlsxreport.compiler as compiler
import xlsxreport.writer as writer
from xlsxreport.exceptions import TemplateWarning
from xlsxreport.schemas import (
    CONDITIONAL_FORMAT_PARAMETERS,
    CONDITIONAL_FORMAT_TYPES,
    FORMAT_PROPERTIES,
    SPECIAL_FORMATS,
)
from xlsxreport.validate import check_template


class ExcelWriteReadTestManager:
    """Helper class for writing an excel file with `xlsxwriter` to buffer and reading it
    from the buffer with `openpyxl`.

    Note that for writing rows and columns xlsxwriter is zero indexed whereas pyopenxl
    is one indexed.
    """

    def __init__(self):
        self.buffer = None
        self.loaded_workbook = None
        self.loaded_worksheet = None

    def __enter__(self):
        self.buffer = BytesIO()
        self.workbook = Workbook(self.buffer)
        self.worksheet_name = "Worksheet"
        self.worksheet = self.workbook.add_worksheet(self.worksheet_name)
        return self

    def __exit__(self, exc_type, exc_value, traceback):
        self.workbook.close()
        self._load_excel_from_buffer()

    def _load_excel_from_buffer(self):
        if self.buffer is None:
            raise Exception("Buffer is not initialized")
        self.loaded_workbook = openpyxl.load_workbook(self.buffer)
        self.loaded_worksheet = self.loaded_workbook[self.worksheet_name]


@pytest.fixture()
def compiled_section() -> compiler.CompiledSection:
    section = compiler.CompiledSection(
        data=pd.DataFrame({"Column 1": [1, 2, 3], "Column 2": ["A", "B", "C"]}),
        column_widths={"Column 1": 10, "Column 2": 10},
    )
    return section


class TestSectionWriter_WriteSections:
    """Tests for SectionWriter.write_section():
    - Test that multiple sections are written with correct column and row positions
    - Test that supheader, header and row heights are set with correct values and on
    correct coordinates
    - Test that freeze panes is applied to the correct coordinates
    - Test that auto filter is applied to the correct coordinates
    """

    @pytest.fixture(autouse=True)
    def _init_compiled_sections(self):
        section_1 = compiler.CompiledSection(
            data=pd.DataFrame({"Column 1": [1, 2, 3], "Column 2": ["A", "B", "C"]}),
        )
        section_2 = compiler.CompiledSection(
            data=pd.DataFrame({"Column 3": [1, 2, 3], "Column 4": ["A", "B", "C"]}),
        )
        self.headers = list(section_1.headers) + list(section_2.headers)
        self.compiled_sections = [section_1, section_2]
        self.col_num = 4
        self.row_num = 3
        self.column_values = []
        for section in self.compiled_sections:
            self.column_values.extend([section.data[c].tolist() for c in section.data.columns])  # fmt: skip

    @pytest.mark.parametrize("start_row", [0, 2, 10])
    def test_all_section_headers_correctly_written_with_different_start_rows(self, start_row):  # fmt: skip
        with ExcelWriteReadTestManager() as excel_manager:
            section_writer = writer.SectionWriter(excel_manager.workbook)
            section_writer.write_sections(
                excel_manager.worksheet,
                self.compiled_sections,
                settings={"write_supheader": False},
                start_row=start_row,
            )
        sheet = excel_manager.loaded_worksheet
        assert [cell.value for cell in list(sheet.rows)[start_row]] == self.headers

    @pytest.mark.parametrize("as_generator", [False, True])
    def test_all_section_values_are_written_to_the_correct_position(self, as_generator):
        sections = (section for section in self.compiled_sections) if as_generator else self.compiled_sections
        with ExcelWriteReadTestManager() as excel_manager:
            section_writer = writer.SectionWriter(excel_manager.workbook)
            section_writer.write_sections(
                excel_manager.worksheet,
                sections,
                settings={"write_supheader": False},
            )
        sheet_columns = list(excel_manager.loaded_worksheet.columns)
        for column_cells, column_values in zip(sheet_columns, self.column_values, strict=True):
            value_cells = column_cells[1:]  # without header cell
            assert [cell.value for cell in value_cells] == column_values

    @pytest.mark.parametrize("start_col", [0, 2, 10])
    def test_start_column_correctly_applied(self, start_col):
        with ExcelWriteReadTestManager() as excel_manager:
            section_writer = writer.SectionWriter(excel_manager.workbook)
            section_writer.write_sections(excel_manager.worksheet, self.compiled_sections, start_column=start_col)
        sheet = excel_manager.loaded_worksheet
        for empty_column in list(sheet.columns)[:start_col]:
            assert all([cell.value is None for cell in empty_column])
        assert len(list(sheet.columns)) == self.col_num + start_col

    @pytest.mark.parametrize("write_supheader, start_row", [(True, 0), (True, 2), (False, 0), (False, 2)])
    def test_start_row_and_supheader_correctly_applied(self, write_supheader, start_row):
        with ExcelWriteReadTestManager() as excel_manager:
            section_writer = writer.SectionWriter(excel_manager.workbook)
            section_writer.write_sections(
                excel_manager.worksheet,
                self.compiled_sections,
                settings={"write_supheader": write_supheader},
                start_row=start_row,
            )
        sheet_rows = list(excel_manager.loaded_worksheet.rows)
        header_row = start_row + int(write_supheader)
        assert [cell.value for cell in sheet_rows[header_row]] == self.headers

    def test_keeps_hidden_width_and_collapses_following_column(self):
        hidden_1 = compiler.CompiledSection(
            data=pd.DataFrame({"H1": [1], "H2": [2]}),
            column_widths={"H1": 45, "H2": 45},
            hide_section=True,
        )
        hidden_2 = compiler.CompiledSection(
            data=pd.DataFrame({"H3": [3]}),
            column_widths={"H3": 70},
            hide_section=True,
        )
        visible = compiler.CompiledSection(
            data=pd.DataFrame({"V1": [4], "V2": [5]}),
            column_widths={"V1": 100, "V2": 100},
        )
        trailing_hidden = compiler.CompiledSection(
            data=pd.DataFrame({"H4": [6]}),
            column_widths={"H4": 45},
            hide_section=True,
        )
        with ExcelWriteReadTestManager() as excel_manager:
            writer.SectionWriter(excel_manager.workbook).write_sections(
                excel_manager.worksheet, [hidden_1, hidden_2, visible, trailing_hidden]
            )
        dims = excel_manager.loaded_worksheet.column_dimensions
        assert (dims["A"].min, dims["A"].max, dims["A"].hidden, dims["A"].outline_level, dims["A"].collapsed) == (
            1,
            2,
            True,
            1,
            False,
        )
        assert dims["A"].width == pytest.approx(6.42578125)
        assert (dims["C"].hidden, dims["C"].outline_level, dims["C"].collapsed) == (True, 1, False)
        assert dims["C"].width == pytest.approx(10.0)
        assert (dims["D"].hidden, dims["D"].outline_level, dims["D"].collapsed) == (False, 0, True)
        assert dims["D"].width == pytest.approx(14.28515625)
        assert (dims["E"].hidden, dims["E"].outline_level, dims["E"].collapsed) == (False, 0, False)
        assert (dims["F"].hidden, dims["F"].outline_level, dims["F"].collapsed) == (True, 1, False)
        assert dims["F"].width == pytest.approx(6.42578125)
        assert (dims["G"].hidden, dims["G"].outline_level, dims["G"].collapsed) == (False, 0, True)
        assert dims["G"].width == pytest.approx(9.140625)


class TestSectionWriter_WriteColumn_Integration:
    """Integration test for writing columns with SectionWriter._write_column."""

    @pytest.fixture(autouse=True)
    def _init_section_writer_with_write_column(self):
        # Note that xlsxwriter is zero indexed whereas pyopenxl is one indexed
        row, column = 2, 2
        with ExcelWriteReadTestManager() as excel_manager:
            section_writer = writer.SectionWriter(excel_manager.workbook)
            section_writer._write_column(
                excel_manager.worksheet,
                row=row - 1,
                column=column - 1,
                header="Header",
                values=[1, 2, "3"],
                header_format={"bold": True, "bottom": 2},
                values_format={"align": "center", "num_format": "0.00"},
                conditional_format={"type": "2_color_scale"},
                column_width=10000,
            )
        self.worksheet = excel_manager.loaded_worksheet
        self.written_column = list(self.worksheet.columns)[1]

    def test_column_is_written_to_correct_position(self):
        columns = list(self.worksheet.columns)
        empty_col_position = 0
        written_col_position = 1
        assert all([cell.value is None for cell in columns[empty_col_position]])
        assert any([cell.value is None for cell in columns[written_col_position]])

    def test_correct_column_values_written(self):
        column_values = [cell.value for cell in self.written_column]
        assert column_values == [None, "Header", 1, 2, "3"]

    def test_header_format_is_applied(self):
        header_cell = self.worksheet.cell(row=2, column=2)
        assert header_cell.font.bold is True
        assert header_cell.border.bottom.style == "medium"

    def test_column_format_is_applied(self):
        column_cells = self.written_column[2:]  # without empty and header cell
        assert all([cell.alignment.horizontal == "center" for cell in column_cells])
        assert all([cell.number_format == "0.00" for cell in column_cells])

    def test_set_correct_column_width(self):
        # xlsxwriter sets column width in pixel units, whereas openpyxl sets width in
        # some kind of "unit" format. So we set the width to a high number and check if
        # the column width in "units" is smaller or bigger than 100.
        empty_col_width = self.worksheet.column_dimensions["A"].width
        written_col_width = self.worksheet.column_dimensions["B"].width
        assert empty_col_width < 100
        assert written_col_width > 100

    def test_conditional_format_applied_to_correct_area(self):
        conditional_format_one = list(self.worksheet.conditional_formatting)[0]
        cell_ranges = list(conditional_format_one.cells.ranges)
        assert cell_ranges[0].top == [(3, 2)]
        assert cell_ranges[0].bottom == [(5, 2)]


class TestSectionWriter_WriteColumn:
    @pytest.mark.parametrize("values, conditional_format", [([1, 2], {}), ([], {"type": "2_color_scale"})])
    def test_no_conditional_format_without_format_or_values(self, values, conditional_format):
        with ExcelWriteReadTestManager() as excel_manager:
            writer.SectionWriter(excel_manager.workbook)._write_column(
                excel_manager.worksheet,
                row=0,
                column=0,
                header="Header",
                values=values,
                header_format={},
                values_format={},
                conditional_format=conditional_format,
                column_width=10,
            )
        assert len(list(excel_manager.loaded_worksheet.conditional_formatting)) == 0


class TestSectionWriter_WriteSupheader_Integration:
    """Integration test for writing supheaders with SectionWriter._write_supheader."""

    def _create_worksheet_with_section_writer_and_write_supheader(
        self,
        row: int = 1,
        column: int = 1,
        num_columns: int = 1,
        supheader="Supheader",  # fmt: skip
    ):
        """Creates an xlsxwriter.workbook, an xlsxwriter.worksheet and a SectionWriter.
        After using the SectionWriter to write a supheader to the worksheet, it is then
        safed to a buffer and loaded with openpyxl. The loaded worksheet is returned.

        Note that row and column are specified as one indexed, whereas xlsxwriter is
        zero indexed.
        """
        with ExcelWriteReadTestManager() as excel_manager:
            section_writer = writer.SectionWriter(excel_manager.workbook)
            section_writer._write_supheader(
                worksheet=excel_manager.worksheet,
                row=row - 1,
                column=column - 1,
                num_columns=num_columns,
                supheader=supheader,
                supheader_format={"bold": True},
            )
        return excel_manager.loaded_worksheet

    @pytest.mark.parametrize("row, column", [(1, 2), (2, 1), (5, 10)])
    def test_supheader_written_to_correct_position(self, row, column):
        worksheet = self._create_worksheet_with_section_writer_and_write_supheader(row, column)  # fmt: skip
        assert worksheet.cell(row=row, column=column).value == "Supheader"

    def test_supheader_format_is_applied(self):
        worksheet = self._create_worksheet_with_section_writer_and_write_supheader()
        assert worksheet.cell(row=1, column=1).font.bold is True

    @pytest.mark.parametrize("num_columns", [2, 4, 10])
    def test_supheader_cell_is_merged(self, num_columns):
        worksheet = self._create_worksheet_with_section_writer_and_write_supheader(num_columns=num_columns)  # fmt: skip
        # Note that the cell ranges are not be equally sorted in different openpyxl versions
        cell_ranges = list(worksheet.merged_cells.ranges)
        merged_cells = list(cell_ranges[0].cells)
        assert merged_cells == [(1, i) for i in range(1, num_columns + 1)]

    def test_no_merge_applied_when_written_with_only_one_column(self):
        worksheet = self._create_worksheet_with_section_writer_and_write_supheader(num_columns=1)  # fmt: skip
        assert len(worksheet.merged_cells.ranges) == 0
        assert worksheet.cell(row=1, column=1).value == "Supheader"

    def test_no_merge_applied_when_no_supheader_specified(self):
        worksheet = self._create_worksheet_with_section_writer_and_write_supheader(num_columns=2, supheader="")
        assert len(worksheet.merged_cells.ranges) == 0


class TestSectionWriter_WriteSection_Integration:
    """Integration test for writing sections with SectionWriter._write_section."""

    def _create_worksheet_with_section_writer_and_write_section(self, compiled_section, write_supheader):
        """Creates an xlsxwriter.workbook, an xlsxwriter.worksheet and a SectionWriter.
        After using the SectionWriter to write a section to the worksheet, it is then
        safed to a buffer and loaded with openpyxl. The loaded worksheet is returned.

        Note that row and column are specified as one indexed, whereas xlsxwriter is
        zero indexed.
        """
        with ExcelWriteReadTestManager() as excel_manager:
            section_writer = writer.SectionWriter(excel_manager.workbook)
            section_writer._write_section(
                excel_manager.worksheet,
                compiled_section,
                start_row=0,
                start_column=0,
                write_supheader=write_supheader,
            )
        return excel_manager.loaded_worksheet

    @pytest.mark.parametrize("write_supheader", [True, False])
    def test_correct_number_of_columns_written(self, compiled_section, write_supheader):
        worksheet = self._create_worksheet_with_section_writer_and_write_section(
            compiled_section, write_supheader=write_supheader
        )
        assert len(list(worksheet.columns)) == compiled_section.data.shape[1]

    @pytest.mark.parametrize("write_supheader, num_headers", [(True, 2), (False, 1)])
    def test_correct_number_of_rows_written(self, compiled_section, write_supheader, num_headers):  # fmt: skip
        worksheet = self._create_worksheet_with_section_writer_and_write_section(
            compiled_section, write_supheader=write_supheader
        )
        for column in worksheet.columns:
            assert len(column) == compiled_section.data.shape[0] + num_headers

    @pytest.mark.parametrize("write_supheader", [True, False])
    def test_supheader_correctly_added_or_ommitted(self, compiled_section, write_supheader):  # fmt: skip
        compiled_section.supheader = "A supheader name"
        worksheet = self._create_worksheet_with_section_writer_and_write_section(
            compiled_section, write_supheader=write_supheader
        )
        # Note that xlsxwriter is zero indexed whereas pyopenxl is one indexed.
        if write_supheader:
            assert worksheet.cell(row=1, column=1).value == compiled_section.supheader
        else:
            assert worksheet.cell(row=1, column=1).value != compiled_section.supheader


class TestSectionWriter_WriteSection:
    def _write_section(self, compiled_section, write_supheader=True):
        with ExcelWriteReadTestManager() as excel_manager:
            writer.SectionWriter(excel_manager.workbook)._write_section(
                excel_manager.worksheet, compiled_section, 0, 0, write_supheader
            )
        return excel_manager.loaded_worksheet

    @pytest.mark.parametrize("write_supheader, expected_range", [(True, "A3:B5"), (False, "A2:B4")])
    def test_section_conditional_format_covers_the_values(self, compiled_section, write_supheader, expected_range):
        compiled_section.section_conditional_format = {"type": "2_color_scale"}
        worksheet = self._write_section(compiled_section, write_supheader)
        assert [str(cf.sqref) for cf in worksheet.conditional_formatting] == [expected_range]

    @pytest.mark.parametrize("conditional_format, num_rows", [({}, 3), ({"type": "2_color_scale"}, 0)])
    def test_no_section_conditional_format_without_format_or_rows(self, compiled_section, conditional_format, num_rows):
        compiled_section.data = compiled_section.data.iloc[:num_rows]
        compiled_section.section_conditional_format = conditional_format
        worksheet = self._write_section(compiled_section)
        assert len(list(worksheet.conditional_formatting)) == 0

    @pytest.mark.parametrize("hide_section", [True, False])
    def test_hide_section_hides_and_groups_the_columns(self, compiled_section, hide_section):
        compiled_section.hide_section = hide_section
        worksheet = self._write_section(compiled_section)
        dimension = worksheet.column_dimensions["A"]
        assert (dimension.min, dimension.max) == (1, 2)
        assert (dimension.hidden, dimension.outline_level, dimension.collapsed) == (
            (True, 1, False) if hide_section else (False, 0, False)
        )
        assert dimension.width > 0


class TestSectionWriter_CellValues:
    def _write(self, data, **kwargs):
        section = compiler.CompiledSection(data=data, column_formats={c: {"num_format": "0.00"} for c in data})
        with ExcelWriteReadTestManager() as excel_manager:
            writer.SectionWriter(excel_manager.workbook).write_sections(excel_manager.worksheet, [section], **kwargs)
        return excel_manager.loaded_worksheet

    @pytest.mark.parametrize("text", ["=1+1", "http://example.com", "mailto:a@b.org", "{=SUM(A1:A2)}", "@value"])
    def test_text_is_written_as_text(self, text):
        worksheet = self._write(pd.DataFrame({"Column": [text]}))
        assert (worksheet["A2"].value, worksheet["A2"].data_type, worksheet["A2"].hyperlink) == (text, "s", None)

    def test_missing_value_is_a_blank_cell_with_the_column_format(self):
        worksheet = self._write(pd.DataFrame({"Column": ["", "a"]}))
        assert (worksheet["A2"].value, worksheet["A2"].number_format) == (None, "0.00")

    @pytest.mark.parametrize("text", ["a" * 32_767, "\U0001f600" * 16_383 + "a"], ids=["ascii", "emoji"])
    def test_string_at_the_excel_limit_is_written_in_full(self, text):
        worksheet = self._write(pd.DataFrame({"Column": [text, "a"]}))
        assert [worksheet["A2"].value, worksheet["A3"].value] == [text, "a"]

    @pytest.mark.parametrize("text", ["a" * 32_768, "\U0001f600" * 16_384], ids=["ascii", "emoji"])
    def test_too_long_string_raises_value_error(self, text):
        with pytest.raises(ValueError, match=r"A3.*'Column'.*'Worksheet'.*32,768"):
            self._write(pd.DataFrame({"Column": ["a", text]}))

    def test_infinite_numbers_are_written_as_text(self):
        worksheet = self._write(
            pd.DataFrame({"Column": pd.Series([float("inf"), Decimal("-Infinity")], dtype="object")})
        )
        assert [worksheet["A2"].value, worksheet["A3"].value] == ["inf", "-inf"]

    @pytest.mark.parametrize(
        "value, match",
        [
            ([1, 2], "'list'"),
            (pd.Timestamp("2026-01-01 12:00", tz="Europe/Vienna"), "timezone"),
        ],
        ids=["list", "timezone"],
    )
    def test_value_of_unsupported_type_raises_type_error_naming_the_column(self, value, match):
        with pytest.raises(TypeError, match=rf"A2.*'Column'.*'Worksheet'.*{match}"):
            self._write(pd.DataFrame({"Column": pd.Series([value], dtype="object")}))

    @pytest.mark.parametrize(
        "start_row, start_column, fits, named",
        [
            (writer.EXCEL_MAX_ROWS - 3, 0, True, ""),
            (writer.EXCEL_MAX_ROWS - 2, 0, False, "'Worksheet'"),
            (0, writer.EXCEL_MAX_COLUMNS - 2, True, ""),
            (0, writer.EXCEL_MAX_COLUMNS - 1, False, "'Worksheet'.*'Column 2'"),
        ],
    )
    def test_table_beyond_the_sheet_limits_raises_value_error_before_writing(
        self, start_row, start_column, fits, named
    ):
        data = pd.DataFrame({"Column 1": [1, 2], "Column 2": [3, 4]})
        if fits:
            self._write(data, start_row=start_row, start_column=start_column)
            return
        with pytest.raises(ValueError, match=named):
            with ExcelWriteReadTestManager() as excel_manager:
                section_writer = writer.SectionWriter(excel_manager.workbook)
                section = compiler.CompiledSection(data=data)
                section_writer.write_sections(
                    excel_manager.worksheet, [section], start_row=start_row, start_column=start_column
                )
        assert excel_manager.loaded_worksheet.calculate_dimension() == "A1:A1"
        assert excel_manager.loaded_worksheet["A1"].value is None

    def test_supheader_and_header_starting_with_equals_sign_are_written_as_text(self):
        section = compiler.CompiledSection(
            data=pd.DataFrame({"Column 1": [1], "Column 2": [2]}),
            headers={"Column 1": "=H1", "Column 2": "=H2"},
            supheader="=S",
        )
        with ExcelWriteReadTestManager() as excel_manager:
            writer.SectionWriter(excel_manager.workbook).write_sections(
                excel_manager.worksheet, [section], settings={"write_supheader": True}
            )
        worksheet = excel_manager.loaded_worksheet
        assert [(cell.value, cell.data_type) for cell in worksheet[1][:1] + worksheet[2]] == [
            ("=S", "s"),
            ("=H1", "s"),
            ("=H2", "s"),
        ]
        assert [str(cell_range) for cell_range in worksheet.merged_cells.ranges] == ["A1:B1"]


class TestSectionWriter_GetXlsxFormat:
    @pytest.fixture(autouse=True)
    def _init_section_writer(self):
        self.writer = writer.SectionWriter(Workbook())
        self.format_description = {"bold": True, "font_color": "#FF0000"}

    def test_xlsx_format_with_correct_properties_is_written(self):
        buffer = BytesIO()
        workbook = Workbook(buffer)
        xlsx_format = writer.SectionWriter(workbook).get_xlsx_format(self.format_description)
        workbook.add_worksheet().write("A1", "value", xlsx_format)
        workbook.close()

        cell = openpyxl.load_workbook(buffer).active["A1"]
        assert cell.font.b is True
        assert cell.font.color.rgb == "FFFF0000"

    def test_multiple_calls_return_same_object(self):
        xlsx_format_1 = self.writer.get_xlsx_format(self.format_description)
        xlsx_format_2 = self.writer.get_xlsx_format(self.format_description)
        assert xlsx_format_1 is xlsx_format_2

    def test_an_invalid_format_warns(self):
        with pytest.warns(TemplateWarning):
            self.writer.get_xlsx_format({"invalid_key": True})


class TestHashableFromDictionary:
    @pytest.mark.parametrize("dictionary", [{"A": 1, "C": 2, "B": 1}, {"B": 1, "A": 1, "C": 2}])
    def test_different_key_order_creates_same_hashable(self, dictionary):
        expected_hash = writer._hashable_from_dict({"A": 1, "B": 1, "C": 2})
        assert writer._hashable_from_dict(dictionary) == expected_hash

    def test_different_dict_values_create_different_hashable(self):
        hashable_1 = writer._hashable_from_dict({"A": 1})
        hashable_2 = writer._hashable_from_dict({"A": 2})
        assert hashable_1 != hashable_2


def write_format(description: dict) -> tuple:
    with ExcelWriteReadTestManager() as excel_manager:
        excel_manager.worksheet.write(0, 0, 1, excel_manager.workbook.add_format(description))
    cell = excel_manager.loaded_worksheet["A1"]
    parts = (cell.number_format, cell.font, cell.alignment, cell.fill, cell.border)
    return tuple(repr(part) for part in parts)


def write_conditional_format(description: dict) -> str:
    with ExcelWriteReadTestManager() as excel_manager:
        assert excel_manager.worksheet.conditional_format("A1:A3", description) == 0
    # openpyxl drops the Excel 2010 parameters of data bars, so read the XML instead.
    with zipfile.ZipFile(excel_manager.buffer) as archive:
        return archive.read("xl/worksheets/sheet1.xml").decode()


def without(description: dict, name: str) -> dict:
    return {key: value for key, value in description.items() if key != name}


CONDITIONAL_FORMAT_CASES = [
    (rule_type, name)
    for name, rules in CONDITIONAL_FORMAT_PARAMETERS.items()
    for rule_type in rules["meta"].get("rule_types", CONDITIONAL_FORMAT_TYPES)
    if name != "type"
]


class TestDescribedFormats:
    """Check that xlsxwriter still works as `xlsxreport reference` describes it."""

    @pytest.mark.parametrize("name", FORMAT_PROPERTIES)
    def test_example_of_format_property_changes_the_written_cell(self, name):
        example = FORMAT_PROPERTIES[name]["meta"]["example"]
        assert write_format(example) != write_format(without(example, name))

    @pytest.mark.parametrize("name", [name for name, rules in FORMAT_PROPERTIES.items() if "allowed" in rules])
    def test_allowed_values_of_format_property_give_different_cells(self, name):
        allowed = FORMAT_PROPERTIES[name]["allowed"]
        assert len({write_format({name: value}) for value in allowed}) == len(allowed)

    @pytest.mark.parametrize("name", [name for name, rules in FORMAT_PROPERTIES.items() if "default" in rules])
    def test_default_of_format_property_does_not_change_the_cell(self, name):
        assert write_format({name: FORMAT_PROPERTIES[name]["default"]}) == write_format({})

    def test_fill_needs_only_one_of_both_colors(self):
        color = "#d9e2f3"
        assert write_format({"bg_color": color}) == write_format({"fg_color": color})
        with ExcelWriteReadTestManager() as excel_manager:
            both = excel_manager.workbook.add_format({"bg_color": color, "fg_color": color})
            excel_manager.worksheet.write(0, 0, 1, both)
        assert excel_manager.loaded_worksheet["A1"].fill.fill_type is None

    @pytest.mark.parametrize("rule_type, name", CONDITIONAL_FORMAT_CASES)
    def test_example_of_conditional_format_parameter_changes_the_rule(self, rule_type, name):
        rule = {"type": rule_type, **CONDITIONAL_FORMAT_PARAMETERS[name]["meta"]["example"]}
        assert write_conditional_format(rule) != write_conditional_format(without(rule, name))

    @pytest.mark.parametrize(
        "rule_type, name",
        [case for case in CONDITIONAL_FORMAT_CASES if "allowed" in CONDITIONAL_FORMAT_PARAMETERS[case[1]]],
    )
    def test_allowed_values_of_conditional_format_parameter_give_different_rules(self, rule_type, name):
        allowed = CONDITIONAL_FORMAT_PARAMETERS[name]["allowed"]
        assert len({write_conditional_format({"type": rule_type, name: value}) for value in allowed}) == len(allowed)

    @pytest.mark.parametrize(
        "rule_type, name",
        [case for case in CONDITIONAL_FORMAT_CASES if "default" in CONDITIONAL_FORMAT_PARAMETERS[case[1]]],
    )
    def test_default_of_conditional_format_parameter_does_not_change_the_rule(self, rule_type, name):
        rule = {"type": rule_type, name: CONDITIONAL_FORMAT_PARAMETERS[name]["default"]}
        if name == "bar_negative_color":  # any value turns on the Excel 2010 style
            rule["data_bar_2010"] = True
        assert write_conditional_format(rule) == write_conditional_format(without(rule, name))

    def test_examples_pass_the_template_check(self):
        document = {"formats": {}, "conditional_formats": {}}
        for rules in SPECIAL_FORMATS.values():
            document["formats"].update(rules["meta"]["example"])
        for name, rules in FORMAT_PROPERTIES.items():
            document["formats"][name] = rules["meta"]["example"]
        for rules in CONDITIONAL_FORMAT_TYPES.values():
            document["conditional_formats"].update(rules["meta"]["example"])
        for rule_type, name in CONDITIONAL_FORMAT_CASES:
            rule = {"type": rule_type, **CONDITIONAL_FORMAT_PARAMETERS[name]["meta"]["example"]}
            document["conditional_formats"][f"{rule_type} {name}"] = rule
        assert check_template(document) == []
