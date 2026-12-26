import copy
import warnings

import pytest
import yaml

from xlsxreport.exceptions import TemplateError, TemplateWarning
from xlsxreport.schemas import DEFAULT_SETTINGS
from xlsxreport.template.section import SectionCategory, TemplateSection
from xlsxreport.template.sections import TableTemplateSections
from xlsxreport.template.settings import TableTemplateSettings
from xlsxreport.template.template import TableTemplate
from xlsxreport.validate import IssueLevel, check_template


@pytest.fixture()
def default_template():
    return {
        "sections": {
            "section_1": {
                "format": "str",
                "width": 70,
                "columns": ["Column 1", "Column 2"],
                "column_format": {"Column 1": "int"},
                "column_conditional_format": {"Column 1": "conditional"},
            },
            "section_2": {"columns": ["Column 3"]},
            "section_3": {"tag": "Intensity", "log2": True, "supheader_format": {"bold": True}},
        },
        "formats": {
            "int": {"align": "center", "num_format": "0"},
            "str": {"align": "left", "num_format": "0"},
            "header": {"bold": True, "align": "center"},
        },
        "conditional_formats": {
            "conditional": {
                "type": "2_color_scale",
                "min_color": "#ffffbf",
                "max_color": "#f25540",
            }
        },
        "settings": {"header_height": 95, "column_width": 45},
    }


@pytest.fixture()
def default_template_path(tmp_path, default_template):
    file_path = tmp_path / "temp_template.yaml"
    with open(file_path, "w", encoding="utf-8") as file:
        yaml.safe_dump(default_template, file, version=(1, 2))
    return file_path


def create_yaml_from_string(tmp_path, content: str = ""):
    file_path = tmp_path / "temp_template.yaml"
    with open(file_path, "w", encoding="utf-8") as file:
        file.write(content)
    return file_path


def build_template(tmp_path, constructor: str, document: dict) -> TableTemplate:
    if constructor == "load":
        return TableTemplate.load(create_yaml_from_string(tmp_path, yaml.safe_dump(document)))
    if constructor == "from_dict":
        return TableTemplate.from_dict(document)
    if constructor == "from_yaml":
        return TableTemplate.from_yaml(yaml.safe_dump(document))
    return TableTemplate(**document)


class TestTableTemplate:
    def test_to_dict_returns_correct_template_document(self, default_template):
        template = TableTemplate(
            sections=default_template["sections"],
            formats=default_template["formats"],
            conditional_formats=default_template["conditional_formats"],
            settings=default_template["settings"],
        )
        assert template.to_dict() == default_template

    def test_from_dict_to_dict_roundtrip(self, default_template):
        template = TableTemplate.from_dict(default_template)
        assert template.to_dict() == default_template

    def test_from_yaml_to_dict_roundtrip(self, default_template):
        template = TableTemplate.from_yaml(yaml.safe_dump(default_template))
        assert template.to_dict() == default_template

    def test_from_yaml_with_a_file_path_raises_type_error(self, default_template_path):
        with pytest.raises(TypeError, match="load"):
            TableTemplate.from_yaml(default_template_path)

    @pytest.mark.parametrize(
        "section",
        [{"columns": ["Column 1"], "border": None}, {"tag": "Intensity", "log2": None}],
    )
    def test_empty_boolean_section_parameter_still_loads(self, section):
        assert "section_1" in TableTemplate.from_dict({"sections": {"section_1": section}}).sections

    def test_load_imports_all_sections_properly(self, default_template_path, default_template):  # fmt: skip
        template = TableTemplate.load(default_template_path)
        assert template.to_dict() == default_template

    def test_template_identical_after_load_save_reload(self, default_template_path, tmp_path):  # fmt: skip
        template = TableTemplate.load(default_template_path)
        saved_template_path = tmp_path / "template_save.yaml"
        template.save(saved_template_path)
        loaded_template = TableTemplate.load(saved_template_path)
        assert template.to_dict() == loaded_template.to_dict()

    def test_init_raises_value_error_when_invalid_parameters_are_passed(self):
        with pytest.raises(ValueError):
            _ = TableTemplate(sections="not a dictionary")

    def test_from_dict_with_invalid_template_document_raises_value_error(self):
        with pytest.raises(ValueError):
            _ = TableTemplate.from_dict({"sections": "not a dictionary"})

    @pytest.mark.parametrize(
        "content",
        [
            '"Parser error',
            "sections: [unclosed",
            "sections:\n  A: \x00\n",
            "sections:\n  A: 2026-02-30\n",
            "",
            "['not a', 'dictrionary']",
            "sections: not a dictionary",
            "sections: {}\nsections: {}\n",
            "sections:\n  A:\n    columns: [1]\n",
            "sections:\n  A:\n    columns: [a]\n    log_2: true\n",
            "sections:\n  A:\n    columns: [a]\n    log2: true\n",
            "sections:\n  A:\n    columns: [a]\n    labels: [x]\n",
            "sections:\n  A:\n    tag: ' ('\n",
            "formats:\n  bold: yes\n",
            "settings:\n  freeze_cols: two\n  column_width: -1\n",
        ],
    )
    @pytest.mark.parametrize("constructor", ["load", "from_yaml"])
    def test_yaml_constructors_raise_template_error_listing_every_error_of_check_template(
        self, content, tmp_path, constructor
    ):
        yaml_path = create_yaml_from_string(tmp_path, content)
        errors = [issue for issue in check_template(yaml_path) if issue.level is IssueLevel.ERROR]
        with pytest.raises(TemplateError) as error_info:
            if constructor == "load":
                TableTemplate.load(yaml_path)
            else:
                TableTemplate.from_yaml(content)
        assert errors
        assert all(error.message in str(error_info.value) for error in errors)
        assert error_info.value.issues == tuple(errors)

    @pytest.mark.parametrize("constructor", ["load", "from_yaml", "from_dict", "init"])
    def test_constructors_warn_about_an_unknown_setting(self, tmp_path, constructor):
        with pytest.warns(TemplateWarning, match="freeze_colz"):
            build_template(tmp_path, constructor, {"settings": {"freeze_colz": 1}})

    @pytest.mark.parametrize("constructor", ["load", "from_yaml", "from_dict", "init"])
    def test_constructors_do_not_warn_about_an_undefined_format_name(self, tmp_path, constructor):
        document = {"sections": {"A": {"columns": ["a"], "format": "missing"}}}
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            build_template(tmp_path, constructor, document)

    def test_invalid_header_format_warns_once_on_load_and_not_on_a_later_assignment(self):
        document = {"sections": {"A": {"columns": ["a"], "header_format": {"not_a_property": 1}}}}
        with pytest.warns(TemplateWarning, match=r"sections\.A\.header_format") as record:
            template = TableTemplate.from_dict(document)
        assert len(record) == 1
        with warnings.catch_warnings():
            warnings.simplefilter("error")
            template.sections["A"]["width"] = 30

    def test_copy_shares_nothing_with_the_original_and_emits_no_warnings(self, default_template):
        default_template["formats"]["odd"] = {"no_such_property": 1}
        with pytest.warns(TemplateWarning):
            template = TableTemplate.from_dict(default_template)
        copied = template.copy()
        copied.sections["section_3"]["supheader_format"]["bold"] = False
        copied.formats["int"]["align"] = "left"
        copied.conditional_formats["conditional"]["type"] = "3_color_scale"
        copied.settings["column_width"] = 10
        assert template.to_dict() == default_template

    def test_typical_edits_in_code_give_the_expected_document(self):
        template = TableTemplate.from_yaml(
            """
            sections:
              Features:
                columns: [Name, Group]
              Signal:
                tag: Signal
                format: float
                supheader: Signal
                supheader_format: {bold: true, bg_color: "#CCCCCC"}
            formats:
              float: {num_format: "0.00"}
            settings:
              write_supheader: true
            """
        )
        template.sections.duplicate("Signal", "Reference signal", to="Signal", supheader="Reference")
        template.sections["Reference signal"]["supheader_format"].update({"bg_color": "#EEEEEE"})
        template.sections["Reference signal"]["labels"] = ["R1"]
        template.sections["Signal"]["labels"] = ["S1", "S2"]
        template.sections["Reference signal"]["min_section_width"] = 120

        document = template.to_dict()
        assert list(document["sections"]) == ["Features", "Reference signal", "Signal"]
        assert document == {
            "sections": {
                "Features": {"columns": ["Name", "Group"]},
                "Reference signal": {
                    "tag": "Signal",
                    "format": "float",
                    "supheader": "Reference",
                    "supheader_format": {"bold": True, "bg_color": "#EEEEEE"},
                    "labels": ["R1"],
                    "min_section_width": 120,
                },
                "Signal": {
                    "tag": "Signal",
                    "format": "float",
                    "supheader": "Signal",
                    "supheader_format": {"bold": True, "bg_color": "#CCCCCC"},
                    "labels": ["S1", "S2"],
                },
            },
            "formats": {"float": {"num_format": "0.00"}},
            "conditional_formats": {},
            "settings": {"write_supheader": True},
        }

    def test_repr_shows_the_settings_that_are_set(self, default_template):
        assert 'settings={"header_height": 95, "column_width": 45}' in repr(TableTemplate.from_dict(default_template))


class TestMainSectionAssignment:
    @pytest.mark.parametrize("name", ["sections", "formats", "conditional_formats", "settings"])
    def test_assigned_dictionary_is_converted_and_copied(self, default_template, name):
        template = TableTemplate()
        container_type = type(getattr(template, name))
        given = copy.deepcopy(default_template[name])
        setattr(template, name, given)
        given.clear()
        assert isinstance(getattr(template, name), container_type)
        assert template.to_dict()[name] == default_template[name]

    @pytest.mark.parametrize(
        "name, value",
        [
            ("sections", {"A": {"columns": [1]}}),
            ("sections", {0: {"columns": ["a"]}}),
            ("sections", TableTemplateSections({0: {"columns": ["a"]}})),
            ("formats", {"a": {"border": "thin"}}),
            ("conditional_formats", {"a": "2_color_scale"}),
            ("settings", {"column_width": "wide"}),
            ("settings", {"evaluate_log2_transformation": True}),
            ("settings", TableTemplateSettings({"evaluate_log2_transformation": True})),
        ],
    )
    def test_invalid_assignment_raises_and_keeps_the_template(self, default_template, name, value):
        template = TableTemplate.from_dict(default_template)
        with pytest.raises(TemplateError, match=name):
            setattr(template, name, value)
        assert template.to_dict() == default_template

    def test_assignment_warns_once_at_the_calling_line(self):
        template = TableTemplate()
        with pytest.warns(TemplateWarning, match="freeze_colz") as record:
            template.settings = {"freeze_colz": 1, "freeze_cols": 2}
        assert [warning.filename for warning in record] == [__file__]
        assert template.settings.to_dict() == {"freeze_cols": 2}

    def test_update_operator_on_the_attribute_warns_once_and_keeps_the_container(self):
        template = TableTemplate()
        formats = template.formats
        with pytest.warns(TemplateWarning) as record:
            template.formats |= {"a": {"no_such_property": 1}}
        assert len(record) == 1
        assert template.formats is formats


class TestTemplateSection:
    @pytest.fixture()
    def section(self):
        return TemplateSection({"tag": "Intensity", "labels": ["A"], "supheader_format": {"bold": True}})

    @pytest.mark.parametrize("remove", [TemplateSection.__delitem__, TemplateSection.pop])
    def test_removing_labels_changes_the_category(self, section, remove):
        remove(section, "labels")
        assert section.category == SectionCategory.TAG
        assert section == {"tag": "Intensity", "supheader_format": {"bold": True}}

    def test_update_can_change_the_category_through_an_invalid_state(self):
        section = TemplateSection({"tag": "Intensity"})
        section.update({"replace_comparison_tag": " / "}, columns=["P-value"])
        assert section.category == SectionCategory.COMPARISON
        assert section == {"tag": "Intensity", "replace_comparison_tag": " / ", "columns": ["P-value"]}

    def test_setdefault_keeps_an_existing_value_and_returns_the_stored_value(self, section):
        assert section.setdefault("tag", "Other") == "Intensity"
        section.setdefault("header_format", {})["bold"] = True
        assert section["header_format"] == {"bold": True}

    @pytest.mark.parametrize(
        "change",
        [
            lambda section: section.__delitem__("tag"),
            lambda section: section.pop("tag"),
            lambda section: section.setdefault("width", "wide"),
            lambda section: section.update(width=50, border="yes"),
            lambda section: section.clear(),
        ],
        ids=["del", "pop", "setdefault", "update", "clear"],
    )
    def test_invalid_change_raises_and_keeps_the_section(self, section, change):
        before = section.to_dict()
        with pytest.raises(TemplateError):
            change(section)
        assert section == before
        assert section.category == SectionCategory.LABEL_TAG

    def test_copy_is_independent_of_the_original(self, section):
        copied = section.copy()
        copied["supheader_format"]["bold"] = False
        assert section["supheader_format"] == {"bold": True}


class TestTemplateContainers:
    @pytest.mark.parametrize(
        "name, path",
        [
            ("sections", ("section_3", "supheader_format")),
            ("formats", ("int",)),
            ("conditional_formats", ("conditional",)),
        ],
    )
    def test_copy_shares_no_nested_values_with_the_original(self, default_template, name, path):
        container = getattr(TableTemplate.from_dict(default_template), name)
        nested = container.copy()
        for key in path:
            nested = nested[key]
        nested["bold"] = "changed"
        assert container.to_dict() == default_template[name]

    def test_copy_of_settings_is_independent_of_the_original(self, default_template):
        settings = TableTemplate.from_dict(default_template).settings
        settings.copy()["column_width"] = 10
        assert settings.to_dict() == default_template["settings"]


class TestTableTemplateSettings:
    @pytest.fixture()
    def settings(self):
        return TableTemplate(settings={"column_width": 45}).settings

    def test_valid_assignment_sets_the_value(self, settings):
        settings["freeze_cols"] = 2
        assert settings.to_dict() == {"column_width": 45, "freeze_cols": 2}

    @pytest.mark.parametrize(
        "name, value, message",
        [
            ("colum_width", 45, "Did you mean 'column_width'"),
            ("column_width", "wide", "column_width"),
            ("column_width", -1, "column_width"),
            (1, 45, "text"),
            ("evaluate_log2_transformation", True, "no longer supported"),
        ],
    )
    @pytest.mark.parametrize("use_update_operator", [False, True])
    def test_invalid_assignment_raises_and_keeps_the_settings(
        self, settings, name, value, message, use_update_operator
    ):
        with pytest.raises(TemplateError, match=message):
            if use_update_operator:
                settings |= {name: value}
            else:
                settings[name] = value
        assert settings.to_dict() == {"column_width": 45}

    @pytest.mark.parametrize("use_update_operator", [False, True])
    def test_update_with_a_later_invalid_setting_raises_and_applies_none(self, settings, use_update_operator):
        changes = {"column_width": 10, "freeze_cols": 2, "header_height": "high", "colum_width": 45}
        with pytest.raises(TemplateError, match="(?s)header_height.*colum_width"):
            if use_update_operator:
                settings |= changes
            else:
                settings.update(changes)
        assert settings.to_dict() == {"column_width": 45}

    @pytest.mark.parametrize("use_update_operator", [False, True])
    def test_deprecated_setting_warns_and_is_not_stored(self, settings, use_update_operator):
        with pytest.warns(TemplateWarning, match="deprecated"):
            if use_update_operator:
                settings |= {"evaluate_log2_transformation": False}
            else:
                settings["evaluate_log2_transformation"] = False
        assert settings.to_dict() == {"column_width": 45}

    def test_update_accepts_pairs_and_keyword_arguments(self, settings):
        settings.update([("column_width", 10)], freeze_cols=2)
        assert settings.to_dict() == {"column_width": 10, "freeze_cols": 2}

    def test_deleting_a_setting_restores_its_default(self, settings):
        del settings["column_width"]
        assert settings["column_width"] == DEFAULT_SETTINGS["column_width"]

    def test_get_returns_the_set_value_the_schema_default_or_the_fallback(self, settings):
        assert settings.get("column_width") == 45
        assert settings.get("freeze_cols") == DEFAULT_SETTINGS["freeze_cols"]
        assert settings.get("unknown", "fallback") == "fallback"

    def test_reading_a_misspelt_setting_suggests_the_name(self, settings):
        with pytest.raises(KeyError, match="Did you mean 'column_width'"):
            settings["colum_width"]

    def test_repr_shows_the_default_of_an_unset_setting(self, settings):
        assert f": {DEFAULT_SETTINGS['freeze_cols']} (default)" in repr(settings)


@pytest.mark.parametrize("name", ["formats", "conditional_formats"])
class TestTableTemplateFormats:
    VALID = {"formats": {"bold": True}, "conditional_formats": {"type": "2_color_scale"}}
    REJECTED = {"formats": {"type": "2_color_scale"}, "conditional_formats": {"bold": True}}

    def test_init_and_assignment_store_copies(self, name):
        description = dict(self.VALID[name])
        given = {"init": description}
        formats = getattr(TableTemplate(**{name: given}), name)
        formats["assigned"] = description
        description["changed"] = True
        given["other"] = {}
        assert formats.to_dict() == {"init": self.VALID[name], "assigned": self.VALID[name]}

    @pytest.mark.parametrize("key, value", [(1, {}), ("a", "bold"), ("a", None)])
    @pytest.mark.parametrize("use_update_operator", [False, True])
    def test_invalid_assignment_raises_and_keeps_the_formats(self, name, key, value, use_update_operator):
        formats = getattr(TableTemplate(**{name: {"a": self.VALID[name]}}), name)
        with pytest.raises(TemplateError):
            if use_update_operator:
                formats |= {key: value}
            else:
                formats[key] = value
        assert formats.to_dict() == {"a": self.VALID[name]}

    @pytest.mark.parametrize("use_update_operator", [False, True])
    def test_update_with_a_later_invalid_format_raises_and_applies_none(self, name, use_update_operator):
        formats = getattr(TableTemplate(**{name: {"a": self.VALID[name]}}), name)
        changes = {"a": {}, "b": self.VALID[name], "c": "bold"}
        with pytest.raises(TemplateError, match="'c'"):
            if use_update_operator:
                formats |= changes
            else:
                formats.update(changes)
        assert formats.to_dict() == {"a": self.VALID[name]}

    @pytest.mark.parametrize("use_update_operator", [False, True])
    def test_update_stores_copies(self, name, use_update_operator):
        formats = getattr(TableTemplate(**{name: {"a": self.VALID[name]}}), name)
        changes = {"b": dict(self.VALID[name])}
        if use_update_operator:
            formats |= changes
        else:
            formats.update(changes)
        changes["b"]["changed"] = True
        assert formats.to_dict() == {"a": self.VALID[name], "b": self.VALID[name]}

    @pytest.mark.parametrize("use_copy", [False, True])
    def test_description_rejected_by_xlsxwriter_warns_and_is_stored(self, name, use_copy):
        formats = getattr(TableTemplate(), name)
        if use_copy:
            formats = formats.copy()
        with pytest.warns(TemplateWarning, match="'a'"):
            formats["a"] = self.REJECTED[name]
        assert formats.to_dict() == {"a": self.REJECTED[name]}

    def test_setdefault_returns_the_stored_description(self, name):
        formats = getattr(TableTemplate(), name)
        formats.setdefault("a", self.VALID[name])["changed"] = True
        assert formats.to_dict() == {"a": {**self.VALID[name], "changed": True}}


class TestTableTemplateSections:
    @pytest.mark.parametrize("to", ["section_3", 2, -2])
    def test_insert_places_the_section_before_a_name_or_at_an_index(self, default_template, to):
        template = TableTemplate.from_dict(default_template)
        template.sections.insert("new", {"columns": ["Column 4"]}, to)
        assert list(template.to_dict()["sections"]) == ["section_1", "section_2", "new", "section_3"]

    @pytest.mark.parametrize("to", ["section_1", "section_2", 0, -1])
    def test_insert_with_an_existing_name_raises_and_keeps_the_sections(self, default_template, to):
        template = TableTemplate.from_dict(default_template)
        with pytest.raises(ValueError, match="'section_2' already exists"):
            template.sections.insert("section_2", {"columns": ["Column 4"]}, to)
        assert list(template.sections) == list(default_template["sections"])
        assert template.sections.to_dict() == default_template["sections"]

    def test_insert_copy_from_to_dict_is_independent_of_original(self, default_template):
        template = TableTemplate.from_dict(default_template)
        template.sections.insert("copy", template.sections["section_3"].to_dict(), "section_3")
        template.sections["section_3"]["supheader_format"].update({"bold": False})
        template.sections["copy"]["width"] = 12.5

        sections = template.to_dict()["sections"]
        assert sections["section_3"] == {"tag": "Intensity", "log2": True, "supheader_format": {"bold": False}}
        assert sections["copy"] == {"tag": "Intensity", "log2": True, "supheader_format": {"bold": True}, "width": 12.5}

    def test_setting_labels_turns_a_tag_section_into_a_label_tag_section_keeping_earlier_edits(self, default_template):
        template = TableTemplate.from_dict(default_template)
        section = template.sections["section_3"]
        section["supheader_format"].update({"bold": False})
        section["width"] = 12.5
        section["labels"] = ["A", "B"]

        assert template.sections["section_3"].category == SectionCategory.LABEL_TAG
        assert template.to_dict()["sections"]["section_3"] == {
            "tag": "Intensity",
            "log2": True,
            "supheader_format": {"bold": False},
            "width": 12.5,
            "labels": ["A", "B"],
        }

    @pytest.mark.parametrize(
        "section",
        [{"columns": [1]}, {"columns": ["Column 4"], "log2": True}, {"tag": "Intensity", "labels": "A"}],
    )
    def test_invalid_section_parameters_raise_value_error(self, default_template, section):
        with pytest.raises(ValueError):
            TableTemplate.from_dict({"sections": {**default_template["sections"], "new": section}})

    def test_adding_an_invalid_section_names_the_section_and_the_parameter(self, default_template):
        template = TableTemplate.from_dict(default_template)
        with pytest.raises(TemplateError, match=r"(?s)'new'.*columns\.0"):
            template.sections.add("new", {"columns": [1]})

    @pytest.mark.parametrize("key, value", [("labels", [1]), ("columns", ["Column 4"])])
    def test_invalid_value_raises_and_keeps_the_section(self, default_template, key, value):
        template = TableTemplate.from_dict(default_template)
        with pytest.raises(ValueError):
            template.sections["section_3"][key] = value
        assert template.to_dict()["sections"]["section_3"] == default_template["sections"]["section_3"]

    @pytest.mark.parametrize("section", ["section_2", 1, -2])
    def test_remove_deletes_the_section(self, default_template, section):
        template = TableTemplate.from_dict(default_template)
        template.sections.remove(section)
        assert list(template.to_dict()["sections"]) == ["section_1", "section_3"]

    def test_pop_deletes_and_returns_the_section(self, default_template):
        template = TableTemplate.from_dict(default_template)
        popped = template.sections.pop("section_2")
        assert popped.to_dict() == default_template["sections"]["section_2"]
        assert list(template.to_dict()["sections"]) == ["section_1", "section_3"]

    @pytest.mark.parametrize("section, to", [("section_3", "section_1"), (2, 0), ("section_3", -3)])
    def test_reposition_moves_the_section(self, default_template, section, to):
        template = TableTemplate.from_dict(default_template)
        template.sections.reposition(section, to)
        assert list(template.to_dict()["sections"]) == ["section_3", "section_1", "section_2"]

    @pytest.mark.parametrize("to", [-3, -1, 0, 2])
    def test_index_is_the_position_afterwards_in_insert_duplicate_and_reposition(self, default_template, to):
        sections = TableTemplate.from_dict(default_template).sections
        sections.remove("section_3")

        inserted, duplicated, repositioned = sections.copy(), sections.copy(), sections.copy()
        inserted.insert("new", {"columns": ["Column 4"]}, to)
        duplicated.duplicate("section_1", "new", to)
        repositioned.add("new", {"columns": ["Column 4"]})
        repositioned.reposition("new", to)

        assert [list(s)[to] for s in (inserted, duplicated, repositioned)] == ["new"] * 3

    @pytest.mark.parametrize(
        "name, to, expected_order",
        [
            ("section_3", None, ["section_1", "section_2", "section_3", "new"]),
            (-1, "section_3", ["section_1", "section_2", "new", "section_3"]),
        ],
    )
    def test_duplicate_adds_an_independent_copy_with_changes(self, default_template, name, to, expected_order):
        template = TableTemplate.from_dict(default_template)
        template.sections.duplicate(name, "new", to, labels=["A"], width=30)
        template.sections["new"]["supheader_format"]["bold"] = False

        assert list(template.sections) == expected_order
        assert template.sections["new"].category is SectionCategory.LABEL_TAG
        assert template.sections["new"] == {
            "tag": "Intensity",
            "log2": True,
            "supheader_format": {"bold": False},
            "labels": ["A"],
            "width": 30,
        }
        assert template.sections["section_3"] == default_template["sections"]["section_3"]

    @pytest.mark.parametrize(
        "new_name, changes, error, match",
        [
            ("section_1", {}, ValueError, "'section_1' already exists"),
            ("new", {"widht": 30}, TemplateError, "(?s)'new'.*widht"),
        ],
    )
    def test_invalid_duplicate_raises_and_keeps_the_sections(self, default_template, new_name, changes, error, match):
        template = TableTemplate.from_dict(default_template)
        with pytest.raises(error, match=match):
            template.sections.duplicate("section_3", new_name, **changes)
        assert template.sections.to_dict() == default_template["sections"]

    @pytest.mark.parametrize("key", ["section_2", 1, -2])
    def test_assignment_replaces_the_section_in_place(self, default_template, key):
        sections = TableTemplate.from_dict(default_template).sections
        sections[key] = {"columns": ["Column 4"]}
        assert list(sections) == ["section_1", "section_2", "section_3"]
        assert sections["section_2"] == {"columns": ["Column 4"]}

    @pytest.mark.parametrize("key", ["section_2", 1, -2])
    def test_get_and_del_accept_a_name_or_an_index(self, default_template, key):
        sections = TableTemplate.from_dict(default_template).sections
        assert sections.get(key) is sections["section_2"]
        del sections[key]
        assert list(sections) == ["section_1", "section_3"]

    def test_get_and_pop_return_the_default_for_a_missing_section(self, default_template):
        sections = TableTemplate.from_dict(default_template).sections
        assert [sections.get("missing", 1), sections.get(3, 1), sections.pop("missing", 1), sections.pop(3, 1)] == [
            1
        ] * 4

    def test_in_accepts_only_names(self, default_template):
        sections = TableTemplate.from_dict(default_template).sections
        assert "section_1" in sections
        assert 0 not in sections

    @pytest.mark.parametrize(
        "key, error, match",
        [
            ("section_x", KeyError, "Did you mean 'section_"),
            (3, IndexError, "from -3 to 2"),
            (-4, IndexError, "from -3 to 2"),
            (True, TypeError, "True"),
            (1.5, TypeError, "1.5"),
        ],
    )
    @pytest.mark.parametrize(
        "method",
        [
            lambda sections, key: sections[key],
            lambda sections, key: sections.__delitem__(key),
            lambda sections, key: sections.pop(key),
            lambda sections, key: sections.remove(key),
            lambda sections, key: sections.reposition(key, 0),
            lambda sections, key: sections.reposition("section_1", key),
            lambda sections, key: sections.duplicate(key, "new"),
        ],
        ids=["getitem", "del", "pop", "remove", "reposition", "reposition to", "duplicate"],
    )
    def test_invalid_key_raises_the_same_error_in_every_method(self, default_template, method, key, error, match):
        sections = TableTemplate.from_dict(default_template).sections
        with pytest.raises(error, match=match):
            method(sections, key)
        assert sections.to_dict() == default_template["sections"]

    @pytest.mark.parametrize(
        "to, error", [("section_x", KeyError), (4, IndexError), (-5, IndexError), (True, TypeError)]
    )
    def test_insert_at_an_invalid_position_raises_and_keeps_the_sections(self, default_template, to, error):
        sections = TableTemplate.from_dict(default_template).sections
        with pytest.raises(error):
            sections.insert("new", {"columns": ["Column 4"]}, to)
        assert sections.to_dict() == default_template["sections"]

    @pytest.mark.parametrize(
        "method",
        [
            lambda sections: sections.add(0, {"columns": ["a"]}),
            lambda sections: sections.insert(0, {"columns": ["a"]}, 0),
            lambda sections: sections.duplicate("section_1", 0),
            lambda sections: sections.update({"new": {"columns": ["a"]}, 0: {"columns": ["a"]}}),
        ],
        ids=["add", "insert", "duplicate", "update"],
    )
    def test_name_that_is_not_text_raises_and_keeps_the_sections(self, default_template, method):
        sections = TableTemplate.from_dict(default_template).sections
        with pytest.raises(TemplateError, match="must be text"):
            method(sections)
        assert sections.to_dict() == default_template["sections"]

    @pytest.mark.parametrize("key, error", [(3, IndexError), (-4, IndexError), (True, TypeError), (1.5, TypeError)])
    def test_assignment_to_an_invalid_key_raises_and_keeps_the_sections(self, default_template, key, error):
        sections = TableTemplate.from_dict(default_template).sections
        with pytest.raises(error):
            sections[key] = {"columns": ["Column 4"]}
        assert sections.to_dict() == default_template["sections"]

    def test_invalid_update_operator_lists_every_error_and_keeps_the_sections(self, default_template):
        template = TableTemplate.from_dict(default_template)
        with pytest.raises(TemplateError) as error_info:
            template.sections |= {"A": {"columns": ["a"]}, "B": {"columns": [1]}, "C": {"tag": 1}}
        assert [issue.path[:2] for issue in error_info.value.issues] == [("sections", "B"), ("sections", "C")]
        assert template.to_dict() == default_template

    def test_update_operator_converts_the_sections(self, default_template):
        template = TableTemplate.from_dict(default_template)
        template.sections |= {"new": {"columns": ["a"]}}
        assert isinstance(template.sections["new"], TemplateSection)

    @pytest.mark.parametrize("method", ["add", "setitem", "insert"])
    def test_adding_a_template_section_stores_a_copy(self, default_template, method):
        template = TableTemplate.from_dict(default_template)
        source = template.sections["section_3"]
        if method == "add":
            template.sections.add("copy", source)
        elif method == "setitem":
            template.sections["copy"] = source
        else:
            template.sections.insert("copy", source, 0)
        source["supheader_format"]["bold"] = False
        template.sections["copy"]["log2"] = False

        assert template.sections["copy"] is not source
        assert template.sections["copy"].to_dict() == {
            "tag": "Intensity",
            "log2": False,
            "supheader_format": {"bold": True},
        }
        assert source.to_dict() == {"tag": "Intensity", "log2": True, "supheader_format": {"bold": False}}

    @pytest.mark.parametrize("use_item_assignment", [False, True])
    def test_adding_a_dict_appends_a_section_independent_of_the_dict(self, default_template, use_item_assignment):
        template = TableTemplate.from_dict(default_template)
        section = {"columns": ["Column 4"], "supheader_format": {"bold": True}}
        if use_item_assignment:
            template.sections["new"] = section
        else:
            template.sections.add("new", section)
        section["supheader_format"]["bold"] = False

        sections = template.to_dict()["sections"]
        assert list(sections) == ["section_1", "section_2", "section_3", "new"]
        assert sections["new"] == {"columns": ["Column 4"], "supheader_format": {"bold": True}}
