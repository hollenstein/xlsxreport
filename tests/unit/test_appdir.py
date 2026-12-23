from __future__ import annotations

import errno
import pathlib
from unittest.mock import MagicMock, patch

import pytest

import xlsxreport.appdir as appdir
from xlsxreport import TableTemplate, check_template


@patch("xlsxreport.appdir.platformdirs.user_data_dir")
def test_locate_appdir(user_data_dir):
    appdir.locate_appdir()
    user_data_dir.assert_called_with(appname=appdir.APPNAME, appauthor=False)


def test_get_default_template_files_returns_yaml_files():
    default_template_files = list(appdir._get_default_template_files())
    assert len(default_template_files) > 0
    assert any([fn.name.endswith(".yaml") for fn in default_template_files])


# fmt: off
@pytest.fixture
def mock_setup():
    with patch("xlsxreport.appdir._get_default_template_files") as mock_get_files, \
         patch("pathlib.Path.is_file") as mock_is_file, \
         patch("shutil.copyfile") as mock_copyfile:
        mock_file = MagicMock(spec=pathlib.Path)
        mock_file.name = "file1"
        mock_get_files.return_value = [mock_file]

        yield mock_get_files, mock_is_file, mock_copyfile
# fmt: on


class TestCopyDefaultTemplates:
    @pytest.fixture(autouse=True)
    def _init(self, mock_setup):
        self.mock_get_files, self.mock_is_file, self.mock_copyfile = mock_setup

    def test_files_are_copied(self, mock_setup):
        self.mock_is_file.return_value = False
        appdir._copy_default_templates("mock_dir", False)
        self.mock_copyfile.assert_called_once_with(
            self.mock_get_files.return_value[0], pathlib.Path("mock_dir", "file1")
        )

    def test_existing_files_are_not_copied(self, mock_setup):
        self.mock_is_file.return_value = True
        appdir._copy_default_templates("mock_dir", False)
        self.mock_copyfile.assert_not_called()

    def test_existing_files_are_overwritten_if_specified(self, mock_setup):
        self.mock_is_file.return_value = False
        appdir._copy_default_templates("mock_dir", True)
        self.mock_copyfile.assert_called_once_with(
            self.mock_get_files.return_value[0], pathlib.Path("mock_dir", "file1")
        )


class TestGetTemplatePath:
    @pytest.fixture(autouse=True)
    def _isolate_appdir(self, tmp_path, monkeypatch):
        self.appdir = tmp_path / "appdir"
        monkeypatch.setattr(appdir, "locate_appdir", lambda: str(self.appdir))
        monkeypatch.chdir(tmp_path)

    @pytest.mark.parametrize("path_type", [str, pathlib.Path])
    def test_valid_filepath(self, tmp_path, path_type):
        template_file = tmp_path / "custom.yaml"
        template_file.write_text("", encoding="utf-8")
        assert appdir.get_template_path(path_type(template_file)) == str(template_file)

    @pytest.mark.parametrize("path_type", [str, pathlib.Path])
    def test_appdir_template_wins_over_bundled_template(self, path_type):
        self.appdir.mkdir()
        appdir_copy = self.appdir / "maxquant.yaml"
        appdir_copy.write_text("", encoding="utf-8")
        assert appdir.get_template_path(path_type("maxquant.yaml")) == appdir_copy.as_posix()

    @pytest.mark.parametrize("path_type", [str, pathlib.Path])
    def test_falls_back_to_bundled_template_when_appdir_is_missing(self, path_type):
        template_path = appdir.get_template_path(path_type("maxquant.yaml"))
        assert isinstance(template_path, str)
        resolved = pathlib.Path(template_path)
        assert resolved.is_file()
        assert resolved.name == "maxquant.yaml"
        assert resolved.parent.name == "default_templates"

    @pytest.mark.parametrize("name, suggestion", [("maxquant", "'maxquant.yaml'"), ("non.existing.file", None)])
    def test_unknown_template_error_names_the_user_directory_and_a_similar_template(self, name, suggestion):
        with pytest.raises(FileNotFoundError) as excinfo:
            appdir.get_template_path(name)
        assert (excinfo.value.errno, excinfo.value.filename) == (errno.ENOENT, name)
        assert self.appdir.as_posix() in str(excinfo.value)
        assert ("Did you mean" in str(excinfo.value)) == (suggestion is not None)
        assert suggestion is None or suggestion in str(excinfo.value)


class TestReadTemplateText:
    @pytest.mark.parametrize("read", [TableTemplate.load, check_template])
    @pytest.mark.parametrize("path_type", [str, pathlib.Path])
    @pytest.mark.parametrize("name, is_known", [("maxquant.yaml", True), ("other.yaml", False)])
    def test_missing_file_error_points_to_get_template_path_for_a_known_template(
        self, tmp_path, monkeypatch, read, path_type, name, is_known
    ):
        monkeypatch.setattr(appdir, "locate_appdir", lambda: str(tmp_path / "appdir"))
        monkeypatch.chdir(tmp_path)
        with pytest.raises(FileNotFoundError) as excinfo:
            read(path_type(name))
        assert excinfo.value.errno == errno.ENOENT
        assert str(excinfo.value.filename) == name
        assert (f"get_template_path({name!r})" in str(excinfo.value)) == is_known
