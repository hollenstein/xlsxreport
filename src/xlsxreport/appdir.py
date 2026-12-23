"""Lookup of template files and the class that describes them.

`xlsxreport.list_templates` returns the templates that can be used by name as
`TemplateFile`s, and `xlsxreport.get_template_path` returns the path of one template.
Templates are found in the user app data directory and among the default templates that
are bundled with the package.
"""

from __future__ import annotations

import errno
import os
import pathlib
import shutil
from collections.abc import Iterator
from dataclasses import dataclass
from difflib import get_close_matches
from typing import Literal

import platformdirs

__all__ = ["TemplateFile"]

APPNAME = "XlsxReport"


@dataclass(frozen=True)
class TemplateFile:
    """A template file that can be used by its filename.

    Attributes:
        name: Filename of the template, used to refer to it by name.
        path: Path to the template file.
        source: `'user'` for a template in the user app data directory, `'bundled'`
            for a default template bundled with the package.
        overrides_bundled: True if a user template has the same filename as a
            bundled template and is used instead of it. Defaults to False.
    """

    name: str
    path: str
    source: Literal["user", "bundled"]
    overrides_bundled: bool = False


def locate_appdir() -> str:
    """Returns the path to the user specific app data directory."""
    return platformdirs.user_data_dir(appname=APPNAME, appauthor=False)


def get_appdir_templates() -> list[str]:
    """Returns a list of template filenames located in the user app data directory."""
    templates = []
    templates.extend([fn.name for fn in pathlib.Path(locate_appdir()).glob("*.yaml")])
    templates.extend([fn.name for fn in pathlib.Path(locate_appdir()).glob("*.yml")])
    return templates


def setup_appdir(overwrite_templates: bool = False) -> None:
    """Creates a user specific app data directory and copies default template files.

    Args:
        overwrite_templates: If True, existing template files will be overwritten.
    """
    data_dir = locate_appdir()
    if not os.path.isdir(data_dir):
        os.makedirs(data_dir)
    _copy_default_templates(data_dir, overwrite_templates)


def get_template_path(template: str | os.PathLike[str]) -> str:
    """Return the path to the specified template file.

    Searches for `template` in this order:

    1. As an existing file path.
    2. By filename in the user app data directory.
    3. By filename in the default templates bundled with the package.

    Args:
        template: Path to a template file or filename of a template in the app
            directory or bundled with the package.

    Returns:
        Path to the template file.

    Raises:
        FileNotFoundError: If `template` is not found in any of those locations. The
            message suggests the available template with the most similar name, if any.
    """
    template = os.fspath(template)
    if pathlib.Path(template).is_file():
        return template
    if template in get_appdir_templates():
        return pathlib.Path(locate_appdir(), template).as_posix()
    for path in _get_default_template_files():
        if path.name == template:
            return path.as_posix()
    similar_name = suggest_template_name(template)
    suggestion = f" Did you mean {similar_name!r}?" if similar_name else ""
    user_dir = pathlib.Path(locate_appdir()).as_posix()
    raise FileNotFoundError(
        errno.ENOENT,
        f"No such template.{suggestion} Searched for a file with this path, and in "
        f"the user template directory {user_dir!r} and the bundled templates",
        template,
    )


def suggest_template_name(template: str) -> str | None:
    """Return the filename of the available template with the most similar name.

    Args:
        template: Path or filename of a template that was not found.

    Returns:
        The filename, or None if no available template has a similar name.
    """
    # Compared without extension, which would make unrelated short names similar.
    names = {pathlib.Path(file.name).stem: file.name for file in list_templates()}
    matches = get_close_matches(pathlib.Path(template).stem, names, n=1)
    return names[matches[0]] if matches else None


def read_template_text(filepath: str | os.PathLike[str]) -> str:
    """Return the text of a template file.

    Does not look for a template by name, but the error for a missing file points to
    `get_template_path` if `filepath` is the name of an available template.

    Args:
        filepath: Path to the template file.

    Returns:
        The content of the file, read with UTF-8 encoding.

    Raises:
        FileNotFoundError: If the file does not exist.
    """
    try:
        with open(filepath, encoding="utf-8") as file:
            return file.read()
    except FileNotFoundError:
        name = os.fspath(filepath)
        if os.path.basename(name) != name:
            raise
        if name not in {template.name for template in list_templates()}:
            raise
        raise FileNotFoundError(
            errno.ENOENT,
            "No such file, but a template with this name is available. Use "
            f"get_template_path({name!r}) as the path",
            name,
        ) from None


def list_templates() -> list[TemplateFile]:
    """Return the templates that can be used by name, sorted by name.

    The name of a template is its filename with the extension, for example
    `'maxquant.yaml'`. Pass `TemplateFile.name` to `get_template_path`, or load the file
    directly with `TableTemplate.load(template.path)`.

    Lists the templates in the user app data directory and the default templates
    bundled with the package. A user template replaces a bundled template with the
    same name, as in `get_template_path`, so each name is listed once.

    Returns:
        One `TemplateFile` per name, with the path that `get_template_path` returns
        for that name.
    """
    templates = {
        path.name: TemplateFile(path.name, path.as_posix(), "bundled")
        for path in _get_default_template_files()
    }
    bundled = set(templates)
    user_dir = pathlib.Path(locate_appdir())
    for name in get_appdir_templates():
        path = (user_dir / name).as_posix()
        templates[name] = TemplateFile(name, path, "user", name in bundled)
    return [templates[name] for name in sorted(templates)]


def _copy_default_templates(directory: str, overwrite: bool) -> None:
    """Copies default template files to the specified directory."""
    for source in _get_default_template_files():
        destiny = pathlib.Path(directory, source.name)
        if not pathlib.Path.is_file(destiny) or overwrite:
            shutil.copyfile(source, destiny)


def _get_default_template_files() -> Iterator[pathlib.Path]:
    """Returns a list of default template files included in the XlsxReport package."""
    default_template_dir = pathlib.Path(__file__).parent / "default_templates"
    return (
        path
        for path in default_template_dir.iterdir()
        if path.is_file() and path.suffix in {".yaml", ".yml"}
    )
