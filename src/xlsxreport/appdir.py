import errno
import os
import pathlib
import shutil
from collections.abc import Iterator

import platformdirs

APPNAME = "XlsxReport"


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


def get_template_path(template: str) -> str:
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
        FileNotFoundError: If `template` is not found in any of those locations.
    """
    if pathlib.Path(template).is_file():
        return template
    if template in get_appdir_templates():
        return pathlib.Path(locate_appdir(), template).as_posix()
    for path in _get_default_template_files():
        if path.name == template:
            return path.as_posix()
    raise FileNotFoundError(errno.ENOENT, os.strerror(errno.ENOENT), template)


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
