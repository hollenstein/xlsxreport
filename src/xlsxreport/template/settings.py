from __future__ import annotations

from collections import UserDict
from copy import deepcopy
from typing import Any

import cerberus  # type: ignore

from xlsxreport.schemas import SETTINGS_SCHEMA
from xlsxreport.validate import check_setting, raise_template_issues, suggest_name


class TableTemplateSettings(UserDict):
    """Container for table template settings.

    Reading a setting that is not set returns its default. Deleting a setting resets it
    to its default.

    Args:
        data: The settings by name. Unknown settings are not used.
    """

    def __init__(self, data: dict):
        self._validator = cerberus.Validator(require_all=False, allow_unknown=False)
        self._schema = SETTINGS_SCHEMA

        settings = {key: value for key, value in data.items() if key in self._schema}
        if not self._validator.validate(settings, self._schema):
            raise TypeError(f"Invalid settings: {self._validator.errors}")

        self.data: dict = settings
        # `restore_ignored_settings` returns them, so that a template can check them.
        self._ignored = {key: data[key] for key in data if key not in self._schema}

    def __getitem__(self, key: str) -> str | float | bool:
        if key not in self._schema:
            raise KeyError(
                f"Unknown setting {key!r}.{suggest_name(key, self._schema)} The known "
                f"settings are {', '.join(self._schema)}."
            )

        if key in self.data:
            return self.data[key]
        else:
            return self._schema[key]["default"]

    def __setitem__(self, key: str, item: str | float | bool) -> None:
        """Set a setting.

        Raises:
            TemplateError: If the setting is unknown or the value is invalid. The
                settings are then left unchanged.

        Warns:
            TemplateWarning: If the setting is deprecated. It is then not stored.
        """
        raise_template_issues(check_setting(key, item), f"The setting {key!r}")
        if key in self._schema:  # A deprecated setting only gives a warning.
            self.data[key] = item

    def update(self, other: Any = (), /, **kwargs: Any) -> None:
        """Set several settings at once.

        Args:
            other: The settings by name, as a mapping or as key-value pairs.
            **kwargs: Further settings.

        Raises:
            TemplateError: If any setting is unknown or any value is invalid. The
                settings are then left unchanged.

        Warns:
            TemplateWarning: If a setting is deprecated. It is then not stored.
        """
        changes = dict(other, **kwargs)
        issues = [
            issue for key, item in changes.items() for issue in check_setting(key, item)
        ]
        raise_template_issues(issues, "The settings update")
        self.data.update(
            {key: item for key, item in changes.items() if key in self._schema}
        )

    def __ior__(self, other):
        self.update(other)
        return self

    def __repr__(self):
        length = max([len(key) for key in self._schema])

        output = []
        for parameter in self._schema:
            value = _format_value(self.get(parameter), quote_char='"')
            if parameter not in self.data:
                value = f"{value} (default)"
            output.append(f"{parameter:<{length}} : {value}")
        return "\n".join(output)

    def get(self, key: str, default: Any = None) -> Any:
        """Return the value of a setting, or the setting's default if it is not set.

        Args:
            key: The name of the setting.
            default: The value to return if there is no setting with this name. Defaults
                to None.
        """
        try:
            return self[key]
        except KeyError:
            return default

    @property
    def schema(self):
        return deepcopy(self._schema)

    def copy(self) -> TableTemplateSettings:
        """Return an independent copy of the settings."""
        return deepcopy(self)

    def to_dict(self) -> dict:
        """Return a copy of the settings as a dictionary."""
        return deepcopy(self.data)


def restore_ignored_settings(settings: Any) -> Any:
    """Return the settings with those that `TableTemplateSettings` has ignored.

    The template check then reports them, like the settings of a dictionary.
    """
    if isinstance(settings, TableTemplateSettings):
        return {**settings._ignored, **settings.data}
    return settings


def _format_value(value, quote_char):
    if isinstance(value, str):
        return f"{quote_char}{value}{quote_char}"
    else:
        return str(value)
