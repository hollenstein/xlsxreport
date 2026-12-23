"""Shared reading of table files for all commands."""

from __future__ import annotations

import pathlib
import re
import warnings
from typing import Any

import pandas as pd
from cyclopts import CycloptsError

from xlsxreport.scripts._app import CommandError, format_path

# A leading zero, or more digits than the 15 that Excel keeps in a number.
_WHOLE_NUMBER_IDENTIFIER = re.compile(
    r"^[ \t]*[+-]?(?:0\d+|\d{16,})[ \t]*$", re.MULTILINE
)
_EXPONENT_IDENTIFIER = re.compile(r"^[ \t]*\d+[Ee]\d+[ \t]*$", re.MULTILINE)
_DECIMAL_POINT_OR_SIGNED_EXPONENT = re.compile(r"\.|[Ee][+-]")


def read_table(
    path: pathlib.Path, sep: str | None = None, nrows: int | None = None
) -> pd.DataFrame:
    r"""Read a delimited text file, with errors that a command can show to the user.

    Rows with more fields than the header are an error, except for a single separator
    at the end of the rows. With `nrows=0`, the rows are not checked.

    A column of numbers stays text if a conversion could change its identifiers. This
    is the case if at least one value is:

    - a whole number with a leading zero, for example `007`
    - a whole number with more than 15 digits, which Excel cannot store exactly
    - digits, `E` or `e`, and digits, for example `2310009E13`, unless a value
      of the column has a decimal point or a signed exponent, as in `5.1E8` or `1E-05`

    Args:
        path: Path to the table file.
        sep: Delimiter of the file. If None (default), uses `','` for a file that ends
            in `'.csv'`, in upper or lower case, and `'\t'` for every other file.
        nrows: Number of rows to read. With 0, reads only the column names. If None
            (default), reads all rows.

    Returns:
        The table with the data types that pandas infers, except for the columns that
        stay text. Values that pandas reads as missing by default, such as `NA`, are
        missing values in every column.

    Raises:
        CycloptsError: If `sep` cannot be used as a separator.
        CommandError: If the file cannot be read as a table.
    """
    if sep is None:
        sep = "," if path.suffix.lower() == ".csv" else "\t"
    else:
        _check_sep(sep)

    try:
        with warnings.catch_warnings():
            warnings.filterwarnings(
                "error", "Length of header or names", pd.errors.ParserWarning
            )
            # Without `index_col=False`, pandas moves the first columns into the index
            # when the rows have more fields than the header.
            table = _read_csv(path, sep, nrows=nrows, index_col=False)
            if nrows != 0:
                # The default parser drops an extra last field without a warning when
                # it is "NA" in every row; the Python parser drops only empty fields.
                pd.read_csv(path, sep=sep, nrows=1, index_col=False, engine="python")
            _restore_identifiers(table, path, sep, nrows)
            return table
    except pd.errors.EmptyDataError as error:
        raise CommandError(
            f"The table {format_path(path)} is empty. It must have at least a line "
            "with the column names."
        ) from error
    except UnicodeDecodeError as error:
        raise CommandError(
            f"The table {format_path(path)} is not a text file with UTF-8 encoding. "
            "Save it as a tab-separated or comma-separated text file with UTF-8 "
            "encoding first. An Excel file cannot be read directly."
        ) from error
    except pd.errors.ParserWarning as error:
        raise CommandError(
            f"The table {format_path(path)} has rows with more fields than the header "
            f"when read with the separator {sep!r}, so the values cannot be assigned "
            "to the columns. Use --sep if the file has another separator. Other "
            "common causes are numbers with a decimal comma in a comma-separated file "
            "and row names without a column name, as R writes them by default."
        ) from error
    except pd.errors.ParserError as error:
        raise CommandError(
            f"The table {format_path(path)} could not be read with the separator "
            f"{sep!r}. Use --sep if the file has another separator. Details: "
            f"{str(error).strip()}"
        ) from error
    except Exception as error:
        # Compressed files alone raise many unrelated types, such as BadZipFile,
        # LZMAError, EOFError and ImportError, besides the usual OSError.
        raise CommandError(
            f"The table {format_path(path)} could not be read: {error}"
        ) from error


def _read_csv(path: pathlib.Path, sep: str, **options: Any) -> pd.DataFrame:
    """Read a table so that each column gets one data type for all its rows."""
    # Only the Python parser supports regular expressions and non-ASCII separators.
    if len(sep.encode()) > 1 and sep != r"\s+":
        return pd.read_csv(path, sep=sep, engine="python", **options)
    # By default, the C parser infers the data types separately for each part of a large
    # file, so that a column can hold both the number 7 and the text "007".
    return pd.read_csv(path, sep=sep, engine="c", low_memory=False, **options)


def _restore_identifiers(
    table: pd.DataFrame, path: pathlib.Path, sep: str, nrows: int | None
) -> None:
    """Replace columns of numbers that hold identifiers with their text, in place."""
    positions = [
        position
        for position in range(table.shape[1])
        if pd.api.types.infer_dtype(table.iloc[:, position]) not in ("string", "empty")
    ]
    if not positions:
        return
    text = _read_csv(
        path, sep, nrows=nrows, index_col=False, usecols=positions, dtype=str
    )
    for position, (_, column) in zip(positions, text.items(), strict=True):
        if _has_identifiers(column):
            table.isetitem(position, column.array)


def _has_identifiers(column: pd.Series) -> bool:
    """Return True if a column of numbers, given as text, must stay text."""
    values = "\n".join(column.dropna())
    if _WHOLE_NUMBER_IDENTIFIER.search(values):
        return True
    return (
        _DECIMAL_POINT_OR_SIGNED_EXPONENT.search(values) is None
        and _EXPONENT_IDENTIFIER.search(values) is not None
    )


def _check_sep(sep: str) -> None:
    """Raise a `CycloptsError` for a separator that pandas does not accept."""
    is_valid = sep not in ("", "\n", "\r")
    if len(sep) > 1:  # pandas reads a longer separator as a regular expression
        try:
            re.compile(sep)
        except re.error:
            is_valid = False
    if not is_valid:
        raise CycloptsError(
            msg=(
                f"Invalid value for '--sep': {sep!r}. Use a single character, for "
                "example ',' or ';', or a valid regular expression."
            )
        )
