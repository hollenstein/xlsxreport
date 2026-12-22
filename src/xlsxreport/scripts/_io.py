"""Shared reading of table files for all commands."""

from __future__ import annotations

import pathlib
import re
import warnings

import pandas as pd
from cyclopts import CycloptsError

from xlsxreport.scripts._app import CommandError, format_path


def read_table(
    path: pathlib.Path, sep: str | None = None, nrows: int | None = None
) -> pd.DataFrame:
    r"""Read a delimited text file, with errors that a command can show to the user.

    Rows with more fields than the header are an error, except for a single separator
    at the end of the rows. With `nrows=0`, the rows are not checked.

    Args:
        path: Path to the table file.
        sep: Delimiter of the file. If None (default), uses `','` for a file that ends
            in `'.csv'`, in upper or lower case, and `'\t'` for every other file.
        nrows: Number of rows to read. With 0, reads only the column names. If None
            (default), reads all rows.

    Returns:
        The table with the columns and data types that pandas infers.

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
            warnings.simplefilter("ignore", category=pd.errors.DtypeWarning)
            warnings.filterwarnings(
                "ignore", "Falling back to the 'python'", pd.errors.ParserWarning
            )
            warnings.filterwarnings(
                "error", "Length of header or names", pd.errors.ParserWarning
            )
            # Without `index_col=False`, pandas moves the first columns into the index
            # when the rows have more fields than the header.
            table = pd.read_csv(path, sep=sep, nrows=nrows, index_col=False)
            if nrows != 0:
                # The default parser drops an extra last field without a warning when
                # it is "NA" in every row; the Python parser drops only empty fields.
                pd.read_csv(path, sep=sep, nrows=1, index_col=False, engine="python")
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
