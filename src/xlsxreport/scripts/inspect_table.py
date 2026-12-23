"""Command to show the columns of a table without showing its values."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Annotated

import pandas as pd
from cyclopts import Parameter
from cyclopts.types import ExistingFile

from xlsxreport.scripts._app import PATH_STYLE, echo, echo_json, format_path
from xlsxreport.scripts._io import read_table


@dataclass(frozen=True)
class ColumnInfo:
    """Description of a table column that contains none of its values.

    Attributes:
        name: Name of the column.
        dtype: Name of the pandas data type, for example `'int64'`.
        has_missing: True if at least one value of the column is missing.
    """

    name: str
    dtype: str
    has_missing: bool


def inspect_command(
    table: ExistingFile,
    /,
    *,
    sep: Annotated[str | None, Parameter(name=["-s", "--sep"])] = None,
    as_json: Annotated[bool, Parameter(name="--json")] = False,
) -> None:
    """Show the name, data type and missing values of each column of a TABLE.

    The values of the table are never shown.

    Columns with identifiers such as 007, 2310009E13 or whole numbers with more \
than 15 digits are read as text. Values such as NA, None, null and empty fields are \
read as missing values, also in text columns.

    With --json, the output is an object with the key "columns", a list with one \
object per column in the order of the table:

      name         name of the column
      dtype        pandas data type, for example "int64"
      has_missing  true if at least one value is missing

    Args:
        table: Path to the tabular text file.
        sep: Delimiter of the table file. By default ',' for a file ending in \
'.csv', otherwise \\t.
        as_json: Print the result as JSON.
    """
    columns = inspect_table(read_table(table, sep))
    if as_json:
        echo_json({"columns": columns})
        return

    echo("Table file: ", (format_path(table), PATH_STYLE))
    echo(f"Number of columns: {len(columns)}")
    width = max(len("Type"), *(len(column.dtype) for column in columns))
    echo(f"  {'Type':<{width}}  Missing  Column")
    for column in columns:
        missing = "yes" if column.has_missing else "no"
        echo(f"  {column.dtype:<{width}}  {missing:<7}  {column.name}")


def inspect_table(table: pd.DataFrame) -> list[ColumnInfo]:
    """Return a `ColumnInfo` for each column of a table, in the order of the table."""
    return [
        ColumnInfo(str(name), str(column.dtype), bool(column.isna().any()))
        for name, column in table.items()
    ]
