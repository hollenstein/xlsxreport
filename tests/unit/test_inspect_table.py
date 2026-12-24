from __future__ import annotations

import pandas as pd

from xlsxreport.scripts.inspect_table import ColumnInfo, inspect_table


class TestInspectTable:
    def test_describes_columns_with_mixed_dtypes_and_missing_values(self):
        table = pd.DataFrame(
            {
                "count": [1, 2],
                "ratio": [0.5, None],
                "name": pd.Series(["a", None], dtype="object"),
                "valid": [True, False],
                "empty": [None, float("nan")],
            }
        )
        assert inspect_table(table) == [
            ColumnInfo("count", "int64", 0),
            ColumnInfo("ratio", "float64", 1),
            ColumnInfo("name", "object", 1),
            ColumnInfo("valid", "bool", 0),
            ColumnInfo("empty", "float64", 2),
        ]

    def test_columns_of_a_table_without_rows_have_no_missing_values(self):
        table = pd.DataFrame({"name": pd.Series([], dtype="float64")})
        assert inspect_table(table) == [ColumnInfo("name", "float64", 0)]
