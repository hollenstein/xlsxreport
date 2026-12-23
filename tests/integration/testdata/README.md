# Test data of the integration tests

All data here is synthetic. It contains no real measurements.

- `table.tsv`: a small random table shaped like the result table of a quantitative proteomics experiment, with three samples (`A`, `B`, `C`) and two comparisons (`A vs B`, `A vs C`). The script `scripts/make_test_table.py` writes it from a fixed seed: `uv run python scripts/make_test_table.py`. The committed `table.tsv` is the reference: other numpy or pandas versions may write a different table from the same seed, so rerun the script only on purpose and then regenerate the golden workbook.
- `quantification_template.yaml` and `identification_template.yaml`: two table templates that together use standard, tag, label tag and comparison sections and the template settings that real report templates use. Every section selects columns of `table.tsv`; a test checks this.
- `report.xlsx`: the golden workbook. It is the report that `ReportBuilder` writes from `table.tsv` with a table of contents, one tab for each template and one tab written with `add_table`. Create it only with `uv run python scripts/regenerate_golden_files.py`; the docstring of that script says when.

Features of the table that the templates rely on:

- The `Expression` columns hold intensities that the template transforms with `log2: True`; the `Intensity` columns are already log2-transformed, so their section has `log2: False` and the label in its `supheader`. One `Expression` value is 0, which becomes an empty cell after the transformation.
- Some values are missing.
- `Spectral count Combined` is selected by two sections of the quantification template, so `remove_duplicate_columns` removes it from the second one.
- `Events total`, `Sequence window`, `Probability` and `Comment` are selected by no section of the quantification template, so only `append_remaining_columns` adds them.
