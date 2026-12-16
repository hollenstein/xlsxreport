"""Write the synthetic table of the integration tests to `tests/integration/testdata/`.

The table is random but reproducible: it uses a fixed seed. It mimics a small result
table of a quantitative proteomics experiment with three samples (`A`, `B`, `C`) and
two comparisons (`A vs B`, `A vs C`), and holds no real data. Usage:

    uv run python scripts/make_test_table.py

The golden workbooks are made from this table. After changing it, regenerate them with
`scripts/regenerate_golden_files.py` and check the differences.
"""

from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

OUTPUT_PATH = (
    Path(__file__).resolve().parents[1]
    / "tests"
    / "integration"
    / "testdata"
    / "table.tsv"
)
NUM_ROWS = 12
SAMPLES = ["A", "B", "C"]
COMPARISONS = ["A vs B", "A vs C"]
SEED = 20261216


def main() -> None:
    make_table().to_csv(OUTPUT_PATH, sep="\t", index=False)
    print(f"Wrote {OUTPUT_PATH}")


def make_table() -> pd.DataFrame:
    rng = np.random.default_rng(SEED)
    rows = np.arange(1, NUM_ROWS + 1)
    table = pd.DataFrame(
        {
            "Protein ID": [f"P{row:03d}" for row in rows],
            "Gene name": [f"GENE{row}" for row in rows],
            "Description": [f"Synthetic protein {row}" for row in rows],
            "Sequence window": [
                "".join(rng.choice(list("ACDEFGHIKLMNPQRSTVWY"), 15)) for _ in rows
            ],
            "Sequence coverage": rng.uniform(0, 100, NUM_ROWS).round(1),
            "Probability": rng.uniform(0.5, 1, NUM_ROWS).round(3),
            "Peptides": rng.integers(1, 30, NUM_ROWS),
            "Valid": rng.random(NUM_ROWS) < 0.8,
            "Potential contaminant": rng.random(NUM_ROWS) < 0.2,
        }
    )
    table.loc[[2, 7], "Gene name"] = np.nan

    for sample in SAMPLES:
        table[f"Spectral count {sample}"] = rng.integers(0, 50, NUM_ROWS)
    spectral_counts = [f"Spectral count {sample}" for sample in SAMPLES]
    table["Spectral count Combined"] = table[spectral_counts].sum(axis=1)
    for sample in SAMPLES:
        table[f"Events {sample}"] = rng.integers(0, 4, NUM_ROWS)
    table["Events total"] = table[[f"Events {s}" for s in SAMPLES]].sum(axis=1)
    for sample in SAMPLES:
        table[f"Intensity {sample}"] = rng.uniform(18, 32, NUM_ROWS).round(2)
    for sample in SAMPLES:
        table[f"Expression {sample}"] = (2 ** rng.uniform(16, 34, NUM_ROWS)).round()
    table.loc[[1, 5], "Intensity B"] = np.nan
    table.loc[[1, 9], "Expression C"] = np.nan
    table.loc[[3], "Expression A"] = 0

    for comparison in COMPARISONS:
        p_values = rng.uniform(0, 1, NUM_ROWS).round(4)
        table[f"P-value {comparison}"] = p_values
        table[f"Adjusted p-value {comparison}"] = np.minimum(p_values * 3, 1).round(4)
        table[f"Ratio [log2] {comparison}"] = rng.normal(0, 2, NUM_ROWS).round(3)
        average = rng.uniform(18, 30, NUM_ROWS).round(2)
        table[f"Average expression {comparison}"] = average
    missing_columns = [
        "P-value A vs C",
        "Adjusted p-value A vs C",
        "Ratio [log2] A vs C",
    ]
    table.loc[[4], missing_columns] = np.nan

    table["Comment"] = ["Checked manually" if row in (1, 7) else None for row in rows]
    return table


if __name__ == "__main__":
    main()
