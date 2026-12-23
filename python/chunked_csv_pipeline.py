"""Bounded-memory CSV aggregation pipeline using Pandas chunks.

Guide: https://python.enterpriseops.dev/posts/pandas-export-dataframe-to-excel-multiple-sheets-formatted-tables-openpyxl/
"""

from __future__ import annotations

from pathlib import Path
import pandas as pd


def aggregate_ledger_csv(
    csv_path: Path,
    group_col: str = "cost_center",
    amount_col: str = "amount_usd",
    chunk_size: int = 100_000,
) -> pd.DataFrame:
    """Stream a large ledger CSV in fixed-size chunks and sum by group_col.

    Uses categorical dtypes for low-cardinality grouping columns and float64
    accumulation to keep peak RAM usage flat across multi-GB exports.
    """
    if not csv_path.exists():
        raise FileNotFoundError(f"CSV file not found: {csv_path}")

    running_totals: pd.Series | None = None

    reader = pd.read_csv(
        csv_path,
        usecols=[group_col, amount_col],
        dtype={group_col: "string", amount_col: "float64"},
        chunksize=chunk_size,
    )

    for chunk in reader:
        chunk[group_col] = chunk[group_col].fillna("UNASSIGNED").str.strip()
        partial = chunk.groupby(group_col, observed=True)[amount_col].sum()
        if running_totals is None:
            running_totals = partial
        else:
            running_totals = running_totals.add(partial, fill_value=0.0)

    if running_totals is None:
        return pd.DataFrame(columns=[group_col, amount_col])

    result = running_totals.reset_index(name=amount_col)
    return result.sort_values(by=amount_col, ascending=False).reset_index(drop=True)


if __name__ == "__main__":
    sample = Path("ledger_export.csv")
    if sample.exists():
        summary = aggregate_ledger_csv(sample)
        print(summary.head(20).to_string(index=False))
    else:
        print("Place a ledger_export.csv file in the working directory to run.")
