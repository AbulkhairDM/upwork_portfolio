"""Process-data cleaning and reporting pipeline.

Reads a CSV of tag readings, removes bad-quality points, fills short gaps,
flags outliers, aggregates per tag per day and writes a formatted Excel report.

Usage:
    python pipeline.py sample_data/process_data.csv -o report.xlsx
"""
import argparse
import sys
from pathlib import Path

import pandas as pd

REQUIRED = {"Timestamp", "Tag", "Value", "Unit", "Quality"}


def load(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path, parse_dates=["Timestamp"])
    missing = REQUIRED - set(df.columns)
    if missing:
        sys.exit(f"Input is missing columns: {sorted(missing)}")
    return df


def clean(df: pd.DataFrame, z_limit: float = 4.0, max_gap: int = 3):
    """Return (clean_df, stats). Outliers use a robust z-score (median/MAD) per tag."""
    stats = {"rows_in": len(df)}
    df = df.copy()
    df["Value"] = pd.to_numeric(df["Value"], errors="coerce")
    bad = df["Quality"].str.lower() != "good"
    stats["bad_quality"] = int(bad.sum())
    df.loc[bad, "Value"] = float("nan")

    def flag(s: pd.Series) -> pd.Series:
        med = s.median()
        mad = (s - med).abs().median() or 1e-9
        return (0.6745 * (s - med) / mad).abs() > z_limit

    df["Outlier"] = df.groupby("Tag")["Value"].transform(flag)
    stats["outliers"] = int(df["Outlier"].sum())
    df.loc[df["Outlier"], "Value"] = float("nan")

    df = df.sort_values(["Tag", "Timestamp"])
    nan_before = int(df["Value"].isna().sum())
    df["Value"] = df.groupby("Tag")["Value"].transform(
        lambda s: s.interpolate(limit=max_gap, limit_area="inside")
    )
    stats["gaps_filled"] = nan_before - int(df["Value"].isna().sum())
    stats["still_missing"] = int(df["Value"].isna().sum())
    return df, stats


def aggregate(df: pd.DataFrame) -> pd.DataFrame:
    df = df.assign(Date=df["Timestamp"].dt.date)
    out = (
        df.groupby(["Tag", "Unit", "Date"])["Value"]
        .agg(Min="min", Max="max", Mean="mean", Count="count")
        .round(2)
        .reset_index()
    )
    return out


def export(daily: pd.DataFrame, stats: dict, path: Path) -> None:
    summary = pd.DataFrame(
        {"Check": list(stats), "Value": list(stats.values())}
    )
    with pd.ExcelWriter(path, engine="openpyxl") as xl:
        summary.to_excel(xl, sheet_name="Data quality", index=False)
        daily.to_excel(xl, sheet_name="Daily summary", index=False)
        for ws in xl.book.worksheets:
            ws.freeze_panes = "A2"
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = width + 3


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", type=Path)
    ap.add_argument("-o", "--output", type=Path, default=Path("report.xlsx"))
    ap.add_argument("--z-limit", type=float, default=4.0, help="robust z-score above which a point is an outlier")
    ap.add_argument("--max-gap", type=int, default=3, help="longest run of missing points to interpolate")
    a = ap.parse_args(argv)

    df, stats = clean(load(a.input), a.z_limit, a.max_gap)
    export(aggregate(df), stats, a.output)
    print(f"Done: {a.output}")
    for k, v in stats.items():
        print(f"  {k}: {v}")


if __name__ == "__main__":
    main()
