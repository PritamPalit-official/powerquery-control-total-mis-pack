"""Build packaged Tableau Public workbook (.twbx) backed by Tableau Hyper extracts."""

from __future__ import annotations

import shutil
import sys
from pathlib import Path

import pandas as pd

ROOT_DIR = Path(__file__).resolve().parent.parent
HELPER_DIR = Path(
    r"C:\Users\prita\.gemini\antigravity\brain\3c3cd7ed-f318-4a88-9962-9b4c4bfb4956\scratch"
)
sys.path.insert(0, str(HELPER_DIR))

from build_remaining_39_twbx import build_and_verify_twbx, prepare_sheet_spec  # noqa: E402


def main() -> None:
    fact_df = pd.read_csv(ROOT_DIR / "output" / "fact_sales.csv")
    val_df = pd.read_csv(ROOT_DIR / "output" / "validation_clean.csv")

    monthly_df = (
        fact_df.groupby(["Month", "Region"], as_index=False)
        .agg(Revenue=("Revenue", "sum"), Returns=("Returns", "sum"), Orders=("Orders", "sum"))
        .sort_values(["Month", "Region"])
    )
    monthly_df["Net_Revenue"] = (monthly_df["Revenue"] - monthly_df["Returns"]).round(2)

    region_df = (
        fact_df.groupby(["Region", "Layout"], as_index=False)
        .agg(Revenue=("Revenue", "sum"), Returns=("Returns", "sum"), Orders=("Orders", "sum"))
        .sort_values("Revenue", ascending=False)
    )

    countries_df = (
        fact_df.groupby(["Country", "Region"], as_index=False)
        .agg(Revenue=("Revenue", "sum"), Orders=("Orders", "sum"))
        .sort_values("Revenue", ascending=False)
        .head(10)
    )

    val_sheet_df = val_df[
        ["SourceFile", "Layout", "Status", "Revenue loaded", "Revenue expected", "Revenue diff"]
    ].copy()

    specs = [
        prepare_sheet_spec("Monthly Gross Revenue", monthly_df, 0),
        prepare_sheet_spec("Regional & Layout Tie-Out", region_df, 1),
        prepare_sheet_spec("Top 10 Countries", countries_df, 2),
        prepare_sheet_spec("Validation Variance Check", val_sheet_df, 3),
    ]
    sheets = [s for s in specs if s is not None]
    assert len(sheets) == 4, f"Expected 4 sheet specs, got {len(sheets)}"

    twbx_path = ROOT_DIR / "tableau" / "powerquery_control_total_mis_cockpit.twbx"
    size_bytes = build_and_verify_twbx(
        name_slug="powerquery_control_total_mis_cockpit",
        dashboard_title="PowerQuery Control-Total MIS Cockpit",
        twbx_out=twbx_path,
        sheets=sheets,
    )
    print(f"Built {twbx_path} ({size_bytes:,} bytes)")

    staging_dir = Path(r"C:\Tableau_Workbooks_39")
    staging_dir.mkdir(parents=True, exist_ok=True)
    staged_twbx = staging_dir / twbx_path.name
    shutil.copy2(twbx_path, staged_twbx)
    print(f"Staged outside OneDrive -> {staged_twbx}")


if __name__ == "__main__":
    main()
