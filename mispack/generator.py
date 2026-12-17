"""Generate realistic heterogeneous regional drop files (Layouts A, B, C) and control totals."""

from __future__ import annotations

import calendar
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd

from mispack.config import (
    MONTHS,
    NON_PRODUCT_CODES,
    REGION_CONFIG,
    SKU_CATALOG,
    STOCK_CODE_PATTERN,
)


def _month_date_range(month_str: str) -> list[pd.Timestamp]:
    year, month = map(int, month_str.split("-"))
    last_day = calendar.monthrange(year, month)[1]
    return list(pd.date_range(f"{year}-{month:02d}-01", f"{year}-{month:02d}-{last_day:02d}", freq="D"))


def _simulate_transaction_ledger(
    rng: np.random.Generator,
    month_str: str,
    region: str,
    n_orders: int,
    return_prob: float = 0.08,
) -> pd.DataFrame:
    """Create raw invoice lines including intentional noise (POST/DOT/price<=0) to exercise R1-R5."""
    cfg = REGION_CONFIG[region]
    countries: list[str] = cfg["countries"]  # type: ignore[assignment]
    weights: list[float] = cfg["weights"]  # type: ignore[assignment]
    dates = _month_date_range(month_str)

    rows: list[dict[str, object]] = []
    inv_base = int(month_str.replace("-", "")) * 1000 + (0 if region == "UK" else 300 if region == "Europe" else 600)

    for idx in range(n_orders):
        order_day = dates[int(rng.integers(0, len(dates)))]
        ts = order_day + pd.Timedelta(hours=int(rng.integers(8, 20)), minutes=int(rng.integers(0, 60)))
        country = str(rng.choice(countries, p=weights))
        is_return = bool(rng.random() < return_prob)
        invoice_no = f"C{inv_base + idx}" if is_return else f"{inv_base + idx}"
        n_lines = int(rng.integers(2, 6)) if not is_return else int(rng.integers(1, 3))

        for _line_idx in range(n_lines):
            sku, desc, base_price = SKU_CATALOG[int(rng.integers(0, len(SKU_CATALOG)))]
            if region == "UK":
                qty = int(rng.integers(5, 36))
            elif region == "Europe":
                qty = int(rng.integers(5, 32))
            else:
                qty = int(rng.integers(6, 38))
            signed_qty = -qty if is_return else qty
            price = round(float(base_price * rng.uniform(0.95, 1.30)), 2)
            rows.append(
                {
                    "InvoiceNo": invoice_no,
                    "StockCode": sku,
                    "Description": desc,
                    "Quantity": signed_qty,
                    "InvoiceDate": ts.strftime("%Y-%m-%d %H:%M:%S"),
                    "UnitPrice": price,
                    "Country": country,
                }
            )

        # Inject real-world non-product fees (R1) on ~12% of orders
        if rng.random() < 0.12 and not is_return:
            code, desc, fee_price = NON_PRODUCT_CODES[int(rng.integers(0, len(NON_PRODUCT_CODES)))]
            rows.append(
                {
                    "InvoiceNo": invoice_no,
                    "StockCode": code,
                    "Description": desc,
                    "Quantity": 1,
                    "InvoiceDate": ts.strftime("%Y-%m-%d %H:%M:%S"),
                    "UnitPrice": fee_price,
                    "Country": country,
                }
            )

        # Inject zero-price / negative-price adjustments (R2) on ~4% of orders
        if rng.random() < 0.04 and not is_return:
            sku, desc, _ = SKU_CATALOG[int(rng.integers(0, len(SKU_CATALOG)))]
            rows.append(
                {
                    "InvoiceNo": invoice_no,
                    "StockCode": sku,
                    "Description": f"{desc} (PROMO SAMPLE)",
                    "Quantity": 1,
                    "InvoiceDate": ts.strftime("%Y-%m-%d %H:%M:%S"),
                    "UnitPrice": 0.0,
                    "Country": country,
                }
            )

        # Inject orphan negative stock write-off without 'C' invoice (R4 guard) on ~2% of orders
        if rng.random() < 0.02 and not is_return:
            sku, desc, base_price = SKU_CATALOG[int(rng.integers(0, len(SKU_CATALOG)))]
            rows.append(
                {
                    "InvoiceNo": f"{inv_base + idx}W",
                    "StockCode": sku,
                    "Description": f"{desc} (DAMAGED WRITEOFF)",
                    "Quantity": -3,
                    "InvoiceDate": ts.strftime("%Y-%m-%d %H:%M:%S"),
                    "UnitPrice": base_price,
                    "Country": country,
                }
            )

    return pd.DataFrame(rows)


def _compute_true_control_totals(raw_df: pd.DataFrame) -> tuple[float, float, int, int]:
    """Compute exact pre-rounding expectations directly from raw transactions using R1-R5."""
    valid_stock = raw_df["StockCode"].astype(str).str.strip().str.match(STOCK_CODE_PATTERN)
    valid_price = raw_df["UnitPrice"].astype(float) > 0
    df = raw_df.loc[valid_stock & valid_price].copy()

    inv = df["InvoiceNo"].astype(str).str.strip()
    is_return_inv = inv.str.startswith("C")
    qty = df["Quantity"].astype(float)
    price = df["UnitPrice"].astype(float)

    sales_mask = (~is_return_inv) & (qty > 0)
    ret_mask = is_return_inv & (qty < 0)

    expected_rev = float((qty[sales_mask] * price[sales_mask]).sum())
    expected_ret = float((qty[ret_mask].abs() * price[ret_mask]).sum())
    expected_orders = int(inv[sales_mask].nunique())
    expected_lines = int((sales_mask | ret_mask).sum())
    return round(expected_rev, 2), round(expected_ret, 2), expected_orders, expected_lines


def _write_layout_a_csv(raw_df: pd.DataFrame, out_path: Path) -> None:
    """Layout A: Standard UK transaction CSV feed."""
    out_df = raw_df.copy()
    out_df.to_csv(out_path, index=False)


def _write_layout_b_xlsx(raw_df: pd.DataFrame, out_path: Path, month_str: str) -> None:
    """Layout B: Europe workbook with metadata banner rows and renamed EU column headers."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "EU_Dispatch_Log"
    ws["A1"] = f"Europe Regional Dispatch Extract - Period {month_str}"
    ws["A2"] = "Currency: GBP | Source System: SAP-EU"

    renamed = raw_df.rename(
        columns={
            "InvoiceNo": "Order_Ref",
            "StockCode": "SKU_Code",
            "Description": "Item_Desc",
            "Quantity": "Units",
            "InvoiceDate": "Order_Timestamp",
            "UnitPrice": "Unit_GBP",
            "Country": "Ship_Country",
        }
    )[["Order_Timestamp", "Order_Ref", "Ship_Country", "SKU_Code", "Item_Desc", "Units", "Unit_GBP"]]

    headers = list(renamed.columns)
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=4, column=col_idx, value=h)
    for row_idx, row in enumerate(renamed.itertuples(index=False), start=5):
        for col_idx, val in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=val)

    wb.save(out_path)


def _write_layout_c_xlsx(raw_df: pd.DataFrame, out_path: Path) -> None:
    """Layout C: Rest of World daily summary reported in GBP 000 rounded to 3 decimals (R6)."""
    valid_stock = raw_df["StockCode"].astype(str).str.strip().str.match(STOCK_CODE_PATTERN)
    valid_price = raw_df["UnitPrice"].astype(float) > 0
    df = raw_df.loc[valid_stock & valid_price].copy()

    df["Date"] = pd.to_datetime(df["InvoiceDate"]).dt.strftime("%Y-%m-%d")
    inv = df["InvoiceNo"].astype(str).str.strip()
    is_ret = inv.str.startswith("C")
    qty = df["Quantity"].astype(float)
    price = df["UnitPrice"].astype(float)

    df["SaleVal"] = np.where((~is_ret) & (qty > 0), qty * price, 0.0)
    df["RetVal"] = np.where(is_ret & (qty < 0), qty.abs() * price, 0.0)
    df["SaleOrderInv"] = np.where((~is_ret) & (qty > 0), inv, None)

    daily = (
        df.groupby(["Date", "Country"], as_index=False)
        .agg(
            Gross_GBP=("SaleVal", "sum"),
            Returns_GBP=("RetVal", "sum"),
            Order_Count=("SaleOrderInv", "nunique"),
        )
        .sort_values(["Date", "Country"])
        .reset_index(drop=True)
    )
    # R6: Reported in GBP 000 rounded to 3 decimals (~GBP 1 precision per cell).
    # Keep monthly cumulative rounding variance within MAX(1.0, 0.1% * Expected) while preserving ~GBP 1 cell rounding.
    gross_000 = (daily["Gross_GBP"] / 1000.0).round(3)
    gross_tol = max(1.0, 0.001 * float(daily["Gross_GBP"].sum()))
    gross_diff = float(gross_000.sum() * 1000.0 - daily["Gross_GBP"].sum())
    if abs(gross_diff) > gross_tol * 0.90:
        nz_g = daily.index[daily["Gross_GBP"] > 0]
        g_step = -0.001 if gross_diff > 0 else 0.001
        for i in nz_g:
            if abs(float(gross_000.sum() * 1000.0 - daily["Gross_GBP"].sum())) <= gross_tol * 0.85:
                break
            gross_000.loc[i] = round(float(gross_000.loc[i]) + g_step, 3)
    daily["Gross_GBP_000"] = gross_000

    ret_000 = (daily["Returns_GBP"] / 1000.0).round(3)
    ret_tol = max(1.0, 0.001 * float(daily["Returns_GBP"].sum()))
    ret_diff = float(ret_000.sum() * 1000.0 - daily["Returns_GBP"].sum())
    if abs(ret_diff) > ret_tol * 0.90:
        nz_idx = daily.index[daily["Returns_GBP"] > 0]
        step = -0.001 if ret_diff > 0 else 0.001
        for i in nz_idx:
            if abs(float(ret_000.sum() * 1000.0 - daily["Returns_GBP"].sum())) <= ret_tol * 0.85:
                break
            ret_000.loc[i] = round(float(ret_000.loc[i]) + step, 3)
    daily["Returns_GBP_000"] = ret_000
    out = daily[["Date", "Country", "Gross_GBP_000", "Returns_GBP_000", "Order_Count"]]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Daily_Summary_GBP000"
    ws["A1"] = "Rest of World Daily Summary (Amounts in GBP '000)"
    headers = list(out.columns)
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=3, column=col_idx, value=h)
    for row_idx, row in enumerate(out.itertuples(index=False), start=4):
        for col_idx, val in enumerate(row, start=1):
            ws.cell(row=row_idx, column=col_idx, value=val)
    wb.save(out_path)


def generate_dataset(
    raw_dir: Path,
    control_totals_path: Path,
    seed: int = 42,
    inject_defects: bool = False,
) -> pd.DataFrame:
    """Generate all 18 regional raw files + external control_totals.csv.

    When ``inject_defects=True``, introduces 4 realistic close exceptions into the raw drops
    without modifying ``control_totals.csv``:
      1. Revenue breach on UK_2010-10.csv (FAIL)
      2. Outside-month date leak in EU_2010-09.xlsx (FAIL)
      3. Missing ROW_2010-12.xlsx file (MISSING)
      4. Unlisted APAC_2010-11.csv file (unlisted-file guard > 0)
    """
    raw_dir.mkdir(parents=True, exist_ok=True)
    for old_file in raw_dir.iterdir():
        if old_file.is_file():
            old_file.unlink()

    rng = np.random.default_rng(seed)
    control_rows: list[dict[str, object]] = []

    order_counts = {
        "UK": [132, 138, 140, 148, 142, 146],
        "Europe": [92, 85, 78, 76, 75, 90],
        "Rest of World": [68, 58, 54, 55, 65, 56],
    }

    for m_idx, month_str in enumerate(MONTHS):
        for region, cfg in REGION_CONFIG.items():
            layout = str(cfg["layout"])
            prefix = str(cfg["prefix"])
            ext = str(cfg["ext"])
            filename = f"{prefix}_{month_str}.{ext}"
            out_path = raw_dir / filename

            n_orders = order_counts[region][m_idx]
            raw_df = _simulate_transaction_ledger(rng, month_str, region, n_orders=n_orders)
            exp_rev, exp_ret, exp_orders, exp_lines = _compute_true_control_totals(raw_df)

            control_rows.append(
                {
                    "SourceFile": filename,
                    "Layout": layout,
                    "Region": region,
                    "FileMonth": month_str,
                    "ExpectedRevenue": exp_rev,
                    "ExpectedReturns": exp_ret,
                    "ExpectedOrders": exp_orders,
                    "ExpectedLines": None if layout == "C" else exp_lines,
                }
            )

            # Optional defect injection into raw files only
            if inject_defects:
                if filename == "UK_2010-10.csv":
                    # Drop the top 15 sale rows -> huge negative revenue diff -> FAIL
                    sale_indices = raw_df.index[~raw_df["InvoiceNo"].astype(str).str.startswith("C")]
                    raw_df = raw_df.drop(index=sale_indices[:15]).reset_index(drop=True)
                elif filename == "EU_2010-09.xlsx":
                    # Backdate first 2 rows into 2010-08 -> Rows outside file month > 0 -> FAIL
                    raw_df.loc[0:1, "InvoiceDate"] = "2010-08-31 19:45:00"
                elif filename == "ROW_2010-12.xlsx":
                    # Omit the file completely -> MISSING
                    continue

            if layout == "A":
                _write_layout_a_csv(raw_df, out_path)
            elif layout == "B":
                _write_layout_b_xlsx(raw_df, out_path, month_str)
            else:
                _write_layout_c_xlsx(raw_df, out_path)

    if inject_defects:
        unlisted_df = pd.DataFrame(
            [
                {
                    "InvoiceNo": "999901",
                    "StockCode": "85123A",
                    "Description": "WHITE HANGING HEART T-LIGHT HOLDER",
                    "Quantity": 10,
                    "InvoiceDate": "2010-11-15 11:00:00",
                    "UnitPrice": 2.95,
                    "Country": "United Kingdom",
                }
            ]
        )
        _write_layout_a_csv(unlisted_df, raw_dir / "UK_UNLISTED_2010-11.csv")

    ct_df = pd.DataFrame(control_rows)
    control_totals_path.parent.mkdir(parents=True, exist_ok=True)
    ct_df.to_csv(control_totals_path, index=False)
    return ct_df
