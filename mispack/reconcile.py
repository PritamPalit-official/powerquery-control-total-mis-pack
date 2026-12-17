"""Multi-layout ingestion engine (Layouts A/B/C) and Control-Total reconciliation gate."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd

from mispack.config import ABS_TOLERANCE_GBP, REL_TOLERANCE, STOCK_CODE_PATTERN


@dataclass(frozen=True)
class ReconciliationResult:
    fact_sales: pd.DataFrame
    control_totals: pd.DataFrame
    validation: pd.DataFrame
    ingestion_audit: pd.DataFrame
    summary: dict[str, object]


def _classify_layout(filename: str) -> tuple[str, str]:
    upper = filename.upper()
    if upper.startswith("UK_") and upper.endswith(".CSV"):
        return "A", "UK"
    if upper.startswith("EU_") and upper.endswith(".XLSX"):
        return "B", "Europe"
    if upper.startswith("ROW_") and upper.endswith(".XLSX"):
        return "C", "Rest of World"
    raise ValueError(f"Unrecognized source file naming convention: {filename}")


def _aggregate_transactional_df(
    df: pd.DataFrame,
    source_file: str,
    layout: str,
    region: str,
) -> tuple[pd.DataFrame, dict[str, object]]:
    """Apply rules R1-R5 to raw transaction rows and aggregate to Date x Country grain."""
    raw_rows = len(df)
    stock = df["StockCode"].astype(str).str.strip()
    valid_stock = stock.str.match(STOCK_CODE_PATTERN)
    dropped_r1 = int((~valid_stock).sum())

    price = pd.to_numeric(df["UnitPrice"], errors="coerce").fillna(0.0)
    valid_price = price > 0
    dropped_r2 = int((valid_stock & (~valid_price)).sum())

    clean = df.loc[valid_stock & valid_price].copy()
    inv = clean["InvoiceNo"].astype(str).str.strip()
    qty = pd.to_numeric(clean["Quantity"], errors="coerce").fillna(0.0)
    unit_p = pd.to_numeric(clean["UnitPrice"], errors="coerce").fillna(0.0)

    is_return_inv = inv.str.startswith("C")
    sale_mask = (~is_return_inv) & (qty > 0)
    ret_mask = is_return_inv & (qty < 0)
    dropped_r3_r4 = int((~(sale_mask | ret_mask)).sum())

    kept = clean.loc[sale_mask | ret_mask].copy()
    kept_inv = inv.loc[sale_mask | ret_mask]
    kept_qty = qty.loc[sale_mask | ret_mask]
    kept_p = unit_p.loc[sale_mask | ret_mask]
    kept_is_sale = sale_mask.loc[sale_mask | ret_mask]

    dt = pd.to_datetime(kept["InvoiceDate"])
    kept["Date"] = dt.dt.strftime("%Y-%m-%d")
    kept["Month"] = dt.dt.strftime("%Y-%m")
    kept["Revenue"] = np.where(kept_is_sale, kept_qty * kept_p, 0.0)
    kept["Returns"] = np.where(~kept_is_sale, kept_qty.abs() * kept_p, 0.0)
    kept["SaleInvoice"] = np.where(kept_is_sale, kept_inv, None)
    kept["Lines"] = 1

    grouped = (
        kept.groupby(["Date", "Month", "Country"], as_index=False)
        .agg(
            Revenue=("Revenue", "sum"),
            Returns=("Returns", "sum"),
            Orders=("SaleInvoice", "nunique"),
            Lines=("Lines", "sum"),
        )
        .sort_values(["Date", "Country"])
    )
    grouped["Revenue"] = grouped["Revenue"].round(2)
    grouped["Returns"] = grouped["Returns"].round(2)
    grouped["Orders"] = grouped["Orders"].astype(int)
    grouped["Lines"] = grouped["Lines"].astype(int)
    grouped.insert(3, "Region", region)
    grouped.insert(4, "Layout", layout)
    grouped.insert(5, "SourceFile", source_file)

    audit = {
        "SourceFile": source_file,
        "Layout": layout,
        "Region": region,
        "RawRows": raw_rows,
        "Dropped_R1_NonProduct": dropped_r1,
        "Dropped_R2_PriceLE0": dropped_r2,
        "Dropped_R3_R4_SignViolation": dropped_r3_r4,
        "CountedLines": int(len(kept)),
        "FactRows": int(len(grouped)),
    }
    return grouped, audit


def _ingest_single_file(file_path: Path) -> tuple[pd.DataFrame, dict[str, object]]:
    filename = file_path.name
    layout, region = _classify_layout(filename)

    if layout == "A":
        raw_df = pd.read_csv(file_path)
        return _aggregate_transactional_df(raw_df, filename, layout, region)

    if layout == "B":
        raw_df = pd.read_excel(file_path, sheet_name="EU_Dispatch_Log", header=3)
        raw_df = raw_df.rename(
            columns={
                "Order_Ref": "InvoiceNo",
                "SKU_Code": "StockCode",
                "Item_Desc": "Description",
                "Units": "Quantity",
                "Order_Timestamp": "InvoiceDate",
                "Unit_GBP": "UnitPrice",
                "Ship_Country": "Country",
            }
        )
        return _aggregate_transactional_df(raw_df, filename, layout, region)

    # Layout C: daily summary already in GBP 000 with Order_Count and no line count
    raw_df = pd.read_excel(file_path, sheet_name="Daily_Summary_GBP000", header=2)
    raw_rows = len(raw_df)
    dt = pd.to_datetime(raw_df["Date"])
    out = pd.DataFrame(
        {
            "Date": dt.dt.strftime("%Y-%m-%d"),
            "Month": dt.dt.strftime("%Y-%m"),
            "Country": raw_df["Country"].astype(str).str.strip(),
            "Region": region,
            "Layout": layout,
            "SourceFile": filename,
            "Revenue": (pd.to_numeric(raw_df["Gross_GBP_000"], errors="coerce").fillna(0.0) * 1000.0).round(2),
            "Returns": (pd.to_numeric(raw_df["Returns_GBP_000"], errors="coerce").fillna(0.0) * 1000.0).round(2),
            "Orders": pd.to_numeric(raw_df["Order_Count"], errors="coerce").fillna(0).astype(int),
            "Lines": pd.Series([pd.NA] * raw_rows, dtype="Int64"),
        }
    )
    audit = {
        "SourceFile": filename,
        "Layout": layout,
        "Region": region,
        "RawRows": raw_rows,
        "Dropped_R1_NonProduct": 0,
        "Dropped_R2_PriceLE0": 0,
        "Dropped_R3_R4_SignViolation": 0,
        "CountedLines": 0,
        "FactRows": int(len(out)),
    }
    return out, audit


def evaluate_validation(
    fact_sales: pd.DataFrame,
    control_totals: pd.DataFrame,
    abs_tol: float = ABS_TOLERANCE_GBP,
    rel_tol: float = REL_TOLERANCE,
) -> tuple[pd.DataFrame, dict[str, object]]:
    """Reconcile unified fact_sales against external control_totals with tolerance rules."""
    expected_files = set(control_totals["SourceFile"].astype(str))
    if len(fact_sales) > 0:
        unlisted_mask = ~fact_sales["SourceFile"].astype(str).isin(expected_files)
        unlisted_rows = int(unlisted_mask.sum())
        unlisted_files = sorted(fact_sales.loc[unlisted_mask, "SourceFile"].astype(str).unique().tolist())
    else:
        unlisted_rows = 0
        unlisted_files = []

    val_rows: list[dict[str, object]] = []
    for ct in control_totals.itertuples(index=False):
        src = str(ct.SourceFile)
        layout = str(ct.Layout)
        file_month = str(ct.FileMonth)
        exp_rev = float(ct.ExpectedRevenue)
        exp_ret = float(ct.ExpectedReturns)
        exp_ord = int(ct.ExpectedOrders)
        exp_lines = None if pd.isna(ct.ExpectedLines) else int(ct.ExpectedLines)

        sub = fact_sales.loc[fact_sales["SourceFile"] == src]
        rows_loaded = int(len(sub))
        rev_loaded = round(float(sub["Revenue"].sum()), 2) if rows_loaded > 0 else 0.0
        ret_loaded = round(float(sub["Returns"].sum()), 2) if rows_loaded > 0 else 0.0
        ord_loaded = int(sub["Orders"].sum()) if rows_loaded > 0 else 0
        lines_loaded = int(sub["Lines"].dropna().sum()) if rows_loaded > 0 else 0

        rev_diff = round(rev_loaded - exp_rev, 2)
        ret_diff = round(ret_loaded - exp_ret, 2)
        ord_diff = ord_loaded - exp_ord
        lines_diff: object = "n/a" if exp_lines is None else (lines_loaded - exp_lines)
        outside_month = int((sub["Month"].astype(str) != file_month).sum()) if rows_loaded > 0 else 0

        rev_tol = max(abs_tol, rel_tol * abs(exp_rev))
        ret_tol = max(abs_tol, rel_tol * abs(exp_ret))

        if rows_loaded == 0:
            status = "MISSING"
        elif (
            abs(rev_diff) <= rev_tol
            and abs(ret_diff) <= ret_tol
            and ord_diff == 0
            and (lines_diff == "n/a" or lines_diff == 0)
            and outside_month == 0
        ):
            status = "PASS"
        else:
            status = "FAIL"

        val_rows.append(
            {
                "SourceFile": src,
                "Layout": layout,
                "File month": file_month,
                "Rows loaded": rows_loaded,
                "Revenue loaded": rev_loaded,
                "Revenue expected": round(exp_rev, 2),
                "Revenue diff": rev_diff,
                "Returns diff": ret_diff,
                "Orders diff": ord_diff,
                "Lines diff": lines_diff,
                "Rows outside file month": outside_month,
                "Status": status,
            }
        )

    val_df = pd.DataFrame(val_rows)
    pass_count = int((val_df["Status"] == "PASS").sum())
    fail_count = int((val_df["Status"] == "FAIL").sum())
    missing_count = int((val_df["Status"] == "MISSING").sum())
    all_pass = (pass_count == len(val_df)) and (unlisted_rows == 0)

    total_rev = float(fact_sales["Revenue"].sum()) if len(fact_sales) else 0.0
    total_ret = float(fact_sales["Returns"].sum()) if len(fact_sales) else 0.0
    net_rev = total_rev - total_ret
    total_orders = int(fact_sales["Orders"].sum()) if len(fact_sales) else 0
    aov = (total_rev / total_orders) if total_orders > 0 else 0.0
    ret_rate = (total_ret / total_rev) if total_rev > 0 else 0.0

    summary: dict[str, object] = {
        "overall_status": "ALL CHECKS PASS" if all_pass else "CHECK FAILED - see table",
        "all_pass": all_pass,
        "files_expected": int(len(val_df)),
        "pass_count": pass_count,
        "fail_count": fail_count,
        "missing_count": missing_count,
        "unlisted_rows": unlisted_rows,
        "unlisted_files": unlisted_files,
        "total_gross_revenue": round(total_rev, 2),
        "total_returns": round(total_ret, 2),
        "net_revenue": round(net_rev, 2),
        "total_orders": total_orders,
        "aov": round(aov, 2),
        "return_rate": round(ret_rate, 6),
    }
    return val_df, summary


def load_and_reconcile(
    raw_dir: Path,
    control_totals_path: Path,
    abs_tol: float = ABS_TOLERANCE_GBP,
    rel_tol: float = REL_TOLERANCE,
) -> ReconciliationResult:
    """Ingest all CSV/XLSX drops in raw_dir, unify into fact_sales, and validate control totals."""
    control_totals = pd.read_csv(control_totals_path)
    if "ExpectedLines" in control_totals.columns:
        control_totals["ExpectedLines"] = control_totals["ExpectedLines"].astype("Int64")

    fact_frames: list[pd.DataFrame] = []
    audit_rows: list[dict[str, object]] = []

    for path in sorted(raw_dir.iterdir()):
        if not path.is_file() or path.name.startswith("~$"):
            continue
        if path.suffix.lower() not in {".csv", ".xlsx"}:
            continue
        frame, audit = _ingest_single_file(path)
        fact_frames.append(frame)
        audit_rows.append(audit)

    if fact_frames:
        fact_sales = pd.concat(fact_frames, ignore_index=True)
        fact_sales = fact_sales.sort_values(["Date", "Region", "Country", "SourceFile"]).reset_index(drop=True)
    else:
        fact_sales = pd.DataFrame(
            columns=["Date", "Month", "Country", "Region", "Layout", "SourceFile", "Revenue", "Returns", "Orders", "Lines"]
        )

    validation_df, summary = evaluate_validation(
        fact_sales=fact_sales,
        control_totals=control_totals,
        abs_tol=abs_tol,
        rel_tol=rel_tol,
    )
    audit_df = pd.DataFrame(audit_rows)

    return ReconciliationResult(
        fact_sales=fact_sales,
        control_totals=control_totals,
        validation=validation_df,
        ingestion_audit=audit_df,
        summary=summary,
    )
