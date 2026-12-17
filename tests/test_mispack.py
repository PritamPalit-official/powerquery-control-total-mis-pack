"""Unit tests covering Rules R1-R6, multi-layout ingestion, control-total validation, and Excel build."""

from pathlib import Path

import openpyxl
import pandas as pd

from mispack.excel_builder import build_mis_workbook
from mispack.generator import generate_dataset
from mispack.reconcile import _aggregate_transactional_df, load_and_reconcile


def test_rules_r1_to_r5_filtering():
    raw = pd.DataFrame(
        [
            # Valid sales line (2 * 10.0 = 20.0)
            {
                "InvoiceNo": "1001",
                "StockCode": "85123A",
                "Description": "ITEM A",
                "Quantity": 2,
                "InvoiceDate": "2010-07-05 10:00:00",
                "UnitPrice": 10.0,
                "Country": "United Kingdom",
            },
            # R1 drop: non-product stock code POST
            {
                "InvoiceNo": "1001",
                "StockCode": "POST",
                "Description": "POSTAGE",
                "Quantity": 1,
                "InvoiceDate": "2010-07-05 10:00:00",
                "UnitPrice": 18.0,
                "Country": "United Kingdom",
            },
            # R2 drop: price <= 0
            {
                "InvoiceNo": "1001",
                "StockCode": "22423",
                "Description": "FREE SAMPLE",
                "Quantity": 5,
                "InvoiceDate": "2010-07-05 10:00:00",
                "UnitPrice": 0.0,
                "Country": "United Kingdom",
            },
            # R3 valid return line: C-prefixed invoice + negative quantity (|-3| * 4.0 = 12.0)
            {
                "InvoiceNo": "C1002",
                "StockCode": "22423",
                "Description": "RETURNED",
                "Quantity": -3,
                "InvoiceDate": "2010-07-05 11:00:00",
                "UnitPrice": 4.0,
                "Country": "United Kingdom",
            },
            # R4 violation: non-C invoice with negative quantity must be excluded
            {
                "InvoiceNo": "1003W",
                "StockCode": "22423",
                "Description": "WRITEOFF",
                "Quantity": -2,
                "InvoiceDate": "2010-07-05 12:00:00",
                "UnitPrice": 5.0,
                "Country": "United Kingdom",
            },
        ]
    )
    fact, audit = _aggregate_transactional_df(raw, "UK_2010-07.csv", "A", "UK")
    assert len(fact) == 1
    row = fact.iloc[0]
    assert row["Revenue"] == 20.0
    assert row["Returns"] == 12.0
    assert row["Orders"] == 1
    assert row["Lines"] == 2
    assert audit["Dropped_R1_NonProduct"] == 1
    assert audit["Dropped_R2_PriceLE0"] == 1
    assert audit["Dropped_R3_R4_SignViolation"] == 1


def test_clean_reconciliation_passes_all_18_files(tmp_path: Path):
    raw_dir = tmp_path / "raw"
    ct_path = tmp_path / "control_totals.csv"
    generate_dataset(raw_dir, ct_path, seed=123, inject_defects=False)

    res = load_and_reconcile(raw_dir, ct_path)
    assert res.summary["overall_status"] == "ALL CHECKS PASS"
    assert res.summary["all_pass"] is True
    assert res.summary["pass_count"] == 18
    assert res.summary["fail_count"] == 0
    assert res.summary["missing_count"] == 0
    assert res.summary["unlisted_rows"] == 0

    # Verify Layout C leaves Lines as NA and validation marks Lines diff = "n/a"
    row_lines = res.fact_sales.loc[res.fact_sales["Layout"] == "C", "Lines"]
    assert row_lines.isna().all()
    val_c = res.validation.loc[res.validation["Layout"] == "C", "Lines diff"]
    assert (val_c == "n/a").all()


def test_defect_injection_catches_fail_missing_month_leak_and_unlisted(tmp_path: Path):
    raw_dir = tmp_path / "raw_defects"
    ct_path = tmp_path / "control_totals.csv"
    generate_dataset(raw_dir, ct_path, seed=123, inject_defects=True)

    res = load_and_reconcile(raw_dir, ct_path)
    assert res.summary["overall_status"] == "CHECK FAILED - see table"
    assert res.summary["all_pass"] is False
    assert res.summary["unlisted_rows"] > 0
    assert "UK_UNLISTED_2010-11.csv" in res.summary["unlisted_files"]

    status_map = dict(zip(res.validation["SourceFile"], res.validation["Status"]))
    assert status_map["UK_2010-10.csv"] == "FAIL"
    assert status_map["EU_2010-09.xlsx"] == "FAIL"
    assert status_map["ROW_2010-12.xlsx"] == "MISSING"

    eu_row = res.validation.loc[res.validation["SourceFile"] == "EU_2010-09.xlsx"].iloc[0]
    assert eu_row["Rows outside file month"] > 0


def test_excel_pack_has_8_tabs_tables_formulas_and_charts(tmp_path: Path):
    raw_dir = tmp_path / "raw"
    ct_path = tmp_path / "control_totals.csv"
    xlsx_path = tmp_path / "pack.xlsx"
    generate_dataset(raw_dir, ct_path, seed=42, inject_defects=False)
    res = load_and_reconcile(raw_dir, ct_path)
    build_mis_workbook(res, output_path=xlsx_path)

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    assert wb.sheetnames == [
        "README",
        "Dashboard",
        "Validation",
        "Assumptions",
        "KPI_Dictionary",
        "fact_sales",
        "control_totals",
        "Lists",
    ]
    assert len(wb["Dashboard"]._charts) == 2
    assert "fact_sales" in wb["fact_sales"].tables
    assert "control_totals" in wb["control_totals"].tables
    assert str(wb["Validation"]["B3"].value).startswith("=IF(")
    assert str(wb["Dashboard"]["A7"].value).startswith("=SUMIFS(")
