"""Build the 8-tab formula-driven Control-Total MIS Pack Excel workbook (.xlsx)."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

from mispack.config import (
    ABS_TOLERANCE_GBP,
    ALL_COUNTRIES,
    BUSINESS_RULES,
    KPI_DICTIONARY,
    MONTHS,
    REL_TOLERANCE,
)
from mispack.reconcile import ReconciliationResult

NAVY_FILL = PatternFill("solid", fgColor="1F3864")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
YELLOW_FILL = PatternFill("solid", fgColor="FFF2CC")
BANNER_FILL = PatternFill("solid", fgColor="FCE4D6")
PASS_FILL = PatternFill("solid", fgColor="E2EFDA")
FAIL_FILL = PatternFill("solid", fgColor="FADBD8")
MISSING_FILL = PatternFill("solid", fgColor="FFF2CC")

TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1F3864")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
SUBHEADER_FONT = Font(name="Calibri", size=11, bold=True, color="1F3864")
BOLD_FONT = Font(name="Calibri", size=11, bold=True)
INPUT_BLUE_FONT = Font(name="Calibri", size=11, bold=True, color="0000FF")
KPI_VAL_FONT = Font(name="Calibri", size=13, bold=True, color="1F3864")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def _auto_fit(ws, min_width: int = 10, max_width: int = 44) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        longest = 0
        for cell in col:
            val = cell.value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                continue
            longest = max(longest, len(s))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, longest + 4))


def _style_header_row(ws, row_idx: int, start_col: int, end_col: int) -> None:
    for c in range(start_col, end_col + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.fill = NAVY_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _build_readme_sheet(wb: Workbook, result: ReconciliationResult) -> None:
    ws = wb.create_sheet("README")
    ws.views.sheetView[0].showGridLines = True
    ws["A1"] = "Control-Total MIS Pack: Multi-Region Sales & Reconciliation Workbook"
    ws["A1"].font = TITLE_FONT
    ws["A3"] = (
        f"Automated close status at export: {result.summary['overall_status']} "
        f"({result.summary['pass_count']}/{result.summary['files_expected']} control checks passed)."
    )
    ws["A3"].fill = PASS_FILL if result.summary["all_pass"] else FAIL_FILL
    ws["A3"].font = BOLD_FONT

    ws["A5"] = "Legend: blue text = editable tolerance input; yellow cell = interactive filter dropdown; all KPIs & status cells are formula-driven."
    ws["A7"] = "Workbook Tabs:"
    ws["A7"].font = SUBHEADER_FONT
    lines = [
        "  Dashboard - Interactive Month & Region dropdowns (yellow cells), 6 executive KPI cards, Monthly Revenue & Top-10 Country tables + charts.",
        "  Validation - Automated control-total reconciliation gate across all 18 regional source files plus unlisted-file guard.",
        "  Assumptions - Absolute/relative reconciliation tolerances and business rules R1-R6 governing ingestion.",
        "  KPI_Dictionary - Metric formulas, business definitions, and analytical caveats.",
        "  fact_sales - Unified standardized table loaded from Layout A (UK CSV), Layout B (EU XLSX), and Layout C (ROW GBP'000 XLSX).",
        "  control_totals - External expected control totals per SourceFile computed outside the Excel reporting layer.",
        "  Lists - Dropdown source ranges and helper ranking keys backing the Dashboard Top-10 country table.",
    ]
    for idx, text in enumerate(lines, start=8):
        ws.cell(row=idx, column=1, value=text)
    ws.column_dimensions["A"].width = 115


def _build_assumptions_sheet(wb: Workbook, abs_tol: float, rel_tol: float) -> None:
    ws = wb.create_sheet("Assumptions")
    ws["A1"] = "Assumptions and business rules"
    ws["A1"].font = TITLE_FONT

    ws["A3"] = "Absolute tolerance on money totals (GBP)"
    ws["B3"] = abs_tol
    ws["B3"].font = INPUT_BLUE_FONT
    ws["B3"].number_format = "#,##0.00"
    ws["A4"] = "Relative tolerance on money totals"
    ws["B4"] = rel_tol
    ws["B4"].font = INPUT_BLUE_FONT
    ws["B4"].number_format = "0.0%"

    ws["A6"] = "Business rules"
    ws["A6"].font = SUBHEADER_FONT
    for idx, rule in enumerate(BUSINESS_RULES, start=7):
        ws.cell(row=idx, column=1, value=rule)

    ws.column_dimensions["A"].width = 108
    ws.column_dimensions["B"].width = 16


def _build_kpi_dict_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet("KPI_Dictionary")
    ws["A1"] = "KPI dictionary"
    ws["A1"].font = TITLE_FONT
    headers = ["KPI", "Definition", "Caveat"]
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=3, column=c_idx, value=h)
    _style_header_row(ws, 3, 1, 3)

    for r_idx, (kpi, defn, caveat) in enumerate(KPI_DICTIONARY, start=4):
        ws.cell(row=r_idx, column=1, value=kpi).font = BOLD_FONT
        ws.cell(row=r_idx, column=2, value=defn)
        ws.cell(row=r_idx, column=3, value=caveat)
        for c in range(1, 4):
            ws.cell(row=r_idx, column=c).border = THIN_BORDER

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 62
    ws.column_dimensions["C"].width = 52


def _build_fact_sales_sheet(wb: Workbook, fact_sales: pd.DataFrame) -> int:
    ws = wb.create_sheet("fact_sales")
    headers = ["Date", "Month", "Country", "Region", "Layout", "SourceFile", "Revenue", "Returns", "Orders", "Lines"]
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c_idx, value=h)
    _style_header_row(ws, 1, 1, len(headers))

    for r_idx, row in enumerate(fact_sales.itertuples(index=False), start=2):
        dt_val = pd.to_datetime(row.Date).date() if not pd.isna(row.Date) else None
        ws.cell(row=r_idx, column=1, value=dt_val).number_format = "yyyy-mm-dd"
        ws.cell(row=r_idx, column=2, value=str(row.Month))
        ws.cell(row=r_idx, column=3, value=str(row.Country))
        ws.cell(row=r_idx, column=4, value=str(row.Region))
        ws.cell(row=r_idx, column=5, value=str(row.Layout))
        ws.cell(row=r_idx, column=6, value=str(row.SourceFile))
        c_rev = ws.cell(row=r_idx, column=7, value=float(row.Revenue))
        c_rev.number_format = "#,##0.00"
        c_ret = ws.cell(row=r_idx, column=8, value=float(row.Returns))
        c_ret.number_format = "#,##0.00"
        c_ord = ws.cell(row=r_idx, column=9, value=int(row.Orders))
        c_ord.number_format = "#,##0"
        lines_val = None if pd.isna(row.Lines) else int(row.Lines)
        c_lines = ws.cell(row=r_idx, column=10, value=lines_val)
        c_lines.number_format = "#,##0"

    last_row = max(2, len(fact_sales) + 1)
    tbl = Table(displayName="fact_sales", ref=f"A1:J{last_row}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tbl)
    ws.freeze_panes = "A2"
    _auto_fit(ws)
    return last_row


def _build_control_totals_sheet(wb: Workbook, control_totals: pd.DataFrame) -> int:
    ws = wb.create_sheet("control_totals")
    headers = [
        "SourceFile",
        "Layout",
        "Region",
        "FileMonth",
        "ExpectedRevenue",
        "ExpectedReturns",
        "ExpectedOrders",
        "ExpectedLines",
    ]
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=1, column=c_idx, value=h)
    _style_header_row(ws, 1, 1, len(headers))

    for r_idx, row in enumerate(control_totals.itertuples(index=False), start=2):
        ws.cell(row=r_idx, column=1, value=str(row.SourceFile))
        ws.cell(row=r_idx, column=2, value=str(row.Layout))
        ws.cell(row=r_idx, column=3, value=str(row.Region))
        ws.cell(row=r_idx, column=4, value=str(row.FileMonth))
        c_rev = ws.cell(row=r_idx, column=5, value=float(row.ExpectedRevenue))
        c_rev.number_format = "#,##0.00"
        c_ret = ws.cell(row=r_idx, column=6, value=float(row.ExpectedReturns))
        c_ret.number_format = "#,##0.00"
        c_ord = ws.cell(row=r_idx, column=7, value=int(row.ExpectedOrders))
        c_ord.number_format = "#,##0"
        exp_lines = None if pd.isna(row.ExpectedLines) else int(row.ExpectedLines)
        c_lines = ws.cell(row=r_idx, column=8, value=exp_lines)
        c_lines.number_format = "#,##0"

    last_row = max(2, len(control_totals) + 1)
    tbl = Table(displayName="control_totals", ref=f"A1:H{last_row}")
    tbl.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(tbl)
    ws.freeze_panes = "A2"
    _auto_fit(ws)
    return last_row


def _build_lists_sheet(wb: Workbook, countries: list[str]) -> int:
    ws = wb.create_sheet("Lists")
    ws["A1"] = "Months"
    ws["C1"] = "Regions"
    ws["E1"] = "Country"
    ws["F1"] = "Revenue (selection)"
    ws["G1"] = "Rank key"
    for col in (1, 3, 5, 6, 7):
        ws.cell(row=1, column=col).fill = NAVY_FILL
        ws.cell(row=1, column=col).font = HEADER_FONT

    month_choices = ["All"] + MONTHS
    for idx, m in enumerate(month_choices, start=2):
        ws.cell(row=idx, column=1, value=m)

    region_choices = ["All", "UK", "Europe", "Rest of World"]
    for idx, reg in enumerate(region_choices, start=2):
        ws.cell(row=idx, column=3, value=reg)

    last_country_row = 1 + len(countries)
    for idx, country in enumerate(countries, start=2):
        ws.cell(row=idx, column=5, value=country)
        c_rev = ws.cell(
            row=idx,
            column=6,
            value=f"=SUMIFS(fact_sales[Revenue],fact_sales[Country],E{idx},fact_sales[Month],Dashboard!$D$3,fact_sales[Region],Dashboard!$D$4)",
        )
        c_rev.number_format = "#,##0.00"
        c_key = ws.cell(row=idx, column=7, value=f"=F{idx}+ROW()/1000000000")
        c_key.number_format = "#,##0.000000"

    _auto_fit(ws)
    return last_country_row


def _build_validation_sheet(wb: Workbook, n_control_files: int) -> None:
    ws = wb.create_sheet("Validation")
    ws["A1"] = "Validation: do the loaded files tie to their control totals?"
    ws["A1"].font = TITLE_FONT

    last_r = 6 + max(1, n_control_files)
    ws["A3"] = "Overall status"
    ws["A3"].font = BOLD_FONT
    ws["B3"] = f'=IF(AND(COUNTIF(L7:L{last_r},"PASS")=ROWS(L7:L{last_r}),B4=0),"ALL CHECKS PASS","CHECK FAILED - see table")'
    ws["B3"].font = BOLD_FONT

    ws["A4"] = "Rows loaded from files not in control_totals"
    ws["B4"] = "=SUMPRODUCT(--(COUNTIF(control_totals[SourceFile],fact_sales[SourceFile])=0))"
    ws["B4"].number_format = "#,##0"

    headers = [
        "SourceFile",
        "Layout",
        "File month",
        "Rows loaded",
        "Revenue loaded",
        "Revenue expected",
        "Revenue diff",
        "Returns diff",
        "Orders diff",
        "Lines diff",
        "Rows outside file month",
        "Status",
    ]
    for c_idx, h in enumerate(headers, start=1):
        ws.cell(row=6, column=c_idx, value=h)
    _style_header_row(ws, 6, 1, len(headers))

    for idx in range(n_control_files):
        r = 7 + idx
        ws.cell(row=r, column=1, value=f"=INDEX(control_totals[SourceFile],ROWS($A$7:A{r}))")
        ws.cell(row=r, column=2, value=f"=INDEX(control_totals[Layout],ROWS($A$7:A{r}))")
        ws.cell(row=r, column=3, value=f"=INDEX(control_totals[FileMonth],ROWS($A$7:A{r}))")
        ws.cell(row=r, column=4, value=f"=COUNTIFS(fact_sales[SourceFile],A{r})").number_format = "#,##0"
        ws.cell(row=r, column=5, value=f"=SUMIFS(fact_sales[Revenue],fact_sales[SourceFile],A{r})").number_format = "#,##0.00"
        ws.cell(row=r, column=6, value=f"=INDEX(control_totals[ExpectedRevenue],ROWS($A$7:A{r}))").number_format = "#,##0.00"
        ws.cell(row=r, column=7, value=f"=E{r}-F{r}").number_format = "#,##0.00"
        ws.cell(
            row=r,
            column=8,
            value=f"=SUMIFS(fact_sales[Returns],fact_sales[SourceFile],A{r})-INDEX(control_totals[ExpectedReturns],ROWS($A$7:A{r}))",
        ).number_format = "#,##0.00"
        ws.cell(
            row=r,
            column=9,
            value=f"=SUMIFS(fact_sales[Orders],fact_sales[SourceFile],A{r})-INDEX(control_totals[ExpectedOrders],ROWS($A$7:A{r}))",
        ).number_format = "#,##0"
        ws.cell(
            row=r,
            column=10,
            value=f'=IF(INDEX(control_totals[ExpectedLines],ROWS($A$7:A{r}))="","n/a",SUMIFS(fact_sales[Lines],fact_sales[SourceFile],A{r})-INDEX(control_totals[ExpectedLines],ROWS($A$7:A{r})))',
        ).number_format = "#,##0"
        ws.cell(row=r, column=11, value=f'=COUNTIFS(fact_sales[SourceFile],A{r},fact_sales[Month],"<>"&C{r})').number_format = "#,##0"
        ws.cell(
            row=r,
            column=12,
            value=(
                f'=IF(D{r}=0,"MISSING",IF(AND('
                f"ABS(G{r})<=MAX(Assumptions!$B$3,Assumptions!$B$4*ABS(F{r})),"
                f"ABS(H{r})<=MAX(Assumptions!$B$3,Assumptions!$B$4*ABS(INDEX(control_totals[ExpectedReturns],ROWS($A$7:A{r})))),"
                f'I{r}=0,OR(J{r}="n/a",J{r}=0),K{r}=0),"PASS","FAIL"))'
            ),
        )
        for c in range(1, 13):
            ws.cell(row=r, column=c).border = THIN_BORDER

    ws.conditional_formatting.add(
        f"L7:L{last_r}",
        CellIsRule(operator="equal", formula=['"PASS"'], fill=PASS_FILL, font=Font(bold=True, color="1E4620")),
    )
    ws.conditional_formatting.add(
        f"L7:L{last_r}",
        CellIsRule(operator="equal", formula=['"FAIL"'], fill=FAIL_FILL, font=Font(bold=True, color="9C0006")),
    )
    ws.conditional_formatting.add(
        f"L7:L{last_r}",
        CellIsRule(operator="equal", formula=['"MISSING"'], fill=MISSING_FILL, font=Font(bold=True, color="9C6500")),
    )
    ws.freeze_panes = "A7"
    _auto_fit(ws)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["L"].width = 14


def _build_dashboard_sheet(wb: Workbook, last_country_row: int) -> None:
    ws = wb.create_sheet("Dashboard")
    ws["A1"] = "Sales MIS dashboard (Power Query + Control-Total Pack)"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Multi-layout ingestion (UK CSV, EU XLSX, ROW GBP'000 XLSX) reconciled before executive reporting."
    ws["A2"].fill = BANNER_FILL

    ws["A3"] = "Month"
    ws["A3"].font = BOLD_FONT
    ws["B3"] = "All"
    ws["B3"].fill = YELLOW_FILL
    ws["B3"].font = INPUT_BLUE_FONT
    ws["C3"] = "criteria ->"
    ws["D3"] = '=IF(B3="All","*",B3)'

    ws["A4"] = "Region"
    ws["A4"].font = BOLD_FONT
    ws["B4"] = "All"
    ws["B4"].fill = YELLOW_FILL
    ws["B4"].font = INPUT_BLUE_FONT
    ws["C4"] = "criteria ->"
    ws["D4"] = '=IF(B4="All","*",B4)'

    dv_month = DataValidation(type="list", formula1=f"=Lists!$A$2:$A${1 + len(MONTHS) + 1}", allow_blank=False)
    dv_region = DataValidation(type="list", formula1="=Lists!$C$2:$C$5", allow_blank=False)
    ws.add_data_validation(dv_month)
    ws.add_data_validation(dv_region)
    dv_month.add("B3")
    dv_region.add("B4")

    kpi_headers = ["Gross revenue", "Returns", "Net revenue", "Orders", "Average order value", "Return rate"]
    for c_idx, h in enumerate(kpi_headers, start=1):
        ws.cell(row=6, column=c_idx, value=h)
    _style_header_row(ws, 6, 1, 6)

    ws["A7"] = "=SUMIFS(fact_sales[Revenue],fact_sales[Month],$D$3,fact_sales[Region],$D$4)"
    ws["B7"] = "=SUMIFS(fact_sales[Returns],fact_sales[Month],$D$3,fact_sales[Region],$D$4)"
    ws["C7"] = "=A7-B7"
    ws["D7"] = "=SUMIFS(fact_sales[Orders],fact_sales[Month],$D$3,fact_sales[Region],$D$4)"
    ws["E7"] = "=IFERROR(A7/D7,0)"
    ws["F7"] = "=IFERROR(B7/A7,0)"

    formats = ["#,##0.00", "#,##0.00", "#,##0.00", "#,##0", "#,##0.00", "0.0%"]
    for c_idx, fmt in enumerate(formats, start=1):
        cell = ws.cell(row=7, column=c_idx)
        cell.font = KPI_VAL_FONT
        cell.number_format = fmt
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center")

    ws["A9"] = "Revenue by month (the region filter applies, the month filter does not)"
    ws["A9"].font = SUBHEADER_FONT
    for c_idx, h in enumerate(["Month", "Gross revenue", "Orders", "Average order value"], start=1):
        ws.cell(row=10, column=c_idx, value=h)
    _style_header_row(ws, 10, 1, 4)

    for m_idx, month_str in enumerate(MONTHS, start=11):
        ws.cell(row=m_idx, column=1, value=month_str).border = THIN_BORDER
        c_rev = ws.cell(row=m_idx, column=2, value=f"=SUMIFS(fact_sales[Revenue],fact_sales[Month],A{m_idx},fact_sales[Region],$D$4)")
        c_rev.number_format = "#,##0.00"
        c_rev.border = THIN_BORDER
        c_ord = ws.cell(row=m_idx, column=3, value=f"=SUMIFS(fact_sales[Orders],fact_sales[Month],A{m_idx},fact_sales[Region],$D$4)")
        c_ord.number_format = "#,##0"
        c_ord.border = THIN_BORDER
        c_aov = ws.cell(row=m_idx, column=4, value=f"=IFERROR(B{m_idx}/C{m_idx},0)")
        c_aov.number_format = "#,##0.00"
        c_aov.border = THIN_BORDER

    ws["A19"] = "Top 10 countries (both filters apply)"
    ws["A19"].font = SUBHEADER_FONT
    for c_idx, h in enumerate(["Rank", "Country", "Revenue"], start=1):
        ws.cell(row=20, column=c_idx, value=h)
    _style_header_row(ws, 20, 1, 3)

    for rank in range(1, 11):
        r = 20 + rank
        ws.cell(row=r, column=1, value=rank).border = THIN_BORDER
        ws.cell(
            row=r,
            column=2,
            value=f"=INDEX(Lists!$E$2:$E${last_country_row},MATCH(LARGE(Lists!$G$2:$G${last_country_row},A{r}),Lists!$G$2:$G${last_country_row},0))",
        ).border = THIN_BORDER
        c_val = ws.cell(
            row=r,
            column=3,
            value=f"=INDEX(Lists!$F$2:$F${last_country_row},MATCH(LARGE(Lists!$G$2:$G${last_country_row},A{r}),Lists!$G$2:$G${last_country_row},0))",
        )
        c_val.number_format = "#,##0.00"
        c_val.border = THIN_BORDER

    # Native Excel Chart 1: Monthly Gross Revenue
    line_chart = LineChart()
    line_chart.title = "Monthly Gross Revenue (GBP)"
    line_chart.y_axis.title = "GBP"
    line_chart.style = 10
    line_data = Reference(ws, min_col=2, min_row=10, max_row=10 + len(MONTHS))
    line_cats = Reference(ws, min_col=1, min_row=11, max_row=10 + len(MONTHS))
    line_chart.add_data(line_data, titles_from_data=True)
    line_chart.set_categories(line_cats)
    line_chart.width = 16
    line_chart.height = 8.5
    ws.add_chart(line_chart, "H6")

    # Native Excel Chart 2: Top 10 Countries
    bar_chart = BarChart()
    bar_chart.type = "bar"
    bar_chart.title = "Top 10 Countries by Revenue (GBP)"
    bar_chart.style = 10
    bar_data = Reference(ws, min_col=3, min_row=20, max_row=30)
    bar_cats = Reference(ws, min_col=2, min_row=21, max_row=30)
    bar_chart.add_data(bar_data, titles_from_data=True)
    bar_chart.set_categories(bar_cats)
    bar_chart.width = 16
    bar_chart.height = 10.5
    ws.add_chart(bar_chart, "H22")

    for col_idx, width in enumerate([20, 22, 18, 16, 22, 16], start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def build_mis_workbook(
    result: ReconciliationResult,
    output_path: Path | None = None,
    abs_tol: float = ABS_TOLERANCE_GBP,
    rel_tol: float = REL_TOLERANCE,
) -> bytes:
    """Create the complete 8-tab Excel MIS pack workbook and optionally save it to disk."""
    wb = Workbook()
    # Remove default sheet after building named sheets cleanly
    default_sheet = wb.active

    countries_present = sorted(set(ALL_COUNTRIES) | set(result.fact_sales["Country"].dropna().astype(str)))

    _build_readme_sheet(wb, result)
    last_country_row = len(countries_present) + 1
    _build_dashboard_sheet(wb, last_country_row)
    _build_validation_sheet(wb, len(result.control_totals))
    _build_assumptions_sheet(wb, abs_tol=abs_tol, rel_tol=rel_tol)
    _build_kpi_dict_sheet(wb)
    _build_fact_sales_sheet(wb, result.fact_sales)
    _build_control_totals_sheet(wb, result.control_totals)
    _build_lists_sheet(wb, countries_present)

    wb.remove(default_sheet)
    # Order sheets identically to reference specification
    desired_order = [
        "README",
        "Dashboard",
        "Validation",
        "Assumptions",
        "KPI_Dictionary",
        "fact_sales",
        "control_totals",
        "Lists",
    ]
    wb._sheets = [wb[name] for name in desired_order]

    buf = BytesIO()
    wb.save(buf)
    payload = buf.getvalue()
    if output_path is not None:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_bytes(payload)
    return payload
