"""Interactive Control-Total MIS Pack & Power Query Reconciliation Workbench."""

from __future__ import annotations

import tempfile
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

from mispack.config import (
    ABS_TOLERANCE_GBP,
    BUSINESS_RULES,
    KPI_DICTIONARY,
    MONTHS,
    REL_TOLERANCE,
)
from mispack.excel_builder import build_mis_workbook
from mispack.reconcile import _ingest_single_file, evaluate_validation, load_and_reconcile

ROOT_DIR = Path(__file__).resolve().parent
PQ_DIR = ROOT_DIR / "pq"

st.set_page_config(
    page_title="Control-Total MIS Excel & Power Query Pack",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


@st.cache_data(show_spinner=False)
def load_scenario(mode: str, abs_tol: float, rel_tol: float):
    if mode == "Clean Monthly Close (18/18 PASS)":
        raw_dir = ROOT_DIR / "data" / "raw"
        ct_path = ROOT_DIR / "data" / "control_totals.csv"
    else:
        raw_dir = ROOT_DIR / "data" / "raw_with_defects"
        ct_path = ROOT_DIR / "data" / "control_totals_defects.csv"
    return load_and_reconcile(raw_dir, ct_path, abs_tol=abs_tol, rel_tol=rel_tol)


def _format_status(val: str) -> str:
    if val == "PASS":
        return "background-color: #E2EFDA; color: #1E4620; font-weight: bold;"
    if val == "FAIL":
        return "background-color: #FADBD8; color: #9C0006; font-weight: bold;"
    if val == "MISSING":
        return "background-color: #FFF2CC; color: #9C6500; font-weight: bold;"
    return ""


def main() -> None:
    st.title("Control-Total MIS Excel & Power Query Reconciliation Pack")
    st.caption(
        "Multi-layout regional ingestion (Layout A: UK CSV, Layout B: EU SAP XLSX, Layout C: ROW GBP'000 Summary) "
        "enforcing Rules R1–R6 and an automated external control-total gate before executive reporting."
    )

    with st.sidebar:
        st.header("Close Scenario & Tolerance Gate")
        scenario = st.radio(
            "Select Dataset Scenario",
            [
                "Clean Monthly Close (18/18 PASS)",
                "Audit Defect Sandbox (FAIL / MISSING / Unlisted)",
            ],
            index=0,
        )
        abs_tol = st.slider(
            "Absolute Tolerance (GBP)",
            min_value=0.0,
            max_value=10.0,
            value=float(ABS_TOLERANCE_GBP),
            step=0.25,
        )
        rel_tol_pct = st.slider(
            "Relative Tolerance (%)",
            min_value=0.0,
            max_value=0.50,
            value=float(REL_TOLERANCE * 100.0),
            step=0.02,
        )
        rel_tol = rel_tol_pct / 100.0
        st.info(
            f"Effective gate per file:\n`MAX(£{abs_tol:.2f}, {rel_tol_pct:.2f}% × Expected)`\n\n"
            "Exact match required on `Orders`, `Lines` (where reported), and `Rows outside file month == 0`."
        )

    res = load_scenario(scenario, abs_tol=abs_tol, rel_tol=rel_tol)
    fact_df = res.fact_sales.copy()
    val_df = res.validation.copy()
    summary = res.summary

    # Top Control-Total Status Banner
    if summary["all_pass"]:
        st.success(
            f"**CONTROL GATE: {summary['overall_status']}** — "
            f"{summary['pass_count']}/{summary['files_expected']} source files reconciled | "
            f"Unlisted rows: {summary['unlisted_rows']}"
        )
    else:
        st.error(
            f"**CONTROL GATE: {summary['overall_status']}** — "
            f"PASS: {summary['pass_count']} | FAIL: {summary['fail_count']} | "
            f"MISSING: {summary['missing_count']} | Unlisted rows: {summary['unlisted_rows']}"
        )

    tabs = st.tabs(
        [
            "📈 Executive Dashboard",
            "🛡️ Validation Control Gate",
            "⚙️ Rules R1–R6 & Power Query (M)",
            "📘 Assumptions & KPI Dictionary",
            "📥 Export 8-Tab Excel MIS Pack",
        ]
    )

    # TAB 1: Executive Dashboard
    with tabs[0]:
        f_col1, f_col2 = st.columns(2)
        with f_col1:
            selected_month = st.selectbox("Month Filter", ["All"] + MONTHS, index=0)
        with f_col2:
            selected_region = st.selectbox("Region Filter", ["All", "UK", "Europe", "Rest of World"], index=0)

        filtered = fact_df.copy()
        if selected_month != "All":
            filtered = filtered.loc[filtered["Month"] == selected_month]
        if selected_region != "All":
            filtered = filtered.loc[filtered["Region"] == selected_region]

        gross_rev = float(filtered["Revenue"].sum())
        returns_val = float(filtered["Returns"].sum())
        net_rev = gross_rev - returns_val
        orders_cnt = int(filtered["Orders"].sum())
        aov = (gross_rev / orders_cnt) if orders_cnt > 0 else 0.0
        ret_rate = (returns_val / gross_rev) if gross_rev > 0 else 0.0

        k1, k2, k3 = st.columns(3)
        k1.metric("Gross Revenue", f"£{gross_rev:,.2f}")
        k2.metric("Returns", f"£{returns_val:,.2f}")
        k3.metric("Net Revenue", f"£{net_rev:,.2f}")
        k4, k5, k6 = st.columns(3)
        k4.metric("Orders", f"{orders_cnt:,}")
        k5.metric("Avg Order Value", f"£{aov:,.2f}")
        k6.metric("Return Rate", f"{ret_rate:.1%}")

        c_left, c_right = st.columns(2)
        with c_left:
            # Matches Excel Dashboard logic: Region filter applies to monthly trend, Month filter does not
            region_only = fact_df if selected_region == "All" else fact_df.loc[fact_df["Region"] == selected_region]
            monthly = (
                region_only.groupby("Month", as_index=False)
                .agg(Revenue=("Revenue", "sum"), Orders=("Orders", "sum"))
                .sort_values("Month")
            )
            monthly["AOV"] = monthly["Revenue"] / monthly["Orders"].clip(lower=1)
            fig_m = px.line(
                monthly,
                x="Month",
                y="Revenue",
                markers=True,
                title=f"Monthly Gross Revenue Trend ({selected_region})",
                labels={"Revenue": "Gross Revenue (GBP)"},
            )
            fig_m.update_layout(height=370)
            st.plotly_chart(fig_m, width="stretch")

        with c_right:
            top_countries = (
                filtered.groupby("Country", as_index=False)
                .agg(Revenue=("Revenue", "sum"), Orders=("Orders", "sum"))
                .sort_values("Revenue", ascending=False)
                .head(10)
            )
            fig_c = px.bar(
                top_countries.sort_values("Revenue", ascending=True),
                x="Revenue",
                y="Country",
                orientation="h",
                title=f"Top 10 Countries ({selected_month} | {selected_region})",
                labels={"Revenue": "Gross Revenue (GBP)"},
            )
            fig_c.update_layout(height=370)
            st.plotly_chart(fig_c, width="stretch")

        reg_summary = (
            filtered.groupby(["Region", "Layout"], as_index=False)
            .agg(
                Gross_Revenue=("Revenue", "sum"),
                Returns=("Returns", "sum"),
                Orders=("Orders", "sum"),
                Fact_Rows=("SourceFile", "count"),
            )
            .sort_values("Gross_Revenue", ascending=False)
        )
        reg_summary["Net_Revenue"] = reg_summary["Gross_Revenue"] - reg_summary["Returns"]
        st.subheader("Regional & Source Layout Breakdown")
        st.dataframe(reg_summary, width="stretch", hide_index=True)

    # TAB 2: Validation Control Gate
    with tabs[1]:
        v1, v2, v3, v4 = st.columns(4)
        v1.metric("Files Expected", int(summary["files_expected"]))
        v2.metric("PASS", int(summary["pass_count"]))
        v3.metric("FAIL / MISSING", f"{summary['fail_count']} / {summary['missing_count']}")
        v4.metric("Unlisted Rows", int(summary["unlisted_rows"]))

        if summary["unlisted_rows"] > 0:
            st.warning(
                f"Unlisted-file guard triggered on: {', '.join(summary['unlisted_files'])}. "
                "Add approved expectations to `control_totals` or remove rogue files from raw drop."
            )

        val_display = val_df.copy()
        val_display["Lines diff"] = val_display["Lines diff"].astype(str)
        styled_val = val_display.style.map(_format_status, subset=["Status"]).format(
            {
                "Revenue loaded": "£{:,.2f}",
                "Revenue expected": "£{:,.2f}",
                "Revenue diff": "£{:,.2f}",
                "Returns diff": "£{:,.2f}",
            }
        )
        st.dataframe(styled_val, width="stretch", hide_index=True)

        st.divider()
        st.subheader("Interactive Drop-File Simulator (Test a Custom CSV / XLSX Against Control Totals)")
        uploaded = st.file_uploader(
            "Upload a regional drop matching `UK_*.csv`, `EU_*.xlsx`, or `ROW_*.xlsx`",
            type=["csv", "xlsx"],
        )
        if uploaded is not None:
            try:
                with tempfile.TemporaryDirectory() as tmp_dir:
                    tmp_path = Path(tmp_dir) / uploaded.name
                    tmp_path.write_bytes(uploaded.getbuffer())
                    sim_fact, sim_audit = _ingest_single_file(tmp_path)
                replaced_fact = pd.concat(
                    [fact_df.loc[fact_df["SourceFile"] != uploaded.name], sim_fact],
                    ignore_index=True,
                )
                sim_val, sim_sum = evaluate_validation(
                    replaced_fact, res.control_totals, abs_tol=abs_tol, rel_tol=rel_tol
                )
                st.write("Ingestion Audit for Uploaded File:", sim_audit)
                st.write(f"Simulated Overall Gate: **{sim_sum['overall_status']}**")
                sim_display = sim_val.loc[sim_val["SourceFile"] == uploaded.name].copy()
                sim_display["Lines diff"] = sim_display["Lines diff"].astype(str)
                st.dataframe(sim_display, width="stretch", hide_index=True)
            except Exception as exc:
                st.error(f"Could not parse `{uploaded.name}`: {exc}")

    # TAB 3: Rules R1-R6 & Power Query (M)
    with tabs[2]:
        st.subheader("Automated Rule Filter Audit (Raw Drop -> Standard Grain)")
        st.dataframe(res.ingestion_audit, width="stretch", hide_index=True)

        st.subheader("Production Power Query (M) Scripts (`pq/*.pq`)")
        pq_files = sorted(PQ_DIR.glob("*.pq"))
        if pq_files:
            chosen_pq = st.selectbox("Inspect Power Query Module", [p.name for p in pq_files])
            st.code((PQ_DIR / chosen_pq).read_text(encoding="utf-8"), language="text")

    # TAB 4: Assumptions & KPI Dictionary
    with tabs[3]:
        st.subheader("Business Rules (R1–R6)")
        for rule in BUSINESS_RULES:
            st.markdown(f"- {rule}")
        st.subheader("KPI Dictionary")
        kpi_df = pd.DataFrame(KPI_DICTIONARY, columns=["KPI", "Definition", "Caveat"])
        st.dataframe(kpi_df, width="stretch", hide_index=True)

    # TAB 5: Export Excel MIS Pack & Fact Tables
    with tabs[4]:
        st.subheader("Download Formula-Driven 8-Tab Excel MIS Pack (`.xlsx`)")
        st.write(
            "Generates a live `.xlsx` workbook containing `README`, `Dashboard` (with dynamic `SUMIFS` KPIs, "
            "dropdown DataValidation, and 2 native Excel charts), `Validation` (conditional formatting + `PASS/FAIL/MISSING` formulas), "
            "`Assumptions`, `KPI_Dictionary`, `fact_sales`, `control_totals`, and `Lists`."
        )
        xlsx_bytes = build_mis_workbook(res, output_path=None, abs_tol=abs_tol, rel_tol=rel_tol)
        fname = (
            "PowerQuery_Control_Total_MIS_Pack_CLEAN.xlsx"
            if summary["all_pass"]
            else "PowerQuery_Control_Total_MIS_Pack_AUDIT_FAIL.xlsx"
        )
        st.download_button(
            label=f"⬇️ Download {fname}",
            data=xlsx_bytes,
            file_name=fname,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )
        with st.expander("Preview `fact_sales` Table (Top 100 Rows)", expanded=False):
            st.dataframe(fact_df.head(100), width="stretch", hide_index=True)
        with st.expander("Preview External `control_totals` Table", expanded=False):
            st.dataframe(res.control_totals, width="stretch", hide_index=True)


if __name__ == "__main__":
    main()
