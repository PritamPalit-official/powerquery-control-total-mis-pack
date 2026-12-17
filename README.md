# Control-Total MIS Excel & Power Query Pack

[![Live Streamlit App](https://img.shields.io/badge/Streamlit-Live%20App-FF4B4B?logo=streamlit&logoColor=white)](https://pritampalit-powerquery-control-total-mis-pack.streamlit.app/)
[![Tableau Public Profile](https://img.shields.io/badge/Tableau%20Public-Profile-E97627?logo=tableau&logoColor=white)](https://public.tableau.com/app/profile/pritam.palit/vizzes)

- **Live Streamlit Audit UI:** https://pritampalit-powerquery-control-total-mis-pack.streamlit.app/
- **Tableau Packaged Cockpit:** [`tableau/powerquery_control_total_mis_cockpit.twbx`](tableau/powerquery_control_total_mis_cockpit.twbx) ([Tableau Public Profile](https://public.tableau.com/app/profile/pritam.palit/vizzes))

An end-to-end financial & sales MIS closing pack that ingests **three heterogeneous regional reporting formats** (`Layout A` UK CSVs, `Layout B` EU SAP Excel dispatches with header banners, and `Layout C` Rest-of-World `GBP '000` rounded daily summaries), enforces explicit business rules **`R1–R6`**, and runs an **automated external control-total reconciliation gate** before unlocking executive KPIs.

---

## Architecture & Workflow

```text
  Raw Regional Drops                 Ingestion & Rules (R1–R6)            Reconciliation & Reporting
  ──────────────────                 ─────────────────────────            ──────────────────────────
  • UK_YYYY-MM.csv    (Layout A) ──┐                                  ┌──► 8-Tab Formula Excel Pack (.xlsx)
  • EU_YYYY-MM.xlsx   (Layout B) ──┼─► Power Query (M) / mispack ─────┼──► Interactive Streamlit Audit UI
  • ROW_YYYY-MM.xlsx  (Layout C) ──┘   Standardized fact_sales grain  └──► Packaged Tableau Hyper Cockpit (.twbx)
                                                │
  control_totals.csv ───────────────────────────┴──► Validation Gate (PASS / FAIL / MISSING + Unlisted Guard)
```

---

## Enforced Business Rules (`R1–R6`)

| Rule | Logic | Implementation |
| --- | --- | --- |
| **R1** | Count only product stock codes (`^\d{5}[A-Za-z]*$`) | Drops `POST`, `DOT`, `M`, `BANK CHARGES`, and `CRUK` fees |
| **R2** | Count only lines with `UnitPrice > 0` | Excludes promotional free-sample and zero-cost lines |
| **R3** | Invoice starting with `'C'` is a return with `Quantity < 0` | Aggregated as positive absolute value in `Returns` |
| **R4** | Any non-`'C'` invoice requires `Quantity > 0` | Isolates orphan negative write-offs (`1003W`) |
| **R5** | `Orders = COUNT(DISTINCT non-return invoices)` | Computed per Date × Country × SourceFile grain |
| **R6** | `ROW` submits daily summaries in `GBP '000` (~£1 rounding) | Triggers tolerance gate: `MAX(£1.00, 0.1% × Expected)` |

---

## Automated Control-Total Validation Gate

The **`Validation`** tab and Streamlit Control Gate audit every source file against external `control_totals.csv`:
- **`PASS`**: File present, revenue & returns within `MAX(£1.00, 0.1% × Expected)`, exact `Orders` & `Lines` match (`n/a` for Layout C), and `0` rows outside `FileMonth`.
- **`FAIL`**: Breaches money tolerance, order/line counts, or contains out-of-month date leakage.
- **`MISSING`**: Expected file absent from raw folder (`Rows loaded = 0`).
- **Unlisted-File Guard**: Flags any rogue/unapproved file dropped into `data/raw/` not listed in `control_totals`.

---

## Repository Structure

```text
powerquery-control-total-mis-pack/
├── app.py                              # 5-tab interactive Streamlit MIS & Audit Workbench
├── build_pack.py                       # Dataset generator + 8-tab Excel MIS Pack builder
├── mispack/
│   ├── config.py                       # Tolerances, stock-code regex, rules R1-R6, KPI dictionary
│   ├── generator.py                    # Heterogeneous Layout A/B/C drop generator + defect injector
│   ├── reconcile.py                    # Multi-layout parser & Validation Control-Total gate
│   └── excel_builder.py                # OpenPyXL 8-tab workbook with tables, formulas & native charts
├── pq/                                 # Production Power Query (M) transformation modules
│   ├── 01_Load_Layout_A_UK_CSV.pq
│   ├── 02_Load_Layout_B_EU_XLSX.pq
│   ├── 03_Load_Layout_C_ROW_XLSX.pq
│   ├── 04_Combine_fact_sales.pq
│   └── 05_Load_control_totals.pq
├── tableau/
│   └── powerquery_control_total_mis_cockpit.twbx
├── data/
│   ├── raw/                            # Clean close: 18 files (UK CSV, EU XLSX, ROW XLSX)
│   ├── raw_with_defects/               # Audit sandbox (PASS, FAIL, MISSING, Outside-Month, Unlisted)
│   ├── control_totals.csv
│   └── control_totals_defects.csv
├── output/
│   └── PowerQuery_Control_Total_MIS_Pack.xlsx
└── tests/
    └── test_mispack.py                 # Pytest verification of R1-R6, clean/defect close & .xlsx build
```

---

## Local Verification & Quickstart

```bash
pip install -r requirements.txt
python build_pack.py
pytest -v
ruff check .
streamlit run app.py
```
