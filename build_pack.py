"""Generate clean & defect-injected regional datasets and build the 8-tab Excel MIS Pack."""

from pathlib import Path

from mispack.excel_builder import build_mis_workbook
from mispack.generator import generate_dataset
from mispack.reconcile import load_and_reconcile


def main() -> None:
    root = Path(__file__).resolve().parent
    raw_clean = root / "data" / "raw"
    ct_clean = root / "data" / "control_totals.csv"
    raw_defects = root / "data" / "raw_with_defects"
    ct_defects = root / "data" / "control_totals_defects.csv"
    out_dir = root / "output"
    out_dir.mkdir(parents=True, exist_ok=True)

    # 1. Clean monthly close data
    generate_dataset(raw_clean, ct_clean, seed=42, inject_defects=False)
    clean_res = load_and_reconcile(raw_clean, ct_clean)
    build_mis_workbook(clean_res, output_path=out_dir / "PowerQuery_Control_Total_MIS_Pack.xlsx")
    clean_res.fact_sales.to_csv(out_dir / "fact_sales.csv", index=False)
    clean_res.validation.to_csv(out_dir / "validation_clean.csv", index=False)

    # 2. Defect-injected audit sandbox (PASS, FAIL, MISSING, UNLISTED)
    generate_dataset(raw_defects, ct_defects, seed=42, inject_defects=True)
    defect_res = load_and_reconcile(raw_defects, ct_defects)
    build_mis_workbook(defect_res, output_path=out_dir / "PowerQuery_Control_Total_MIS_Pack_DEFECT_DEMO.xlsx")
    defect_res.validation.to_csv(out_dir / "validation_defects.csv", index=False)

    print("Clean close summary:", clean_res.summary)
    print("Defect sandbox summary:", defect_res.summary)


if __name__ == "__main__":
    main()
