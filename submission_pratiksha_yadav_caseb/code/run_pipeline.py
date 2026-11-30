"""Single-command end-to-end pipeline runner for Case B (AR, DSO & Aging).

Usage:
    python submission_pratiksha_yadav_caseb/code/run_pipeline.py
"""

from __future__ import annotations

import argparse
import sqlite3
import sys
from pathlib import Path

from etl_cleaning import run_etl
from generate_report import build_excel_report
from test_pipeline import run_tests


def _resolve_paths(input_dir_arg: str | None) -> tuple[Path, Path, Path, Path, Path]:
    code_dir = Path(__file__).resolve().parent
    sub_dir = code_dir.parent
    repo_root = sub_dir.parent

    if input_dir_arg:
        input_dir = Path(input_dir_arg).resolve()
    elif (repo_root / "input_data").exists():
        input_dir = repo_root / "input_data"
    elif (Path.cwd() / "input_data").exists():
        input_dir = Path.cwd() / "input_data"
    else:
        raise FileNotFoundError(
            "Could not locate 'input_data/' folder. Pass --input-dir explicitly."
        )

    template_candidates = [
        repo_root / "submission_yourname_caseb" / "Results.xlsx",
        sub_dir / "Results_template.xlsx",
        sub_dir / "Results.xlsx",
    ]
    template_path = next((p for p in template_candidates if p.exists()), None)
    if template_path is None:
        raise FileNotFoundError("Could not locate Results.xlsx template.")

    db_path = code_dir / "output" / "ar_warehouse.db"
    sql_path = code_dir / "kpi_queries.sql"
    output_xlsx = sub_dir / "Results.xlsx"
    return input_dir, template_path, db_path, sql_path, output_xlsx


def main() -> int:
    parser = argparse.ArgumentParser(description="Run Case B Finance Data Engineering pipeline.")
    parser.add_argument("--input-dir", help="Optional path to input_data/ folder", default=None)
    args = parser.parse_args()

    input_dir, template_path, db_path, sql_path, output_xlsx = _resolve_paths(args.input_dir)

    print(f"[1/4] Running Bronze -> Silver ETL from {input_dir} ...")
    etl_res = run_etl(input_dir=input_dir, db_path=db_path)
    counts = etl_res["counts"]
    for tbl, (r_in, r_load, r_rej) in counts.items():
        print(f"      - {tbl:16s}: {r_in:5d} in -> {r_load:5d} loaded / {r_rej:3d} rejected")

    print(f"[2/4] Executing Gold SQL marts ({sql_path.name}) ...")
    sql_script = sql_path.read_text(encoding="utf-8")
    with sqlite3.connect(db_path) as conn:
        conn.executescript(sql_script)

    print("[3/4] Running automated data quality & reconciliation tests ...")
    checks = run_tests(db_path=db_path, counts=counts)
    for chk in checks:
        print(f"      [PASS] {chk}")

    print(f"[4/4] Generating executive workbook ({output_xlsx}) ...")
    report_data = build_excel_report(
        template_path=template_path,
        output_path=output_xlsx,
        db_path=db_path,
        counts=counts,
        dq_audit=etl_res["dq_audit"],
        dq_rejected=etl_res["dq_rejected"],
    )

    dso_df = report_data["dso_df"]
    aging_df = report_data["aging_df"]
    feb_dso = float(dso_df.loc[dso_df["month_key"] == "2026-02", "dso_days"].iloc[0])
    jun_dso = float(dso_df.loc[dso_df["month_key"] == "2026-06", "dso_days"].iloc[0])
    jun_oar = float(dso_df.loc[dso_df["month_key"] == "2026-06", "open_ar_usd"].iloc[0])
    in_pct = float(aging_df.loc[aging_df["customer_country"] == "IN", "pct_past_due"].iloc[0])
    gb_pct = float(aging_df.loc[aging_df["customer_country"] == "GB", "pct_past_due"].iloc[0])

    print("\n=== PIPELINE COMPLETE ===")
    print(f"SQLite Warehouse : {db_path}")
    print(f"Results Workbook : {output_xlsx}")
    print(f"DSO (Feb -> Jun) : {feb_dso:.1f} -> {jun_dso:.1f} days | Jun Open AR: ${jun_oar:,.2f}")
    print(f"India % Past Due : {in_pct:.1f}% | UK % Past Due: {gb_pct:.1f}%")
    return 0


if __name__ == "__main__":
    sys.exit(main())
