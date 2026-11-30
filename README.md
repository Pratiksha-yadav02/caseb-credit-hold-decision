# Case B Finance Data Engineering Pipeline (`submission_pratiksha_yadav_caseb/code`)

## Overview
End-to-end, idempotent Medallion pipeline (Bronze -> Silver -> Gold) built in Python + SQLite SQL to clean multi-ERP, multi-currency Accounts Receivable data, calculate Jan–Jun 2026 DSO and 30-Jun-2026 AR Aging, validate data quality, and generate `Results.xlsx`.

## How to Run (One Command)
From the repository root:
```bash
python submission_pratiksha_yadav_caseb/code/run_pipeline.py
```
Or from inside `submission_pratiksha_yadav_caseb/code/`:
```bash
python run_pipeline.py
```
Optional flag if `input_data/` is in a custom location:
```bash
python run_pipeline.py --input-dir /path/to/input_data
```

## File Structure
- `run_pipeline.py` — Single-command orchestrator (Extract/Clean -> Gold SQL -> Verification Tests -> `Results.xlsx`).
- `etl_cleaning.py` — Bronze raw ingestion, deterministic cleaning rules, quarantine logging (`dq_rejected_records`), and audit logging (`dq_audit_log`).
- `kpi_queries.sql` — Pure SQL Gold layer views/tables (`mart_dso_monthly`, `mart_dso_by_region`, `mart_ar_aging_country`, `mart_ar_aging_company_region`, `mart_customer_risk_watchlist`).
- `test_pipeline.py` — 8 automated assertions covering row conservation (`loaded + rejected = source`), PK uniqueness, null checks, FX bounds, and exact Open AR reconciliation (`$24,779,052.63`).
- `generate_report.py` — Populates `Results.xlsx` with formulas, conditional formatting, and native Excel charts.

## Dependencies
- Python 3.12+
- `pandas`, `numpy`, `openpyxl`, `sqlite3` (standard library)
