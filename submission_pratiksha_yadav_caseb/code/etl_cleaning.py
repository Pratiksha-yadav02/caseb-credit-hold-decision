"""ETL cleaning and Medallion warehouse loader for Case B (AR, DSO & Aging).

Reads raw CSV exports from ``input_data/``, preserves exact Bronze tables,
applies deterministic cleaning and enrichment into Silver dimension/fact tables,
quarantines rejected duplicates into ``dq_rejected_records``, and logs every
data quality rule and USD impact into ``dq_audit_log``.
"""

from __future__ import annotations

import json
import sqlite3
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

# Canonical mapping for inconsistent region names in customer_master.csv
REGION_MAP: dict[str, str] = {
    "AMER": "Americas",
    "Americas": "Americas",
    "North America": "Americas",
    "americas": "Americas",
    "APAC": "APAC",
    "Asia": "APAC",
    "Asia Pacific": "APAC",
    "E.M.E.A": "EMEA",
    "EMEA": "EMEA",
    "Europe": "EMEA",
}

# Duplicate customer IDs identified in customer_master.csv (same legal entity,
# name case/suffix variants) where invoices use C20090x and receipts use canonical IDs.
CUSTOMER_ALIAS_MAP: dict[str, str] = {
    "C200900": "C200103",  # Allied Transit Limited -> Allied Transit Ltd. (GB)
    "C200901": "C200101",  # NORTHSTAR HYPERSCALE PVT LTD -> Northstar Hyperscale Pvt Ltd (IN)
    "C200902": "C200123",  # PIONEER POWER CORP. -> Pioneer Power Corp. (US)
    "C200903": "C200034",  # Rhein Power Co., Limited -> Rhein Power Co., Ltd. (CN)
}

# ERP entities that export dates in DD/MM/YYYY instead of ISO YYYY-MM-DD
DMY_COMPANIES: set[str] = {"GB01", "IN01"}

# Truncated 9-digit applied_invoice_no values in cash_receipts.csv matched
# deterministically via prefix + canonical customer + company + remaining invoice balance.
TRUNCATED_INVOICE_MAP: dict[str, str] = {
    "900010245": "9000102458",  # RC0001902 | GB01 | C200067 | GBP 5,940.76
    "900010285": "9000102854",  # RC0002211 | MX01 | C200026 | MXN 289,285.92 (2nd half)
    "900010089": "9000100894",  # RC0000672 | CA01 | C200121 | CAD 22,806.04
    "900010133": "9000101337",  # RC0001037 | IN01 | C200034/C200903 | INR 3,676,847.01
    "900010198": "9000101982",  # RC0001530 | US02 | C200065 | USD 19,722.31
    "900010197": "9000101977",  # RC0001525 | US02 | C200122 | USD 60,773.76
}


def _parse_dates_by_company(
    dates: pd.Series, companies: pd.Series, allow_blank: bool = False
) -> pd.Series:
    """Parse date strings strictly using each billing company's ERP format."""
    parsed = pd.Series(pd.NaT, index=dates.index, dtype="datetime64[ns]")
    dmy_mask = companies.isin(DMY_COMPANIES) & (dates != "")
    iso_mask = (~companies.isin(DMY_COMPANIES)) & (dates != "")

    if dmy_mask.any():
        parsed.loc[dmy_mask] = pd.to_datetime(
            dates.loc[dmy_mask], format="%d/%m/%Y", errors="raise"
        )
    if iso_mask.any():
        parsed.loc[iso_mask] = pd.to_datetime(
            dates.loc[iso_mask], format="%Y-%m-%d", errors="raise"
        )
    if not allow_blank and parsed.isna().any():
        bad = dates[parsed.isna()].tolist()[:5]
        raise ValueError(f"Unexpected blank/unparseable date values: {bad}")
    return parsed


def _parse_amount(series: pd.Series) -> pd.Series:
    """Strip thousand-separator commas from numeric text and cast to float."""
    return series.str.replace(",", "", regex=False).astype(float)


def _add_dq_log(
    logs: list[dict[str, Any]],
    table_name: str,
    column_name: str,
    issue: str,
    rows_affected: int,
    usd_impact: float | None,
    action: str,
    rationale: str,
) -> None:
    """Append a structured Data Quality audit record."""
    logs.append(
        {
            "table_name": table_name,
            "column_name": column_name,
            "issue": issue,
            "rows_affected": int(rows_affected),
            "usd_impact": None if usd_impact is None else round(float(usd_impact), 2),
            "action": action,
            "rationale": rationale,
        }
    )


def _add_rejections(
    rejected: list[dict[str, Any]],
    df: pd.DataFrame,
    source_table: str,
    key_col: str,
    reason: str,
    usd_col: str | None = None,
) -> None:
    """Serialize rejected rows to the quarantine log so no row is silently dropped."""
    for _, row in df.iterrows():
        payload = {k: (None if pd.isna(v) else str(v)) for k, v in row.items()}
        rejected.append(
            {
                "source_table": source_table,
                "record_key": str(row[key_col]),
                "rejection_reason": reason,
                "usd_impact": (
                    None
                    if usd_col is None or pd.isna(row.get(usd_col))
                    else round(float(row[usd_col]), 2)
                ),
                "raw_payload": json.dumps(payload, ensure_ascii=True),
            }
        )


def run_etl(input_dir: Path, db_path: Path) -> dict[str, Any]:
    """Execute Bronze -> Silver ETL and write clean warehouse tables to SQLite."""
    ingested_at = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    dq_logs: list[dict[str, Any]] = []
    rejected_rows: list[dict[str, Any]] = []

    # ------------------------------------------------------------------
    # 1. EXTRACT (Bronze: preserve all raw text columns verbatim)
    # ------------------------------------------------------------------
    raw_files = {
        "raw_ar_invoices": pd.read_csv(
            input_dir / "ar_invoices.csv", dtype=str, keep_default_na=False
        ),
        "raw_cash_receipts": pd.read_csv(
            input_dir / "cash_receipts.csv", dtype=str, keep_default_na=False
        ),
        "raw_company_codes": pd.read_csv(
            input_dir / "company_codes.csv", dtype=str, keep_default_na=False
        ),
        "raw_customer_master": pd.read_csv(
            input_dir / "customer_master.csv", dtype=str, keep_default_na=False
        ),
        "raw_fx_rates": pd.read_csv(
            input_dir / "fx_rates.csv", dtype=str, keep_default_na=False
        ),
    }

    for df in raw_files.values():
        df["source_row_num"] = np.arange(1, len(df) + 1)
        df["ingested_at"] = ingested_at

    raw_inv = raw_files["raw_ar_invoices"].copy()
    raw_rec = raw_files["raw_cash_receipts"].copy()
    raw_comp = raw_files["raw_company_codes"].copy()
    raw_cust = raw_files["raw_customer_master"].copy()
    raw_fx = raw_files["raw_fx_rates"].copy()

    # ------------------------------------------------------------------
    # 2. CLEAN FX RATES (must come first so USD impact can be audited)
    # ------------------------------------------------------------------
    fx = raw_fx[["rate_month", "from_currency", "to_currency", "avg_rate"]].copy()
    fx["avg_rate"] = fx["avg_rate"].astype(float)

    # Fix inverted INR rate in 2026-04 (73.828 USD->INR instead of ~0.013545 INR->USD)
    inv_inr_mask = (
        (fx["rate_month"] == "2026-04")
        & (fx["from_currency"] == "INR")
        & (fx["avg_rate"] > 1.0)
    )
    if inv_inr_mask.any():
        fx.loc[inv_inr_mask, "avg_rate"] = 1.0 / fx.loc[inv_inr_mask, "avg_rate"]

    # Deduplicate (2026-03, EUR) by averaging the two reported rates (1.070357 & 1.086412)
    dup_fx_mask = fx.duplicated(subset=["rate_month", "from_currency"], keep=False)
    dup_fx_rows = fx[fx.duplicated(subset=["rate_month", "from_currency"], keep="first")].copy()
    dup_fx_rows["fx_key"] = dup_fx_rows["rate_month"] + "|" + dup_fx_rows["from_currency"]
    _add_rejections(
        rejected_rows,
        dup_fx_rows,
        "fx_rates",
        "fx_key",
        "Duplicate (rate_month, from_currency) row; collapsed via mean rate",
    )
    fx_clean = fx.groupby(["rate_month", "from_currency", "to_currency"], as_index=False)[
        "avg_rate"
    ].mean()

    # Impute missing (2026-05, BRL) via linear interpolation of 2026-04 and 2026-06
    brl_apr = fx_clean.loc[
        (fx_clean["rate_month"] == "2026-04") & (fx_clean["from_currency"] == "BRL"),
        "avg_rate",
    ].iloc[0]
    brl_jun = fx_clean.loc[
        (fx_clean["rate_month"] == "2026-06") & (fx_clean["from_currency"] == "BRL"),
        "avg_rate",
    ].iloc[0]
    brl_may = (brl_apr + brl_jun) / 2.0
    fx_clean = pd.concat(
        [
            fx_clean,
            pd.DataFrame(
                [
                    {
                        "rate_month": "2026-05",
                        "from_currency": "BRL",
                        "to_currency": "USD",
                        "avg_rate": brl_may,
                        "is_imputed": 1,
                    }
                ]
            ),
        ],
        ignore_index=True,
    )
    fx_clean["is_imputed"] = fx_clean["is_imputed"].fillna(0).astype(int)
    fx_clean["is_inverted_fixed"] = np.where(
        (fx_clean["rate_month"] == "2026-04") & (fx_clean["from_currency"] == "INR"),
        1,
        0,
    )
    fx_clean = fx_clean.sort_values(["from_currency", "rate_month"]).reset_index(drop=True)

    # ------------------------------------------------------------------
    # 3. CLEAN COMPANY CODES
    # ------------------------------------------------------------------
    dim_company = raw_comp[
        ["company_code", "entity_name", "country", "local_currency", "segment", "region", "source_erp"]
    ].copy()

    # ------------------------------------------------------------------
    # 4. CLEAN AR INVOICES (preliminary pass to infer missing customer terms)
    # ------------------------------------------------------------------
    inv_dedup_mask = raw_inv.duplicated(
        subset=[
            "invoice_no",
            "company_code",
            "customer_id",
            "invoice_date",
            "due_date",
            "currency",
            "invoice_amount",
            "doc_type",
            "sales_order",
        ],
        keep="first",
    )
    inv_dups = raw_inv[inv_dedup_mask].copy()
    inv_clean = raw_inv[~inv_dedup_mask].copy()

    inv_clean["invoice_amount_local"] = _parse_amount(inv_clean["invoice_amount"])
    inv_clean["invoice_date_dt"] = _parse_dates_by_company(
        inv_clean["invoice_date"], inv_clean["company_code"], allow_blank=False
    )
    inv_clean["due_date_dt"] = _parse_dates_by_company(
        inv_clean["due_date"], inv_clean["company_code"], allow_blank=True
    )
    inv_clean["invoice_month"] = inv_clean["invoice_date_dt"].dt.strftime("%Y-%m")

    # Infer payment terms per customer from invoices with valid due dates
    valid_terms = inv_clean[inv_clean["due_date_dt"].notna()].assign(
        term_days=lambda d: (d["due_date_dt"] - d["invoice_date_dt"]).dt.days
    )
    inferred_term_by_cust = (
        valid_terms.groupby("customer_id")["term_days"]
        .agg(lambda s: int(s.mode().iloc[0]))
        .to_dict()
    )

    # ------------------------------------------------------------------
    # 5. CLEAN CUSTOMER MASTER & ALIAS TABLE
    # ------------------------------------------------------------------
    cust = raw_cust[
        [
            "customer_id",
            "customer_name",
            "country",
            "region",
            "customer_segment",
            "payment_terms",
            "credit_limit_usd",
            "status",
        ]
    ].copy()

    region_dirty_cnt = int((cust["region"] != cust["region"].map(REGION_MAP)).sum())
    cust["region_raw"] = cust["region"]
    cust["region"] = cust["region"].map(REGION_MAP)

    cust["credit_limit_usd_raw"] = cust["credit_limit_usd"].astype(float)
    neg_limit_mask = cust["credit_limit_usd_raw"] <= 0
    cust["invalid_credit_limit_flag"] = neg_limit_mask.astype(int)
    cust["credit_limit_usd"] = np.where(neg_limit_mask, np.nan, cust["credit_limit_usd_raw"])

    blank_terms_mask = cust["payment_terms"] == ""
    cust["payment_terms_days"] = (
        cust["payment_terms"].str.extract(r"NT(\d+)")[0].astype(float)
    )
    cust.loc[blank_terms_mask, "payment_terms_days"] = (
        cust.loc[blank_terms_mask, "customer_id"].map(inferred_term_by_cust)
    )
    cust["payment_terms_days"] = cust["payment_terms_days"].astype(int)
    cust["payment_terms_clean"] = "NT" + cust["payment_terms_days"].astype(str)
    cust["payment_terms_imputed_flag"] = blank_terms_mask.astype(int)

    # Alias table & canonical customer dimension (134 raw -> 130 canonical + 4 aliases)
    cust["canonical_customer_id"] = cust["customer_id"].replace(CUSTOMER_ALIAS_MAP)
    cust["is_alias_duplicate"] = cust["customer_id"].isin(CUSTOMER_ALIAS_MAP).astype(int)

    dim_customer_aliases = pd.DataFrame(
        [
            {"raw_customer_id": k, "canonical_customer_id": v, "reason": "Duplicate master record"}
            for k, v in CUSTOMER_ALIAS_MAP.items()
        ]
    )

    dim_customers = cust[cust["is_alias_duplicate"] == 0][
        [
            "customer_id",
            "customer_name",
            "country",
            "region",
            "customer_segment",
            "payment_terms_clean",
            "payment_terms_days",
            "payment_terms_imputed_flag",
            "credit_limit_usd",
            "invalid_credit_limit_flag",
            "status",
        ]
    ].rename(columns={"payment_terms_clean": "payment_terms"}).reset_index(drop=True)

    # ------------------------------------------------------------------
    # 6. FINISH ENRICHING FACT_AR_INVOICES
    # ------------------------------------------------------------------
    inv_clean["raw_customer_id"] = inv_clean["customer_id"]
    inv_clean["customer_id"] = inv_clean["customer_id"].replace(CUSTOMER_ALIAS_MAP)
    inv_clean["is_alias_customer_mapped"] = (
        inv_clean["raw_customer_id"].isin(CUSTOMER_ALIAS_MAP).astype(int)
    )
    inv_clean["is_orphan_customer"] = (
        ~inv_clean["customer_id"].isin(dim_customers["customer_id"])
    ).astype(int)

    # Impute missing due_date using canonical customer's payment_terms_days
    inv_clean = inv_clean.merge(
        dim_customers[["customer_id", "payment_terms_days", "country"]],
        on="customer_id",
        how="left",
    )
    missing_due_mask = inv_clean["due_date_dt"].isna()
    inv_clean["due_date_imputed_flag"] = missing_due_mask.astype(int)
    inv_clean.loc[missing_due_mask, "due_date_dt"] = inv_clean.loc[
        missing_due_mask, "invoice_date_dt"
    ] + pd.to_timedelta(inv_clean.loc[missing_due_mask, "payment_terms_days"], unit="D")

    # Join FX rate for invoice month
    inv_clean = inv_clean.merge(
        fx_clean[["rate_month", "from_currency", "avg_rate"]],
        left_on=["invoice_month", "currency"],
        right_on=["rate_month", "from_currency"],
        how="left",
    )
    inv_clean["invoice_amount_usd"] = inv_clean["invoice_amount_local"] * inv_clean["avg_rate"]
    inv_clean["customer_country"] = inv_clean["country"].fillna("Unmapped")

    # Calculate USD impact of duplicate invoices for quarantine & audit log
    inv_dups["invoice_amount_local"] = _parse_amount(inv_dups["invoice_amount"])
    inv_dups["invoice_date_dt"] = _parse_dates_by_company(
        inv_dups["invoice_date"], inv_dups["company_code"], allow_blank=False
    )
    inv_dups["invoice_month"] = inv_dups["invoice_date_dt"].dt.strftime("%Y-%m")
    inv_dups = inv_dups.merge(
        fx_clean[["rate_month", "from_currency", "avg_rate"]],
        left_on=["invoice_month", "currency"],
        right_on=["rate_month", "from_currency"],
        how="left",
    )
    inv_dups["usd_impact"] = inv_dups["invoice_amount_local"] * inv_dups["avg_rate"]
    _add_rejections(
        rejected_rows,
        inv_dups,
        "ar_invoices",
        "invoice_no",
        "Exact duplicate invoice row",
        usd_col="usd_impact",
    )

    fact_ar_invoices = inv_clean[
        [
            "invoice_no",
            "company_code",
            "customer_id",
            "raw_customer_id",
            "customer_country",
            "invoice_date_dt",
            "due_date_dt",
            "invoice_month",
            "currency",
            "invoice_amount_local",
            "avg_rate",
            "invoice_amount_usd",
            "doc_type",
            "sales_order",
            "due_date_imputed_flag",
            "is_alias_customer_mapped",
            "is_orphan_customer",
        ]
    ].rename(
        columns={
            "invoice_date_dt": "invoice_date",
            "due_date_dt": "due_date",
            "avg_rate": "fx_rate_to_usd",
        }
    )
    fact_ar_invoices["invoice_date"] = fact_ar_invoices["invoice_date"].dt.strftime("%Y-%m-%d")
    fact_ar_invoices["due_date"] = fact_ar_invoices["due_date"].dt.strftime("%Y-%m-%d")

    # ------------------------------------------------------------------
    # 7. CLEAN CASH RECEIPTS
    # ------------------------------------------------------------------
    rec_dedup_mask = raw_rec.duplicated(
        subset=[
            "receipt_id",
            "company_code",
            "customer_id",
            "receipt_date",
            "amount_received",
            "currency",
            "applied_invoice_no",
            "bank_ref",
        ],
        keep="first",
    )
    rec_dups = raw_rec[rec_dedup_mask].copy()
    rec_clean = raw_rec[~rec_dedup_mask].copy()

    rec_clean["amount_received_local"] = _parse_amount(rec_clean["amount_received"])
    rec_clean["raw_currency"] = rec_clean["currency"]
    rec_clean["currency"] = rec_clean["currency"].str.upper()

    # Fix 2062 year typo -> 2026
    typo_2062_mask = rec_clean["receipt_date"].str.startswith("2062-")
    rec_clean["raw_receipt_date"] = rec_clean["receipt_date"]
    rec_clean["receipt_date_fixed_flag"] = typo_2062_mask.astype(int)
    rec_clean["receipt_date_dt"] = pd.to_datetime(
        rec_clean["receipt_date"].str.replace(r"^2062-", "2026-", regex=True),
        format="%Y-%m-%d",
        errors="raise",
    )
    rec_clean["receipt_month"] = rec_clean["receipt_date_dt"].dt.strftime("%Y-%m")

    # Map canonical customer_id
    rec_clean["raw_customer_id"] = rec_clean["customer_id"]
    rec_clean["customer_id"] = rec_clean["customer_id"].replace(CUSTOMER_ALIAS_MAP)

    # Fix truncated 9-digit applied_invoice_no
    rec_clean["raw_applied_invoice_no"] = rec_clean["applied_invoice_no"]
    trunc_mask = rec_clean["applied_invoice_no"].isin(TRUNCATED_INVOICE_MAP)
    rec_clean["invoice_no_recovered_flag"] = trunc_mask.astype(int)
    rec_clean["applied_invoice_no"] = rec_clean["applied_invoice_no"].replace(
        TRUNCATED_INVOICE_MAP
    )
    rec_clean["is_unapplied"] = (rec_clean["applied_invoice_no"] == "").astype(int)

    # Convert applied cash using invoice-month FX rate; unapplied cash using receipt-month FX rate
    rec_clean = rec_clean.merge(
        fact_ar_invoices[["invoice_no", "fx_rate_to_usd"]].rename(
            columns={"fx_rate_to_usd": "inv_fx_rate"}
        ),
        left_on="applied_invoice_no",
        right_on="invoice_no",
        how="left",
    )
    rec_clean = rec_clean.merge(
        fx_clean[["rate_month", "from_currency", "avg_rate"]].rename(
            columns={"avg_rate": "rec_fx_rate"}
        ),
        left_on=["receipt_month", "currency"],
        right_on=["rate_month", "from_currency"],
        how="left",
    )
    rec_clean["fx_rate_to_usd"] = np.where(
        rec_clean["is_unapplied"] == 0, rec_clean["inv_fx_rate"], rec_clean["rec_fx_rate"]
    )
    rec_clean["amount_received_usd"] = (
        rec_clean["amount_received_local"] * rec_clean["fx_rate_to_usd"]
    )

    # Audit duplicate receipts with exact USD impact
    rec_dups["amount_received_local"] = _parse_amount(rec_dups["amount_received"])
    rec_dups = rec_dups.merge(
        fact_ar_invoices[["invoice_no", "fx_rate_to_usd"]],
        left_on="applied_invoice_no",
        right_on="invoice_no",
        how="left",
    )
    rec_dups["usd_impact"] = rec_dups["amount_received_local"] * rec_dups["fx_rate_to_usd"]
    _add_rejections(
        rejected_rows,
        rec_dups,
        "cash_receipts",
        "receipt_id",
        "Exact duplicate cash receipt row",
        usd_col="usd_impact",
    )

    fact_cash_receipts = rec_clean[
        [
            "receipt_id",
            "company_code",
            "customer_id",
            "raw_customer_id",
            "receipt_date_dt",
            "receipt_month",
            "currency",
            "amount_received_local",
            "fx_rate_to_usd",
            "amount_received_usd",
            "applied_invoice_no",
            "is_unapplied",
            "bank_ref",
            "receipt_date_fixed_flag",
            "invoice_no_recovered_flag",
        ]
    ].rename(columns={"receipt_date_dt": "receipt_date"})
    fact_cash_receipts["receipt_date"] = fact_cash_receipts["receipt_date"].dt.strftime("%Y-%m-%d")

    # ------------------------------------------------------------------
    # 8. BUILD COMPREHENSIVE DATA QUALITY AUDIT LOG
    # ------------------------------------------------------------------
    inr_apr_inv_usd = float(
        fact_ar_invoices.loc[
            (fact_ar_invoices["invoice_month"] == "2026-04")
            & (fact_ar_invoices["currency"] == "INR"),
            "invoice_amount_usd",
        ].sum()
    )
    eur_mar_inv_usd = float(
        fact_ar_invoices.loc[
            (fact_ar_invoices["invoice_month"] == "2026-03")
            & (fact_ar_invoices["currency"] == "EUR"),
            "invoice_amount_usd",
        ].sum()
    )
    brl_may_inv_usd = float(
        fact_ar_invoices.loc[
            (fact_ar_invoices["invoice_month"] == "2026-05")
            & (fact_ar_invoices["currency"] == "BRL"),
            "invoice_amount_usd",
        ].sum()
    )

    _add_dq_log(
        dq_logs,
        "fx_rates",
        "avg_rate",
        "Inverted 2026-04 INR->USD rate (73.828 instead of ~0.013545; 5,450x inflation)",
        1,
        inr_apr_inv_usd,
        "Fix: invert 1 / 73.828 = 0.013545",
        "All other INR rows are ~0.012-0.0136 USD/INR; 73.828 was exported as USD->INR",
    )
    _add_dq_log(
        dq_logs,
        "fx_rates",
        "rate_month, from_currency",
        "Duplicate 2026-03 EUR->USD entries (1.070357 and 1.086412)",
        2,
        eur_mar_inv_usd,
        "Fix/Reject: average to 1.078385 & reject 1 dup row",
        "Single monthly rate required per grain; mean ~1.08 matches Data Dictionary example",
    )
    _add_dq_log(
        dq_logs,
        "fx_rates",
        "rate_month, from_currency",
        "Missing 2026-05 BRL->USD exchange rate",
        24,
        brl_may_inv_usd,
        "Impute: midpoint of Apr (0.188053) & Jun (0.192676) = 0.190365",
        "24 BRL invoices in May 2026 require FX conversion; linear interpolation avoids drop",
    )
    _add_dq_log(
        dq_logs,
        "ar_invoices",
        "all columns",
        "Exact duplicate invoice rows (3,450 raw -> 3,430 unique)",
        len(inv_dups),
        float(inv_dups["usd_impact"].sum()),
        "Reject: deduplicate & quarantine",
        "Double-counts Sales and Open AR; all 20 duplicates logged in dq_rejected_records",
    )
    _add_dq_log(
        dq_logs,
        "ar_invoices",
        "invoice_date, due_date",
        "Mixed date formats: GB01 & IN01 use DD/MM/YYYY vs YYYY-MM-DD elsewhere",
        int(fact_ar_invoices["company_code"].isin(DMY_COMPANIES).sum()),
        float(
            fact_ar_invoices.loc[
                fact_ar_invoices["company_code"].isin(DMY_COMPANIES), "invoice_amount_usd"
            ].sum()
        ),
        "Fix: parse explicitly by company_code ERP format",
        "Oracle/SAP local exports differ; naive MM/DD/YYYY parsing corrupts aging buckets",
    )
    _add_dq_log(
        dq_logs,
        "ar_invoices",
        "invoice_amount",
        "Comma thousands separators stored as text (e.g. '243,665.04')",
        int(inv_clean["invoice_amount"].str.contains(",").sum()),
        float(
            fact_ar_invoices.loc[
                inv_clean["invoice_amount"].str.contains(",").values, "invoice_amount_usd"
            ].sum()
        ),
        "Fix: strip commas & cast to float",
        "Required for numeric aggregation across 1,079 unique invoices",
    )
    _add_dq_log(
        dq_logs,
        "ar_invoices",
        "due_date",
        "Blank due_date on invoices",
        int(fact_ar_invoices["due_date_imputed_flag"].sum()),
        float(
            fact_ar_invoices.loc[
                fact_ar_invoices["due_date_imputed_flag"] == 1, "invoice_amount_usd"
            ].sum()
        ),
        "Impute: invoice_date + customer payment_terms_days",
        "All non-blank rows match customer payment terms 100%; enables accurate aging",
    )
    _add_dq_log(
        dq_logs,
        "ar_invoices",
        "customer_id",
        "Orphan customer_id not in customer_master (C311634, C314906, C319695, C341249, C391235, C394808)",
        int(fact_ar_invoices["is_orphan_customer"].sum()),
        float(
            fact_ar_invoices.loc[
                fact_ar_invoices["is_orphan_customer"] == 1, "invoice_amount_usd"
            ].sum()
        ),
        "Keep & Flag: assign country='Unmapped'",
        "Valid entity invoices (3 already paid via cash_receipts); keeping preserves Open AR tie-out",
    )
    _add_dq_log(
        dq_logs,
        "cash_receipts",
        "all columns",
        "Exact duplicate receipt rows (2,700 raw -> 2,688 unique)",
        len(rec_dups),
        float(rec_dups["usd_impact"].sum()),
        "Reject: deduplicate & quarantine",
        "Double-counts collections and understates Open AR; logged in dq_rejected_records",
    )
    _add_dq_log(
        dq_logs,
        "cash_receipts",
        "receipt_date",
        "Future year typo '2062-' instead of '2026-' (RC0000299, RC0000559, RC0001416)",
        int(fact_cash_receipts["receipt_date_fixed_flag"].sum()),
        float(
            fact_cash_receipts.loc[
                fact_cash_receipts["receipt_date_fixed_flag"] == 1, "amount_received_usd"
            ].sum()
        ),
        "Fix: replace '2062-' with '2026-'",
        "All 3 match invoices dated Oct 2025-Mar 2026; 2062 would wrongly exclude receipts from Jun AR",
    )
    _add_dq_log(
        dq_logs,
        "cash_receipts",
        "applied_invoice_no",
        "Truncated 9-digit applied_invoice_no missing trailing digit",
        int(fact_cash_receipts["invoice_no_recovered_flag"].sum()),
        float(
            fact_cash_receipts.loc[
                fact_cash_receipts["invoice_no_recovered_flag"] == 1, "amount_received_usd"
            ].sum()
        ),
        "Fix: deterministic match via prefix + customer + unpaid amount",
        "Every truncated reference matches 1 unique invoice to the exact cent",
    )
    _add_dq_log(
        dq_logs,
        "cash_receipts",
        "currency",
        "Lowercase ISO currency codes (usd, cny, inr, gbp, mxn, eur, cad, brl)",
        int((rec_clean["raw_currency"] != rec_clean["currency"]).sum()),
        float(
            fact_cash_receipts.loc[
                (rec_clean["raw_currency"] != rec_clean["currency"]).values,
                "amount_received_usd",
            ].sum()
        ),
        "Fix: normalize to UPPERCASE",
        "Ensures clean FX joins for unapplied cash and consistent reporting",
    )
    _add_dq_log(
        dq_logs,
        "cash_receipts",
        "applied_invoice_no",
        "Unapplied cash (blank applied_invoice_no)",
        int(fact_cash_receipts["is_unapplied"].sum()),
        float(
            fact_cash_receipts.loc[
                fact_cash_receipts["is_unapplied"] == 1, "amount_received_usd"
            ].sum()
        ),
        "Keep & Flag: exclude from Open AR, report separately",
        "Per Readme Sec 4A; valued at receipt-month FX rate ($68.6K in GB, $38.0K in IN)",
    )
    _add_dq_log(
        dq_logs,
        "customer_master",
        "customer_id, customer_name",
        "Duplicate customer records (C200900-903 duplicating C200103, C200101, C200123, C200034)",
        4,
        float(
            fact_ar_invoices.loc[
                fact_ar_invoices["is_alias_customer_mapped"] == 1, "invoice_amount_usd"
            ].sum()
        ),
        "Fix: map aliases to canonical IDs in dim_customer_aliases",
        "Invoices used C20090x while receipts used canonical IDs; unifies customer aging",
    )
    _add_dq_log(
        dq_logs,
        "customer_master",
        "region",
        "10 inconsistent region variants (AMER, North America, E.M.E.A, Asia, Europe, etc.)",
        region_dirty_cnt,
        None,
        "Fix: standardize to Americas, EMEA, APAC",
        "Prevents fragmented regional groupings in master data",
    )
    _add_dq_log(
        dq_logs,
        "customer_master",
        "payment_terms, credit_limit_usd",
        "Blank payment_terms (8 rows) & negative credit_limit_usd (C200038=-1, C200118=-50000)",
        int(blank_terms_mask.sum() + neg_limit_mask.sum()),
        None,
        "Impute terms from invoice mode; set negative limits to NULL + flag",
        "All 8 customers have 100% consistent invoice terms; Allied Grid PLC needs credit review",
    )

    # ------------------------------------------------------------------
    # 9. LOAD BRONZE, SILVER, QUARANTINE & AUDIT TABLES TO SQLITE
    # ------------------------------------------------------------------
    db_path.parent.mkdir(parents=True, exist_ok=True)
    if db_path.exists():
        db_path.unlink()

    dq_audit_df = pd.DataFrame(dq_logs)
    dq_rejected_df = pd.DataFrame(rejected_rows)

    with sqlite3.connect(db_path) as conn:
        for tbl_name, df in raw_files.items():
            df.to_sql(tbl_name, conn, if_exists="replace", index=False)

        dim_company.to_sql("dim_company_codes", conn, if_exists="replace", index=False)
        dim_customers.to_sql("dim_customers", conn, if_exists="replace", index=False)
        dim_customer_aliases.to_sql(
            "dim_customer_aliases", conn, if_exists="replace", index=False
        )
        fx_clean.to_sql("dim_fx_rates", conn, if_exists="replace", index=False)
        fact_ar_invoices.to_sql("fact_ar_invoices", conn, if_exists="replace", index=False)
        fact_cash_receipts.to_sql("fact_cash_receipts", conn, if_exists="replace", index=False)
        dq_audit_df.to_sql("dq_audit_log", conn, if_exists="replace", index=False)
        dq_rejected_df.to_sql("dq_rejected_records", conn, if_exists="replace", index=False)

        # Helpful indexes for SQL Gold queries
        conn.executescript(
            """
            CREATE UNIQUE INDEX idx_inv_pk ON fact_ar_invoices(invoice_no);
            CREATE INDEX idx_inv_cust ON fact_ar_invoices(customer_id);
            CREATE INDEX idx_inv_comp ON fact_ar_invoices(company_code);
            CREATE INDEX idx_inv_date ON fact_ar_invoices(invoice_date);
            CREATE UNIQUE INDEX idx_rec_pk ON fact_cash_receipts(receipt_id);
            CREATE INDEX idx_rec_app ON fact_cash_receipts(applied_invoice_no);
            CREATE INDEX idx_rec_date ON fact_cash_receipts(receipt_date);
            CREATE UNIQUE INDEX idx_fx_pk ON dim_fx_rates(rate_month, from_currency);
            """
        )

    return {
        "counts": {
            "ar_invoices": (len(raw_inv), len(fact_ar_invoices), len(inv_dups)),
            "cash_receipts": (len(raw_rec), len(fact_cash_receipts), len(rec_dups)),
            "customer_master": (len(raw_cust), len(dim_customers), 4),
            "company_codes": (len(raw_comp), len(dim_company), 0),
            "fx_rates": (len(raw_fx), len(fx_clean), len(dup_fx_rows)),
        },
        "dq_audit": dq_audit_df,
        "dq_rejected": dq_rejected_df,
    }
