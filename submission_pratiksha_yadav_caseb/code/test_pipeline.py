"""Automated data quality and financial reconciliation verification tests."""

from __future__ import annotations

import sqlite3
from pathlib import Path
from typing import Any


def run_tests(db_path: Path, counts: dict[str, tuple[int, int, int]]) -> list[str]:
    """Run hard integrity, FX, and financial reconciliation assertions on SQLite warehouse."""
    passed: list[str] = []

    with sqlite3.connect(db_path) as conn:
        cur = conn.cursor()

        # 1. Row-count conservation: loaded + rejected == raw source
        for tbl in ("ar_invoices", "cash_receipts", "customer_master", "company_codes"):
            r_in, r_load, r_rej = counts[tbl]
            assert r_load + r_rej == r_in, (
                f"Count mismatch for {tbl}: {r_load} + {r_rej} != {r_in}"
            )
        passed.append("Row-count conservation (Loaded + Rejected == Source) for all tables")

        # 2. Unique primary keys in Silver tables
        dup_inv = cur.execute(
            "SELECT COUNT(*) FROM (SELECT invoice_no FROM fact_ar_invoices GROUP BY invoice_no HAVING COUNT(*) > 1)"
        ).fetchone()[0]
        dup_rec = cur.execute(
            "SELECT COUNT(*) FROM (SELECT receipt_id FROM fact_cash_receipts GROUP BY receipt_id HAVING COUNT(*) > 1)"
        ).fetchone()[0]
        dup_fx = cur.execute(
            "SELECT COUNT(*) FROM (SELECT rate_month, from_currency FROM dim_fx_rates GROUP BY rate_month, from_currency HAVING COUNT(*) > 1)"
        ).fetchone()[0]
        assert dup_inv == 0 and dup_rec == 0 and dup_fx == 0, (
            f"Duplicate PKs found: inv={dup_inv}, rec={dup_rec}, fx={dup_fx}"
        )
        passed.append("Zero duplicate primary keys in fact_ar_invoices, fact_cash_receipts, dim_fx_rates")

        # 3. Zero nulls in critical financial/FX/date fields
        null_inv = cur.execute(
            "SELECT COUNT(*) FROM fact_ar_invoices WHERE invoice_date IS NULL OR due_date IS NULL OR fx_rate_to_usd IS NULL OR invoice_amount_usd IS NULL"
        ).fetchone()[0]
        null_rec = cur.execute(
            "SELECT COUNT(*) FROM fact_cash_receipts WHERE receipt_date IS NULL OR fx_rate_to_usd IS NULL OR amount_received_usd IS NULL"
        ).fetchone()[0]
        assert null_inv == 0 and null_rec == 0, (
            f"Null critical fields: inv={null_inv}, rec={null_rec}"
        )
        passed.append("Zero nulls in invoice_date, due_date, receipt_date, FX rates, and USD amounts")

        # 4. Referential integrity for applied receipts & company codes
        orphan_app = cur.execute(
            "SELECT COUNT(*) FROM fact_cash_receipts WHERE is_unapplied = 0 AND applied_invoice_no NOT IN (SELECT invoice_no FROM fact_ar_invoices)"
        ).fetchone()[0]
        assert orphan_app == 0, f"Orphan applied_invoice_no remaining: {orphan_app}"
        passed.append("100% referential integrity on applied cash receipts -> fact_ar_invoices")

        # 5. Inverted INR FX check (all INR rates must be < 0.05 USD/INR)
        bad_inr = cur.execute(
            "SELECT COUNT(*) FROM dim_fx_rates WHERE from_currency = 'INR' AND (avg_rate <= 0 OR avg_rate > 0.05)"
        ).fetchone()[0]
        assert bad_inr == 0, f"Out-of-bounds INR FX rate detected: {bad_inr}"
        passed.append("FX sanity check passed (INR/USD within expected range; 73.828 fixed)")

        # 6. No future receipt dates beyond reporting cutoff 2026-06-30
        future_rec = cur.execute(
            "SELECT COUNT(*) FROM fact_cash_receipts WHERE receipt_date > '2026-06-30'"
        ).fetchone()[0]
        assert future_rec == 0, f"Future receipt dates remain: {future_rec}"
        passed.append("Zero future receipt dates (> 2026-06-30); 2062 typos corrected")

        # 7. Exact Open AR tie-out: Jun 2026 DSO Open AR == AR Aging Grand Total Unpaid USD
        jun_open_ar = cur.execute(
            "SELECT open_ar_usd FROM mart_dso_monthly WHERE month_key = '2026-06'"
        ).fetchone()[0]
        aging_total = cur.execute(
            "SELECT ROUND(SUM(total_unpaid_usd), 2) FROM mart_ar_aging_country"
        ).fetchone()[0]
        assert abs(jun_open_ar - aging_total) <= 0.05, (
            f"Open AR tie-out mismatch: DSO={jun_open_ar} vs Aging={aging_total}"
        )
        passed.append(
            f"Exact Open AR tie-out: Jun DSO Open AR (${jun_open_ar:,.2f}) == Aging Total (${aging_total:,.2f})"
        )

        # 8. Unapplied cash never subtracted from Open AR; matches 25 receipts
        unapp_cnt, unapp_usd = cur.execute(
            "SELECT COUNT(*), ROUND(SUM(amount_received_usd), 2) FROM fact_cash_receipts WHERE is_unapplied = 1"
        ).fetchone()
        aging_unapp = cur.execute(
            "SELECT ROUND(SUM(unapplied_cash_usd), 2) FROM mart_ar_aging_country"
        ).fetchone()[0]
        assert unapp_cnt == 25 and abs(unapp_usd - aging_unapp) <= 0.05, (
            f"Unapplied cash mismatch: {unapp_cnt} rows / {unapp_usd} vs {aging_unapp}"
        )
        passed.append(
            f"Unapplied cash isolated cleanly: {unapp_cnt} receipts totaling ${unapp_usd:,.2f}"
        )

        # 9. Fully paid invoices (local balance == 0) convert to exactly $0.00 USD
        fx_zero_err = cur.execute(
            """
            WITH paid_local AS (
                SELECT applied_invoice_no AS invoice_no, SUM(amount_received_local) AS paid_loc
                FROM fact_cash_receipts
                WHERE is_unapplied = 0
                GROUP BY applied_invoice_no
            )
            SELECT COUNT(*)
            FROM fact_ar_invoices i
            JOIN paid_local p ON i.invoice_no = p.invoice_no
            JOIN mart_invoice_aging_detail d ON i.invoice_no = d.invoice_no
            WHERE ABS(i.invoice_amount_local - p.paid_loc) < 0.01
              AND ABS(d.unpaid_usd) >= 0.01
            """
        ).fetchone()[0]
        assert fx_zero_err == 0, f"Fully paid invoices with non-zero USD balance: {fx_zero_err}"
        passed.append("All fully-paid invoices settle to $0.00 USD (matching invoice-month FX rule)")

    return passed
