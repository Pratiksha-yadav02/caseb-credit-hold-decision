-- Gold Analytics Layer for Case B: AR, DSO, Country Aging & Targeted Hold Watchlist
-- Executed directly against the SQLite warehouse built by etl_cleaning.py.

-- ---------------------------------------------------------------------------
-- 1. Monthly DSO (Jan 2026 - Jun 2026) per README Section 4A & 4B
-- ---------------------------------------------------------------------------
DROP TABLE IF EXISTS mart_dso_monthly;
CREATE TABLE mart_dso_monthly AS
WITH months(month_key, month_label, month_end, rolling_start, rolling_days) AS (
    VALUES
        ('2026-01', 'Jan 2026', '2026-01-31', '2025-11-01', 92),
        ('2026-02', 'Feb 2026', '2026-02-28', '2025-12-01', 90),
        ('2026-03', 'Mar 2026', '2026-03-31', '2026-01-01', 90),
        ('2026-04', 'Apr 2026', '2026-04-30', '2026-02-01', 89),
        ('2026-05', 'May 2026', '2026-05-31', '2026-03-01', 92),
        ('2026-06', 'Jun 2026', '2026-06-30', '2026-04-01', 91)
),
calc AS (
    SELECT
        m.month_key,
        m.month_label,
        m.month_end,
        m.rolling_days,
        (
            SELECT COALESCE(SUM(i.invoice_amount_usd), 0.0)
            FROM fact_ar_invoices i
            WHERE i.invoice_date <= m.month_end
        ) AS cum_invoiced_usd,
        (
            SELECT COALESCE(SUM(r.amount_received_usd), 0.0)
            FROM fact_cash_receipts r
            WHERE r.is_unapplied = 0
              AND r.receipt_date <= m.month_end
        ) AS cum_applied_cash_usd,
        (
            SELECT COALESCE(SUM(i.invoice_amount_usd), 0.0)
            FROM fact_ar_invoices i
            WHERE i.invoice_date BETWEEN m.rolling_start AND m.month_end
        ) AS sales_3m_usd,
        (
            SELECT COALESCE(SUM(i.invoice_amount_usd), 0.0)
            FROM fact_ar_invoices i
            WHERE i.invoice_month = m.month_key
        ) AS monthly_sales_usd,
        (
            SELECT COALESCE(SUM(r.amount_received_usd), 0.0)
            FROM fact_cash_receipts r
            WHERE r.is_unapplied = 0
              AND r.receipt_month = m.month_key
        ) AS monthly_applied_cash_usd
    FROM months m
)
SELECT
    month_key,
    month_label,
    month_end,
    ROUND(cum_invoiced_usd - cum_applied_cash_usd, 2) AS open_ar_usd,
    ROUND(sales_3m_usd, 2) AS sales_3m_usd,
    ROUND(monthly_sales_usd, 2) AS monthly_sales_usd,
    ROUND(monthly_applied_cash_usd, 2) AS monthly_applied_cash_usd,
    rolling_days,
    ROUND(((cum_invoiced_usd - cum_applied_cash_usd) / sales_3m_usd) * rolling_days, 2) AS dso_days
FROM calc
ORDER BY month_key;

-- ---------------------------------------------------------------------------
-- 2. Regional & Entity DSO Comparison (Feb 2026 vs Jun 2026)
-- ---------------------------------------------------------------------------
DROP TABLE IF EXISTS mart_dso_by_region;
CREATE TABLE mart_dso_by_region AS
WITH months(month_key, month_end, rolling_start, rolling_days) AS (
    VALUES
        ('2026-01', '2026-01-31', '2025-11-01', 92),
        ('2026-02', '2026-02-28', '2025-12-01', 90),
        ('2026-03', '2026-03-31', '2026-01-01', 90),
        ('2026-04', '2026-04-30', '2026-02-01', 89),
        ('2026-05', '2026-05-31', '2026-03-01', 92),
        ('2026-06', '2026-06-30', '2026-04-01', 91)
),
regions AS (
    SELECT DISTINCT region FROM dim_company_codes
)
SELECT
    r.region,
    m.month_key,
    ROUND(
        (
            SELECT COALESCE(SUM(i.invoice_amount_usd), 0.0)
            FROM fact_ar_invoices i
            JOIN dim_company_codes c ON i.company_code = c.company_code
            WHERE c.region = r.region AND i.invoice_date <= m.month_end
        ) - (
            SELECT COALESCE(SUM(cr.amount_received_usd), 0.0)
            FROM fact_cash_receipts cr
            JOIN fact_ar_invoices i ON cr.applied_invoice_no = i.invoice_no
            JOIN dim_company_codes c ON i.company_code = c.company_code
            WHERE c.region = r.region AND cr.is_unapplied = 0 AND cr.receipt_date <= m.month_end
        ),
        2
    ) AS open_ar_usd,
    ROUND(
        (
            SELECT COALESCE(SUM(i.invoice_amount_usd), 0.0)
            FROM fact_ar_invoices i
            JOIN dim_company_codes c ON i.company_code = c.company_code
            WHERE c.region = r.region AND i.invoice_date BETWEEN m.rolling_start AND m.month_end
        ),
        2
    ) AS sales_3m_usd,
    ROUND(
        (
            (
                (
                    SELECT COALESCE(SUM(i.invoice_amount_usd), 0.0)
                    FROM fact_ar_invoices i
                    JOIN dim_company_codes c ON i.company_code = c.company_code
                    WHERE c.region = r.region AND i.invoice_date <= m.month_end
                ) - (
                    SELECT COALESCE(SUM(cr.amount_received_usd), 0.0)
                    FROM fact_cash_receipts cr
                    JOIN fact_ar_invoices i ON cr.applied_invoice_no = i.invoice_no
                    JOIN dim_company_codes c ON i.company_code = c.company_code
                    WHERE c.region = r.region AND cr.is_unapplied = 0 AND cr.receipt_date <= m.month_end
                )
            ) / (
                SELECT COALESCE(SUM(i.invoice_amount_usd), 0.0)
                FROM fact_ar_invoices i
                JOIN dim_company_codes c ON i.company_code = c.company_code
                WHERE c.region = r.region AND i.invoice_date BETWEEN m.rolling_start AND m.month_end
            )
        ) * m.rolling_days,
        2
    ) AS dso_days
FROM regions r
CROSS JOIN months m
ORDER BY r.region, m.month_key;

-- ---------------------------------------------------------------------------
-- 3. Invoice-Level Open AR & Aging Snapshot as of 2026-06-30
-- ---------------------------------------------------------------------------
DROP TABLE IF EXISTS mart_invoice_aging_detail;
CREATE TABLE mart_invoice_aging_detail AS
WITH applied_cash AS (
    SELECT
        applied_invoice_no AS invoice_no,
        SUM(amount_received_usd) AS applied_cash_usd
    FROM fact_cash_receipts
    WHERE is_unapplied = 0
      AND receipt_date <= '2026-06-30'
    GROUP BY applied_invoice_no
)
SELECT
    i.invoice_no,
    i.company_code,
    comp.country AS company_country,
    comp.region AS company_region,
    comp.segment AS business_segment,
    i.customer_id,
    COALESCE(cust.customer_name, 'Unmapped (' || i.raw_customer_id || ')') AS customer_name,
    i.customer_country,
    i.doc_type,
    i.invoice_date,
    i.due_date,
    CAST(julianday('2026-06-30') - julianday(i.due_date) AS INTEGER) AS days_past_due,
    CASE
        WHEN julianday('2026-06-30') - julianday(i.due_date) <= 0 THEN 'Current'
        WHEN julianday('2026-06-30') - julianday(i.due_date) <= 30 THEN '1-30'
        WHEN julianday('2026-06-30') - julianday(i.due_date) <= 60 THEN '31-60'
        WHEN julianday('2026-06-30') - julianday(i.due_date) <= 90 THEN '61-90'
        ELSE '90+'
    END AS aging_bucket,
    i.invoice_amount_usd,
    COALESCE(a.applied_cash_usd, 0.0) AS applied_cash_usd,
    i.invoice_amount_usd - COALESCE(a.applied_cash_usd, 0.0) AS unpaid_usd
FROM fact_ar_invoices i
JOIN dim_company_codes comp ON i.company_code = comp.company_code
LEFT JOIN dim_customers cust ON i.customer_id = cust.customer_id
LEFT JOIN applied_cash a ON i.invoice_no = a.invoice_no
WHERE i.invoice_date <= '2026-06-30';

-- ---------------------------------------------------------------------------
-- 4. AR Aging by Customer Country as of 2026-06-30 (USD, with Unapplied Cash memo)
-- ---------------------------------------------------------------------------
DROP TABLE IF EXISTS mart_ar_aging_country;
CREATE TABLE mart_ar_aging_country AS
WITH unapplied_by_country AS (
    SELECT
        COALESCE(cust.country, 'Unmapped') AS customer_country,
        COUNT(*) AS unapplied_receipt_count,
        SUM(r.amount_received_usd) AS unapplied_cash_usd
    FROM fact_cash_receipts r
    LEFT JOIN dim_customers cust ON r.customer_id = cust.customer_id
    WHERE r.is_unapplied = 1
      AND r.receipt_date <= '2026-06-30'
    GROUP BY COALESCE(cust.country, 'Unmapped')
),
agg AS (
    SELECT
        customer_country,
        SUM(CASE WHEN aging_bucket = 'Current' THEN unpaid_usd ELSE 0.0 END) AS current_usd,
        SUM(CASE WHEN aging_bucket = '1-30' THEN unpaid_usd ELSE 0.0 END) AS dpd_1_30_usd,
        SUM(CASE WHEN aging_bucket = '31-60' THEN unpaid_usd ELSE 0.0 END) AS dpd_31_60_usd,
        SUM(CASE WHEN aging_bucket = '61-90' THEN unpaid_usd ELSE 0.0 END) AS dpd_61_90_usd,
        SUM(CASE WHEN aging_bucket = '90+' THEN unpaid_usd ELSE 0.0 END) AS dpd_90_plus_usd,
        SUM(unpaid_usd) AS total_unpaid_usd,
        SUM(CASE WHEN aging_bucket != 'Current' THEN unpaid_usd ELSE 0.0 END) AS past_due_usd
    FROM mart_invoice_aging_detail
    GROUP BY customer_country
)
SELECT
    a.customer_country,
    ROUND(a.current_usd, 2) AS current_usd,
    ROUND(a.dpd_1_30_usd, 2) AS dpd_1_30_usd,
    ROUND(a.dpd_31_60_usd, 2) AS dpd_31_60_usd,
    ROUND(a.dpd_61_90_usd, 2) AS dpd_61_90_usd,
    ROUND(a.dpd_90_plus_usd, 2) AS dpd_90_plus_usd,
    ROUND(a.total_unpaid_usd, 2) AS total_unpaid_usd,
    ROUND(a.past_due_usd, 2) AS past_due_usd,
    ROUND(CASE WHEN a.total_unpaid_usd != 0 THEN (a.past_due_usd / a.total_unpaid_usd) * 100.0 ELSE 0.0 END, 2) AS pct_past_due,
    COALESCE(u.unapplied_receipt_count, 0) AS unapplied_receipt_count,
    ROUND(COALESCE(u.unapplied_cash_usd, 0.0), 2) AS unapplied_cash_usd
FROM agg a
LEFT JOIN unapplied_by_country u ON a.customer_country = u.customer_country
ORDER BY a.past_due_usd DESC;

-- ---------------------------------------------------------------------------
-- 5. AR Aging by Billing Company Region & Entity (per README Section 3 Region rule)
-- ---------------------------------------------------------------------------
DROP TABLE IF EXISTS mart_ar_aging_company_region;
CREATE TABLE mart_ar_aging_company_region AS
SELECT
    company_region,
    company_code,
    company_country,
    business_segment,
    ROUND(SUM(CASE WHEN aging_bucket = 'Current' THEN unpaid_usd ELSE 0.0 END), 2) AS current_usd,
    ROUND(SUM(CASE WHEN aging_bucket = '1-30' THEN unpaid_usd ELSE 0.0 END), 2) AS dpd_1_30_usd,
    ROUND(SUM(CASE WHEN aging_bucket = '31-60' THEN unpaid_usd ELSE 0.0 END), 2) AS dpd_31_60_usd,
    ROUND(SUM(CASE WHEN aging_bucket = '61-90' THEN unpaid_usd ELSE 0.0 END), 2) AS dpd_61_90_usd,
    ROUND(SUM(CASE WHEN aging_bucket = '90+' THEN unpaid_usd ELSE 0.0 END), 2) AS dpd_90_plus_usd,
    ROUND(SUM(unpaid_usd), 2) AS total_unpaid_usd,
    ROUND(SUM(CASE WHEN aging_bucket != 'Current' THEN unpaid_usd ELSE 0.0 END), 2) AS past_due_usd,
    ROUND(
        CASE WHEN SUM(unpaid_usd) != 0
             THEN (SUM(CASE WHEN aging_bucket != 'Current' THEN unpaid_usd ELSE 0.0 END) / SUM(unpaid_usd)) * 100.0
             ELSE 0.0 END,
        2
    ) AS pct_past_due
FROM mart_invoice_aging_detail
GROUP BY company_region, company_code, company_country, business_segment
ORDER BY past_due_usd DESC;

-- ---------------------------------------------------------------------------
-- 6. Targeted Credit Hold Watchlist (Customer-Level Risk Scoring)
-- ---------------------------------------------------------------------------
DROP TABLE IF EXISTS mart_customer_risk_watchlist;
CREATE TABLE mart_customer_risk_watchlist AS
WITH unapplied_cust AS (
    SELECT
        customer_id,
        SUM(amount_received_usd) AS unapplied_cash_usd
    FROM fact_cash_receipts
    WHERE is_unapplied = 1 AND receipt_date <= '2026-06-30'
    GROUP BY customer_id
),
cust_ar AS (
    SELECT
        d.customer_id,
        d.customer_name,
        d.customer_country,
        c.customer_segment,
        c.payment_terms,
        c.credit_limit_usd,
        c.invalid_credit_limit_flag,
        SUM(d.unpaid_usd) AS total_unpaid_usd,
        SUM(CASE WHEN d.aging_bucket != 'Current' THEN d.unpaid_usd ELSE 0.0 END) AS past_due_usd,
        SUM(CASE WHEN d.aging_bucket IN ('61-90', '90+') THEN d.unpaid_usd ELSE 0.0 END) AS severe_61_plus_usd,
        SUM(CASE WHEN d.aging_bucket = '90+' THEN d.unpaid_usd ELSE 0.0 END) AS over_90_usd,
        SUM(CASE WHEN d.doc_type = 'CN' THEN d.unpaid_usd ELSE 0.0 END) AS open_credit_notes_usd
    FROM mart_invoice_aging_detail d
    LEFT JOIN dim_customers c ON d.customer_id = c.customer_id
    WHERE d.customer_id IN (SELECT customer_id FROM dim_customers)
    GROUP BY d.customer_id, d.customer_name, d.customer_country, c.customer_segment,
             c.payment_terms, c.credit_limit_usd, c.invalid_credit_limit_flag
)
SELECT
    a.customer_id,
    a.customer_name,
    a.customer_country,
    a.customer_segment,
    a.payment_terms,
    ROUND(a.credit_limit_usd, 2) AS credit_limit_usd,
    a.invalid_credit_limit_flag,
    ROUND(a.total_unpaid_usd, 2) AS total_unpaid_usd,
    ROUND(a.past_due_usd, 2) AS past_due_usd,
    ROUND(a.severe_61_plus_usd, 2) AS severe_61_plus_usd,
    ROUND(a.over_90_usd, 2) AS over_90_usd,
    ROUND(COALESCE(u.unapplied_cash_usd, 0.0), 2) AS unapplied_cash_usd,
    ROUND(a.open_credit_notes_usd, 2) AS open_credit_notes_usd,
    ROUND(CASE WHEN a.total_unpaid_usd > 0 THEN (a.past_due_usd / a.total_unpaid_usd) * 100.0 ELSE 0.0 END, 2) AS pct_past_due,
    ROUND(CASE WHEN a.credit_limit_usd > 0 THEN (a.total_unpaid_usd / a.credit_limit_usd) * 100.0 ELSE NULL END, 2) AS credit_util_pct,
    CASE
        WHEN a.credit_limit_usd > 0 AND a.total_unpaid_usd > a.credit_limit_usd THEN 1
        ELSE 0
    END AS credit_limit_breach_flag,
    CASE
        WHEN (a.credit_limit_usd > 0 AND a.total_unpaid_usd > a.credit_limit_usd)
             OR a.over_90_usd >= 25000
             OR (a.past_due_usd >= 100000 AND (a.past_due_usd / NULLIF(a.total_unpaid_usd, 0)) >= 0.30)
            THEN 'HOLD - Targeted Risk Action'
        WHEN a.past_due_usd >= 25000 AND COALESCE(u.unapplied_cash_usd, 0.0) > 0
            THEN 'RECONCILE FIRST - Clear Unapplied Cash'
        WHEN a.past_due_usd >= 25000
            THEN 'WATCH - Collections Follow-up'
        ELSE 'HEALTHY - No Hold'
    END AS recommended_action
FROM cust_ar a
LEFT JOIN unapplied_cust u ON a.customer_id = u.customer_id
ORDER BY a.past_due_usd DESC;
