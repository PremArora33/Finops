-- ============================================================
-- FILE: sql/01_schema_and_load.sql
-- Creates tables and loads raw data into SQLite
-- ============================================================

CREATE TABLE IF NOT EXISTS seller_payouts (
    record_id             TEXT PRIMARY KEY,
    seller_id             TEXT NOT NULL,
    seller_name           TEXT,
    tier                  TEXT,
    category              TEXT,
    region                TEXT,
    fulfillment_type      TEXT,
    month                 TEXT,
    payout_date           TEXT,
    gmv                   REAL,
    commission_rate       REAL,
    commission_charged    REAL,
    shipping_fees         REAL,
    returns_deducted      REAL,
    taxes_withheld        REAL,
    net_payout            REAL,
    expected_net_payout   REAL,
    anomaly_flag          TEXT DEFAULT 'NORMAL',
    anomaly_detail        TEXT DEFAULT ''
);

CREATE TABLE IF NOT EXISTS platform_payouts (
    seller_id              TEXT,
    month                  TEXT,
    platform_net_payout    REAL,
    PRIMARY KEY (seller_id, month)
);

-- ============================================================
-- FILE: sql/02_monthly_partner_payouts.sql
-- Executes complex analysis of monthly partner payouts
-- Core requirement: "Execute complex SQL queries to analyze
-- monthly partner payouts"
-- ============================================================

-- Query 1: Monthly payout summary per seller with running totals
WITH monthly_base AS (
    SELECT
        seller_id,
        seller_name,
        tier,
        category,
        region,
        month,
        SUM(gmv)                   AS total_gmv,
        SUM(commission_charged)    AS total_commission,
        SUM(returns_deducted)      AS total_returns,
        SUM(taxes_withheld)        AS total_taxes,
        SUM(net_payout)            AS total_net_payout,
        SUM(expected_net_payout)   AS total_expected_payout,
        COUNT(*)                   AS transaction_count
    FROM seller_payouts
    GROUP BY seller_id, seller_name, tier, category, region, month
),
with_variance AS (
    SELECT *,
        ROUND(total_net_payout - total_expected_payout, 2)        AS payout_variance,
        ROUND((total_net_payout - total_expected_payout)
              / NULLIF(total_expected_payout, 0) * 100, 2)        AS variance_pct,
        SUM(total_net_payout) OVER (
            PARTITION BY seller_id ORDER BY month
        )                                                          AS cumulative_payout,
        AVG(total_net_payout) OVER (
            PARTITION BY seller_id
            ORDER BY month ROWS BETWEEN 2 PRECEDING AND CURRENT ROW
        )                                                          AS rolling_3m_avg
    FROM monthly_base
)
SELECT * FROM with_variance ORDER BY seller_id, month;


-- Query 2: Top discrepancy sellers this month
WITH discrepancy AS (
    SELECT
        sp.seller_id,
        sp.seller_name,
        sp.tier,
        sp.month,
        sp.net_payout          AS internal_payout,
        pp.platform_net_payout AS platform_payout,
        ROUND(sp.net_payout - pp.platform_net_payout, 2) AS discrepancy_amount,
        ROUND(ABS(sp.net_payout - pp.platform_net_payout)
              / NULLIF(pp.platform_net_payout, 0) * 100, 2) AS discrepancy_pct
    FROM seller_payouts sp
    JOIN platform_payouts pp
        ON sp.seller_id = pp.seller_id AND sp.month = pp.month
    WHERE ABS(sp.net_payout - pp.platform_net_payout) > 500
)
SELECT *,
    RANK() OVER (PARTITION BY month ORDER BY ABS(discrepancy_amount) DESC) AS discrepancy_rank
FROM discrepancy
ORDER BY ABS(discrepancy_amount) DESC;


-- Query 3: Commission rate anomalies — sellers charged incorrectly
SELECT
    seller_id,
    seller_name,
    tier,
    month,
    gmv,
    commission_rate              AS expected_rate,
    ROUND(commission_charged / NULLIF(gmv, 0), 4) AS applied_rate,
    ROUND((commission_charged / NULLIF(gmv, 0) - commission_rate)
          / commission_rate * 100, 2)              AS rate_deviation_pct,
    commission_charged,
    ROUND(gmv * commission_rate, 2)                AS expected_commission,
    ROUND(commission_charged - gmv * commission_rate, 2) AS overcharge_amount
FROM seller_payouts
WHERE ABS(commission_charged / NULLIF(gmv, 0) - commission_rate)
      / commission_rate > 0.10   -- >10% deviation flags for review
ORDER BY ABS(overcharge_amount) DESC;


-- Query 4: Tier-wise monthly aggregation for KPI dashboard
SELECT
    month,
    tier,
    COUNT(DISTINCT seller_id)  AS active_sellers,
    ROUND(SUM(gmv), 0)         AS total_gmv,
    ROUND(AVG(gmv), 0)         AS avg_gmv_per_seller,
    ROUND(SUM(net_payout), 0)  AS total_net_payout,
    ROUND(SUM(expected_net_payout), 0) AS total_expected,
    ROUND(SUM(net_payout - expected_net_payout), 0) AS total_variance,
    COUNT(CASE WHEN anomaly_flag != 'NORMAL' THEN 1 END) AS anomaly_count
FROM seller_payouts
GROUP BY month, tier
ORDER BY month, CASE tier
    WHEN 'Platinum' THEN 1 WHEN 'Gold' THEN 2
    WHEN 'Silver'   THEN 3 ELSE 4 END;


-- Query 5: Category-wise returns analysis
SELECT
    category,
    month,
    COUNT(*)                            AS records,
    ROUND(SUM(returns_deducted), 0)     AS total_returns,
    ROUND(SUM(gmv), 0)                  AS total_gmv,
    ROUND(SUM(returns_deducted) / NULLIF(SUM(gmv), 0) * 100, 2) AS return_rate_pct,
    ROUND(AVG(returns_deducted), 0)     AS avg_return_per_seller
FROM seller_payouts
GROUP BY category, month
ORDER BY return_rate_pct DESC;


-- ============================================================
-- FILE: sql/03_anomaly_detection.sql
-- Statistical anomaly detection queries
-- ============================================================

-- Z-score based anomaly scoring per seller
WITH seller_stats AS (
    SELECT
        seller_id,
        AVG(net_payout)                                        AS mean_payout,
        -- population std dev approximation using variance
        SQRT(SUM((net_payout - avg_val) * (net_payout - avg_val)) / COUNT(*)) AS std_payout
    FROM (
        SELECT seller_id, net_payout,
               AVG(net_payout) OVER (PARTITION BY seller_id) AS avg_val
        FROM seller_payouts
    )
    GROUP BY seller_id
),
z_scored AS (
    SELECT
        sp.record_id,
        sp.seller_id,
        sp.seller_name,
        sp.tier,
        sp.month,
        sp.net_payout,
        ss.mean_payout,
        ss.std_payout,
        ROUND((sp.net_payout - ss.mean_payout) / NULLIF(ss.std_payout, 0), 3) AS z_score,
        sp.anomaly_flag
    FROM seller_payouts sp
    JOIN seller_stats ss ON sp.seller_id = ss.seller_id
)
SELECT *,
    CASE
        WHEN ABS(z_score) > 3.0 THEN 'CRITICAL'
        WHEN ABS(z_score) > 2.0 THEN 'HIGH'
        WHEN ABS(z_score) > 1.5 THEN 'MEDIUM'
        ELSE 'LOW'
    END AS risk_level
FROM z_scored
WHERE ABS(z_score) > 1.5
ORDER BY ABS(z_score) DESC;
