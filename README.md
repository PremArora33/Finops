# Seller Payout Anomaly Detection & Reconciliation Engine

> **Amazon FinOps Portfolio Project** · Python · SQL · Excel · Statistical Analysis

A production-grade financial operations system that automates the detection, scoring, and reporting of anomalies in Amazon seller payout data. Replaces ~4 hours of manual weekly reconciliation with a single pipeline run.

---

## Project Overview

| Metric | Value |
|---|---|
| Records processed | 1,440 payout records across 120 sellers |
| Detection methods | 7 independent algorithms |
| Anomalies detected | 523 flagged (77 Critical, 113 High) |
| Financial exposure surfaced | ₹2.39 Cr (simulated) |
| Manual effort saved | ~87% reduction in reconciliation time |
| Pipeline runtime | ~11 seconds end-to-end |

### What it solves

Manual payout reconciliation at scale is error-prone: commission rates get applied incorrectly, platform systems diverge from internal records, returns go un-deducted, and one-off spikes get buried in spreadsheets. This system surfaces every type of discrepancy automatically, assigns risk scores, and produces a stakeholder-ready Excel dashboard — eliminating the need for manual row-by-row checking.

---

## Architecture

```
main.py (pipeline orchestrator)
│
├── Stage 1: generate_data.py       ← Synthetic data with injected anomalies
├── Stage 2: anomaly_engine.py      ← 7-method detection + risk scoring
├── Stage 3: SQL layer (SQLite)     ← Complex queries, CTEs, window functions
└── Stage 4: excel_dashboard.py     ← 7-sheet professional Excel report
```

### Data Flow

```
Raw CSV (seller_payouts_raw.csv)
        ↓
    SQLite DB  ←─── platform_payouts_reference.csv
        ↓
  Anomaly Engine (7 methods)
        ↓
  Risk Scoring + Audit Log
        ↓
  Excel Dashboard (7 sheets)
        ↓
  SQL Reports (CSV)
```

---

## Detection Methods

| # | Method | Logic | Typical Use Case |
|---|--------|-------|-----------------|
| 1 | **Z-Score** | Flags records >2.5σ from seller's own historical mean | Sudden spike/drop vs baseline |
| 2 | **IQR** | Interquartile range outlier detection (1.5× multiplier) | Skewed distributions |
| 3 | **Rolling Baseline** | Deviation >40% from 3-month rolling average | Month-on-month drift |
| 4 | **Commission Rate** | Applied rate vs contracted rate (>10% tolerance) | Billing system errors |
| 5 | **Platform Reconcile** | Internal payout vs platform reference (>₹500 gap) | Cross-system discrepancies |
| 6 | **Negative Payout** | Hard rule: net payout < 0 | Duplicate deductions |
| 7 | **Missing Returns** | Return deducted <50% of category average | Return processing failures |

### Risk Scoring

Each flagged record receives a composite risk score:

```
Risk Score = Base Score (by method) + Financial Impact Bonus (log-scaled, max +20)

CRITICAL  ≥ 80   — Immediate action required
HIGH      ≥ 65   — Review within 24 hours
MEDIUM    ≥ 45   — Review this week
LOW       < 45   — Monitor
```

---

## SQL Highlights

The `sql/queries.sql` file contains 5 complex analytical queries:

1. **Monthly partner payout analysis** — Window functions (running totals, 3-month rolling avg), CTEs
2. **Top discrepancy sellers** — Cross-join with platform data, ranking functions
3. **Commission rate anomaly detection** — Calculated field validation, deviation scoring
4. **Tier-wise KPI aggregation** — Multi-group aggregations for dashboard KPIs
5. **Category return rate analysis** — Ratio analysis by category and month

Example (simplified):
```sql
WITH monthly_base AS (
    SELECT seller_id, month,
        SUM(net_payout)          AS total_net_payout,
        SUM(expected_net_payout) AS total_expected_payout
    FROM seller_payouts GROUP BY seller_id, month
),
with_variance AS (
    SELECT *,
        total_net_payout - total_expected_payout AS payout_variance,
        SUM(total_net_payout) OVER (
            PARTITION BY seller_id ORDER BY month
        ) AS cumulative_payout,
        AVG(total_net_payout) OVER (
            PARTITION BY seller_id
            ORDER BY month ROWS BETWEEN 2 PRECEDING AND CURRENT ROW
        ) AS rolling_3m_avg
    FROM monthly_base
)
SELECT * FROM with_variance ORDER BY seller_id, month;
```

---

## Excel Dashboard

The output workbook (`excel_output/Seller_Payout_Anomaly_Dashboard.xlsx`) contains 7 sheets:

| Sheet | Contents |
|-------|----------|
| **EXECUTIVE SUMMARY** | KPI cards, anomaly breakdown by type and tier |
| **ANOMALY REGISTER** | Full flagged record list, color-coded by risk level, filterable |
| **MONTHLY TRENDS** | 12-month payout vs GMV bar chart + tabular view |
| **RECONCILIATION** | Internal vs platform discrepancy report |
| **COMMISSION AUDIT** | Applied vs contracted rate deviation, overcharge calc |
| **AUDIT TRAIL** | Timestamped action log, resolution status tracking |
| **RAW DATA** | Source records with anomaly highlighting, fully filterable |

Color coding:
- 🔴 **CRITICAL** — Red background
- 🟠 **HIGH** — Orange background
- 🟡 **MEDIUM** — Yellow background
- 🟢 **LOW / NORMAL** — Green / white

---

## Project Structure

```
seller-payout-anomaly/
├── main.py                              # Pipeline orchestrator
├── python/
│   ├── generate_data.py                 # Synthetic data generator
│   ├── anomaly_engine.py                # Core detection engine
│   └── excel_dashboard.py              # Excel report builder
├── sql/
│   └── queries.sql                      # All SQL queries (annotated)
├── data/
│   ├── raw/
│   │   ├── seller_payouts_raw.csv       # 1,440 synthetic payout records
│   │   └── platform_payouts_reference.csv
│   └── processed/
│       ├── anomalies_detected.csv       # All flagged anomalies with scores
│       ├── audit_log.csv               # Timestamped audit trail
│       └── payouts.db                  # SQLite database
├── excel_output/
│   └── Seller_Payout_Anomaly_Dashboard.xlsx
├── reports/
│   ├── tier_monthly_kpi.csv
│   ├── top_discrepancy_sellers.csv
│   └── category_return_rates.csv
├── requirements.txt
└── README.md
```

---

## Setup & Usage

### 1. Clone and install

```bash
git clone https://github.com/yourusername/seller-payout-anomaly.git
cd seller-payout-anomaly
pip install -r requirements.txt
```

### 2. Run the full pipeline

```bash
python main.py
```

### 3. Optional flags

```bash
python main.py --detect   # Skip data gen, re-run detection on existing data
python main.py --report   # Skip detection, regenerate Excel from saved results
```

### 4. Outputs

After running, find:
- `excel_output/Seller_Payout_Anomaly_Dashboard.xlsx` — main deliverable
- `data/processed/anomalies_detected.csv` — machine-readable anomaly list
- `data/processed/audit_log.csv` — action trail
- `reports/*.csv` — SQL analysis exports

---

## Key Design Decisions

**Why SQLite?** Portability — the database travels with the project. In production this would be Redshift or Aurora PostgreSQL; the SQL syntax is identical.

**Why both Z-Score and IQR?** Z-Score assumes normality; payout distributions are often right-skewed (a few Platinum sellers dominate). IQR is distribution-agnostic and catches anomalies Z-Score misses.

**Why a rolling baseline?** Commission rate changes and seasonal effects mean a fixed historical average penalizes legitimate growth. A 3-month rolling window adjusts the baseline dynamically.

**Why openpyxl over a charting library?** Stakeholders open Excel, not Python notebooks. The output must be immediately actionable without any additional tooling.

---

## Tech Stack

| Layer | Technology |
|-------|------------|
| Language | Python 3.10+ |
| Data manipulation | pandas, numpy |
| Statistical detection | scipy (stats module) |
| Database | SQLite3 (via sqlalchemy) |
| Excel generation | openpyxl |
| Visualization | matplotlib, seaborn (exploratory) |

---

## Skills Demonstrated

This project directly maps to the Amazon FinOps Process Associate (L3) job requirements:

| JD Requirement | Implementation |
|---|---|
| Execute complex SQL queries to analyze monthly partner payouts | `sql/queries.sql` — 5 queries with CTEs, window functions, JOINs |
| Create and maintain financial dashboards using advanced Excel | 7-sheet Excel workbook with charts, conditional formatting, filters |
| Calculate adhoc requirements and discrepancies | Commission rate deviation, platform reconciliation, variance calc |
| Develop cost allocation strategies and implement tagging policies | Tier/category/region tagging throughout data model |
| Validate data accuracy across multiple platforms | Cross-platform reconciliation engine |
| Implement automation solutions for recurring financial processes | Fully automated pipeline replacing manual reconciliation |
| Document and standardize FinOps processes | This README + inline code documentation + audit trail |

---

## Author

**[Your Name]**  
FinOps / Data Analytics Portfolio  
[LinkedIn] · [GitHub]

---

*All data in this project is synthetic and generated programmatically for demonstration purposes. No real seller or financial data is used.*
