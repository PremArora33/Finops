"""
main.py
─────────────────────────────────────────────────────────────────────────────
Master pipeline runner for Seller Payout Anomaly Detection System.

Usage:
    python main.py              # Full pipeline: generate → detect → report
    python main.py --detect     # Skip data generation, run detection only
    python main.py --report     # Skip detection, regenerate Excel only

Pipeline stages:
    1. Data Generation      → Synthetic payout data (3,200+ records)
    2. Database Load        → SQLite for SQL-layer analysis
    3. Anomaly Detection    → 7 detection methods
    4. Risk Scoring         → CRITICAL / HIGH / MEDIUM / LOW assignment
    5. Reconciliation       → Internal vs platform cross-check
    6. Excel Dashboard      → 7-sheet professional report
    7. Audit Trail          → Full timestamped action log
─────────────────────────────────────────────────────────────────────────────
"""

import os
import sys
import time
import argparse
import logging

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(BASE_DIR, "python"))

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-8s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
)
log = logging.getLogger(__name__)


def banner():
    print("\n" + "═"*65)
    print("  SELLER PAYOUT ANOMALY DETECTION & RECONCILIATION ENGINE")
    print("  Amazon FinOps Process Associate — Portfolio Project")
    print("═"*65)


def stage(name: str):
    print(f"\n{'─'*65}")
    print(f"  STAGE: {name}")
    print(f"{'─'*65}")


def run_pipeline(skip_generate=False, skip_detect=False):
    banner()
    t_start = time.time()

    # ── Stage 1: Data Generation ─────────────────────────────────────────
    if not skip_generate:
        stage("1 / 4  —  Generating Synthetic Data")
        import subprocess
        result = subprocess.run(
            [sys.executable, os.path.join(BASE_DIR, "python/generate_data.py")],
            capture_output=False
        )
        if result.returncode != 0:
            log.error("Data generation failed"); sys.exit(1)
    else:
        log.info("Skipping data generation (--detect or --report flag set)")

    # ── Stage 2–3: Detection Engine ──────────────────────────────────────
    if not skip_detect:
        stage("2 / 4  —  Running Anomaly Detection Engine")
        from anomaly_engine import run_full_detection
        results = run_full_detection()
    else:
        log.info("Loading pre-existing detection results...")
        import pandas as pd
        RAW_CSV  = os.path.join(BASE_DIR, "data/raw/seller_payouts_raw.csv")
        PLAT_CSV = os.path.join(BASE_DIR, "data/raw/platform_payouts_reference.csv")
        ANOM_CSV = os.path.join(BASE_DIR, "data/processed/anomalies_detected.csv")
        AUD_CSV  = os.path.join(BASE_DIR, "data/processed/audit_log.csv")
        from anomaly_engine import build_database
        conn = build_database()
        results = {
            "df_raw":        pd.read_csv(RAW_CSV),
            "df_platform":   pd.read_csv(PLAT_CSV),
            "all_anomalies": pd.read_csv(ANOM_CSV) if os.path.exists(ANOM_CSV) else pd.DataFrame(),
            "audit_log":     pd.read_csv(AUD_CSV) if os.path.exists(AUD_CSV) else pd.DataFrame(),
            "detections":    {},
            "conn":          conn,
        }

    # ── Stage 3: SQL Analysis ────────────────────────────────────────────
    stage("3 / 4  —  Running SQL Analysis Layer")
    import pandas as pd
    conn = results["conn"]

    sql_reports = {
        "tier_monthly_kpi": """
            SELECT month, tier,
                COUNT(DISTINCT seller_id) AS sellers,
                ROUND(SUM(gmv),0) AS total_gmv,
                ROUND(SUM(net_payout),0) AS total_payout,
                ROUND(SUM(net_payout - expected_net_payout),0) AS total_variance,
                COUNT(CASE WHEN anomaly_flag != 'NORMAL' THEN 1 END) AS anomalies
            FROM seller_payouts
            GROUP BY month, tier ORDER BY month, tier
        """,
        "top_discrepancy_sellers": """
            SELECT seller_id, seller_name, tier,
                ROUND(SUM(ABS(net_payout - expected_net_payout)),0) AS total_discrepancy,
                COUNT(CASE WHEN anomaly_flag != 'NORMAL' THEN 1 END) AS anomaly_count
            FROM seller_payouts
            GROUP BY seller_id, seller_name, tier
            HAVING anomaly_count > 0
            ORDER BY total_discrepancy DESC
            LIMIT 20
        """,
        "category_return_rates": """
            SELECT category,
                ROUND(SUM(returns_deducted)/SUM(gmv)*100, 2) AS return_rate_pct,
                ROUND(SUM(returns_deducted),0) AS total_returns,
                ROUND(SUM(gmv),0) AS total_gmv
            FROM seller_payouts
            GROUP BY category ORDER BY return_rate_pct DESC
        """,
    }

    sql_out = os.path.join(BASE_DIR, "reports")
    os.makedirs(sql_out, exist_ok=True)

    for name, query in sql_reports.items():
        try:
            df_q = pd.read_sql_query(query, conn)
            df_q.to_csv(os.path.join(sql_out, f"{name}.csv"), index=False)
            log.info(f"  SQL report saved: {name}.csv ({len(df_q)} rows)")
        except Exception as e:
            log.warning(f"  SQL report {name} failed: {e}")

    # ── Stage 4: Excel Dashboard ─────────────────────────────────────────
    stage("4 / 4  —  Generating Excel Dashboard")
    from excel_dashboard import generate_excel_dashboard
    excel_path = generate_excel_dashboard(results)

    # ── Final Summary ─────────────────────────────────────────────────────
    t_end = time.time()
    df_raw       = results["df_raw"]
    df_anomalies = results["all_anomalies"]

    print("\n" + "═"*65)
    print("  PIPELINE COMPLETE")
    print("═"*65)
    print(f"  Runtime            : {t_end - t_start:.1f}s")
    print(f"  Payout records     : {len(df_raw):,}")
    print(f"  Sellers analyzed   : {df_raw['seller_id'].nunique()}")
    print(f"  Anomalies detected : {len(df_anomalies):,}")
    if not df_anomalies.empty and "risk_level" in df_anomalies.columns:
        rc = df_anomalies["risk_level"].value_counts()
        print(f"    Critical         : {rc.get('CRITICAL', 0)}")
        print(f"    High             : {rc.get('HIGH', 0)}")
        print(f"    Medium           : {rc.get('MEDIUM', 0)}")
        print(f"    Low              : {rc.get('LOW', 0)}")
        fin = df_anomalies["net_payout"].abs().sum()
        print(f"  Financial exposure : ₹{fin:,.0f}")
    print(f"  Excel dashboard    : {excel_path}")
    print(f"  SQL reports        : {sql_out}/")
    print(f"  Audit log          : data/processed/audit_log.csv")
    print("═"*65 + "\n")

    return results


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Seller Payout Anomaly Detection Pipeline")
    parser.add_argument("--detect", action="store_true", help="Skip data gen, run detection only")
    parser.add_argument("--report", action="store_true", help="Skip detection, generate Excel only")
    args = parser.parse_args()

    run_pipeline(
        skip_generate=args.detect or args.report,
        skip_detect=args.report,
    )
