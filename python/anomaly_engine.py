"""
anomaly_engine.py
─────────────────────────────────────────────────────────────────────────────
Core anomaly detection engine for Seller Payout Reconciliation System.

Methods implemented:
  1. Z-Score detection          — flags outliers per-seller historical baseline
  2. IQR (Interquartile Range)  — robust to non-normal distributions
  3. Rolling baseline deviation — compares to seller's own 3-month rolling avg
  4. Commission rate validation — cross-checks applied vs contracted rate
  5. Cross-platform reconcile   — compares internal records vs platform data
  6. Negative payout check      — hard rule
  7. Missing return deduction   — cross-field validation

Each anomaly is assigned a RISK_LEVEL (CRITICAL / HIGH / MEDIUM / LOW)
and a financial impact estimate.
─────────────────────────────────────────────────────────────────────────────
"""

import pandas as pd
import numpy as np
from scipy import stats
import sqlite3
import os
import logging
from datetime import datetime

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-8s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
)
log = logging.getLogger(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH  = os.path.join(BASE_DIR, "../data/processed/payouts.db")
RAW_CSV  = os.path.join(BASE_DIR, "../data/raw/seller_payouts_raw.csv")
PLAT_CSV = os.path.join(BASE_DIR, "../data/raw/platform_payouts_reference.csv")


# ═══════════════════════════════════════════════════════════════════════════
# DB Utilities
# ═══════════════════════════════════════════════════════════════════════════

def build_database() -> sqlite3.Connection:
    """Load CSVs into SQLite for SQL-layer analysis."""
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)

    df      = pd.read_csv(RAW_CSV)
    df_plat = pd.read_csv(PLAT_CSV)

    df.to_sql("seller_payouts",   conn, if_exists="replace", index=False)
    df_plat.to_sql("platform_payouts", conn, if_exists="replace", index=False)

    log.info(f"DB built: {len(df):,} payout records | {len(df_plat):,} platform records")
    return conn


def run_sql(conn: sqlite3.Connection, sql: str) -> pd.DataFrame:
    return pd.read_sql_query(sql, conn)


# ═══════════════════════════════════════════════════════════════════════════
# Detection Methods
# ═══════════════════════════════════════════════════════════════════════════

def detect_zscore_anomalies(df: pd.DataFrame, threshold: float = 2.5) -> pd.DataFrame:
    """
    Per-seller Z-score on net_payout.
    Sellers with fewer than 3 months history are skipped (insufficient baseline).
    """
    results = []
    for seller_id, grp in df.groupby("seller_id"):
        if len(grp) < 3:
            continue
        mean = grp["net_payout"].mean()
        std  = grp["net_payout"].std(ddof=1)
        if std == 0:
            continue
        grp = grp.copy()
        grp["z_score"] = (grp["net_payout"] - mean) / std
        flagged = grp[grp["z_score"].abs() > threshold].copy()
        flagged["detection_method"] = "Z-SCORE"
        flagged["baseline_mean"]    = round(mean, 2)
        flagged["baseline_std"]     = round(std, 2)
        results.append(flagged)

    if not results:
        return pd.DataFrame()
    return pd.concat(results, ignore_index=True)


def detect_iqr_anomalies(df: pd.DataFrame, multiplier: float = 1.5) -> pd.DataFrame:
    """
    IQR-based detection — more robust than Z-score for skewed payout distributions.
    """
    results = []
    for seller_id, grp in df.groupby("seller_id"):
        if len(grp) < 4:
            continue
        Q1 = grp["net_payout"].quantile(0.25)
        Q3 = grp["net_payout"].quantile(0.75)
        IQR = Q3 - Q1
        lower = Q1 - multiplier * IQR
        upper = Q3 + multiplier * IQR
        flagged = grp[(grp["net_payout"] < lower) | (grp["net_payout"] > upper)].copy()
        flagged["detection_method"] = "IQR"
        flagged["iqr_lower_bound"]  = round(lower, 2)
        flagged["iqr_upper_bound"]  = round(upper, 2)
        results.append(flagged)

    if not results:
        return pd.DataFrame()
    return pd.concat(results, ignore_index=True)


def detect_rolling_baseline_deviation(df: pd.DataFrame, dev_threshold: float = 0.40) -> pd.DataFrame:
    """
    Compares current month payout to seller's 3-month rolling average.
    Flags if deviation > dev_threshold (default 40%).
    """
    df_sorted = df.sort_values(["seller_id", "month"]).copy()
    df_sorted["rolling_3m_avg"] = (
        df_sorted.groupby("seller_id")["net_payout"]
        .transform(lambda x: x.shift(1).rolling(3, min_periods=1).mean())
    )
    df_sorted["rolling_deviation_pct"] = (
        (df_sorted["net_payout"] - df_sorted["rolling_3m_avg"])
        / df_sorted["rolling_3m_avg"].abs()
    ).round(4)

    flagged = df_sorted[
        df_sorted["rolling_deviation_pct"].abs() > dev_threshold
    ].copy()
    flagged["detection_method"] = "ROLLING_BASELINE"
    return flagged


def detect_commission_rate_anomalies(df: pd.DataFrame, tolerance: float = 0.10) -> pd.DataFrame:
    """
    Validates applied commission rate vs contracted rate.
    Flags if applied rate deviates by more than tolerance (default 10%).
    """
    df2 = df.copy()
    df2["applied_rate"]       = df2["commission_charged"] / df2["gmv"].replace(0, np.nan)
    df2["rate_deviation_pct"] = ((df2["applied_rate"] - df2["commission_rate"])
                                  / df2["commission_rate"]).round(4)
    flagged = df2[df2["rate_deviation_pct"].abs() > tolerance].copy()
    flagged["detection_method"]    = "COMMISSION_RATE"
    flagged["overcharge_amount"]   = (
        (df2["applied_rate"] - df2["commission_rate"]) * df2["gmv"]
    ).round(2)
    return flagged


def detect_platform_discrepancies(df: pd.DataFrame, df_plat: pd.DataFrame,
                                   threshold_inr: float = 500) -> pd.DataFrame:
    """
    Cross-platform reconciliation.
    Joins internal payouts with platform reference data and flags mismatches.
    """
    merged = df.merge(df_plat, on=["seller_id", "month"], how="inner")
    merged["discrepancy"]     = (merged["net_payout"] - merged["platform_net_payout"]).round(2)
    merged["discrepancy_pct"] = (merged["discrepancy"] / merged["platform_net_payout"].abs() * 100).round(2)
    flagged = merged[merged["discrepancy"].abs() > threshold_inr].copy()
    flagged["detection_method"] = "PLATFORM_RECONCILE"
    return flagged


def detect_negative_payouts(df: pd.DataFrame) -> pd.DataFrame:
    """Hard rule: net_payout should never be negative."""
    flagged = df[df["net_payout"] < 0].copy()
    flagged["detection_method"] = "NEGATIVE_PAYOUT"
    return flagged


def detect_missing_return_deductions(df: pd.DataFrame, tolerance_pct: float = 0.05) -> pd.DataFrame:
    """
    Cross-field validation: checks if returns_deducted is suspiciously low
    relative to the GMV (using category-level return rate baseline).
    """
    df2 = df.copy()
    category_avg_return_rate = df2.groupby("category")["returns_deducted"].transform(
        lambda x: (x / df2.loc[x.index, "gmv"]).mean()
    )
    df2["expected_returns"] = (df2["gmv"] * category_avg_return_rate).round(2)
    df2["return_gap"]       = (df2["expected_returns"] - df2["returns_deducted"]).round(2)
    df2["return_gap_pct"]   = (df2["return_gap"] / df2["expected_returns"].replace(0, np.nan)).round(4)

    flagged = df2[df2["return_gap_pct"] > 0.50].copy()   # returns are <50% of expected
    flagged["detection_method"] = "MISSING_RETURN_DEDUCTION"
    return flagged


# ═══════════════════════════════════════════════════════════════════════════
# Risk Scoring
# ═══════════════════════════════════════════════════════════════════════════

RISK_WEIGHTS = {
    "NEGATIVE_PAYOUT":          {"base_score": 90, "financial_multiplier": 3.0},
    "COMMISSION_RATE":          {"base_score": 80, "financial_multiplier": 2.5},
    "PLATFORM_RECONCILE":       {"base_score": 75, "financial_multiplier": 2.0},
    "HIGH_PAYOUT_SPIKE":        {"base_score": 70, "financial_multiplier": 2.0},
    "Z-SCORE":                  {"base_score": 65, "financial_multiplier": 1.5},
    "IQR":                      {"base_score": 55, "financial_multiplier": 1.5},
    "ROLLING_BASELINE":         {"base_score": 50, "financial_multiplier": 1.2},
    "MISSING_RETURN_DEDUCTION": {"base_score": 45, "financial_multiplier": 1.2},
}

def assign_risk_level(score: float) -> str:
    if score >= 80: return "CRITICAL"
    if score >= 65: return "HIGH"
    if score >= 45: return "MEDIUM"
    return "LOW"


def score_anomalies(anomaly_df: pd.DataFrame) -> pd.DataFrame:
    """Assign a risk score and level to each flagged record."""
    if anomaly_df.empty:
        return anomaly_df

    def compute_score(row):
        method = row.get("detection_method", "UNKNOWN")
        cfg    = RISK_WEIGHTS.get(method, {"base_score": 40, "financial_multiplier": 1.0})
        fin    = abs(row.get("net_payout", 0))
        # Higher financial impact → higher score (log-scaled, capped at +20)
        fin_bonus = min(20, np.log1p(fin / 5000) * 5)
        return round(cfg["base_score"] + fin_bonus, 1)

    anomaly_df = anomaly_df.copy()
    anomaly_df["risk_score"] = anomaly_df.apply(compute_score, axis=1)
    anomaly_df["risk_level"] = anomaly_df["risk_score"].apply(assign_risk_level)
    return anomaly_df


# ═══════════════════════════════════════════════════════════════════════════
# Audit Trail
# ═══════════════════════════════════════════════════════════════════════════

def generate_audit_log(all_anomalies: pd.DataFrame) -> pd.DataFrame:
    """Creates a timestamped audit log of all detected anomalies."""
    audit = all_anomalies[[
        "record_id", "seller_id", "seller_name", "tier",
        "month", "net_payout", "detection_method",
        "risk_level", "risk_score"
    ]].copy() if "record_id" in all_anomalies.columns else all_anomalies.copy()

    audit["audit_timestamp"]  = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    audit["reviewed_by"]      = "AutoEngine_v1.0"
    audit["resolution_status"] = "PENDING_REVIEW"
    audit["notes"]             = ""
    return audit


# ═══════════════════════════════════════════════════════════════════════════
# Master Runner
# ═══════════════════════════════════════════════════════════════════════════

def run_full_detection() -> dict:
    log.info("═" * 60)
    log.info("SELLER PAYOUT ANOMALY DETECTION ENGINE — START")
    log.info("═" * 60)

    conn    = build_database()
    df      = pd.read_csv(RAW_CSV)
    df_plat = pd.read_csv(PLAT_CSV)

    log.info(f"Loaded {len(df):,} payout records for {df['seller_id'].nunique()} sellers")

    detections = {}

    # Run all methods
    methods = [
        ("zscore",          lambda: detect_zscore_anomalies(df)),
        ("iqr",             lambda: detect_iqr_anomalies(df)),
        ("rolling",         lambda: detect_rolling_baseline_deviation(df)),
        ("commission",      lambda: detect_commission_rate_anomalies(df)),
        ("platform",        lambda: detect_platform_discrepancies(df, df_plat)),
        ("negative",        lambda: detect_negative_payouts(df)),
        ("missing_returns", lambda: detect_missing_return_deductions(df)),
    ]

    total_flagged = 0
    for name, fn in methods:
        result = fn()
        result = score_anomalies(result)
        detections[name] = result
        count = len(result)
        total_flagged += count
        log.info(f"  {name:<20} → {count:>4} anomalies flagged")

    # Combine all detections (deduplicated by record_id + method)
    all_frames = [v for v in detections.values() if not v.empty]
    if all_frames:
        combined = pd.concat(all_frames, ignore_index=True)
        # Keep highest-risk duplicate (same record flagged by multiple methods)
        combined = combined.sort_values("risk_score", ascending=False)
        combined_deduped = combined.drop_duplicates(
            subset=["seller_id", "month", "detection_method"]
        )
    else:
        combined_deduped = pd.DataFrame()

    audit_log = generate_audit_log(combined_deduped)

    # Financial impact summary
    critical_df  = combined_deduped[combined_deduped["risk_level"] == "CRITICAL"]
    high_df      = combined_deduped[combined_deduped["risk_level"] == "HIGH"]
    total_impact = combined_deduped["net_payout"].abs().sum() if not combined_deduped.empty else 0

    log.info("═" * 60)
    log.info(f"DETECTION COMPLETE")
    log.info(f"  Total anomalies     : {len(combined_deduped):,}")
    log.info(f"  Critical            : {len(critical_df)}")
    log.info(f"  High                : {len(high_df)}")
    log.info(f"  Est. financial risk : ₹{total_impact:,.0f}")
    log.info("═" * 60)

    # Save processed outputs
    out_dir = os.path.join(BASE_DIR, "../data/processed")
    os.makedirs(out_dir, exist_ok=True)
    combined_deduped.to_csv(os.path.join(out_dir, "anomalies_detected.csv"), index=False)
    audit_log.to_csv(os.path.join(out_dir, "audit_log.csv"), index=False)
    log.info("Outputs saved to data/processed/")

    return {
        "df_raw":        df,
        "df_platform":   df_plat,
        "detections":    detections,
        "all_anomalies": combined_deduped,
        "audit_log":     audit_log,
        "conn":          conn,
    }


if __name__ == "__main__":
    run_full_detection()
