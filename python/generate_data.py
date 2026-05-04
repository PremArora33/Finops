"""
generate_data.py
Generates synthetic Amazon seller payout data for testing and demonstration.
Creates 3,200+ records across 12 months with realistic anomalies injected.
"""

import pandas as pd
import numpy as np
import random
from datetime import datetime, timedelta
import os

np.random.seed(42)
random.seed(42)

# ── Config ────────────────────────────────────────────────────────────────────
NUM_SELLERS   = 120
MONTHS        = 12         # Jan 2024 – Dec 2024
BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
OUT_RAW       = os.path.join(BASE_DIR, "../data/raw/seller_payouts_raw.csv")
OUT_PLATFORM  = os.path.join(BASE_DIR, "../data/raw/platform_payouts_reference.csv")

CATEGORIES = [
    "Electronics", "Fashion", "Home & Kitchen", "Books",
    "Sports", "Beauty", "Toys", "Automotive", "Grocery", "Furniture"
]
FULFILLMENT = ["FBA", "FBM", "Easy Ship"]
REGIONS     = ["North", "South", "East", "West", "Central"]

SELLER_TIERS = {
    "Platinum": {"base_gmv": (80000, 500000), "commission_rate": (0.08, 0.12), "count": 10},
    "Gold":     {"base_gmv": (30000, 79999),  "commission_rate": (0.10, 0.14), "count": 25},
    "Silver":   {"base_gmv": (10000, 29999),  "commission_rate": (0.12, 0.16), "count": 45},
    "Bronze":   {"base_gmv": (2000,  9999),   "commission_rate": (0.14, 0.18), "count": 40},
}

# ── Generate seller master ────────────────────────────────────────────────────
sellers = []
seller_id = 1001
for tier, cfg in SELLER_TIERS.items():
    for _ in range(cfg["count"]):
        category = random.choice(CATEGORIES)
        region   = random.choice(REGIONS)
        base_gmv = random.randint(*cfg["base_gmv"])
        comm     = round(random.uniform(*cfg["commission_rate"]), 3)
        fulfil   = random.choices(FULFILLMENT, weights=[0.5, 0.3, 0.2])[0]
        sellers.append({
            "seller_id":        f"AMZS{seller_id:05d}",
            "seller_name":      f"Seller_{tier[0]}{seller_id}",
            "tier":             tier,
            "category":         category,
            "region":           region,
            "fulfillment_type": fulfil,
            "base_gmv":         base_gmv,
            "commission_rate":  comm,
        })
        seller_id += 1

sellers_df = pd.DataFrame(sellers)

# ── Generate monthly payout records ──────────────────────────────────────────
records        = []
platform_refs  = []
ANOMALY_COUNT  = 0

for _, seller in sellers_df.iterrows():
    for month_num in range(1, MONTHS + 1):
        month_str = f"2024-{month_num:02d}"
        payout_date = datetime(2024, month_num, random.randint(1, 28))

        # Seasonal multiplier (Q4 spike, Q1 dip)
        seasonal = {1:0.80, 2:0.85, 3:0.90, 4:0.95, 5:1.00,
                    6:1.05, 7:1.02, 8:1.05, 9:1.10, 10:1.20,
                    11:1.50, 12:1.45}[month_num]

        gmv          = seller["base_gmv"] * seasonal * np.random.uniform(0.85, 1.15)
        commission   = round(gmv * seller["commission_rate"], 2)
        shipping_fee = round(gmv * random.uniform(0.005, 0.02), 2) if seller["fulfillment_type"] == "FBA" else 0
        returns_pct  = random.uniform(0.02, 0.08)
        returns_val  = round(gmv * returns_pct, 2)
        taxes_withheld = round(commission * 0.18, 2)          # GST 18%
        net_payout   = round(gmv - commission - shipping_fee - returns_val - taxes_withheld, 2)

        # ── Inject anomalies ──────────────────────────────────────────────────
        anomaly_flag   = "NORMAL"
        anomaly_detail = ""
        original_net   = net_payout

        roll = random.random()

        # 1. Payout spike (double-credit error)
        if roll < 0.018:
            net_payout   = round(net_payout * random.uniform(1.8, 2.5), 2)
            anomaly_flag = "HIGH_PAYOUT_SPIKE"
            anomaly_detail = f"Payout {round((net_payout/original_net-1)*100,1)}% above expected"
            ANOMALY_COUNT += 1

        # 2. Payout drop (under-credit / deduction error)
        elif roll < 0.035:
            net_payout   = round(net_payout * random.uniform(0.2, 0.55), 2)
            anomaly_flag = "LOW_PAYOUT_DROP"
            anomaly_detail = f"Payout {round((1-net_payout/original_net)*100,1)}% below expected"
            ANOMALY_COUNT += 1

        # 3. Negative payout (data entry error)
        elif roll < 0.042:
            net_payout   = round(-abs(net_payout) * random.uniform(0.1, 0.4), 2)
            anomaly_flag = "NEGATIVE_PAYOUT"
            anomaly_detail = "Negative net payout — possible duplicate deduction"
            ANOMALY_COUNT += 1

        # 4. Commission rate anomaly
        elif roll < 0.055:
            wrong_rate   = seller["commission_rate"] * random.uniform(1.4, 2.0)
            commission   = round(gmv * wrong_rate, 2)
            net_payout   = round(gmv - commission - shipping_fee - returns_val - taxes_withheld, 2)
            anomaly_flag = "COMMISSION_RATE_ANOMALY"
            anomaly_detail = f"Applied rate {round(wrong_rate*100,2)}% vs expected {round(seller['commission_rate']*100,2)}%"
            ANOMALY_COUNT += 1

        # 5. Missing return deduction
        elif roll < 0.062:
            net_payout   = round(net_payout + returns_val, 2)   # returns not deducted
            anomaly_flag = "MISSING_RETURN_DEDUCTION"
            anomaly_detail = f"Return deduction ₹{returns_val:,.0f} not applied"
            ANOMALY_COUNT += 1

        records.append({
            "record_id":         f"REC{len(records)+10001}",
            "seller_id":         seller["seller_id"],
            "seller_name":       seller["seller_name"],
            "tier":              seller["tier"],
            "category":          seller["category"],
            "region":            seller["region"],
            "fulfillment_type":  seller["fulfillment_type"],
            "month":             month_str,
            "payout_date":       payout_date.strftime("%Y-%m-%d"),
            "gmv":               round(gmv, 2),
            "commission_rate":   seller["commission_rate"],
            "commission_charged": commission,
            "shipping_fees":     shipping_fee,
            "returns_deducted":  returns_val,
            "taxes_withheld":    taxes_withheld,
            "net_payout":        net_payout,
            "expected_net_payout": round(original_net, 2),
            "anomaly_flag":      anomaly_flag,
            "anomaly_detail":    anomaly_detail,
        })

        # Platform reference (simulates a second system — slight timing diffs)
        platform_payout = round(original_net * random.uniform(0.999, 1.001), 2)
        if anomaly_flag != "NORMAL" and random.random() < 0.6:
            platform_payout = round(original_net, 2)   # platform has correct value
        platform_refs.append({
            "seller_id":            seller["seller_id"],
            "month":                month_str,
            "platform_net_payout":  platform_payout,
        })

df         = pd.DataFrame(records)
df_plat    = pd.DataFrame(platform_refs)

os.makedirs(os.path.dirname(OUT_RAW), exist_ok=True)
df.to_csv(OUT_RAW, index=False)
df_plat.to_csv(OUT_PLATFORM, index=False)

print(f"✅  Raw payout records   : {len(df):,}")
print(f"✅  Platform ref records : {len(df_plat):,}")
print(f"✅  Anomalies injected   : {ANOMALY_COUNT}")
print(f"✅  Anomaly types        : {df[df.anomaly_flag!='NORMAL'].anomaly_flag.value_counts().to_dict()}")
print(f"✅  Files saved to data/raw/")
