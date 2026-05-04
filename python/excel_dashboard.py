"""
excel_dashboard.py
─────────────────────────────────────────────────────────────────────────────
Generates a professional multi-sheet Excel dashboard using openpyxl.

Sheets produced:
  1. EXECUTIVE SUMMARY   — KPI cards, headline metrics
  2. ANOMALY REGISTER    — Full anomaly list with color-coded risk levels
  3. MONTHLY TRENDS      — Tier-wise payout trends across 12 months
  4. RECONCILIATION      — Internal vs platform discrepancies
  5. COMMISSION AUDIT    — Rate deviation analysis
  6. AUDIT TRAIL         — Timestamped action log
  7. RAW DATA            — Source records (filtered view)
─────────────────────────────────────────────────────────────────────────────
"""

import os
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
import sqlite3
from datetime import datetime

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_PATH = os.path.join(BASE_DIR, "../excel_output/Seller_Payout_Anomaly_Dashboard.xlsx")

# ── Color Palette ─────────────────────────────────────────────────────────────
C = {
    "amazon_orange":  "FF9900",
    "amazon_dark":    "131A22",
    "amazon_blue":    "146EB4",
    "critical_red":   "C0392B",
    "critical_bg":    "FADBD8",
    "high_orange":    "D35400",
    "high_bg":        "FAE5D3",
    "medium_yellow":  "D4AC0D",
    "medium_bg":      "FDEBD0",
    "low_green":      "1E8449",
    "low_bg":         "D5F5E3",
    "normal_bg":      "EBF5FB",
    "header_dark":    "1B2631",
    "header_mid":     "2E4057",
    "subheader":      "5D6D7E",
    "row_alt":        "F2F3F4",
    "border_light":   "D5DBDB",
    "white":          "FFFFFF",
    "kpi_bg1":        "EAF2FF",
    "kpi_bg2":        "FFF3E0",
    "kpi_bg3":        "FCE4EC",
    "kpi_bg4":        "E8F5E9",
}


def make_fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)

def make_font(bold=False, size=11, color="000000", italic=False) -> Font:
    return Font(bold=bold, size=size, color=color, italic=italic, name="Calibri")

def make_border(all_sides=False, bottom_only=False) -> Border:
    thin = Side(style="thin", color=C["border_light"])
    medium = Side(style="medium", color=C["header_dark"])
    if all_sides:
        return Border(left=thin, right=thin, top=thin, bottom=thin)
    if bottom_only:
        return Border(bottom=medium)
    return Border(bottom=thin)

def center_align(wrap=False) -> Alignment:
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def left_align(wrap=False) -> Alignment:
    return Alignment(horizontal="left", vertical="center", wrap_text=wrap)

def auto_width(ws, min_w=10, max_w=50):
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            except:
                pass
        ws.column_dimensions[col_letter].width = min(max_w, max(min_w, max_len + 3))


def write_header_row(ws, row: int, cols: list, start_col=1,
                     bg=C["header_dark"], fg="FFFFFF", size=11):
    for i, label in enumerate(cols):
        c = ws.cell(row=row, column=start_col + i, value=label)
        c.fill  = make_fill(bg)
        c.font  = make_font(bold=True, size=size, color=fg)
        c.alignment = center_align()
        c.border = make_border(all_sides=True)


RISK_COLORS = {
    "CRITICAL": (C["critical_red"], C["critical_bg"]),
    "HIGH":     (C["high_orange"],  C["high_bg"]),
    "MEDIUM":   (C["medium_yellow"], C["medium_bg"]),
    "LOW":      (C["low_green"],    C["low_bg"]),
    "NORMAL":   (C["amazon_blue"],  C["normal_bg"]),
}

def color_risk_cell(cell, risk: str):
    fg, bg = RISK_COLORS.get(risk, ("000000", "FFFFFF"))
    cell.fill  = make_fill(bg)
    cell.font  = make_font(bold=True, color=fg)
    cell.alignment = center_align()


# ═══════════════════════════════════════════════════════════════════════════
# Sheet 1 — Executive Summary
# ═══════════════════════════════════════════════════════════════════════════

def build_executive_summary(ws, df_raw, df_anomalies):
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2

    # Title banner
    ws.merge_cells("B2:L3")
    title = ws["B2"]
    title.value     = "SELLER PAYOUT ANOMALY DETECTION — EXECUTIVE SUMMARY"
    title.fill      = make_fill(C["amazon_dark"])
    title.font      = make_font(bold=True, size=16, color=C["amazon_orange"])
    title.alignment = center_align()

    ws.merge_cells("B4:L4")
    sub = ws["B4"]
    sub.value     = f"Report Generated: {datetime.now().strftime('%d %B %Y %H:%M')}  |  Period: Jan 2024 – Dec 2024  |  Data Source: Internal FinOps + Platform Reference"
    sub.fill      = make_fill(C["subheader"])
    sub.font      = make_font(size=10, color="FFFFFF")
    sub.alignment = center_align()

    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 30
    ws.row_dimensions[4].height = 18

    # ── KPI Cards ────────────────────────────────────────────────────────
    kpis = [
        ("Total Payout Records",  f"{len(df_raw):,}",          "Across all seller tiers",    C["kpi_bg1"], C["amazon_blue"]),
        ("Anomalies Detected",    f"{len(df_anomalies):,}",    "Requires investigation",     C["kpi_bg3"], C["critical_red"]),
        ("Critical / High Risk",  f"{len(df_anomalies[df_anomalies.get('risk_level','NORMAL').eq('CRITICAL') | df_anomalies.get('risk_level','NORMAL').eq('HIGH')]):,}" if not df_anomalies.empty else "0", "Immediate action needed", C["kpi_bg2"], C["high_orange"]),
        ("Estimated Risk (₹)",    f"₹{df_anomalies['net_payout'].abs().sum():,.0f}" if not df_anomalies.empty else "₹0", "Financial exposure",       C["kpi_bg4"], C["low_green"]),
    ]

    kpi_positions = [("B", "D"), ("E", "G"), ("H", "J"), ("K", "M")]
    for (sc, ec), (label, value, sub_text, bg, accent) in zip(kpi_positions, kpis):
        ws.merge_cells(f"{sc}6:{ec}7")
        top = ws[f"{sc}6"]
        top.value = label
        top.fill  = make_fill(bg)
        top.font  = make_font(size=10, color=C["subheader"])
        top.alignment = center_align()

        ws.merge_cells(f"{sc}8:{ec}9")
        mid = ws[f"{sc}8"]
        mid.value = value
        mid.fill  = make_fill(bg)
        mid.font  = make_font(bold=True, size=18, color=accent)
        mid.alignment = center_align()

        ws.merge_cells(f"{sc}10:{ec}10")
        bot = ws[f"{sc}10"]
        bot.value = sub_text
        bot.fill  = make_fill(bg)
        bot.font  = make_font(size=9, color=C["subheader"], italic=True)
        bot.alignment = center_align()

    for r in range(6, 11):
        ws.row_dimensions[r].height = 22

    # ── Anomaly Breakdown Table ───────────────────────────────────────────
    ws["B12"] = "ANOMALY BREAKDOWN BY TYPE & RISK LEVEL"
    ws["B12"].font      = make_font(bold=True, size=12, color=C["header_dark"])
    ws["B12"].alignment = left_align()
    ws.row_dimensions[12].height = 20

    headers = ["Detection Method", "Total Flagged", "Critical", "High", "Medium", "Low", "Est. Impact (₹)"]
    write_header_row(ws, 13, headers, start_col=2, bg=C["amazon_dark"])

    if not df_anomalies.empty and "detection_method" in df_anomalies.columns:
        summary = df_anomalies.groupby("detection_method").agg(
            total=("risk_level", "count"),
            critical=("risk_level", lambda x: (x=="CRITICAL").sum()),
            high=("risk_level", lambda x: (x=="HIGH").sum()),
            medium=("risk_level", lambda x: (x=="MEDIUM").sum()),
            low=("risk_level", lambda x: (x=="LOW").sum()),
            impact=("net_payout", lambda x: abs(x).sum()),
        ).reset_index()

        for i, row in summary.iterrows():
            r = 14 + i
            bg = C["row_alt"] if i % 2 == 0 else C["white"]
            values = [row["detection_method"], row["total"], row["critical"],
                      row["high"], row["medium"], row["low"], f'₹{row["impact"]:,.0f}']
            for j, val in enumerate(values):
                c = ws.cell(row=r, column=2+j, value=val)
                c.fill      = make_fill(bg)
                c.border    = make_border(all_sides=True)
                c.alignment = center_align()
                c.font      = make_font(size=10)
            ws.row_dimensions[r].height = 18

    # ── Anomaly by Seller Tier ────────────────────────────────────────────
    row_start = 14 + (len(df_anomalies["detection_method"].unique()) if not df_anomalies.empty and "detection_method" in df_anomalies.columns else 0) + 3

    ws.cell(row=row_start, column=2).value = "ANOMALY RATE BY SELLER TIER"
    ws.cell(row=row_start, column=2).font  = make_font(bold=True, size=12, color=C["header_dark"])

    tier_headers = ["Tier", "Total Records", "Anomalies", "Anomaly Rate %", "Avg Payout (₹)", "Avg Anomaly Impact (₹)"]
    write_header_row(ws, row_start+1, tier_headers, start_col=2, bg=C["header_mid"])

    tiers = ["Platinum", "Gold", "Silver", "Bronze"]
    for i, tier in enumerate(tiers):
        r = row_start + 2 + i
        t_total = len(df_raw[df_raw["tier"] == tier])
        t_anom  = len(df_anomalies[df_anomalies["tier"] == tier]) if not df_anomalies.empty and "tier" in df_anomalies.columns else 0
        t_rate  = round(t_anom / t_total * 100, 1) if t_total > 0 else 0
        t_avg_p = df_raw[df_raw["tier"] == tier]["net_payout"].mean()
        t_avg_i = df_anomalies[df_anomalies["tier"] == tier]["net_payout"].abs().mean() if not df_anomalies.empty and "tier" in df_anomalies.columns and t_anom > 0 else 0
        bg = C["row_alt"] if i % 2 == 0 else C["white"]
        for j, val in enumerate([tier, t_total, t_anom, f"{t_rate}%",
                                  f"₹{t_avg_p:,.0f}", f"₹{t_avg_i:,.0f}"]):
            c = ws.cell(row=r, column=2+j, value=val)
            c.fill = make_fill(bg); c.border = make_border(all_sides=True)
            c.alignment = center_align(); c.font = make_font(size=10)
        ws.row_dimensions[r].height = 18

    auto_width(ws)


# ═══════════════════════════════════════════════════════════════════════════
# Sheet 2 — Anomaly Register
# ═══════════════════════════════════════════════════════════════════════════

def build_anomaly_register(ws, df_anomalies):
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:N1")
    h = ws["A1"]
    h.value     = "ANOMALY REGISTER — ALL DETECTED ANOMALIES"
    h.fill      = make_fill(C["amazon_dark"])
    h.font      = make_font(bold=True, size=14, color=C["amazon_orange"])
    h.alignment = center_align()
    ws.row_dimensions[1].height = 28

    cols = ["Record ID", "Seller ID", "Seller Name", "Tier", "Category",
            "Region", "Month", "GMV (₹)", "Net Payout (₹)", "Expected (₹)",
            "Variance (₹)", "Detection Method", "Risk Level", "Risk Score"]
    write_header_row(ws, 2, cols, bg=C["header_dark"])
    ws.row_dimensions[2].height = 20

    if df_anomalies.empty:
        return

    display_cols = {
        "record_id":        "Record ID",
        "seller_id":        "Seller ID",
        "seller_name":      "Seller Name",
        "tier":             "Tier",
        "category":         "Category",
        "region":           "Region",
        "month":            "Month",
        "gmv":              "GMV",
        "net_payout":       "Net Payout",
        "expected_net_payout": "Expected",
        "detection_method": "Detection Method",
        "risk_level":       "Risk Level",
        "risk_score":       "Risk Score",
    }

    available = {k: v for k, v in display_cols.items() if k in df_anomalies.columns}
    df_show = df_anomalies[list(available.keys())].copy()
    df_show.columns = list(available.values())

    if "GMV" in df_show.columns and "Net Payout" in df_show.columns and "Expected" in df_show.columns:
        df_show.insert(df_show.columns.get_loc("Expected")+1, "Variance",
                       (df_show["Net Payout"] - df_show["Expected"]).round(2))

    df_show = df_show.sort_values("Risk Score", ascending=False) if "Risk Score" in df_show.columns else df_show

    for i, row in df_show.iterrows():
        r = 3 + list(df_show.index).index(i)
        bg = C["row_alt"] if r % 2 == 0 else C["white"]
        risk = str(row.get("Risk Level", "LOW"))
        _, risk_bg = RISK_COLORS.get(risk, ("000000", "FFFFFF"))

        for j, (col_name, val) in enumerate(row.items()):
            c = ws.cell(row=r, column=j+1)
            if isinstance(val, float):
                c.value = round(val, 2)
                if col_name in ["GMV", "Net Payout", "Expected", "Variance"]:
                    c.number_format = '#,##0.00'
            else:
                c.value = val
            c.border    = make_border(all_sides=True)
            c.alignment = center_align(wrap=False)
            c.font      = make_font(size=10)

            if col_name == "Risk Level":
                color_risk_cell(c, risk)
            elif col_name == "Risk Score":
                c.fill = make_fill(risk_bg)
                c.font = make_font(bold=True, size=10)
            else:
                c.fill = make_fill(bg)

        ws.row_dimensions[r].height = 16

    auto_width(ws, max_w=30)
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(df_show.columns))}2"


# ═══════════════════════════════════════════════════════════════════════════
# Sheet 3 — Monthly Trends
# ═══════════════════════════════════════════════════════════════════════════

def build_monthly_trends(ws, df_raw):
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:J1")
    h = ws["A1"]
    h.value = "MONTHLY PAYOUT TRENDS — 2024"
    h.fill  = make_fill(C["amazon_dark"])
    h.font  = make_font(bold=True, size=14, color=C["amazon_orange"])
    h.alignment = center_align()
    ws.row_dimensions[1].height = 28

    monthly = df_raw.groupby("month").agg(
        sellers=("seller_id", "nunique"),
        total_gmv=("gmv", "sum"),
        total_payout=("net_payout", "sum"),
        total_commission=("commission_charged", "sum"),
        total_returns=("returns_deducted", "sum"),
        anomaly_count=("anomaly_flag", lambda x: (x != "NORMAL").sum()),
    ).reset_index()
    monthly = monthly.sort_values("month")

    headers = ["Month", "Active Sellers", "Total GMV (₹)", "Total Net Payout (₹)",
               "Commission (₹)", "Returns (₹)", "Anomaly Count", "Anomaly Rate %"]
    write_header_row(ws, 3, headers, bg=C["header_dark"])

    for i, row in monthly.iterrows():
        r = 4 + list(monthly.index).index(i)
        anom_rate = round(row["anomaly_count"] / len(df_raw[df_raw["month"] == row["month"]]) * 100, 1)
        bg = C["row_alt"] if r % 2 == 0 else C["white"]
        values = [row["month"], int(row["sellers"]),
                  round(row["total_gmv"], 0), round(row["total_payout"], 0),
                  round(row["total_commission"], 0), round(row["total_returns"], 0),
                  int(row["anomaly_count"]), f"{anom_rate}%"]
        for j, val in enumerate(values):
            c = ws.cell(row=r, column=j+1, value=val)
            c.fill  = make_fill(bg); c.border = make_border(all_sides=True)
            c.alignment = center_align(); c.font = make_font(size=10)
            if j in [2, 3, 4, 5] and isinstance(val, (int, float)):
                c.number_format = '#,##0'
        ws.row_dimensions[r].height = 18

    # Add bar chart
    chart = BarChart()
    chart.type = "col"
    chart.title = "Monthly Net Payout vs GMV"
    chart.style = 10
    chart.y_axis.title = "Amount (₹)"
    chart.x_axis.title = "Month"
    chart.width  = 20
    chart.height = 12

    n = len(monthly)
    data_gmv  = Reference(ws, min_col=3, min_row=3, max_row=3+n)
    data_pay  = Reference(ws, min_col=4, min_row=3, max_row=3+n)
    cats      = Reference(ws, min_col=1, min_row=4, max_row=3+n)
    chart.add_data(data_gmv, titles_from_data=True)
    chart.add_data(data_pay, titles_from_data=True)
    chart.set_categories(cats)
    ws.add_chart(chart, "A18")

    auto_width(ws)
    ws.freeze_panes = "A4"


# ═══════════════════════════════════════════════════════════════════════════
# Sheet 4 — Reconciliation
# ═══════════════════════════════════════════════════════════════════════════

def build_reconciliation(ws, df_raw, df_platform):
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:J1")
    h = ws["A1"]
    h.value = "CROSS-PLATFORM RECONCILIATION REPORT"
    h.fill  = make_fill(C["amazon_dark"])
    h.font  = make_font(bold=True, size=14, color=C["amazon_orange"])
    h.alignment = center_align()
    ws.row_dimensions[1].height = 28

    merged = df_raw.merge(df_platform, on=["seller_id", "month"], how="inner")
    merged["discrepancy"]     = (merged["net_payout"] - merged["platform_net_payout"]).round(2)
    merged["discrepancy_pct"] = (merged["discrepancy"] / merged["platform_net_payout"].abs() * 100).round(2)
    merged["status"]          = merged["discrepancy"].abs().apply(
        lambda x: "MATCHED" if x < 100 else ("MINOR" if x < 1000 else "MAJOR DISCREPANCY")
    )

    summary_row = 3
    ws.cell(row=summary_row, column=1).value = "RECONCILIATION SUMMARY"
    ws.cell(row=summary_row, column=1).font  = make_font(bold=True, size=11)

    total   = len(merged)
    matched = len(merged[merged["status"] == "MATCHED"])
    minor   = len(merged[merged["status"] == "MINOR"])
    major   = len(merged[merged["status"] == "MAJOR DISCREPANCY"])

    for j, (label, val, color) in enumerate([
        ("Total Pairs", total, C["kpi_bg1"]),
        ("Matched", matched, C["kpi_bg4"]),
        ("Minor Diff", minor, C["kpi_bg2"]),
        ("Major Diff", major, C["kpi_bg3"]),
    ]):
        c_label = ws.cell(row=4, column=j*2+1, value=label)
        c_val   = ws.cell(row=5, column=j*2+1, value=val)
        c_label.fill = c_val.fill = make_fill(color)
        c_label.font = make_font(bold=True, size=10)
        c_val.font   = make_font(bold=True, size=16)
        c_label.alignment = c_val.alignment = center_align()

    headers = ["Seller ID", "Seller Name", "Tier", "Month",
               "Internal Payout (₹)", "Platform Payout (₹)",
               "Discrepancy (₹)", "Discrepancy %", "Status"]
    write_header_row(ws, 7, headers, bg=C["header_dark"])

    major_only = merged[merged["status"] != "MATCHED"].sort_values("discrepancy", key=abs, ascending=False)
    for i, row in major_only.head(200).iterrows():
        r = 8 + list(major_only.head(200).index).index(i)
        bg = C["row_alt"] if r % 2 == 0 else C["white"]
        values = [row.get("seller_id"), row.get("seller_name",""), row.get("tier",""),
                  row["month"], round(row["net_payout"],2), round(row["platform_net_payout"],2),
                  round(row["discrepancy"],2), f'{round(row["discrepancy_pct"],2)}%', row["status"]]
        for j, val in enumerate(values):
            c = ws.cell(row=r, column=j+1, value=val)
            c.border = make_border(all_sides=True)
            c.alignment = center_align(); c.font = make_font(size=10)
            if j in [4,5,6] and isinstance(val, (int,float)):
                c.number_format = '#,##0.00'
            if j == 8:  # status column
                status_colors = {
                    "MATCHED":             (C["low_green"],    C["low_bg"]),
                    "MINOR":               (C["medium_yellow"],C["medium_bg"]),
                    "MAJOR DISCREPANCY":   (C["critical_red"], C["critical_bg"]),
                }
                fg2, bg2 = status_colors.get(str(val), ("000000","FFFFFF"))
                c.fill = make_fill(bg2); c.font = make_font(bold=True, color=fg2)
            else:
                c.fill = make_fill(bg)
        ws.row_dimensions[r].height = 16

    auto_width(ws)
    ws.freeze_panes = "A8"


# ═══════════════════════════════════════════════════════════════════════════
# Sheet 5 — Commission Audit
# ═══════════════════════════════════════════════════════════════════════════

def build_commission_audit(ws, df_raw):
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:K1")
    h = ws["A1"]
    h.value = "COMMISSION RATE AUDIT — DEVIATION ANALYSIS"
    h.fill  = make_fill(C["amazon_dark"])
    h.font  = make_font(bold=True, size=14, color=C["amazon_orange"])
    h.alignment = center_align()
    ws.row_dimensions[1].height = 28

    df2 = df_raw.copy()
    df2["applied_rate"]       = (df2["commission_charged"] / df2["gmv"].replace(0, np.nan)).round(4)
    df2["rate_deviation_pct"] = ((df2["applied_rate"] - df2["commission_rate"]) / df2["commission_rate"] * 100).round(2)
    df2["overcharge"]         = (df2["commission_charged"] - df2["gmv"] * df2["commission_rate"]).round(2)
    df2["flag"]               = df2["rate_deviation_pct"].abs().apply(
        lambda x: "CRITICAL" if x > 30 else ("HIGH" if x > 15 else ("MEDIUM" if x > 5 else "OK"))
    )

    flagged = df2[df2["flag"] != "OK"].sort_values("overcharge", key=abs, ascending=False)

    summary_data = df2.groupby("tier").agg(
        records=("seller_id","count"),
        avg_contracted=("commission_rate","mean"),
        avg_applied=("applied_rate","mean"),
        total_overcharge=("overcharge","sum"),
    ).reset_index()

    ws.cell(row=3,column=1).value = "SUMMARY BY TIER"
    ws.cell(row=3,column=1).font  = make_font(bold=True)
    tier_headers = ["Tier", "Records", "Avg Contracted Rate", "Avg Applied Rate", "Total Overcharge (₹)"]
    write_header_row(ws, 4, tier_headers, bg=C["header_mid"])
    for i, row in summary_data.iterrows():
        r = 5+i
        for j, val in enumerate([row["tier"], int(row["records"]),
                                  f'{round(row["avg_contracted"]*100,2)}%',
                                  f'{round(row["avg_applied"]*100,2)}%',
                                  f'₹{round(row["total_overcharge"],0):,.0f}']):
            c = ws.cell(row=r,column=j+1,value=val)
            c.fill = make_fill(C["row_alt"] if i%2==0 else C["white"])
            c.border = make_border(all_sides=True)
            c.alignment = center_align(); c.font = make_font(size=10)

    detail_start = 5 + len(summary_data) + 2
    ws.cell(row=detail_start, column=1).value = "FLAGGED RECORDS — RATE ANOMALIES"
    ws.cell(row=detail_start, column=1).font  = make_font(bold=True)
    det_headers = ["Seller ID","Seller Name","Tier","Category","Month","GMV (₹)",
                   "Contracted Rate","Applied Rate","Deviation %","Overcharge (₹)","Flag"]
    write_header_row(ws, detail_start+1, det_headers, bg=C["header_dark"])

    for i, row in flagged.head(150).iterrows():
        r = detail_start + 2 + list(flagged.head(150).index).index(i)
        bg = C["row_alt"] if i%2==0 else C["white"]
        vals = [row.get("seller_id"), row.get("seller_name",""), row.get("tier",""),
                row.get("category",""), row["month"], round(row["gmv"],0),
                f'{round(row["commission_rate"]*100,2)}%',
                f'{round(row["applied_rate"]*100,2)}%',
                f'{row["rate_deviation_pct"]}%',
                round(row["overcharge"],2), row["flag"]]
        for j, val in enumerate(vals):
            c = ws.cell(row=r, column=j+1, value=val)
            c.border = make_border(all_sides=True)
            c.alignment = center_align(); c.font = make_font(size=10)
            if j == 10:
                color_risk_cell(c, str(val))
            else:
                c.fill = make_fill(bg)
        ws.row_dimensions[r].height = 16

    auto_width(ws); ws.freeze_panes = f"A{detail_start+2}"


# ═══════════════════════════════════════════════════════════════════════════
# Sheet 6 — Audit Trail
# ═══════════════════════════════════════════════════════════════════════════

def build_audit_trail(ws, audit_df):
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:J1")
    h = ws["A1"]
    h.value = "AUDIT TRAIL — ANOMALY ACTION LOG"
    h.fill  = make_fill(C["amazon_dark"])
    h.font  = make_font(bold=True, size=14, color=C["amazon_orange"])
    h.alignment = center_align()
    ws.row_dimensions[1].height = 28

    cols = list(audit_df.columns)
    write_header_row(ws, 2, cols, bg=C["header_dark"])

    for i, row in audit_df.iterrows():
        r = 3 + i
        bg = C["row_alt"] if i % 2 == 0 else C["white"]
        for j, val in enumerate(row):
            c = ws.cell(row=r, column=j+1, value=str(val) if pd.isna(val) == False else "")
            c.fill = make_fill(bg); c.border = make_border(all_sides=True)
            c.alignment = center_align(); c.font = make_font(size=9)
        ws.row_dimensions[r].height = 15

    auto_width(ws, max_w=25)
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(cols))}2"


# ═══════════════════════════════════════════════════════════════════════════
# Sheet 7 — Raw Data
# ═══════════════════════════════════════════════════════════════════════════

def build_raw_data(ws, df_raw):
    ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:S1")
    h = ws["A1"]
    h.value = "RAW DATA — SOURCE PAYOUT RECORDS"
    h.fill  = make_fill(C["header_mid"])
    h.font  = make_font(bold=True, size=12, color="FFFFFF")
    h.alignment = center_align()

    write_header_row(ws, 2, list(df_raw.columns), bg=C["header_dark"])

    for i, row in df_raw.iterrows():
        r = 3 + i
        bg = C["row_alt"] if i % 2 == 0 else C["white"]
        anom = str(row.get("anomaly_flag", "NORMAL"))
        for j, val in enumerate(row):
            c = ws.cell(row=r, column=j+1)
            if isinstance(val, float):
                c.value = round(val, 2)
            else:
                c.value = val
            c.font  = make_font(size=9)
            c.border = make_border(all_sides=True)
            c.alignment = center_align()
            if anom != "NORMAL":
                _, risk_bg = RISK_COLORS.get("HIGH", ("000000", C["high_bg"]))
                c.fill = make_fill(risk_bg)
            else:
                c.fill = make_fill(bg)
        ws.row_dimensions[r].height = 14

    auto_width(ws, max_w=25)
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(df_raw.columns))}2"


# ═══════════════════════════════════════════════════════════════════════════
# Master Builder
# ═══════════════════════════════════════════════════════════════════════════

def generate_excel_dashboard(results: dict) -> str:
    df_raw       = results["df_raw"]
    df_platform  = results["df_platform"]
    df_anomalies = results["all_anomalies"] if not results["all_anomalies"].empty else pd.DataFrame()
    audit_log    = results["audit_log"]

    wb = Workbook()
    wb.remove(wb.active)

    sheet_configs = [
        ("EXECUTIVE SUMMARY",    lambda ws: build_executive_summary(ws, df_raw, df_anomalies)),
        ("ANOMALY REGISTER",     lambda ws: build_anomaly_register(ws, df_anomalies)),
        ("MONTHLY TRENDS",       lambda ws: build_monthly_trends(ws, df_raw)),
        ("RECONCILIATION",       lambda ws: build_reconciliation(ws, df_raw, df_platform)),
        ("COMMISSION AUDIT",     lambda ws: build_commission_audit(ws, df_raw)),
        ("AUDIT TRAIL",          lambda ws: build_audit_trail(ws, audit_log)),
        ("RAW DATA",             lambda ws: build_raw_data(ws, df_raw)),
    ]

    tab_colors = ["FF9900", "C0392B", "146EB4", "1E8449", "8E44AD", "5D6D7E", "2C3E50"]

    for (name, builder), color in zip(sheet_configs, tab_colors):
        ws = wb.create_sheet(title=name)
        ws.sheet_properties.tabColor = color
        builder(ws)
        print(f"  ✅  Sheet built: {name}")

    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    wb.save(OUT_PATH)
    print(f"\n✅  Excel dashboard saved: {OUT_PATH}")
    return OUT_PATH


if __name__ == "__main__":
    import sys
    sys.path.insert(0, os.path.dirname(__file__))
    from anomaly_engine import run_full_detection
    results = run_full_detection()
    generate_excel_dashboard(results)
