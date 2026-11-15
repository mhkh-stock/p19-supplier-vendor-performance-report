#!/usr/bin/env python3
"""Build the P19 deliverables from the SAMPLE purchase-order data.

Recomputes every number from outputs/summary.json (itself recomputed
from the raw CSV by src/analyze.py — nothing is typed in by hand)
and produces:
  * outputs/monthly_performance.png — monthly on-time % vs defect %
    chart (matplotlib)
  * outputs/supplier_scores.png — supplier overall scores, ranked
    (matplotlib)
  * outputs/supplier_report.pdf — 2-page client report (headline,
    supplier scorecard, category table, monthly trend, 3
    recommendations)

Run:  python3 src/build_report.py
"""
import json
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    Image,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

ROOT = Path(__file__).resolve().parent.parent
SUMMARY = ROOT / "outputs" / "summary.json"
CHART_MO = ROOT / "outputs" / "monthly_performance.png"
CHART_SUP = ROOT / "outputs" / "supplier_scores.png"
PDF = ROOT / "outputs" / "supplier_report.pdf"

s = json.loads(SUMMARY.read_text(encoding="utf-8"))
OV = s["overall"]
TOT = s["total_pos"]
SUP = s["by_supplier"]
CATS = s["categories"]
MO = s["months"]
ACTS = s["actions"]

# monthly chart: on-time % bars + defect % line
months = [m["month"] for m in MO]
ot = [m["on_time_pct"] for m in MO]
df = [m["defect_pct"] for m in MO]
x = range(len(months))
fig, ax1 = plt.subplots(figsize=(8, 3.2))
ax1.bar(x, ot, width=0.55, label="On-time %", color="#1F4E79")
ax1.set_ylim(0, 100)
ax1.set_ylabel("On-time %")
ax1.set_xticks(list(x))
ax1.set_xticklabels(months)
ax2 = ax1.twinx()
ax2.plot(x, df, marker="o", color="#C62828", label="Defect %")
ax2.set_ylim(0, max(df) * 2)
ax2.set_ylabel("Defect %")
ax1.set_title("Monthly performance — CityMart (SAMPLE, Jan–Jun 2026)")
fig.tight_layout()
plt.savefig(CHART_MO, dpi=150)
plt.close()

# supplier scores, ranked best-first
names = [x["supplier"] for x in SUP]
scores = [x["score"] for x in SUP]
cols = ["#C62828" if x < 60 else ("#F9A825" if x < 80 else "#2E7D32")
        for x in scores]
plt.figure(figsize=(8, 4.2))
plt.barh(names[::-1], scores[::-1], color=cols[::-1])
plt.xlim(0, 100)
plt.axvline(80, color="#2E7D32", linestyle="--", linewidth=1)
plt.axvline(60, color="#C62828", linestyle="--", linewidth=1)
plt.xlabel("Overall score (0–100) — green ≥ 80 Good, amber 60–79 Watch, "
           "red < 60 At risk")
plt.title("Supplier overall scores — CityMart (SAMPLE)")
plt.tight_layout()
plt.savefig(CHART_SUP, dpi=150)
plt.close()

styles = getSampleStyleSheet()
hdr = colors.HexColor("#1F4E79")


def table(rows, widths, size=9):
    t = Table(rows, colWidths=widths)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), hdr),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("FONTSIZE", (0, 0), (-1, -1), size),
    ]))
    return t


story = [
    Paragraph("CityMart — Supplier / Vendor Performance Report",
              styles["Title"]),
    Paragraph("Purchase orders analysed by supplier · "
              "1 Jan – 30 Jun 2026 (6 months, 181 days) · SAMPLE data — "
              "fictional retail buyer, generated for this delivery "
              "(seed 20261115)", styles["Normal"]),
    Spacer(1, 0.25 * cm),
    Paragraph(
        f"Headline: <b>{TOT:,} purchase orders</b> across "
        f"<b>{s['suppliers']} suppliers</b>, total spend "
        f"<b>PKR {OV['line_value']:,.0f}</b>. "
        f"<b>{OV['on_time_pct']}% arrived on time</b> "
        f"({OV['late_pos']:,} late), "
        f"<b>{OV['defect_pct']}% of received units were defective</b> "
        f"({OV['defective_qty']:,} of {OV['received_qty']:,}), fill rate "
        f"<b>{OV['fill_pct']}%</b>, and the buyer paid "
        f"<b>{OV['cost_var_pct']:+.2f}% over quote</b> — "
        f"PKR {OV['excess_cost']:,.0f} above the quoted value. "
        f"Best supplier: <b>{s['best_supplier']} "
        f"({s['best_supplier_score']})</b>; worst: "
        f"<b>{s['worst_supplier']} ({s['worst_supplier_score']}, "
        f"{s['worst_supplier_on_time_pct']}% on time)</b>.",
        styles["Normal"]),
    Spacer(1, 0.25 * cm),
    Paragraph("<b>Supplier scorecard — ranked by overall score</b>",
              styles["Heading2"]),
]
sup_rows = [["Supplier", "POs", "On-time %", "Defect %", "Fill %",
             "Cost var %", "Spend (PKR)", "Score", "Rating"]]
for x in SUP:
    sup_rows.append([x["supplier"], f"{x['pos']}",
                     f"{x['on_time_pct']}%", f"{x['defect_pct']}%",
                     f"{x['fill_pct']}%", f"{x['cost_var_pct']:+.2f}%",
                     f"{x['spend']:,.0f}", f"{x['score']}",
                     x["rating"]])
story.append(table(sup_rows,
                   [4.6 * cm, 1.1 * cm, 1.9 * cm, 1.6 * cm, 1.4 * cm,
                    1.8 * cm, 2.4 * cm, 1.3 * cm, 1.6 * cm], size=8))
story.append(Spacer(1, 0.2 * cm))
story.append(Image(str(CHART_SUP), width=15.5 * cm, height=8.1 * cm))
story.append(Spacer(1, 0.2 * cm))
story.append(Paragraph(
    f"Score = 40 x on-time % + 30 x (1 - defect %) + 15 x cost score + "
    f"15 x lead score. <b>{len(s['at_risk_suppliers'])} supplier(s) "
    f"rated At risk</b>"
    + (f": {', '.join(s['at_risk_suppliers'])}" if s["at_risk_suppliers"]
       else "") +
    f"; {len(s['watch_suppliers'])} on Watch: "
    f"{', '.join(s['watch_suppliers'])}.",
    styles["Normal"]))
story.append(Spacer(1, 0.25 * cm))
story.append(Paragraph("<b>Performance by product category</b>",
                       styles["Heading2"]))
cat_rows = [["Category", "POs", "On-time %", "Defect %", "Fill %",
             "Cost var %", "Spend (PKR)"]]
for c in CATS:
    cat_rows.append([c["category"], f"{c['pos']}",
                     f"{c['on_time_pct']}%", f"{c['defect_pct']}%",
                     f"{c['fill_pct']}%", f"{c['cost_var_pct']:+.2f}%",
                     f"{c['spend']:,.0f}"])
story.append(table(cat_rows, [3.8 * cm, 1.6 * cm, 2.4 * cm, 2.2 * cm,
                             2.2 * cm, 2.4 * cm, 3.1 * cm]))
story.append(Spacer(1, 0.2 * cm))
story.append(Paragraph(
    f"<b>{s['worst_category']}</b> has the highest defect rate at "
    f"<b>{s['worst_category_defect_pct']}%</b>; "
    f"<b>{s['best_category']}</b> is lowest at "
    f"<b>{s['best_category_defect_pct']}%</b>.",
    styles["Normal"]))
story.append(Spacer(1, 0.25 * cm))
story.append(Paragraph("<b>Month by month</b>", styles["Heading2"]))
mo_rows = [["Month", "POs", "On-time %", "Defect %", "Fill %",
            "Spend (PKR)"]]
for m in MO:
    mo_rows.append([m["month"], f"{m['pos']}", f"{m['on_time_pct']}%",
                    f"{m['defect_pct']}%", f"{m['fill_pct']}%",
                    f"{m['spend']:,.0f}"])
story.append(table(mo_rows, [3.0 * cm, 2.0 * cm, 2.8 * cm, 2.6 * cm,
                            2.6 * cm, 3.7 * cm]))
story.append(Spacer(1, 0.2 * cm))
story.append(Image(str(CHART_MO), width=15.5 * cm, height=6.2 * cm))
story.append(Spacer(1, 0.2 * cm))
story.append(Paragraph(
    f"On-time delivery moved "
    f"<b>{s['on_time_trend_jan_to_jun_points']:+.2f} points from January "
    f"({MO[0]['on_time_pct']}%) to June ({MO[-1]['on_time_pct']}%)</b>.",
    styles["Normal"]))
story.append(Spacer(1, 0.25 * cm))
story.append(Paragraph("<b>3 recommendations</b>", styles["Heading2"]))
for i, a in enumerate(ACTS, 1):
    story.append(Paragraph(
        f"{i}. <b>{a['title']}.</b> {a['detail']}", styles["Normal"]))
    story.append(Spacer(1, 0.15 * cm))
story.append(Spacer(1, 0.2 * cm))
story.append(Paragraph(
    "Method: every number above is recomputed from "
    "data/raw/purchase_orders_SAMPLE.csv by src/analyze.py and "
    "verified by src/checks.py. The workbook carries the same numbers "
    "as live formulas. Limits: the score weights are a judgement — "
    "raise the quality weight if quality matters more than speed; "
    "lead time is judged on lateness against the promised date, not "
    "absolute speed; defect rate counts received units only.",
    styles["Normal"]))
SimpleDocTemplate(str(PDF), pagesize=A4,
                  title="CityMart — Supplier / Vendor Performance Report "
                        "(SAMPLE)",
                  author="Muhammad Hashir",
                  topMargin=1.4 * cm, bottomMargin=1.4 * cm).build(story)
print(f"charts: {CHART_MO.name}, {CHART_SUP.name}")
print(f"report: {PDF}")
