#!/usr/bin/env python3
"""P19 — analyse the SAMPLE purchase-order file and regenerate every
output number from the raw CSV (never typed): the headline KPIs, the
per-supplier scorecard (on-time %, defect %, fill %, cost variance,
lead time, spend, weighted overall score + RAG rating), the category
and monthly summaries, and the prioritised action list.

Derived per PO: on-time (actual <= promised), lead days
(actual - order), late days (max(0, actual - promised)), fill rate
(received / ordered), defect rate (defective / received), cost
variance (unit_cost / quoted - 1), line value (received * unit_cost),
quoted value (received * quoted_unit_cost).

Overall supplier score (weights stated plainly, in the workbook too):
    40 x on-time %  +  30 x (1 - defect %)  +  15 x cost score
    + 15 x lead score
  cost score  = clamp(1 - max(cost variance, 0) / 0.05, 0, 1)
                (a supplier charging 5%+ over quote scores 0 here)
  lead score  = clamp(1 - avg late days / 5, 0, 1)
                (never late scores 1; 5+ days late on average scores 0)
RAG rating: score >= 80 "Good", 60-79 "Watch", < 60 "At risk".

Writes:
  data/processed/purchase_orders_enriched.csv
  data/processed/supplier_summary.csv
  data/processed/category_summary.csv
  data/processed/monthly_summary.csv
  outputs/summary.json
  outputs/supplier_report.md

    python3 src/analyze.py
"""
import calendar
import csv
import json
import sys
from datetime import date
from pathlib import Path

PROJECT = Path(__file__).resolve().parent.parent
RAW = PROJECT / "data" / "raw"
# Supplier, category and month lists are read from the purchase-order
# file itself (see main), never hardcoded: the same script must run
# unchanged on a real client's export with different suppliers,
# categories and months.

W_ON_TIME, W_QUALITY, W_COST, W_LEAD = 40, 30, 15, 15


def pct(n, d):
    return round(100.0 * n / d, 2) if d else 0.0


def clamp(x, lo=0.0, hi=1.0):
    return max(lo, min(hi, x))


def d(s):
    y, m, dd = (int(x) for x in s.split("-"))
    return date(y, m, dd)


def score_parts(on_time, defect, cost_var, avg_late):
    cost_score = clamp(1 - max(cost_var, 0) / 0.05)
    lead_score = clamp(1 - avg_late / 5)
    score = round(W_ON_TIME * on_time + W_QUALITY * (1 - defect)
                  + W_COST * cost_score + W_LEAD * lead_score, 2)
    return cost_score, lead_score, score


def rag(score):
    return "Good" if score >= 80 else ("Watch" if score >= 60
                                        else "At risk")


def supplier_stats(rows):
    n = len(rows)
    on_time = sum(r["on_time"] for r in rows) / n if n else 0
    ordered = sum(r["ordered_qty"] for r in rows)
    received = sum(r["received_qty"] for r in rows)
    defective = sum(r["defective_qty"] for r in rows)
    defect = defective / received if received else 0
    fill = received / ordered if ordered else 0
    line_value = sum(r["line_value"] for r in rows)
    quoted_value = sum(r["quoted_value"] for r in rows)
    cost_var = (line_value / quoted_value - 1) if quoted_value else 0
    avg_lead = (sum(r["lead_days"] for r in rows) / n) if n else 0
    avg_late = (sum(r["late_days"] for r in rows) / n) if n else 0
    cost_score, lead_score, score = score_parts(
        on_time, defect, cost_var, avg_late)
    return {
        "pos": n,
        "on_time_pos": sum(r["on_time"] for r in rows),
        "late_pos": n - sum(r["on_time"] for r in rows),
        "on_time_pct": round(100 * on_time, 2),
        "ordered_qty": ordered, "received_qty": received,
        "defective_qty": defective,
        "defect_pct": round(100 * defect, 2),
        "fill_pct": round(100 * fill, 2),
        "line_value": round(line_value, 2),
        "quoted_value": round(quoted_value, 2),
        "cost_var_pct": round(100 * cost_var, 2),
        "avg_lead_days": round(avg_lead, 2),
        "avg_late_days": round(avg_late, 2),
        "cost_score": round(cost_score, 4),
        "lead_score": round(lead_score, 4),
        "score": score,
        "rating": rag(score),
    }


def month_name(month):
    return calendar.month_name[int(month[5:7])]


def main():
    raw_path = RAW / "purchase_orders_SAMPLE.csv"
    if not raw_path.exists():
        print(f"purchase-order file not found: {raw_path}")
        sys.exit(1)
    raw = list(csv.DictReader(open(raw_path, encoding="utf-8")))
    if not raw:
        print(f"no purchase orders in {raw_path} — nothing to analyse")
        sys.exit(1)
    pos = []
    for r in raw:
        order, promised, actual = d(r["order_date"]), d(r["promised_date"]), \
            d(r["actual_date"])
        ordered, received = int(r["ordered_qty"]), int(r["received_qty"])
        defective = int(r["defective_qty"])
        unit, quoted = float(r["unit_cost"]), float(r["quoted_unit_cost"])
        pos.append({
            "po_id": r["po_id"], "order_date": r["order_date"],
            "month": r["month"], "supplier": r["supplier"],
            "category": r["category"],
            "promised_date": r["promised_date"],
            "actual_date": r["actual_date"],
            "ordered_qty": ordered, "received_qty": received,
            "defective_qty": defective, "unit_cost": unit,
            "quoted_unit_cost": quoted,
            "line_value": round(received * unit, 2),
            "quoted_value": round(received * quoted, 2),
            "lead_days": (actual - order).days,
            "late_days": max(0, (actual - promised).days),
            "on_time": 1 if actual <= promised else 0,
            "fill_rate": round(received / ordered, 4) if ordered else 0,
            "defect_rate": round(defective / received, 4)
            if received else 0,
            "cost_var": round(unit / quoted - 1, 4) if quoted else 0,
        })
    total = len(pos)
    suppliers = sorted({r["supplier"] for r in pos})
    categories = sorted({r["category"] for r in pos})
    months = sorted({r["month"] for r in pos})
    start = min(r["order_date"] for r in pos)
    end = max(r["order_date"] for r in pos)
    days = (d(end) - d(start)).days + 1
    overall = supplier_stats(pos)
    overall["spend"] = overall["line_value"]
    overall["excess_cost"] = round(
        overall["line_value"] - overall["quoted_value"], 2)

    by_sup = []
    for s in suppliers:
        rs = [r for r in pos if r["supplier"] == s]
        st = supplier_stats(rs)
        by_sup.append({"supplier": s, "category": rs[0]["category"],
                       "spend": st["line_value"], **st})
    by_sup.sort(key=lambda x: -x["score"])
    best = by_sup[0]
    worst = by_sup[-1]
    at_risk = [s for s in by_sup if s["rating"] == "At risk"]
    watch = [s for s in by_sup if s["rating"] == "Watch"]

    by_cat = []
    for c in categories:
        rs = [r for r in pos if r["category"] == c]
        st = supplier_stats(rs)
        by_cat.append({"category": c, "spend": st["line_value"], **st})
    worst_cat = max(by_cat, key=lambda c: c["defect_pct"])
    best_cat = min(by_cat, key=lambda c: c["defect_pct"])

    by_month = []
    for m in months:
        rs = [r for r in pos if r["month"] == m]
        st = supplier_stats(rs)
        by_month.append({"month": m, "spend": st["line_value"], **st})
    for i, mo in enumerate(by_month):
        prev = by_month[i - 1]["on_time_pct"] if i else None
        mo["on_time_change_points"] = (
            round(mo["on_time_pct"] - prev, 2) if prev is not None else None)
    ot_trend = round(by_month[-1]["on_time_pct"]
                     - by_month[0]["on_time_pct"], 2)

    # the three recommendations, built from the numbers above
    excess = round(worst["line_value"] - worst["quoted_value"], 2)

    def quote_phrase(pct_value):
        side = "over" if pct_value >= 0 else "under"
        return f"{abs(pct_value)}% {side} quote"
    actions = [
        {
            "title": f"Put {worst['supplier']} on notice first",
            "detail": f"{worst['supplier']} scores {worst['score']} "
                      f"({worst['rating']}) — the worst of all "
                      f"{len(by_sup)} suppliers: only "
                      f"{worst['on_time_pct']}% on time, "
                      f"{worst['defect_pct']}% defective and "
                      f"{quote_phrase(worst['cost_var_pct'])} on "
                      f"PKR {worst['spend']:,.0f} of spend. Renegotiate "
                      "or shift its volume to "
                      f"{best['supplier']} before the next order cycle.",
        },
        {
            "title": f"Fix quality in {worst_cat['category']}",
            "detail": f"{worst_cat['category']} has the highest defect "
                      f"rate at {worst_cat['defect_pct']}% "
                      f"({worst_cat['defective_qty']:,} defective units "
                      f"of {worst_cat['received_qty']:,} received), "
                      f"against {best_cat['defect_pct']}% in "
                      f"{best_cat['category']}. Inspect incoming goods "
                      "from this category before they reach the shelves.",
        },
        {
            "title": ("Stop paying over quote"
                      if overall["excess_cost"] >= 0
                      else "Keep the under-quote saving"),
            "detail": f"Across all {total} POs the buyer paid "
                      f"{quote_phrase(overall['cost_var_pct'])} — "
                      f"PKR {abs(overall['excess_cost']):,.0f} "
                      f"{'above' if overall['excess_cost'] >= 0 else 'below'} "
                      f"the quoted value on PKR "
                      f"{overall['line_value']:,.0f} of spend. "
                      f"{worst['supplier']} alone accounts for "
                      f"PKR {abs(excess):,.0f} "
                      f"{'of that excess' if excess >= 0 else 'below quote'}. "
                      "Hold suppliers to the quoted price or re-quote "
                      "before ordering.",
        },
    ]

    summary = {
        "buyer": "CityMart (SAMPLE)",
        "period": f"{start} to {end}",
        "days": days,
        "total_pos": total,
        "suppliers": len(suppliers),
        "overall": overall,
        "by_supplier": by_sup,
        "best_supplier": best["supplier"],
        "best_supplier_score": best["score"],
        "best_supplier_on_time_pct": best["on_time_pct"],
        "worst_supplier": worst["supplier"],
        "worst_supplier_score": worst["score"],
        "worst_supplier_on_time_pct": worst["on_time_pct"],
        "worst_supplier_defect_pct": worst["defect_pct"],
        "at_risk_suppliers": [s["supplier"] for s in at_risk],
        "watch_suppliers": [s["supplier"] for s in watch],
        "categories": by_cat,
        "best_category": best_cat["category"],
        "best_category_defect_pct": best_cat["defect_pct"],
        "worst_category": worst_cat["category"],
        "worst_category_defect_pct": worst_cat["defect_pct"],
        "months": by_month,
        "on_time_trend_first_to_last_points": ot_trend,
        "weights": {"on_time": W_ON_TIME, "quality": W_QUALITY,
                    "cost": W_COST, "lead_time": W_LEAD},
        "actions": actions,
    }
    (PROJECT / "outputs" / "summary.json").write_text(
        json.dumps(summary, indent=2), encoding="utf-8")

    def write_csv(name, fields, rows):
        with open(PROJECT / "data" / "processed" / name, "w",
                  newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=fields)
            w.writeheader()
            w.writerows(rows)

    write_csv("purchase_orders_enriched.csv",
              ["po_id", "order_date", "month", "supplier", "category",
               "promised_date", "actual_date", "ordered_qty",
               "received_qty", "defective_qty", "unit_cost",
               "quoted_unit_cost", "line_value", "quoted_value",
               "lead_days", "late_days", "on_time", "fill_rate",
               "defect_rate", "cost_var"], pos)
    write_csv("supplier_summary.csv",
              ["supplier", "category", "pos", "on_time_pos", "late_pos",
               "on_time_pct", "ordered_qty", "received_qty",
               "defective_qty", "defect_pct", "fill_pct", "spend",
               "cost_var_pct", "avg_lead_days", "avg_late_days",
               "cost_score", "lead_score", "score", "rating"],
              [{k: s[k] for k in
                ["supplier", "category", "pos", "on_time_pos", "late_pos",
                 "on_time_pct", "ordered_qty", "received_qty",
                 "defective_qty", "defect_pct", "fill_pct", "spend",
                 "cost_var_pct", "avg_lead_days", "avg_late_days",
                 "cost_score", "lead_score", "score", "rating"]}
               for s in by_sup])
    write_csv("category_summary.csv",
              ["category", "pos", "on_time_pos", "late_pos",
               "on_time_pct", "ordered_qty", "received_qty",
               "defective_qty", "defect_pct", "fill_pct", "spend",
               "cost_var_pct", "avg_lead_days", "avg_late_days", "score"],
              [{k: c[k] for k in
                ["category", "pos", "on_time_pos", "late_pos",
                 "on_time_pct", "ordered_qty", "received_qty",
                 "defective_qty", "defect_pct", "fill_pct", "spend",
                 "cost_var_pct", "avg_lead_days", "avg_late_days",
                 "score"]} for c in by_cat])
    write_csv("monthly_summary.csv",
              ["month", "pos", "on_time_pos", "late_pos", "on_time_pct",
               "ordered_qty", "received_qty", "defective_qty",
               "defect_pct", "fill_pct", "spend", "cost_var_pct",
               "avg_lead_days", "avg_late_days",
               "on_time_change_points"],
              [{k: m[k] for k in
                ["month", "pos", "on_time_pos", "late_pos", "on_time_pct",
                 "ordered_qty", "received_qty", "defective_qty",
                 "defect_pct", "fill_pct", "spend", "cost_var_pct",
                 "avg_lead_days", "avg_late_days",
                 "on_time_change_points"]} for m in by_month])

    # findings report (markdown) — every number from the data above
    ov = overall
    L = [
        "# P19 — Supplier / Vendor Performance Report: CityMart (SAMPLE)",
        "",
        f"**Period:** {d(start):%a} {start} → {d(end):%a} {end} "
        f"({len(months)} months, {days} days)",
        f"**Purchase orders:** {total:,} · **Suppliers:** "
        f"{len(suppliers)} · **Total spend:** "
        f"PKR {ov['line_value']:,.0f} · **On-time:** "
        f"{ov['on_time_pct']}% · **Defect rate:** {ov['defect_pct']}% · "
        f"**Fill rate:** {ov['fill_pct']}% · **Cost vs quote:** "
        f"{ov['cost_var_pct']:+.2f}%",
        "",
        "## 1. The headline — which suppliers are costing money?",
        "",
        f"{ov['late_pos']} of {total} purchase orders arrived late "
        f"({pct(ov['late_pos'], total)}%), "
        f"{ov['defective_qty']:,} of {ov['received_qty']:,} received "
        f"units were defective ({ov['defect_pct']}%), and the buyer paid "
        f"PKR {ov['excess_cost']:,.0f} above the quoted value "
        f"({ov['cost_var_pct']:+.2f}%). The scorecard ranks every "
        f"supplier on one 0–100 score (on-time 40 / quality 30 / cost "
        f"15 / lead time 15): **{best['supplier']} is best at "
        f"{best['score']}** and **{worst['supplier']} is worst at "
        f"{worst['score']} ({worst['rating']})**. "
        f"{len(at_risk)} supplier(s) are rated At risk: "
        f"{', '.join(s['supplier'] for s in at_risk) if at_risk else 'none'}.",
        "",
        "## 2. Supplier scorecard (ranked by overall score)",
        "",
        "| Supplier | Category | POs | On-time % | Defect % | Fill % | "
        "Avg lead (d) | Avg late (d) | Cost var % | Spend (PKR) | Score | Rating |",
        "|---|---|---|---|---|---|---|---|---|---|---|---|",
    ]
    for s in by_sup:
        L.append(f"| {s['supplier']} | {s['category']} | {s['pos']} | "
                 f"{s['on_time_pct']}% | {s['defect_pct']}% | "
                 f"{s['fill_pct']}% | {s['avg_lead_days']} | "
                 f"{s['avg_late_days']} | {s['cost_var_pct']:+.2f}% | "
                 f"{s['spend']:,.0f} | {s['score']} | {s['rating']} |")
    L += [
        "",
        f"**Best: {best['supplier']} ({best['score']}, "
        f"{best['on_time_pct']}% on time, {best['defect_pct']}% "
        f"defective)**; worst: **{worst['supplier']} "
        f"({worst['score']}, {worst['on_time_pct']}% on time, "
        f"{worst['defect_pct']}% defective)**.",
        "",
        "## 3. By product category",
        "",
        "| Category | POs | On-time % | Defect % | Fill % | Avg lead (d) | "
        "Cost var % | Spend (PKR) |",
        "|---|---|---|---|---|---|---|---|",
    ]
    for c in by_cat:
        L.append(f"| {c['category']} | {c['pos']} | {c['on_time_pct']}% | "
                 f"{c['defect_pct']}% | {c['fill_pct']}% | "
                 f"{c['avg_lead_days']} | {c['cost_var_pct']:+.2f}% | "
                 f"{c['spend']:,.0f} |")
    L += [
        "",
        f"**Highest defect rate: {worst_cat['category']} "
        f"({worst_cat['defect_pct']}%)**; lowest: "
        f"{best_cat['category']} ({best_cat['defect_pct']}%).",
        "",
        "## 4. Month by month",
        "",
        "| Month | POs | On-time % | Defect % | Fill % | Spend (PKR) | "
        "On-time change (pts) |",
        "|---|---|---|---|---|---|---|",
    ]
    for mo in by_month:
        chg = "—" if mo["on_time_change_points"] is None else (
            f"{mo['on_time_change_points']:+.2f}")
        L.append(f"| {mo['month']} | {mo['pos']} | "
                 f"{mo['on_time_pct']}% | {mo['defect_pct']}% | "
                 f"{mo['fill_pct']}% | {mo['spend']:,.0f} | {chg} |")
    L += [
        "",
        f"On-time delivery moved **{ot_trend:+.2f} points from "
        f"{month_name(by_month[0]['month'])} "
        f"({by_month[0]['on_time_pct']}%) to "
        f"{month_name(by_month[-1]['month'])} "
        f"({by_month[-1]['on_time_pct']}%)**.",
        "",
        "## 5. Three recommendations",
        "",
    ]
    for i, a in enumerate(actions, 1):
        L.append(f"{i}. **{a['title']}.** {a['detail']}")
    L += [
        "",
        "> Every number in this report is recomputed from "
        "`data/raw/purchase_orders_SAMPLE.csv` by `src/analyze.py` — "
        "nothing is typed by hand. Run `python3 src/checks.py` to "
        "re-verify.",
    ]
    (PROJECT / "outputs" / "supplier_report.md").write_text(
        "\n".join(L) + "\n", encoding="utf-8")
    print(f"POs {total:,}, suppliers {len(suppliers)}, "
          f"spend PKR {ov['line_value']:,.0f}, on-time "
          f"{ov['on_time_pct']}%, defect {ov['defect_pct']}%, "
          f"best {best['supplier']} ({best['score']}), "
          f"worst {worst['supplier']} ({worst['score']})")


if __name__ == "__main__":
    main()
