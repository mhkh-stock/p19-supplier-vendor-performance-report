#!/usr/bin/env python3
"""Checks as code for P19. Recomputes every headline number from the
raw CSV and verifies the JSON, the processed CSVs, the workbook
formulas and the LibreOffice recalc against it — three independent
paths that must agree.

    python3 src/checks.py        (after the full pipeline + recalc:
    python3 src/recalc.py — LibreOffice headless recalc into
    outputs/.recalc/)

Exit code 0 when every check passes, 1 otherwise.
"""
import csv
import json
import re
import subprocess
import sys
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

PROJECT = Path(__file__).resolve().parent.parent
RAW = PROJECT / "data" / "raw"
SUMMARY = PROJECT / "outputs" / "summary.json"
WORKBOOK = PROJECT / "outputs" / "supplier_performance_report_SAMPLE.xlsx"
RECALC = PROJECT / "outputs" / ".recalc" / "supplier_performance_report_SAMPLE.xlsx"
PDF = PROJECT / "outputs" / "supplier_report.pdf"

SUPPLIERS = [
    "Punjab Rice Traders", "Lahore Spice House",
    "Fresh Foods Distributors", "Karachi Electronics Wholesale",
    "TechZone Supplies", "BrightGadgets Pvt",
    "Faisalabad Textile Mills", "StyleHub Garments",
    "CottonCraft Suppliers", "KitchenKing Traders",
    "HomeEssentials Wholesale", "Cookware Centre",
]
CATEGORIES = ["Grocery", "Electronics", "Fashion", "Home & Kitchen"]
MONTHS = [f"2026-{m:02d}" for m in range(1, 7)]
fails = []
ran = []


def check(name, cond, detail=""):
    ran.append(name)
    print(("PASS " if cond else "FAIL ") + name +
          (f" — {detail}" if detail else ""))
    if not cond:
        fails.append(name)


def clamp(x, lo=0.0, hi=1.0):
    return max(lo, min(hi, x))


def d(s):
    y, m, dd = (int(x) for x in s.split("-"))
    return date(y, m, dd)


def stats(rows):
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
    cost_score = clamp(1 - max(cost_var, 0) / 0.05)
    lead_score = clamp(1 - avg_late / 5)
    score = round(40 * on_time + 30 * (1 - defect)
                  + 15 * cost_score + 15 * lead_score, 2)
    return {
        "pos": n, "on_time_pos": sum(r["on_time"] for r in rows),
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
        "score": score,
        "rating": ("Good" if score >= 80 else
                   ("Watch" if score >= 60 else "At risk")),
    }


raw = list(csv.DictReader(open(RAW / "purchase_orders_SAMPLE.csv",
                               encoding="utf-8")))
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
        "category": r["category"], "promised_date": r["promised_date"],
        "actual_date": r["actual_date"], "ordered_qty": ordered,
        "received_qty": received, "defective_qty": defective,
        "unit_cost": unit, "quoted_unit_cost": quoted,
        "line_value": round(received * unit, 2),
        "quoted_value": round(received * quoted, 2),
        "lead_days": (actual - order).days,
        "late_days": max(0, (actual - promised).days),
        "on_time": 1 if actual <= promised else 0,
    })
total = len(pos)
ov = stats(pos)
by_sup = {}
for s in SUPPLIERS:
    rs = [r for r in pos if r["supplier"] == s]
    by_sup[s] = {"category": rs[0]["category"],
                 "spend": stats(rs)["line_value"], **stats(rs)}
best = max(by_sup, key=lambda s: by_sup[s]["score"])
worst = min(by_sup, key=lambda s: by_sup[s]["score"])
by_cat = {c: stats([r for r in pos if r["category"] == c])
          for c in CATEGORIES}
by_month = {m: stats([r for r in pos if r["month"] == m])
            for m in MONTHS}

# ── raw file ───────────────────────────────────────────────────────────
check("PO rows = 240", total == 240, str(total))
check("dates span 2026-01-01..2026-06-30",
      min(r["order_date"] for r in pos) == "2026-01-01" and
      max(r["order_date"] for r in pos) == "2026-06-30")
check("6 distinct months",
      sorted({r["month"] for r in pos}) == MONTHS)
check("12 suppliers only",
      {r["supplier"] for r in pos} == set(SUPPLIERS))
check("4 categories only",
      {r["category"] for r in pos} == set(CATEGORIES))
check("po_ids unique",
      len({r["po_id"] for r in pos}) == total)
check("po_ids are PO-####",
      all(re.fullmatch(r"PO-\d{4}", r["po_id"]) for r in pos))
check("month matches the order-date prefix",
      all(r["month"] == r["order_date"][:7] for r in pos))
check("actual date never before order date",
      all(r["actual_date"] >= r["order_date"] for r in pos))
check("promised date never before order date",
      all(r["promised_date"] >= r["order_date"] for r in pos))
check("received never exceeds ordered",
      all(r["received_qty"] <= r["ordered_qty"] for r in pos))
check("defective never exceeds received",
      all(r["defective_qty"] <= r["received_qty"] for r in pos))
check("unit cost and quoted cost are positive",
      all(r["unit_cost"] > 0 and r["quoted_unit_cost"] > 0 for r in pos))
check("each supplier maps to exactly one category",
      all(len({r["category"] for r in pos if r["supplier"] == s}) == 1
          for s in SUPPLIERS))
check("every supplier has >= 10 POs",
      min(v["pos"] for v in by_sup.values()) >= 10,
      str(min(v["pos"] for v in by_sup.values())))
check("every month has >= 30 POs",
      min(v["pos"] for v in by_month.values()) >= 30,
      str(min(v["pos"] for v in by_month.values())))

# ── recompute: headline KPIs ───────────────────────────────────────────
check("on-time + late = total",
      ov["on_time_pos"] + ov["late_pos"] == total)
check("overall on-time % recomputes",
      ov["on_time_pct"] == round(100.0 * ov["on_time_pos"] / total, 2),
      str(ov["on_time_pct"]))
check("overall defect % recomputes",
      ov["defect_pct"] == round(100.0 * ov["defective_qty"]
                                / ov["received_qty"], 2),
      str(ov["defect_pct"]))
check("overall fill % recomputes",
      ov["fill_pct"] == round(100.0 * ov["received_qty"]
                              / ov["ordered_qty"], 2),
      str(ov["fill_pct"]))
check("overall cost variance recomputes",
      ov["cost_var_pct"] == round(
          100.0 * (ov["line_value"] / ov["quoted_value"] - 1), 2),
      str(ov["cost_var_pct"]))
check("excess cost = spend - quoted value",
      round(ov["line_value"] - ov["quoted_value"], 2)
      == round(sum(r["line_value"] - r["quoted_value"] for r in pos), 2))
check("overall score recomputes from its parts (within 0.05)",
      abs(ov["score"] - round(
          40 * ov["on_time_pct"] / 100
          + 30 * (1 - ov["defect_pct"] / 100)
          + 15 * clamp(1 - max(ov["cost_var_pct"] / 100, 0) / 0.05)
          + 15 * clamp(1 - ov["avg_late_days"] / 5), 2)) < 0.05,
      str(ov["score"]))
check("best supplier = Faisalabad Textile Mills",
      best == "Faisalabad Textile Mills", best)
check("best supplier is 100% on time",
      by_sup[best]["on_time_pct"] == 100.0,
      str(by_sup[best]["on_time_pct"]))
check("worst supplier = BrightGadgets Pvt",
      worst == "BrightGadgets Pvt", worst)
check("worst supplier is rated At risk",
      by_sup[worst]["rating"] == "At risk", by_sup[worst]["rating"])
check("worst supplier score is below 60",
      by_sup[worst]["score"] < 60, str(by_sup[worst]["score"]))
check("exactly 1 supplier is At risk",
      sum(1 for v in by_sup.values() if v["rating"] == "At risk") == 1)
check("2 suppliers are on Watch",
      sum(1 for v in by_sup.values() if v["rating"] == "Watch") == 2)
check("supplier POs sum to 240",
      sum(v["pos"] for v in by_sup.values()) == total)
check("supplier spend sums to total spend",
      abs(sum(v["spend"] for v in by_sup.values())
          - ov["line_value"]) < 0.01)
check("worst category by defect = Electronics",
      max(by_cat, key=lambda c: by_cat[c]["defect_pct"]) == "Electronics")
check("best category by defect = Grocery",
      min(by_cat, key=lambda c: by_cat[c]["defect_pct"]) == "Grocery")
check("category POs sum to 240",
      sum(v["pos"] for v in by_cat.values()) == total)
check("monthly POs sum to 240",
      sum(v["pos"] for v in by_month.values()) == total)
check("January is the worst month for on-time %",
      min(by_month, key=lambda m: by_month[m]["on_time_pct"])
      == "2026-01")
for s in SUPPLIERS:
    check(f"supplier {s}: score recomputes from its parts (within 0.05)",
          abs(by_sup[s]["score"] - round(
              40 * by_sup[s]["on_time_pct"] / 100
              + 30 * (1 - by_sup[s]["defect_pct"] / 100)
              + 15 * clamp(1 - max(by_sup[s]["cost_var_pct"] / 100, 0)
                           / 0.05)
              + 15 * clamp(1 - by_sup[s]["avg_late_days"] / 5), 2))
          < 0.05,
          str(by_sup[s]["score"]))

# ── summary JSON ───────────────────────────────────────────────────────
s = json.loads(SUMMARY.read_text(encoding="utf-8"))
check("JSON total POs = 240", s["total_pos"] == total)
check("JSON overall on-time % matches recompute",
      s["overall"]["on_time_pct"] == ov["on_time_pct"])
check("JSON overall defect % matches recompute",
      s["overall"]["defect_pct"] == ov["defect_pct"])
check("JSON overall fill % matches recompute",
      s["overall"]["fill_pct"] == ov["fill_pct"])
check("JSON overall spend matches recompute",
      abs(s["overall"]["line_value"] - ov["line_value"]) < 0.01)
check("JSON overall cost variance matches recompute",
      s["overall"]["cost_var_pct"] == ov["cost_var_pct"])
check("JSON best supplier matches recompute",
      s["best_supplier"] == best)
check("JSON worst supplier matches recompute",
      s["worst_supplier"] == worst)
check("JSON best score matches recompute",
      s["best_supplier_score"] == by_sup[best]["score"])
check("JSON worst score matches recompute",
      s["worst_supplier_score"] == by_sup[worst]["score"])
check("JSON at-risk list matches recompute",
      s["at_risk_suppliers"] == [x for x in SUPPLIERS
                                 if by_sup[x]["rating"] == "At risk"])
check("JSON watch list matches recompute",
      sorted(s["watch_suppliers"]) == sorted(
          x for x in SUPPLIERS if by_sup[x]["rating"] == "Watch"))
check("JSON suppliers match recompute",
      all(x["score"] == by_sup[x["supplier"]]["score"]
          and x["on_time_pct"] == by_sup[x["supplier"]]["on_time_pct"]
          and x["defect_pct"] == by_sup[x["supplier"]]["defect_pct"]
          and x["rating"] == by_sup[x["supplier"]]["rating"]
          for x in s["by_supplier"]))
check("JSON categories match recompute",
      all(c["defect_pct"] == by_cat[c["category"]]["defect_pct"]
          and c["on_time_pct"] == by_cat[c["category"]]["on_time_pct"]
          for c in s["categories"]))
check("JSON months match recompute",
      all(m["on_time_pct"] == by_month[m["month"]]["on_time_pct"]
          and m["defect_pct"] == by_month[m["month"]]["defect_pct"]
          for m in s["months"]))
check("JSON weights are 40/30/15/15",
      s["weights"] == {"on_time": 40, "quality": 30, "cost": 15,
                       "lead_time": 15})
check("JSON on-time trend first->last month matches recompute",
      s["on_time_trend_first_to_last_points"]
      == round(by_month["2026-06"]["on_time_pct"]
               - by_month["2026-01"]["on_time_pct"], 2))
check("JSON has 3 actions", len(s["actions"]) == 3)
check("JSON action 1 names the worst supplier",
      worst in s["actions"][0]["title"])
check("JSON action 2 names the worst category",
      max(by_cat, key=lambda c: by_cat[c]["defect_pct"])
      in s["actions"][1]["title"])


def read_csv(name):
    return list(csv.DictReader(open(
        PROJECT / "data" / "processed" / name, encoding="utf-8")))


enr = read_csv("purchase_orders_enriched.csv")
check("enriched CSV has 240 rows", len(enr) == 240)
check("enriched first row line_value = received x unit_cost",
      abs(float(enr[0]["line_value"])
          - int(enr[0]["received_qty"]) * float(enr[0]["unit_cost"]))
      < 0.01)
check("enriched on_time flags match dates throughout",
      all((int(r["on_time"]) == 1)
          == (r["actual_date"] <= r["promised_date"]) for r in enr))
check("enriched late_days match dates throughout",
      all(int(r["late_days"])
          == max(0, (d(r["actual_date"]) - d(r["promised_date"])).days)
          for r in enr))
check("enriched lead_days match dates throughout",
      all(int(r["lead_days"])
          == (d(r["actual_date"]) - d(r["order_date"])).days
          for r in enr))
scsv = read_csv("supplier_summary.csv")
check("supplier CSV has 12 rows", len(scsv) == 12)
check("supplier CSV scores match recompute",
      all(abs(float(r["score"]) - by_sup[r["supplier"]]["score"]) < 0.01
          for r in scsv))
check("supplier CSV worst row = BrightGadgets Pvt",
      scsv[-1]["supplier"] == "BrightGadgets Pvt")
ccsv = read_csv("category_summary.csv")
check("category CSV has 4 rows", len(ccsv) == 4)
check("category CSV defect % matches recompute",
      all(float(r["defect_pct"]) == by_cat[r["category"]]["defect_pct"]
          for r in ccsv))
mcsv = read_csv("monthly_summary.csv")
check("monthly CSV has 6 rows", len(mcsv) == 6)
check("monthly CSV on-time % matches recompute",
      all(float(r["on_time_pct"])
          == by_month[r["month"]]["on_time_pct"] for r in mcsv))

# ── workbook (formulas) ────────────────────────────────────────────────
wb = load_workbook(WORKBOOK)
check("sheets = Dashboard, Orders, Suppliers, By Category, "
      "Monthly Trend, Method",
      wb.sheetnames == ["Dashboard", "Orders", "Suppliers", "By Category",
                        "Monthly Trend", "Method"], str(wb.sheetnames))
odw = wb["Orders"]
check("Orders rows = 241 incl header", odw.max_row == 241,
      str(odw.max_row))
check("Orders header has 20 columns", odw.max_column == 20,
      str(odw.max_column))
check("Orders A2 = PO-0001", odw["A2"].value == "PO-0001",
      str(odw["A2"].value))
check("Orders M2 is the line-value formula",
      odw["M2"].value == "=I2*K2", str(odw["M2"].value))
check("Orders O2 is the lead-days formula",
      odw["O2"].value == "=G2-B2", str(odw["O2"].value))
check("Orders P2 is the late-days formula",
      odw["P2"].value == "=MAX(0,G2-F2)", str(odw["P2"].value))
check("Orders Q2 is the on-time IF formula",
      odw["Q2"].value == "=IF(G2<=F2,1,0)", str(odw["Q2"].value))
check("Orders R2 is the fill-rate formula",
      odw["R2"].value == "=IF(H2=0,0,I2/H2)", str(odw["R2"].value))
check("Orders S2 is the defect-rate formula",
      odw["S2"].value == "=IF(I2=0,0,J2/I2)", str(odw["S2"].value))
check("Orders T2 is the cost-variance formula",
      odw["T2"].value == "=IF(L2=0,0,K2/L2-1)", str(odw["T2"].value))
dash = wb["Dashboard"]
check("Dashboard B5 is a COUNTA formula over Orders",
      dash["B5"].value == f"=COUNTA(Orders!A2:A{total + 1})",
      str(dash["B5"].value))
check("Dashboard B7 is the on-time % formula (no literal {last})",
      dash["B7"].value == f"=SUM(Orders!Q2:Q{total + 1})/B5",
      str(dash["B7"].value))
check("Dashboard B8 is the late-POs formula",
      dash["B8"].value == f"=B5-SUM(Orders!Q2:Q{total + 1})",
      str(dash["B8"].value))
check("Dashboard B9 is the defect % formula",
      dash["B9"].value == f"=SUM(Orders!J2:J{total + 1})"
                          f"/SUM(Orders!I2:I{total + 1})",
      str(dash["B9"].value))
check("Dashboard B12 is the cost-variance formula",
      dash["B12"].value == f"=SUM(Orders!M2:M{total + 1})"
                           f"/SUM(Orders!N2:N{total + 1})-1",
      str(dash["B12"].value))
check("Dashboard B14 counts At-risk suppliers",
      dash["B14"].value == '=COUNTIF(Suppliers!L4:L15,"At risk")',
      str(dash["B14"].value))
check("Dashboard B15 is the best-supplier INDEX/MATCH",
      isinstance(dash["B15"].value, str) and
      dash["B15"].value.startswith("=INDEX(Suppliers!A4:A15,MATCH(MAX("),
      str(dash["B15"].value))
check("Dashboard B16 is the worst-supplier INDEX/MATCH",
      isinstance(dash["B16"].value, str) and
      dash["B16"].value.startswith("=INDEX(Suppliers!A4:A15,MATCH(MIN("),
      str(dash["B16"].value))
check("Dashboard B28 uses _xlfn.MAXIFS for best on-time %",
      isinstance(dash["B28"].value, str) and
      dash["B28"].value.startswith("=_xlfn.MAXIFS("),
      str(dash["B28"].value))
check("Dashboard B29 uses _xlfn.MAXIFS for worst defect %",
      isinstance(dash["B29"].value, str) and
      dash["B29"].value.startswith("=_xlfn.MAXIFS("),
      str(dash["B29"].value))
check("Dashboard has a chart", len(dash._charts) >= 1)
supw = wb["Suppliers"]
check("Suppliers rows = 16 incl header + total", supw.max_row == 16,
      str(supw.max_row))
check("Suppliers K4 is the weighted-score formula",
      isinstance(supw["K4"].value, str) and
      supw["K4"].value.startswith("=40*D4+30*(1-E4)"),
      str(supw["K4"].value))
check("Suppliers L4 is the RAG IF formula",
      supw["L4"].value == '=IF(K4>=80,"Good",IF(K4>=60,"Watch",'
                           '"At risk"))',
      str(supw["L4"].value))
check("Suppliers D4 is a SUMIFS on-time formula",
      isinstance(supw["D4"].value, str) and
      supw["D4"].value.startswith("=IF(C4=0,0,SUMIFS(Orders!$Q$"),
      str(supw["D4"].value))
check("Suppliers J4 is a SUMIFS spend formula",
      isinstance(supw["J4"].value, str) and
      supw["J4"].value.startswith("=SUMIFS(Orders!$M$"),
      str(supw["J4"].value))
check("Suppliers total row C16 sums POs",
      supw["C16"].value == "=SUM(C4:C15)", str(supw["C16"].value))
catw = wb["By Category"]
check("By Category B4 is a COUNTIFS over Orders category",
      isinstance(catw["B4"].value, str) and
      catw["B4"].value.startswith("=COUNTIFS(Orders!$E$"),
      str(catw["B4"].value))
check("By Category total row uses SUM",
      catw["B8"].value == "=SUM(B4:B7)", str(catw["B8"].value))
mow = wb["Monthly Trend"]
check("Monthly B4 is a COUNTIFS over Orders month",
      isinstance(mow["B4"].value, str) and
      mow["B4"].value.startswith("=COUNTIFS(Orders!$C$"),
      str(mow["B4"].value))
check("Monthly total row uses SUM",
      mow["B10"].value == "=SUM(B4:B9)", str(mow["B10"].value))
check("Method sheet mentions _xlfn.",
      any("_xlfn." in (wb["Method"].cell(row=r, column=2).value or "")
          for r in range(3, 12)))
check("Method sheet states the 40/30/15/15 weights",
      any("40 x on-time" in (wb["Method"].cell(row=r, column=2).value
                             or "")
          for r in range(3, 12)))
# no literal {last} / unexpanded placeholder in any formula
bad = []
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("=") \
                    and "{" in cell.value:
                bad.append(f"{ws.title}!{cell.coordinate}={cell.value}")
check("no formula contains an unexpanded {placeholder}",
      not bad, "; ".join(bad[:3]))

# ── regression: nothing sample-specific hardcoded downstream ──────────
# analyze / build_workbook / build_report must read supplier, category
# and month names from the file, so a real client's export (different
# names, different months) runs unchanged. The sample names belong in
# generate_data.py and in these checks only.
_downstream = ""
for _name in ("analyze.py", "build_workbook.py", "build_report.py"):
    _downstream += (PROJECT / "src" / _name).read_text(encoding="utf-8")
check("downstream scripts hardcode no sample supplier/category names",
      not any(name in _downstream for name in SUPPLIERS + CATEGORIES))
check("Orders derived-column formulas present on every row",
      all(odw.cell(row=r, column=13).value == f"=I{r}*K{r}"
          and odw.cell(row=r, column=17).value == f"=IF(G{r}<=F{r},1,0)"
          and odw.cell(row=r, column=20).value
          == f"=IF(L{r}=0,0,K{r}/L{r}-1)"
          for r in range(2, total + 2)))
check("Suppliers score + rating formulas present on every row",
      all(isinstance(supw.cell(row=r, column=11).value, str)
          and supw.cell(row=r, column=11).value.startswith(
              f"=40*D{r}+30*(1-E{r})")
          and supw.cell(row=r, column=12).value
          == f'=IF(K{r}>=80,"Good",IF(K{r}>=60,"Watch","At risk"))'
          for r in range(4, 4 + len(SUPPLIERS))))
check("Category + Monthly formulas present on every row",
      all(isinstance(ws.cell(row=r, column=c).value, str)
          and ws.cell(row=r, column=c).value.startswith("=")
          for ws, nrows in ((catw, len(CATEGORIES)),
                            (mow, len(MONTHS)))
          for r in range(4, 4 + nrows) for c in range(2, 11)))

# ── LibreOffice recalculated values ────────────────────────────────────
if RECALC.exists():
    wb2 = load_workbook(RECALC, data_only=True)
    d2 = wb2["Dashboard"]
    check("recalc Dashboard total POs = 240",
          d2["B5"].value == 240, str(d2["B5"].value))
    check("recalc Dashboard spend matches recompute",
          abs(d2["B6"].value - ov["line_value"]) < 0.01,
          str(d2["B6"].value))
    check("recalc Dashboard on-time % matches recompute",
          abs(d2["B7"].value - ov["on_time_pct"] / 100) < 0.0005,
          str(d2["B7"].value))
    check("recalc Dashboard late POs matches recompute",
          d2["B8"].value == ov["late_pos"], str(d2["B8"].value))
    check("recalc Dashboard defect % matches recompute",
          abs(d2["B9"].value - ov["defect_pct"] / 100) < 0.0005,
          str(d2["B9"].value))
    check("recalc Dashboard fill % matches recompute",
          abs(d2["B10"].value - ov["fill_pct"] / 100) < 0.0005,
          str(d2["B10"].value))
    check("recalc Dashboard avg lead matches recompute",
          abs(d2["B11"].value - ov["avg_lead_days"]) < 0.01,
          str(d2["B11"].value))
    check("recalc Dashboard cost variance matches recompute",
          abs(d2["B12"].value - ov["cost_var_pct"] / 100) < 0.0005,
          str(d2["B12"].value))
    check("recalc Dashboard excess cost matches recompute",
          abs(d2["B13"].value
              - (ov["line_value"] - ov["quoted_value"])) < 0.01,
          str(d2["B13"].value))
    check("recalc Dashboard At-risk count = 1",
          d2["B14"].value == 1, str(d2["B14"].value))
    check("recalc Dashboard best supplier = Faisalabad Textile Mills",
          d2["B15"].value == "Faisalabad Textile Mills",
          str(d2["B15"].value))
    check("recalc Dashboard best score matches recompute",
          abs(d2["C15"].value - by_sup[best]["score"]) < 0.02,
          str(d2["C15"].value))
    check("recalc Dashboard worst supplier = BrightGadgets Pvt",
          d2["B16"].value == "BrightGadgets Pvt", str(d2["B16"].value))
    check("recalc Dashboard worst score matches recompute",
          abs(d2["C16"].value - by_sup[worst]["score"]) < 0.02,
          str(d2["C16"].value))
    check("recalc best on-time % = 100%",
          abs(d2["B28"].value - 1.0) < 0.0005, str(d2["B28"].value))
    check("recalc best on-time supplier = Faisalabad Textile Mills",
          d2["C28"].value == "Faisalabad Textile Mills",
          str(d2["C28"].value))
    check("recalc worst defect % matches recompute",
          abs(d2["B29"].value
              - by_sup[worst]["defect_pct"] / 100) < 0.0005,
          str(d2["B29"].value))
    check("recalc worst defect supplier = BrightGadgets Pvt",
          d2["C29"].value == "BrightGadgets Pvt", str(d2["C29"].value))
    check("recalc monthly Jan on-time % matches recompute",
          abs(d2["C20"].value - by_month["2026-01"]["on_time_pct"] / 100)
          < 0.0005, str(d2["C20"].value))
    check("recalc monthly Jun on-time % matches recompute",
          abs(d2["C25"].value - by_month["2026-06"]["on_time_pct"] / 100)
          < 0.0005, str(d2["C25"].value))
    check("recalc monthly TOTAL POs = 240",
          d2["B26"].value == 240, str(d2["B26"].value))
    check("recalc monthly TOTAL spend matches recompute",
          abs(d2["F26"].value - ov["line_value"]) < 0.01,
          str(d2["F26"].value))
    s2 = wb2["Suppliers"]
    for name in SUPPLIERS:
        row = next(r for r in range(4, 16)
                   if s2.cell(row=r, column=1).value == name)
        v = by_sup[name]
        check(f"recalc Suppliers {name}: score matches",
              abs(s2.cell(row=row, column=11).value - v["score"]) < 0.02,
              str(s2.cell(row=row, column=11).value))
        check(f"recalc Suppliers {name}: on-time % matches",
              abs(s2.cell(row=row, column=4).value
                  - v["on_time_pct"] / 100) < 0.0005,
              str(s2.cell(row=row, column=4).value))
        check(f"recalc Suppliers {name}: rating matches",
              s2.cell(row=row, column=12).value == v["rating"],
              str(s2.cell(row=row, column=12).value))
    check("recalc Suppliers TOTAL POs = 240",
          s2["C16"].value == 240, str(s2["C16"].value))
    check("recalc Suppliers TOTAL spend matches recompute",
          abs(s2["J16"].value - ov["line_value"]) < 0.01,
          str(s2["J16"].value))
    c2 = wb2["By Category"]
    check("recalc Category TOTAL POs = 240",
          c2["B8"].value == 240, str(c2["B8"].value))
    elec_row = next(r for r in range(4, 8)
                    if c2.cell(row=r, column=1).value == "Electronics")
    check("recalc Electronics defect % matches recompute",
          abs(c2.cell(row=elec_row, column=4).value
              - by_cat["Electronics"]["defect_pct"] / 100) < 0.0005,
          str(c2.cell(row=elec_row, column=4).value))
    m2 = wb2["Monthly Trend"]
    check("recalc Monthly TOTAL POs = 240",
          m2["B10"].value == 240, str(m2["B10"].value))
    check("recalc Monthly TOTAL spend matches recompute",
          abs(m2["I10"].value - ov["line_value"]) < 0.01,
          str(m2["I10"].value))
    o2 = wb2["Orders"]
    check("recalc Orders on-time flags sum to on-time POs",
          sum(o2.cell(row=r, column=17).value or 0 for r in range(2, 242))
          == ov["on_time_pos"])
    check("recalc Orders line values sum to total spend",
          abs(sum(o2.cell(row=r, column=13).value or 0
                  for r in range(2, 242)) - ov["line_value"]) < 0.01)
    errors = []
    for ws in wb2.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("#"):
                    errors.append(f"{ws.title}!{cell.coordinate}={cell.value}")
    check("recalc workbook has no error values (#NAME?, #VALUE!, ...)",
          not errors, "; ".join(errors[:5]))
else:
    print(f"  NOTE: no LibreOffice recalc copy found at {RECALC} — "
          "recalc checks skipped (run `python3 src/recalc.py` first)")

# ── PDF ────────────────────────────────────────────────────────────────
check("supplier_report.pdf exists", PDF.exists())
if PDF.exists():
    try:
        info = subprocess.run(["pdfinfo", str(PDF)], capture_output=True,
                              text=True)
        pages = re.search(r"Pages:\s+(\d+)", info.stdout)
        check("PDF has exactly 2 pages",
              pages is not None and int(pages.group(1)) == 2,
              info.stdout.splitlines()[0] if info.stdout
              else "pdfinfo failed")
        text = subprocess.run(["pdftotext", str(PDF), "-"],
                              capture_output=True, text=True).stdout
    except FileNotFoundError:
        check("PDF has exactly 2 pages", False,
              "pdfinfo/pdftotext not installed (poppler-utils)")
        text = ""
    check("PDF text contains total POs", "240" in text)
    check("PDF text contains best supplier",
          "Faisalabad Textile Mills" in text)
    check("PDF text contains worst supplier", "BrightGadgets Pvt" in text)
    check("PDF text contains At risk", "At risk" in text)

print(f"\n{len(ran) - len(fails)}/{len(ran)} checks passed")
if fails:
    print("FAILURES:", fails)
    sys.exit(1)
