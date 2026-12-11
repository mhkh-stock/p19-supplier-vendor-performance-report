#!/usr/bin/env python3
"""P19 — build the deliverable workbook for CityMart (SAMPLE):

  Dashboard              — KPIs + monthly on-time trend, all live
                           formulas over Orders; best on-time % and
                           worst defect % via MAXIFS (written with the
                           _xlfn. prefix so LibreOffice and Excel
                           calculate them)
  Suppliers              — supplier scorecard (one row per supplier
                           in the file): on-time %, defect %, fill %,
                           lead/late days, cost variance, spend,
                           weighted overall score + RAG rating, all
                           live SUMIFS / COUNTIFS / AVERAGEIFS over
                           Orders
  By Category            — one row per category in the file, live
                           formulas over Orders
  Monthly Trend          — one row per month in the file, live
                           formulas over Orders
  Orders                 — all POs (values for the source columns,
                           live formulas for line value, lead/late
                           days, on-time flag, fill/defect/cost rates)
  Method                 — how to read it, the score weights and their
                           limits, how to re-verify

    python3 src/build_workbook.py
"""
import csv
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

PROJECT = Path(__file__).resolve().parent.parent
RAW = PROJECT / "data" / "raw"
OUT = PROJECT / "outputs" / "supplier_performance_report_SAMPLE.xlsx"

# Supplier, category and month lists are read from the purchase-order
# file itself (see main), never hardcoded: the same script must run
# unchanged on a real client's export with different suppliers,
# categories and months.
HDR_FILL = PatternFill("solid", fgColor="1F4E79")
HDR_FONT = Font(bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(bold=True, size=14, color="1F4E79")
COUNT_FMT = "#,##0"
PKR_FMT = "#,##0"
PCT_FMT = "0.00%"
AVG_FMT = "0.00"


def style_header(ws, ncols, row=1):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT


def main():
    raw_path = RAW / "purchase_orders_SAMPLE.csv"
    if not raw_path.exists():
        print(f"purchase-order file not found: {raw_path}")
        sys.exit(1)
    raw = list(csv.DictReader(open(raw_path, encoding="utf-8")))
    if not raw:
        print(f"no purchase orders in {raw_path} — nothing to build")
        sys.exit(1)
    suppliers = sorted({r["supplier"] for r in raw})
    categories = sorted({r["category"] for r in raw})
    months = sorted({r["month"] for r in raw})
    start = min(r["order_date"] for r in raw)
    end = max(r["order_date"] for r in raw)
    days = (date.fromisoformat(end) - date.fromisoformat(start)).days + 1
    sup_last = 3 + len(suppliers)  # last supplier row on Suppliers
    n = len(raw)
    last = n + 1  # last data row on Orders (row 1 = header)

    wb = Workbook()

    # ── Orders (values for source columns, formulas for derived) ──────
    od = wb.active
    od.title = "Orders"
    od.append(["po_id", "order_date", "month", "supplier", "category",
               "promised_date", "actual_date", "ordered_qty",
               "received_qty", "defective_qty", "unit_cost",
               "quoted_unit_cost", "line_value", "quoted_value",
               "lead_days", "late_days", "on_time", "fill_rate",
               "defect_rate", "cost_var"])
    for r in raw:
        od.append([r["po_id"], r["order_date"], r["month"], r["supplier"],
                   r["category"], r["promised_date"], r["actual_date"],
                   int(r["ordered_qty"]), int(r["received_qty"]),
                   int(r["defective_qty"]), float(r["unit_cost"]),
                   float(r["quoted_unit_cost"])])
    for i in range(2, last + 1):
        od.cell(row=i, column=13).value = f"=I{i}*K{i}"        # line value
        od.cell(row=i, column=14).value = f"=I{i}*L{i}"        # quoted value
        od.cell(row=i, column=15).value = f"=G{i}-B{i}"        # lead days
        od.cell(row=i, column=16).value = f"=MAX(0,G{i}-F{i})"  # late days
        od.cell(row=i, column=17).value = f"=IF(G{i}<=F{i},1,0)"  # on-time flag
        od.cell(row=i, column=18).value = f"=IF(H{i}=0,0,I{i}/H{i})"
        od.cell(row=i, column=19).value = f"=IF(I{i}=0,0,J{i}/I{i})"
        od.cell(row=i, column=20).value = f"=IF(L{i}=0,0,K{i}/L{i}-1)"
    style_header(od, 20)
    od.freeze_panes = "A2"
    widths = {"A": 10, "B": 12, "C": 9, "D": 30, "E": 15, "F": 13,
              "G": 13, "H": 12, "I": 12, "J": 12, "K": 11, "L": 15,
              "M": 14, "N": 14, "O": 10, "P": 10, "Q": 9, "R": 10,
              "S": 11, "T": 10}
    for col, w in widths.items():
        od.column_dimensions[col].width = w
    for r in range(2, last + 1):
        for col in (8, 9, 10):
            od.cell(row=r, column=col).number_format = COUNT_FMT
        for col in (11, 12, 13, 14):
            od.cell(row=r, column=col).number_format = PKR_FMT
        for col in (15, 16):
            od.cell(row=r, column=col).number_format = COUNT_FMT
        for col in (18, 19, 20):
            od.cell(row=r, column=col).number_format = PCT_FMT

    # ── Suppliers scorecard ────────────────────────────────────────────
    sup = wb.create_sheet("Suppliers", 1)
    sup["A1"] = ("Supplier scorecard — CityMart (SAMPLE) · overall score "
                 "= 40 x on-time % + 30 x (1 - defect %) + 15 x cost "
                 "score + 15 x lead score")
    sup["A1"].font = TITLE_FONT
    sup.merge_cells("A1:L1")
    headers = ["Supplier", "Category", "POs", "On-time %", "Defect %",
               "Fill %", "Avg lead (days)", "Avg late (days)",
               "Cost var %", "Spend (PKR)", "Overall score", "Rating"]
    for c, h in enumerate(headers, start=1):
        sup.cell(row=3, column=c, value=h)
    style_header(sup, 12, row=3)
    sup.freeze_panes = "A4"
    for i, name in enumerate(suppliers):
        r = 4 + i
        sup.cell(row=r, column=1, value=name)
        # category is a value (from the raw file, one per supplier)
        sup.cell(row=r, column=2, value=next(
            x["category"] for x in raw if x["supplier"] == name))
        sup.cell(row=r, column=3).value = (
            f"=COUNTIF(Orders!$D$2:$D${last},$A{r})")
        sup.cell(row=r, column=4).value = (
            f"=IF(C{r}=0,0,SUMIFS(Orders!$Q$2:$Q${last},"
            f"Orders!$D$2:$D${last},$A{r})/C{r})")
        sup.cell(row=r, column=4).number_format = PCT_FMT
        sup.cell(row=r, column=5).value = (
            f"=IF(SUMIFS(Orders!$I$2:$I${last},Orders!$D$2:$D${last},"
            f"$A{r})=0,0,SUMIFS(Orders!$J$2:$J${last},"
            f"Orders!$D$2:$D${last},$A{r})/SUMIFS(Orders!$I$2:$I${last},"
            f"Orders!$D$2:$D${last},$A{r}))")
        sup.cell(row=r, column=5).number_format = PCT_FMT
        sup.cell(row=r, column=6).value = (
            f"=IF(SUMIFS(Orders!$H$2:$H${last},Orders!$D$2:$D${last},"
            f"$A{r})=0,0,SUMIFS(Orders!$I$2:$I${last},"
            f"Orders!$D$2:$D${last},$A{r})/SUMIFS(Orders!$H$2:$H${last},"
            f"Orders!$D$2:$D${last},$A{r}))")
        sup.cell(row=r, column=6).number_format = PCT_FMT
        sup.cell(row=r, column=7).value = (
            f"=AVERAGEIFS(Orders!$O$2:$O${last},"
            f"Orders!$D$2:$D${last},$A{r})")
        sup.cell(row=r, column=7).number_format = AVG_FMT
        sup.cell(row=r, column=8).value = (
            f"=AVERAGEIFS(Orders!$P$2:$P${last},"
            f"Orders!$D$2:$D${last},$A{r})")
        sup.cell(row=r, column=8).number_format = AVG_FMT
        sup.cell(row=r, column=9).value = (
            f"=IF(SUMIFS(Orders!$N$2:$N${last},Orders!$D$2:$D${last},"
            f"$A{r})=0,0,SUMIFS(Orders!$M$2:$M${last},"
            f"Orders!$D$2:$D${last},$A{r})/SUMIFS(Orders!$N$2:$N${last},"
            f"Orders!$D$2:$D${last},$A{r})-1)")
        sup.cell(row=r, column=9).number_format = PCT_FMT
        sup.cell(row=r, column=10).value = (
            f"=SUMIFS(Orders!$M$2:$M${last},Orders!$D$2:$D${last},$A{r})")
        sup.cell(row=r, column=10).number_format = PKR_FMT
        sup.cell(row=r, column=11).value = (
            f"=40*D{r}+30*(1-E{r})+15*MAX(0,MIN(1,1-MAX(I{r},0)/0.05))"
            f"+15*MAX(0,MIN(1,1-H{r}/5))")
        sup.cell(row=r, column=11).number_format = AVG_FMT
        sup.cell(row=r, column=12).value = (
            f'=IF(K{r}>=80,"Good",IF(K{r}>=60,"Watch","At risk"))')
    t = 4 + len(suppliers)  # total row, below the supplier rows
    sup.cell(row=t, column=1, value="TOTAL (all suppliers)").font = Font(
        bold=True)
    sup.cell(row=t, column=3).value = f"=SUM(C4:C{t-1})"
    sup.cell(row=t, column=4).value = f"=SUM(Orders!Q2:Q{last})/C{t}"
    sup.cell(row=t, column=4).number_format = PCT_FMT
    sup.cell(row=t, column=5).value = (
        f"=SUM(Orders!J2:J{last})/SUM(Orders!I2:I{last})")
    sup.cell(row=t, column=5).number_format = PCT_FMT
    sup.cell(row=t, column=6).value = (
        f"=SUM(Orders!I2:I{last})/SUM(Orders!H2:H{last})")
    sup.cell(row=t, column=6).number_format = PCT_FMT
    sup.cell(row=t, column=7).value = f"=AVERAGE(Orders!O2:O{last})"
    sup.cell(row=t, column=7).number_format = AVG_FMT
    sup.cell(row=t, column=8).value = f"=AVERAGE(Orders!P2:P{last})"
    sup.cell(row=t, column=8).number_format = AVG_FMT
    sup.cell(row=t, column=9).value = (
        f"=SUM(Orders!M2:M{last})/SUM(Orders!N2:N{last})-1")
    sup.cell(row=t, column=9).number_format = PCT_FMT
    sup.cell(row=t, column=10).value = f"=SUM(Orders!M2:M{last})"
    sup.cell(row=t, column=10).number_format = PKR_FMT
    sup.cell(row=t, column=11).value = (
        f"=40*D{t}+30*(1-E{t})+15*MAX(0,MIN(1,1-MAX(I{t},0)/0.05))"
        f"+15*MAX(0,MIN(1,1-H{t}/5))")
    sup.cell(row=t, column=11).number_format = AVG_FMT
    sup.cell(row=t, column=12).value = (
        f'=IF(K{t}>=80,"Good",IF(K{t}>=60,"Watch","At risk"))')
    for col, w in zip("ABCDEFGHIJKL",
                      [30, 15, 7, 11, 10, 9, 14, 13, 11, 14, 13, 10]):
        sup.column_dimensions[col].width = w

    # ── Dashboard ──────────────────────────────────────────────────────
    dash = wb.create_sheet("Dashboard", 0)
    dash["A1"] = "Supplier / Vendor Performance — CityMart (SAMPLE)"
    dash["A1"].font = TITLE_FONT
    dash["A2"] = (f"{len(months)} months, {start} → {end} · every number "
                  "below is a live formula over the Orders sheet — change the "
                  "data and the report rebuilds itself. Overall score = "
                  "40 x on-time % + 30 x (1 - defect %) + 15 x cost "
                  "score + 15 x lead score; see the Method sheet.")
    dash["A2"].font = Font(italic=True, size=10, color="595959")
    dash["A4"] = "Key metrics"
    dash["A4"].font = Font(bold=True, size=12, color="1F4E79")
    kpis = [
        ("Total purchase orders", f"=COUNTA(Orders!A2:A{last})", COUNT_FMT),
        ("Total spend (PKR)", f"=SUM(Orders!M2:M{last})", PKR_FMT),
        ("On-time delivery %", f"=SUM(Orders!Q2:Q{last})/B5", PCT_FMT),
        ("Late purchase orders", f"=B5-SUM(Orders!Q2:Q{last})", COUNT_FMT),
        ("Defect rate %",
         f"=SUM(Orders!J2:J{last})/SUM(Orders!I2:I{last})", PCT_FMT),
        ("Fill rate %",
         f"=SUM(Orders!I2:I{last})/SUM(Orders!H2:H{last})", PCT_FMT),
        ("Average lead time (days)", f"=AVERAGE(Orders!O2:O{last})",
         AVG_FMT),
        ("Cost variance vs quote %",
         f"=SUM(Orders!M2:M{last})/SUM(Orders!N2:N{last})-1", PCT_FMT),
        ("Excess cost vs quote (PKR)",
         f"=SUM(Orders!M2:M{last})-SUM(Orders!N2:N{last})", PKR_FMT),
        ("Suppliers rated At risk",
         f'=COUNTIF(Suppliers!L4:L{sup_last},"At risk")', COUNT_FMT),
        ("Best supplier (score)",
         f'=INDEX(Suppliers!A4:A{sup_last},'
         f'MATCH(MAX(Suppliers!K4:K{sup_last}),'
         f'Suppliers!K4:K{sup_last},0))', None),
        ("Worst supplier (score)",
         f'=INDEX(Suppliers!A4:A{sup_last},'
         f'MATCH(MIN(Suppliers!K4:K{sup_last}),'
         f'Suppliers!K4:K{sup_last},0))', None),
    ]
    for i, (label, formula, fmt) in enumerate(kpis):
        r = 5 + i
        dash.cell(row=r, column=1, value=label)
        c = dash.cell(row=r, column=2, value=formula)
        if fmt:
            c.number_format = fmt
        c.font = Font(bold=True)
    # KPI rows: 5 total POs, 6 spend, 7 on-time %, 8 late POs,
    # 9 defect %, 10 fill %, 11 avg lead, 12 cost var %,
    # 13 excess cost, 14 at-risk count, 15 best supplier,
    # 16 worst supplier
    dash.cell(row=15, column=3).value = f"=MAX(Suppliers!K4:K{sup_last})"
    dash.cell(row=15, column=3).number_format = AVG_FMT
    dash.cell(row=16, column=3).value = f"=MIN(Suppliers!K4:K{sup_last})"
    dash.cell(row=16, column=3).number_format = AVG_FMT
    dash.column_dimensions["A"].width = 30
    dash.column_dimensions["B"].width = 30
    dash.column_dimensions["C"].width = 14
    dash["C7"] = "Share of POs delivered on or before the promised date."
    dash["C9"] = "Defective units / received units."
    dash["C12"] = "Paid vs quoted, weighted by received value."
    dash["C14"] = "Score below 60 (see Suppliers sheet)."

    tr = 18  # monthly trend title row
    dash.cell(row=tr, column=1, value="Monthly trend").font = Font(
        bold=True, size=12, color="1F4E79")
    headers = ["Month", "POs", "On-time %", "Defect %", "Fill %",
               "Spend (PKR)", "Avg lead (d)", "Cost var %"]
    for c, h in enumerate(headers, start=1):
        dash.cell(row=tr + 1, column=c, value=h)
    style_header(dash, 8, row=tr + 1)
    for i, m in enumerate(months):
        r = tr + 2 + i  # rows 20..25
        dash.cell(row=r, column=1, value=m)
        dash.cell(row=r, column=2).value = (
            f"=COUNTIFS(Orders!$C$2:$C${last},$A{r})")
        dash.cell(row=r, column=3).value = (
            f"=IF(B{r}=0,0,SUMIFS(Orders!$Q$2:$Q${last},"
            f"Orders!$C$2:$C${last},$A{r})/B{r})")
        dash.cell(row=r, column=3).number_format = PCT_FMT
        dash.cell(row=r, column=4).value = (
            f"=IF(SUMIFS(Orders!$I$2:$I${last},Orders!$C$2:$C${last},"
            f"$A{r})=0,0,SUMIFS(Orders!$J$2:$J${last},"
            f"Orders!$C$2:$C${last},$A{r})/SUMIFS(Orders!$I$2:$I${last},"
            f"Orders!$C$2:$C${last},$A{r}))")
        dash.cell(row=r, column=4).number_format = PCT_FMT
        dash.cell(row=r, column=5).value = (
            f"=IF(SUMIFS(Orders!$H$2:$H${last},Orders!$C$2:$C${last},"
            f"$A{r})=0,0,SUMIFS(Orders!$I$2:$I${last},"
            f"Orders!$C$2:$C${last},$A{r})/SUMIFS(Orders!$H$2:$H${last},"
            f"Orders!$C$2:$C${last},$A{r}))")
        dash.cell(row=r, column=5).number_format = PCT_FMT
        dash.cell(row=r, column=6).value = (
            f"=SUMIFS(Orders!$M$2:$M${last},Orders!$C$2:$C${last},$A{r})")
        dash.cell(row=r, column=6).number_format = PKR_FMT
        dash.cell(row=r, column=7).value = (
            f"=AVERAGEIFS(Orders!$O$2:$O${last},"
            f"Orders!$C$2:$C${last},$A{r})")
        dash.cell(row=r, column=7).number_format = AVG_FMT
        dash.cell(row=r, column=8).value = (
            f"=IF(SUMIFS(Orders!$N$2:$N${last},Orders!$C$2:$C${last},"
            f"$A{r})=0,0,SUMIFS(Orders!$M$2:$M${last},"
            f"Orders!$C$2:$C${last},$A{r})/SUMIFS(Orders!$N$2:$N${last},"
            f"Orders!$C$2:$C${last},$A{r})-1)")
        dash.cell(row=r, column=8).number_format = PCT_FMT
    t = tr + 2 + len(months)  # monthly total row
    dash.cell(row=t, column=1,
              value=f"TOTAL ({len(months)} months)").font = Font(bold=True)
    dash.cell(row=t, column=2).value = f"=SUM(B{tr+2}:B{t-1})"
    dash.cell(row=t, column=3).value = f"=SUM(Orders!Q2:Q{last})/B{t}"
    dash.cell(row=t, column=3).number_format = PCT_FMT
    dash.cell(row=t, column=4).value = (
        f"=SUM(Orders!J2:J{last})/SUM(Orders!I2:I{last})")
    dash.cell(row=t, column=4).number_format = PCT_FMT
    dash.cell(row=t, column=5).value = (
        f"=SUM(Orders!I2:I{last})/SUM(Orders!H2:H{last})")
    dash.cell(row=t, column=5).number_format = PCT_FMT
    dash.cell(row=t, column=6).value = f"=SUM(Orders!M2:M{last})"
    dash.cell(row=t, column=6).number_format = PKR_FMT
    dash.cell(row=t, column=7).value = f"=AVERAGE(Orders!O2:O{last})"
    dash.cell(row=t, column=7).number_format = AVG_FMT
    dash.cell(row=t, column=8).value = (
        f"=SUM(Orders!M2:M{last})/SUM(Orders!N2:N{last})-1")
    dash.cell(row=t, column=8).number_format = PCT_FMT

    # best on-time % / worst defect % via MAXIFS (suppliers, 10+ POs)
    bw = t + 2  # row 28
    dash.cell(row=bw, column=1,
             value="Best on-time % (10+ POs)").font = Font(bold=True)
    dash.cell(row=bw, column=2).value = (
        f'=_xlfn.MAXIFS(Suppliers!$D$4:$D${sup_last},'
        f'Suppliers!$C$4:$C${sup_last},">=10")')
    dash.cell(row=bw, column=2).number_format = PCT_FMT
    dash.cell(row=bw, column=3).value = (
        f"=INDEX(Suppliers!$A$4:$A${sup_last},"
        f"MATCH(B{bw},Suppliers!$D$4:$D${sup_last},0))")
    dash.cell(row=bw + 1, column=1,
             value="Worst defect % (10+ POs)").font = Font(bold=True)
    dash.cell(row=bw + 1, column=2).value = (
        f'=_xlfn.MAXIFS(Suppliers!$E$4:$E${sup_last},'
        f'Suppliers!$C$4:$C${sup_last},">=10")')
    dash.cell(row=bw + 1, column=2).number_format = PCT_FMT
    dash.cell(row=bw + 1, column=3).value = (
        f"=INDEX(Suppliers!$A$4:$A${sup_last},"
        f"MATCH(B{bw + 1},Suppliers!$E$4:$E${sup_last},0))")
    # widths serve both blocks on this sheet: column A/B hold the KPI
    # labels and values above and the monthly table below, so they
    # stay wide enough for the longest KPI label / supplier name
    for col, w in zip("ABCDEFGH", [30, 28, 16, 12, 10, 15, 12, 11]):
        dash.column_dimensions[col].width = w

    chart = BarChart()
    chart.type = "col"
    chart.title = "On-time delivery % by month"
    chart.y_axis.title = "% on time"
    chart.x_axis.title = "Month"
    chart.data = Reference(dash, min_col=3, min_row=tr + 1, max_row=t - 1)
    chart.categories = Reference(dash, min_col=1, min_row=tr + 2,
                                 max_row=t - 1)
    chart.height, chart.width = 7.5, 15
    dash.add_chart(chart, f"A{bw + 3}")

    # ── shared summary-sheet builder (category / month) ───────────────
    def summary_sheet(name, title, labels, key_col, key_letter, nrows):
        ws = wb.create_sheet(name)
        ws["A1"] = title
        ws["A1"].font = TITLE_FONT
        for c, h in enumerate(["Label", "POs", "On-time %", "Defect %",
                               "Fill %", "Avg lead (days)",
                               "Avg late (days)", "Cost var %",
                               "Spend (PKR)", "Overall score"], start=1):
            ws.cell(row=3, column=c, value=h)
        style_header(ws, 10, row=3)
        ws.freeze_panes = "A4"
        for i, label in enumerate(labels):
            r = 4 + i
            ws.cell(row=r, column=1, value=label)
            ws.cell(row=r, column=2).value = (
                f"=COUNTIFS(Orders!${key_letter}$2:${key_letter}${last},"
                f"$A{r})")
            ws.cell(row=r, column=3).value = (
                f"=IF(B{r}=0,0,SUMIFS(Orders!$Q$2:$Q${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})/B{r})")
            ws.cell(row=r, column=3).number_format = PCT_FMT
            ws.cell(row=r, column=4).value = (
                f"=IF(SUMIFS(Orders!$I$2:$I${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})=0,0,"
                f"SUMIFS(Orders!$J$2:$J${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})/"
                f"SUMIFS(Orders!$I$2:$I${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r}))")
            ws.cell(row=r, column=4).number_format = PCT_FMT
            ws.cell(row=r, column=5).value = (
                f"=IF(SUMIFS(Orders!$H$2:$H${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})=0,0,"
                f"SUMIFS(Orders!$I$2:$I${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})/"
                f"SUMIFS(Orders!$H$2:$H${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r}))")
            ws.cell(row=r, column=5).number_format = PCT_FMT
            ws.cell(row=r, column=6).value = (
                f"=AVERAGEIFS(Orders!$O$2:$O${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})")
            ws.cell(row=r, column=6).number_format = AVG_FMT
            ws.cell(row=r, column=7).value = (
                f"=AVERAGEIFS(Orders!$P$2:$P${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})")
            ws.cell(row=r, column=7).number_format = AVG_FMT
            ws.cell(row=r, column=8).value = (
                f"=IF(SUMIFS(Orders!$N$2:$N${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})=0,0,"
                f"SUMIFS(Orders!$M$2:$M${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})/"
                f"SUMIFS(Orders!$N$2:$N${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})-1)")
            ws.cell(row=r, column=8).number_format = PCT_FMT
            ws.cell(row=r, column=9).value = (
                f"=SUMIFS(Orders!$M$2:$M${last},"
                f"Orders!${key_letter}$2:${key_letter}${last},$A{r})")
            ws.cell(row=r, column=9).number_format = PKR_FMT
            ws.cell(row=r, column=10).value = (
                f"=40*C{r}+30*(1-D{r})+15*MAX(0,MIN(1,1-MAX(H{r},0)/0.05))"
                f"+15*MAX(0,MIN(1,1-G{r}/5))")
            ws.cell(row=r, column=10).number_format = AVG_FMT
        t = 4 + nrows  # total row
        ws.cell(row=t, column=1, value="TOTAL").font = Font(bold=True)
        ws.cell(row=t, column=2).value = f"=SUM(B4:B{t-1})"
        ws.cell(row=t, column=3).value = f"=SUM(Orders!Q2:Q{last})/B{t}"
        ws.cell(row=t, column=3).number_format = PCT_FMT
        ws.cell(row=t, column=4).value = (
            f"=SUM(Orders!J2:J{last})/SUM(Orders!I2:I{last})")
        ws.cell(row=t, column=4).number_format = PCT_FMT
        ws.cell(row=t, column=5).value = (
            f"=SUM(Orders!I2:I{last})/SUM(Orders!H2:H{last})")
        ws.cell(row=t, column=5).number_format = PCT_FMT
        ws.cell(row=t, column=6).value = f"=AVERAGE(Orders!O2:O{last})"
        ws.cell(row=t, column=6).number_format = AVG_FMT
        ws.cell(row=t, column=7).value = f"=AVERAGE(Orders!P2:P{last})"
        ws.cell(row=t, column=7).number_format = AVG_FMT
        ws.cell(row=t, column=8).value = (
            f"=SUM(Orders!M2:M{last})/SUM(Orders!N2:N{last})-1")
        ws.cell(row=t, column=8).number_format = PCT_FMT
        ws.cell(row=t, column=9).value = f"=SUM(Orders!M2:M{last})"
        ws.cell(row=t, column=9).number_format = PKR_FMT
        ws.cell(row=t, column=10).value = (
            f"=40*C{t}+30*(1-D{t})+15*MAX(0,MIN(1,1-MAX(H{t},0)/0.05))"
            f"+15*MAX(0,MIN(1,1-G{t}/5))")
        ws.cell(row=t, column=10).number_format = AVG_FMT
        for col, w in zip("ABCDEFGHIJ",
                          [22, 8, 11, 10, 9, 14, 13, 11, 14, 13]):
            ws.column_dimensions[col].width = w
        return ws

    summary_sheet("By Category",
                  "Performance by product category — live formulas over "
                  "Orders",
                  categories, "category", "E", len(categories))
    summary_sheet("Monthly Trend",
                  "Monthly performance — live formulas over Orders",
                  months, "month", "C", len(months))

    # ── Method ─────────────────────────────────────────────────────────
    m = wb.create_sheet("Method")
    m["A1"] = "How this report is built"
    m["A1"].font = TITLE_FONT
    lines = [
        ("What this is", "A supplier / vendor performance report for "
         f"CityMart, a fictional Pakistani retail buyer. {len(months)} "
         f"months, {start} → {end}, {days} days, {n} purchase orders, "
         f"{len(suppliers)} suppliers, {len(categories)} categories."),
        ("Data", f"SAMPLE: {n:,} purchase orders. Generated by "
         "src/generate_data.py (seed 20261115). Demo data, never claimed "
         "as real client work. Each supplier was given a fixed behaviour "
         "profile (on-time probability, defect rate, fill rate, lead "
         "time, cost bias) so the scorecard has a real best and worst "
         "supplier to find."),
        ("Definitions", "On-time = actual delivery date on or before "
         "the promised date. Lead time = actual date - order date "
         "(days). Late days = max(0, actual - promised). Fill rate = "
         "received / ordered. Defect rate = defective / received. Cost "
         "variance = unit cost / quoted unit cost - 1, weighted by "
         "received value. Spend = received qty x unit cost."),
        ("The score", "Overall score (0-100) = 40 x on-time % + 30 x "
         "(1 - defect %) + 15 x cost score + 15 x lead score. Cost "
         "score = 1 - max(cost variance, 0) / 5%: a supplier charging "
         "5% or more over quote scores 0 on cost; charging at or below "
         "quote scores 1. Lead score = 1 - average late days / 5: "
         "never late scores 1, 5+ days late on average scores 0. "
         "Rating: score >= 80 Good, 60-79 Watch, below 60 At risk."),
        ("Limits", "The score weights are a judgement, not a law — a "
         "buyer who cares more about quality than speed should raise "
         "the quality weight and re-rank. Lead time is judged on "
         "lateness against the promised date, not on absolute speed: a "
         "slow supplier who always keeps its promise scores well. "
         "Defect rate is measured on received units only; units never "
         "shipped do not count as defects (they show up in fill "
         "rate). Small suppliers (few POs) can look extreme — the "
         "workbook shows the PO count next to every share."),
        ("Live formulas", "Every KPI, supplier, category and month "
         "number is a live SUMIFS / COUNTIFS / AVERAGEIFS formula over "
         "the Orders sheet — paste a real purchase-order export in the "
         "same columns and the report rebuilds itself. The Orders "
         "sheet's derived columns (line value, lead/late days, "
         "on-time flag, fill/defect/cost rates) are formulas too."),
        ("MAXIFS", "Best on-time % and worst defect % on the Dashboard "
         "use MAXIFS, written with the _xlfn. prefix "
         "(=_xlfn.MAXIFS(...)) so LibreOffice and Excel calculate "
         "them — the plain form shows #NAME? in LibreOffice."),
        ("Check it", "Every number here is recomputed from the raw CSV "
         "by src/analyze.py and verified by src/checks.py — run it: "
         "python3 src/checks.py"),
        ("Same logic, two ways", "The headline KPIs, the supplier "
         "scorecard, the category and the monthly totals exist in two "
         "forms that must agree: the Python in src/analyze.py and "
         "this workbook's formulas. src/checks.py verifies both "
         "against the raw file, including a LibreOffice recalc."),
    ]
    r = 3
    for title, text in lines:
        m.cell(row=r, column=1, value=title).font = Font(bold=True)
        m.cell(row=r, column=2, value=text)
        m.cell(row=r, column=2).alignment = Alignment(wrap_text=True,
                                                      vertical="top")
        r += 1
    m.column_dimensions["A"].width = 22
    m.column_dimensions["B"].width = 110

    wb.save(OUT)
    print(f"wrote {OUT.name}: sheets {wb.sheetnames}")


if __name__ == "__main__":
    main()
