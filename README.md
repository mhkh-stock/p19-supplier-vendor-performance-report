# P19 — Supplier / Vendor Performance Report

**Client (SAMPLE):** CityMart — fictional Pakistani retail buyer,
6 months (Thu 2026-01-01 → Tue 2026-06-30, 181 days) ·
**Status: SAMPLE delivery on DEMO data**
**Tools:** Python · Excel (live formulas) · reportlab
**Deliverable:** `outputs/supplier_report.pdf` (2 pages) +
`outputs/supplier_performance_report_SAMPLE.xlsx`

> ⚠️ **What this is and is not.** The purchase-order file is a
> fictional buyer's demo data, generated to show the method. No real
> buyer, supplier or order is involved. What is real is the analysis:
> the same scorecard, cross-tabs and workbook run on a real client's
> purchase-order export the same way, and every number in the report
> is recomputed from the data, never typed.

## Business question it answers

> "Which suppliers are costing me money?"

A buyer who only watches the total spend cannot tell whether a
supplier is cheap and reliable, or cheap because it delivers late,
short and defective. This delivery answers it from the purchase
orders: how every supplier scores on one 0–100 scale (on-time
delivery, quality, cost, lead time), which ones are worth more
volume and which ones should be put on notice — with the rupees
attached to each answer.

## The method (plainly stated)

Each supplier is scored on four measured things, with the weights
stated in the open:

| Component | Weight | How it is measured |
|---|---|---|
| On-time delivery | 40 | Share of POs delivered on or before the promised date |
| Quality | 30 | 1 − defect rate (defective / received units) |
| Cost | 15 | Cost score = 1 − max(cost variance, 0) / 5%: a supplier charging 5%+ over quote scores 0 here; at or below quote scores 1 |
| Lead time | 15 | Lead score = 1 − average late days / 5: never late scores 1; 5+ days late on average scores 0 |

**Rating:** score ≥ 80 "Good", 60–79 "Watch", below 60 "At risk".
Cost variance is weighted by received value, so a big expensive
order counts more than a small cheap one.

**Limits, stated upfront:** the weights are a judgement, not a law —
a buyer who cares more about quality than speed should raise the
quality weight and re-rank. Lead time is judged on lateness against
the promised date, not on absolute speed: a slow supplier who always
keeps its promise scores well. Defect rate is measured on received
units only; units never shipped do not count as defects (they show
up in the fill rate). A supplier with few POs can look extreme — the
workbook shows the PO count next to every share.

## What is inside

| File | What it does |
|---|---|
| `outputs/supplier_report.pdf` | The deliverable: 2-page client report — headline, supplier scorecard, category table, monthly trend, 3 recommendations |
| `outputs/supplier_performance_report_SAMPLE.xlsx` | The working report: Dashboard (KPIs + monthly trend, live formulas) + Suppliers scorecard + By Category + Monthly Trend + Orders + Method sheets |
| `outputs/supplier_report.md` | Findings report: headline numbers, all tables, the reasoning |
| `outputs/summary.json` | Machine-readable summary (overall KPIs + suppliers + categories + months + actions) |
| `outputs/monthly_performance.png` | Monthly on-time % vs defect % chart (render of the same data) |
| `outputs/supplier_scores.png` | Supplier overall scores, ranked (render of the same data) |
| `data/raw/purchase_orders_SAMPLE.csv` | The purchase-order file: 240 POs, supplier + category + order/promised/actual dates + quantities + unit/quoted costs |
| `data/processed/purchase_orders_enriched.csv` | All 240 POs with the derived columns attached (line value, lead/late days, on-time flag, fill/defect/cost rates) |
| `data/processed/supplier_summary.csv` | 12-row supplier scorecard produced by `src/analyze.py` |
| `data/processed/category_summary.csv` | 4-category summary produced by `src/analyze.py` |
| `data/processed/monthly_summary.csv` | 6-month summary produced by `src/analyze.py` |
| `data/README.md` | Data dictionary + known quirks |
| `src/generate_data.py` | Makes the demo file (seeded; NOT run on a real client file) |
| `src/analyze.py` | Recomputes every headline number from the raw CSV |
| `src/build_workbook.py` | Builds the workbook: 6 sheets, live formulas |
| `src/build_report.py` | Builds the 2-page PDF + charts from `outputs/summary.json` |
| `src/checks.py` | Data-quality + reconciliation checks as code — 193 checks, all passing |
| `src/recalc.py` | Recalculates the workbook's formulas with LibreOffice (headless) → `outputs/.recalc/` copy for the 67 recalc checks |
| `requirements.txt` | Pinned: `openpyxl==3.1.2`, `reportlab==5.0.1`, `matplotlib==3.8.4` (Python 3.12) |

## How it fits together

```
Client PO export (same columns) ──▶ src/analyze.py ──▶ summary.json
        (240 rows in the demo)                + supplier_report.md
                                                 ▼
                                       src/build_workbook.py ──▶ supplier_performance_report_SAMPLE.xlsx
                                                 │              (6 sheets, live formulas)
                                                 ▼
                                       src/build_report.py ──▶ supplier_report.pdf (2 pages)
                                                 ▲ src/checks.py verifies all of it (193 checks)
```

## Headline numbers (SAMPLE — CityMart, 6 months)

- **240 purchase orders across 12 suppliers** · **total spend
  PKR 17,036,230** · **82.92% on time (199 of 240)** ·
  **defect rate 2.5% (432 of 17,277 received units)** · **fill rate
  99.82%** · **cost vs quote +1.63% (PKR 272,950 above the quoted
  value)** · average lead time 9.55 days
- **Best supplier: Faisalabad Textile Mills (score 96.53, 100% on
  time, 1.27% defective)**; worst: **BrightGadgets Pvt (score
  56.52, At risk — 38.89% on time, 9.84% defective, +4.08% over
  quote)**
- **1 supplier rated At risk** (BrightGadgets Pvt); **2 on Watch**
  (Cookware Centre 74.45, CottonCraft Suppliers 69.20); 9 rated Good
- **Worst category: Electronics (4.38% defective)**; best: Grocery
  (1.91%)
- **On-time delivery rose +9.76 points from January (70.73%) to
  June (80.49%)** — April is the best month (90.91%)

## Supplier scorecard (ranked by overall score)

| Supplier | Category | POs | On-time % | Defect % | Fill % | Avg lead (d) | Avg late (d) | Cost var % | Spend (PKR) | Score | Rating |
|---|---|---|---|---|---|---|---|---|---|---|---|
| Faisalabad Textile Mills | Fashion | 25 | 100.0% | 1.27% | 100.0% | 11.4 | 0.0 | +1.03% | 2,478,046 | 96.53 | Good |
| Punjab Rice Traders | Grocery | 23 | 95.65% | 0.82% | 100.0% | 4.52 | 0.17 | +0.60% | 1,124,703 | 95.68 | Good |
| KitchenKing Traders | Home & Kitchen | 23 | 95.65% | 1.95% | 99.81% | 7.74 | 0.13 | +0.72% | 2,273,833 | 95.11 | Good |
| Lahore Spice House | Grocery | 22 | 90.91% | 1.98% | 100.0% | 6.18 | 0.36 | +1.14% | 811,761 | 91.26 | Good |
| StyleHub Garments | Fashion | 16 | 87.5% | 1.82% | 100.0% | 12.56 | 0.25 | +0.93% | 1,054,701 | 90.92 | Good |
| HomeEssentials Wholesale | Home & Kitchen | 24 | 87.5% | 2.99% | 99.68% | 9.29 | 0.46 | +1.74% | 2,012,087 | 87.5 | Good |
| Karachi Electronics Wholesale | Electronics | 20 | 85.0% | 0.45% | 99.33% | 10.2 | 0.55 | +1.61% | 2,025,609 | 87.38 | Good |
| TechZone Supplies | Electronics | 20 | 85.0% | 2.93% | 99.33% | 10.45 | 0.45 | +1.85% | 1,266,260 | 86.21 | Good |
| Fresh Foods Distributors | Grocery | 17 | 82.35% | 3.23% | 99.57% | 6.94 | 0.71 | +2.19% | 702,072 | 83.27 | Good |
| Cookware Centre | Home & Kitchen | 19 | 68.42% | 5.19% | 99.03% | 10.68 | 0.68 | +3.10% | 1,473,759 | 74.45 | Watch |
| CottonCraft Suppliers | Fashion | 13 | 53.85% | 5.01% | 100.0% | 14.38 | 1.15 | +2.46% | 949,186 | 69.2 | Watch |
| BrightGadgets Pvt | Electronics | 18 | 38.89% | 9.84% | 100.0% | 13.5 | 1.28 | +4.08% | 864,213 | 56.52 | At risk |

The gap is the story: the best supplier is on time every time and
barely defective; the worst is late on 11 of its 18 orders, nearly
one unit in ten arrives defective, and it charges 4.08% over quote —
on PKR 864,213 of spend.

## By product category

| Category | POs | On-time % | Defect % | Fill % | Avg lead (d) | Cost var % | Spend (PKR) |
|---|---|---|---|---|---|---|---|
| Electronics | 58 | 70.69% | 4.38% | 99.55% | 11.31 | +2.19% | 4,156,082 |
| Fashion | 54 | 85.19% | 2.42% | 100.0% | 12.46 | +1.30% | 4,481,933 |
| Grocery | 62 | 90.32% | 1.91% | 99.88% | 5.77 | +1.19% | 2,638,536 |
| Home & Kitchen | 66 | 84.85% | 3.33% | 99.52% | 9.15 | +1.68% | 5,759,679 |

Electronics is the problem category on both axes at once: the
lowest on-time rate (70.69%) and the highest defect rate (4.38%).
Grocery is the most reliable (90.32% on time, 1.91% defective) and
also the fastest (5.77 days average lead).

## Month by month

| Month | POs | On-time % | Defect % | Fill % | Spend (PKR) | On-time change (pts) |
|---|---|---|---|---|---|---|
| 2026-01 | 41 | 70.73% | 2.94% | 99.66% | 3,052,200 | — |
| 2026-02 | 34 | 88.24% | 2.47% | 99.93% | 2,332,771 | +17.51 |
| 2026-03 | 34 | 88.24% | 2.3% | 99.69% | 2,197,486 | 0.0 |
| 2026-04 | 44 | 90.91% | 2.1% | 99.94% | 3,046,230 | +2.67 |
| 2026-05 | 46 | 80.43% | 2.41% | 99.9% | 3,617,719 | -10.48 |
| 2026-06 | 41 | 80.49% | 2.84% | 99.72% | 2,789,823 | +0.06 |

On-time delivery moved **+9.76 points from January to June**.
January is the worst month (70.73%); April the best (90.91%). May
breaks the improving trend — on-time falls 10.48 points in one
month. The report shows the measured months, never a smoothed trend
line.

## The three recommendations (from the data, not from a template)

1. **Put BrightGadgets Pvt on notice first.** BrightGadgets Pvt
   scores 56.52 (At risk) — the worst of all 12 suppliers: only
   38.89% on time, 9.84% defective and 4.08% over quote on
   PKR 864,213 of spend. Renegotiate or shift its volume to
   Faisalabad Textile Mills before the next order cycle.
2. **Fix quality in Electronics.** Electronics has the highest
   defect rate at 4.38% (58 defective units of 1,324 received),
   against 1.91% in Grocery. Inspect incoming goods from this
   category before they reach the shelves.
3. **Stop paying over quote.** Across all 240 POs the buyer paid
   1.63% over quote — PKR 272,950 above the quoted value on
   PKR 17,036,230 of spend. BrightGadgets Pvt alone accounts for
   PKR 33,913 of that excess. Hold suppliers to the quoted price or
   re-quote before ordering.

## Same logic, two ways — and they must agree

The headline KPIs, the supplier scorecard, the category and the
monthly totals exist in two forms: the Python in `src/analyze.py`
and this workbook's formulas. `src/checks.py` runs both against the
raw file and compares them — a mistake in either one shows up as a
failure. The workbook's formulas were also recalculated in
LibreOffice (including the `_xlfn.MAXIFS` best on-time % / worst
defect % cells): every total matches the recompute exactly, with
zero error values.

## Reproduce it (2 minutes)

```bash
python3 -m pip install -r requirements.txt  # first time only
python3 src/generate_data.py   # rebuild the SAMPLE file (seed 20261115)
python3 src/analyze.py         # summary.json + supplier_report.md
python3 src/build_workbook.py  # outputs/supplier_performance_report_SAMPLE.xlsx
python3 src/recalc.py          # LibreOffice recalc → outputs/.recalc/ (for the 67 recalc checks)
python3 src/build_report.py    # outputs/supplier_report.pdf (2 pages)
python3 src/checks.py          # 193 checks — expect all passing
```

On a real client file, replace `data/raw/purchase_orders_SAMPLE.csv`
with the purchase-order export (same columns) and skip
`generate_data.py` — everything downstream runs unchanged: the
supplier, category and month lists and the period are read from the
file itself, never hardcoded. (`src/checks.py` verifies this sample
delivery, so its expectations name the sample suppliers.)
