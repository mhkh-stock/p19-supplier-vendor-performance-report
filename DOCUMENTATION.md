# P19 — Supplier / Vendor Performance Report: Full Documentation

I am Muhammad Hashir. I built this project as a sample delivery for a service I offer retail and wholesale buyers: take their purchase-order file, score every supplier on one 0–100 scale, and say in numbers which suppliers are costing them money and what to do first.

This document explains the whole project in order. It covers the problem, the data, the build, the scoring method, the calculations, the checks, and the limits. Every number in this document comes from the code or the sample data in this repo. I checked each number before writing it.

One warning first. The buyer in this sample, "CityMart", is fictional. All 240 purchase orders are SAMPLE data. I generated them with a script in this repo. No real buyer, supplier, or order is involved. The analysis method is the real product here. The numbers only prove that the method works.

## 1. Overview

This project turns a file of purchase orders into a supplier performance report.

The input is one CSV file. Each row is one purchase order, with its supplier, category, order date, promised date, actual delivery date, quantities ordered, received and defective, and the unit cost charged against the unit cost quoted. The outputs are:

- A 2-page PDF report with the headline, the ranked supplier scorecard, a category table, a monthly trend, two charts, and 3 recommendations.
- An Excel workbook with 6 sheets and live formulas, so the buyer can re-run it on next month's purchase orders.
- A markdown findings report and a machine-readable JSON summary with every figure.
- Four processed CSV files: all orders with derived columns attached, plus summaries by supplier, category, and month.
- Two chart images: monthly on-time % against defect %, and supplier scores ranked.

The sample covers 6 months, Thursday 1 January to Tuesday 30 June 2026, which is 181 days. There are 240 purchase orders across 12 suppliers and 4 categories. Total spend is PKR 17,036,230. Delivery was on time on 82.92% of orders. The defect rate is 2.5% of received units. The buyer paid 1.63% over quote, which is PKR 272,950 above the quoted value.

The key design choice is one open score. Every supplier gets a score from 0 to 100, built from four measured things with the weights stated in the open: on-time delivery 40, quality 30, cost 15, and lead time 15. A score of 80 or more is "Good", 60 to 79 is "Watch", and below 60 is "At risk". There is no hidden model. A client can read the formula, argue with the weights, and change them. Section 7 explains the scoring in full.

The second design choice is that the same logic exists two ways, and the two must agree. The Python in `src/analyze.py` and the workbook's live formulas both compute the same totals from the same raw file. `src/checks.py` runs 193 checks across both, including a LibreOffice recalculation of the workbook. A mistake in either path shows up as a failure.

Every number in the outputs is recomputed from the raw CSV by the scripts. Nothing is typed into the report by hand. The buyer name "CityMart" and some recommendation wording are written into the scripts for the sample, and section 12 states that plainly. The supplier, category, and month lists are read from the file itself, never hardcoded in the downstream scripts. The checks verify that too.

The tools are plain on purpose:

- Python 3.12 with openpyxl 3.1.2 for the workbook, reportlab 5.0.1 for the PDF, and matplotlib 3.8.4 for the charts, pinned in `requirements.txt`.
- Plain CSV data from a buyer's purchase-order export. The scripts never log in to any accounting system or supplier account.
- LibreOffice, headless, only to recalculate the workbook formulas for the checks.

There is no database, no server, no paid service, and no external API in this project. Section 6 explains why no database is needed.

## 2. Business problem

A buyer watches the total spend. The total cannot tell them whether a supplier is cheap and reliable, or cheap because it delivers late, short, and defective.

So the buyer guesses. The guess usually keeps the wrong supplier: more volume to the one with the lowest unit price, while its late deliveries empty the shelves and its defective units go straight to returns. Meanwhile the answer sits in the purchase-order file nobody has time to analyse by hand. A buyer with 240 orders across 12 suppliers in 6 months cannot score them all on a spreadsheet afternoon and trust the result.

Unit price alone also misleads. In this sample, the worst supplier charges 4.08% over its own quote, so even its price is not what was agreed. And the best supplier is not the cheapest on paper. It is the one that delivered on time on all 25 of its orders.

The business question behind this project is:

> "Which suppliers are costing me money?"

That gave me five requirements for the build:

1. **Score every supplier on one scale.** On-time delivery, quality, cost against quote, and lead time in one 0–100 score, with the weights stated openly so the buyer can challenge them.
2. **Attach the rupees.** Spend, excess over quote, and defective units next to every score, because "put them on notice" is a money decision before it is anything else.
3. **Show where the problems sit.** Performance by category as well as by supplier, because sometimes the fix is inspecting a whole category, not blaming one supplier.
4. **Show the trend.** Month by month, so the buyer can see whether delivery is improving or slipping.
5. **End with actions in priority order.** Three recommendations, each with its number attached. A scorecard with no order is not advice.

One more requirement sits under all five: the client must be able to see exactly how every score was built. That is why the method is four plain measurements and stated weights, not a black box.

## 3. What it delivers

The deliverables are a 2-page PDF report and a live Excel workbook, backed by a markdown report, a JSON summary, four processed CSV files, and two chart images.

An honest note on where the files live. Unlike some of my projects, this repo carries the built files as well as the scripts: the PDF, the workbook, and both chart images are committed to GitHub next to the raw data, the processed CSV files, the markdown report, and the JSON summary. The only local-only file is the LibreOffice recalculated copy of the workbook, which exists just so the checks can read calculated formula values. Section 10 gives the rebuild steps, and section 13 lists exactly what is in the repo and what is local-only.

**The PDF report** (`outputs/supplier_report.pdf`, 2 pages, A4) carries, in order:

- **Headline.** 240 purchase orders across 12 suppliers, total spend PKR 17,036,230. 82.92% arrived on time, with 41 late. 2.5% of received units were defective, 432 of 17,277. Fill rate 99.82%. The buyer paid 1.63% over quote, PKR 272,950 above the quoted value.
- **Supplier scorecard table.** All 12 suppliers ranked by score, with POs, on-time %, defect %, fill %, cost variance, spend, score, and rating. Best: Faisalabad Textile Mills at 96.53. Worst: BrightGadgets Pvt at 56.52, rated At risk.
- **Supplier scores chart.** The same ranking as bars, coloured by rating, with the 80 and 60 lines drawn.
- **Rating summary.** 1 supplier At risk (BrightGadgets Pvt), 2 on Watch (Cookware Centre and CottonCraft Suppliers), 9 rated Good.
- **Category table.** Electronics is the problem category: 70.69% on time and 4.38% defective. Grocery is the most reliable: 90.32% on time and 1.91% defective.
- **Month-by-month table and chart.** On-time delivery rose 9.76 points from January (70.73%) to June (80.49%), with April the best month at 90.91% and a dip in May.
- **3 recommendations**, each built from the computed numbers.
- **Method note.** The score formula and its limits, stated in the report itself.

**The Excel workbook** (`outputs/supplier_performance_report_SAMPLE.xlsx`) has 6 sheets: Dashboard, Orders, Suppliers, By Category, Monthly Trend, and Method. Every KPI and summary number is a live formula over the Orders sheet. The Dashboard also has a monthly on-time chart and best/worst supplier cells. Section 8 describes each sheet.

**The markdown report** (`outputs/supplier_report.md`) holds the same findings as text tables, including the average lead and late days per supplier that the PDF leaves out.

**The JSON summary** (`outputs/summary.json`) holds every figure in machine-readable form: overall KPIs, suppliers, categories, months, the score weights, and the 3 actions. The PDF is built from this file.

**The processed CSV files** (`data/processed/`) hold all 240 orders with derived columns attached, plus one summary file each for supplier, category, and month.

**The chart images** (`outputs/monthly_performance.png` and `outputs/supplier_scores.png`) are the two charts on their own, the same ones embedded in the PDF.

**Checks.** `src/checks.py` runs 193 checks over the raw data, the JSON, the processed CSV files, the workbook formulas, a LibreOffice recalculation of the workbook, and the PDF. All 193 pass on the sample. Section 9 lists what they cover.

**Package note.** `PACKAGE-NOTE.md` describes how I sell this as a service, with three tiers. That file is about the offer, not the build, so I only mention it here and in the file list.

What this project does not deliver is just as clear. It does not collect or chase supplier data. It does not negotiate with suppliers or place orders. It is not a live dashboard that updates itself. Section 12 covers these limits in full.

## 4. Data

The data file is `data/raw/purchase_orders_SAMPLE.csv`. It is in this repo. It holds 240 SAMPLE purchase orders for the fictional buyer CityMart, with order dates from 1 January to 30 June 2026. The orders fall on 141 distinct days inside the 181-day window.

I generated the file with `src/generate_data.py`. The script uses random seed 20261115. Re-running it reproduces the identical CSV. I verified this in a clean copy: the regenerated file is byte-identical to the one in the repo. Anyone can regenerate the data and get the same numbers I report here.

The generator is built to behave the way real suppliers usually behave, so the analysis has a realistic shape to find. The design, stated openly:

- **12 suppliers in 4 categories**, 3 suppliers each. Grocery: Punjab Rice Traders, Lahore Spice House, Fresh Foods Distributors. Electronics: Karachi Electronics Wholesale, TechZone Supplies, BrightGadgets Pvt. Fashion: Faisalabad Textile Mills, StyleHub Garments, CottonCraft Suppliers. Home & Kitchen: KitchenKing Traders, HomeEssentials Wholesale, Cookware Centre.
- **Each supplier has a fixed behaviour profile**: an on-time probability, a defect rate, a fill probability, a promised lead time, a cost bias against quote, a quoted unit cost, an order-quantity range, and a volume weight.
- **One problem supplier on purpose.** BrightGadgets Pvt has a 45% on-time probability, a 10% defect rate, and a cost bias of +5% over quote, so it is late, defective, and over-quoted at once.
- **One reliable supplier on purpose.** Faisalabad Textile Mills has a 93% on-time probability and a 1.2% defect rate, so it should come out best. In the generated file it delivered on time on all 25 of its orders.
- **Order volume grows slightly through the half year**, with month weights rising from 0.15 in January to 0.18 in June. The actual month counts came out 41, 34, 34, 44, 46, and 41 orders.
- **Late orders are late by 1 to 7 days**, drawn with falling weights, so most late orders are a little late and few are very late. In the file, the 41 late orders average 2.76 late days, and the worst is 7 days.
- **Short shipments are rare.** A supplier usually delivers the full order. When it does not, it delivers 85% to 98% of the ordered quantity. Only 10 of the 240 orders arrived short.
- **Cost variance is capped** between −2% and +8% per order, drawn around each supplier's bias. 36 of the 240 orders were charged at or below quote. The rest were charged above it.

I state the generator's shape openly for a reason. The sample is designed so BrightGadgets Pvt comes out worst, Faisalabad Textile Mills comes out best, and Electronics comes out the problem category. The analysis then finds that pattern. On a real client's export, the pattern will be whatever their data says, and the same code will report it. The method is the product. The pattern in the sample is illustrative, not evidence about any real supplier.

The CSV has 12 columns:

| Column | Meaning |
|---|---|
| `po_id` | Purchase-order key, PO-0001 to PO-0240, in order-date order. Unique. |
| `order_date` | Day the order was placed, `YYYY-MM-DD`. |
| `month` | Month key, `YYYY-MM`. Always matches the order-date prefix. |
| `supplier` | One of the 12 fictional suppliers. Each supplier maps to exactly one category. |
| `category` | One of Grocery, Electronics, Fashion, Home & Kitchen. |
| `promised_date` | Delivery date the supplier promised, `YYYY-MM-DD`. |
| `actual_date` | Day the goods actually arrived, `YYYY-MM-DD`. |
| `ordered_qty` | Units ordered on this PO. |
| `received_qty` | Units actually received. Never above ordered. |
| `defective_qty` | Defective units among those received. Never above received. |
| `unit_cost` | PKR per unit actually charged. |
| `quoted_unit_cost` | PKR per unit quoted before the order. |

Totals across the 240 orders, recomputed from the CSV: 17,309 units ordered, 17,277 received, 432 defective. 199 orders on time and 41 late. 65 orders arrived before the promised date, 134 arrived exactly on it, and 41 arrived after it. Spend is PKR 17,036,230 against a quoted value of PKR 16,763,280. Average lead time is 9.55 days, running from 2 to 18 days per order. Every supplier has at least 13 orders, every category at least 54, and every month at least 34, so no headline share rests on a tiny base. The smallest supplier base is CottonCraft Suppliers at 13 orders.

The processed files in `data/processed/` are derived from this file by `src/analyze.py`: `purchase_orders_enriched.csv` with all 240 orders plus 8 derived columns, and three summary files with 12 supplier rows, 4 category rows, and 6 month rows.

`data/README.md` in this repo holds the data dictionary and the known quirks. This section repeats the essentials so the document stands alone.

For a real client, I replace this CSV with their purchase-order export in the same 12 columns. The supplier, category, and month lists are read from the file itself, so a client with different suppliers, categories, or months needs no list edits. The buyer name and the checks' expected values are written for the sample and do need updating. Sections 10 and 12 explain this plainly.

## 5. Architecture / pipeline

The pipeline has five small scripts. Each script does one job.

```text
src/generate_data.py ──▶ data/raw/purchase_orders_SAMPLE.csv
        (seed 20261115)             │
                                    ▼
                        src/analyze.py ──▶ data/processed/*.csv (4 files)
                               │            outputs/summary.json
                               │            outputs/supplier_report.md
                               ▼
                        src/build_workbook.py ──▶ outputs/supplier_
                               │                  performance_report_
                               │                  SAMPLE.xlsx (6 sheets)
                               ▼
                        src/recalc.py ──▶ outputs/.recalc/ copy
                               │            (LibreOffice, local-only)
                               ▼
                        src/build_report.py ──▶ outputs/monthly_
                                                performance.png
                                                outputs/supplier_
                                                scores.png
                                                outputs/supplier_
                                                report.pdf (2 pages)
src/checks.py ──▶ 193 checks over the data, JSON, CSVs, workbook
                  formulas, LibreOffice recalc, and PDF
```

**Step 1: generate.** `src/generate_data.py` writes the SAMPLE CSV and prints the order count, date range, late count, and total spend. It is only needed to reproduce the sample. A real client's export takes its place, and this step is skipped.

**Step 2: analyse.** `src/analyze.py` reads the raw CSV and recomputes every figure: the overall KPIs, the supplier scorecard with scores and ratings, the category and monthly summaries, and the 3 recommendations. It writes the four processed CSV files, `outputs/summary.json`, and `outputs/supplier_report.md`. It prints the headline as a quick sanity check.

**Step 3: build the workbook.** `src/build_workbook.py` reads the raw CSV and builds the 6-sheet workbook. The Orders sheet holds the data, with live formulas for the derived columns. Every other sheet is live formulas over Orders. Section 8 describes the sheets.

**Step 4: recalculate.** `src/recalc.py` opens the workbook in LibreOffice, headless, which calculates every formula, and saves the result to `outputs/.recalc/`. This copy exists only so the checks can read calculated values, because openpyxl writes formulas without cached values. The `.gitignore` excludes it. If LibreOffice is not installed, the script says so plainly and exits with an error, and the checks then run 126 checks instead of 193.

**Step 5: build the report.** `src/build_report.py` reads `outputs/summary.json`, draws the two charts with matplotlib, and assembles the 2-page PDF with reportlab. It does not read the raw CSV itself. The JSON is its single source, so the PDF can never disagree with the analysis.

**Step 6: check.** `src/checks.py` recomputes everything from the raw CSV and compares the JSON, the processed CSV files, the workbook formulas, the LibreOffice recalculation, and the PDF against that recompute. It exits with a failure code if any check fails. Section 9 gives the details.

One design point runs through the build. The report text is assembled from computed values, not typed around them. The headline figures, the tables, and the numbers inside the recommendations all come from variables the scripts calculated from the CSV. If the data changes, the report changes with it. The supplier, category, and month names in the downstream scripts all come from the file. A check in `src/checks.py` reads the three downstream scripts as text and fails if any sample supplier or category name is hardcoded in them.

There are honest exceptions, and I name them here rather than bury them. The buyer name "CityMart" is written into the analysis, workbook, and report scripts for the sample, and some recommendation wording assumes the sample's story. For example, the first recommendation always says to shift the worst supplier's volume to the best supplier, which in this sample means shifting Electronics volume to a Fashion supplier. Section 12 repeats this.

## 6. Database design

There is no database in this project, and that is a deliberate choice, not a gap.

The whole dataset is one flat file: 240 purchase orders, one row per order. The analysis is grouping and summing that one table by supplier, by category, and by month. A database would add a load step, a schema, and a file to maintain, and would not change a single number. The raw and processed files are plain CSVs, and the workbook is the working report. `data/README.md` states this in the repo: no `.db` file is shipped because nothing needs a database.

The data still has a clear structure, and it is worth stating the way a schema would state it.

**The order table** is `data/raw/purchase_orders_SAMPLE.csv`, 240 rows in the sample. `po_id` is the key and is unique. The grain is one purchase order. Every other column describes that order: who supplied it, what category it belongs to, the three dates, the three quantities, and the two unit costs.

**The derived columns** are computed per order and stored in `data/processed/purchase_orders_enriched.csv`, 20 columns in total: the 12 input columns plus `line_value`, `quoted_value`, `lead_days`, `late_days`, `on_time`, `fill_rate`, `defect_rate`, and `cost_var`. Section 7 defines each one. The workbook's Orders sheet holds the same 20 columns, with the 8 derived ones as live formulas.

**The summary tables** are the groupings. `supplier_summary.csv` has one row per supplier, 12 rows, ranked best-first by score. `category_summary.csv` has one row per category, 4 rows. `monthly_summary.csv` has one row per month, 6 rows. Each carries the same measure set: order counts, on-time and late counts, on-time %, quantities, defect %, fill %, spend, cost variance %, and average lead and late days. The supplier file adds the cost score, lead score, overall score, and rating. The category file adds the overall score. The monthly file adds the month-on-month change in on-time % instead.

Two relationships matter, and both are properties of the data rather than enforced constraints.

First, each supplier belongs to exactly one category. In the sample this holds for all 12 suppliers, and the checks verify it. The analysis takes a supplier's category from its first order in the file. If a real supplier sold across two categories, the scorecard would label it with the first one only, though the category totals would still be right because they group on each order's own category. Section 12 notes this.

Second, the month key matches the order date. In the sample, `month` is always the first 7 characters of `order_date`, and the checks verify it on every row. The analysis groups by the `month` column as given. It does not derive the month from the date. A client file with a wrong month value would group that order into the wrong month, quietly. Section 12 notes this too.

What a database would have enforced with constraints, the checks enforce after the fact on the sample: unique order keys, received never above ordered, defective never above received, positive costs, and dates in a sane order. On a real client file those checks need their expected values updated before they mean anything, as section 9 states.

## 7. Transformation & analysis logic

This section lists every calculation the scripts make, so the logic can be checked against the CSV.

### Derived columns, per order

For each of the 240 orders, `src/analyze.py` computes 8 derived values:

- **Line value** = received qty × unit cost. This is what the buyer actually paid for the order. Spend throughout the report is the sum of line values, so defective units are included in spend, because the buyer paid for them.
- **Quoted value** = received qty × quoted unit cost. What the same received quantity would have cost at the quoted price.
- **Lead days** = actual date − order date, in days.
- **Late days** = max(0, actual date − promised date). Early and on-date deliveries score 0 late days, never a negative number.
- **On-time flag** = 1 if actual date is on or before the promised date, else 0. Arriving exactly on the promised date counts as on time. In the sample that is 134 of the 199 on-time orders.
- **Fill rate** = received qty / ordered qty.
- **Defect rate** = defective qty / received qty.
- **Cost variance** = unit cost / quoted unit cost − 1, per order. Group cost variance is not the average of these. It is computed from summed values, as explained below.

### Group measures

For every group — overall, each supplier, each category, each month — one shared function computes the same set, so no group is calculated differently from another:

- **On-time %** = on-time orders / all orders in the group. Each order counts once, whatever its size.
- **Defect %** = defective units / received units. This is unit-weighted, so a big order's defects count more than a small order's.
- **Fill %** = received units / ordered units.
- **Spend** = sum of line values. **Cost variance %** = total line value / total quoted value − 1. This weights cost variance by received value, so a big expensive order counts more than a small cheap one. That is deliberate: it is the variance on the money, not the average variance per order.
- **Average lead days** and **average late days** are simple averages over the group's orders. Average late days is averaged over all orders, not only the late ones, so a supplier late once by 5 days in 20 orders averages 0.25. The overall average late is 0.47 days, from 113 total late days over 240 orders.

### The overall score

Each supplier's score is built from its group measures:

```text
Score = 40 × on-time share
      + 30 × (1 − defect share)
      + 15 × cost score
      + 15 × lead score

Cost score = clamp(1 − max(cost variance, 0) / 0.05, 0, 1)
Lead score = clamp(1 − average late days / 5, 0, 1)
```

The cost score falls in a straight line from 1 at or below quote to 0 at 5% or more over quote. Charging under quote earns no extra credit above 1. The lead score falls from 1 when a supplier is never late to 0 at an average of 5 or more late days per order. The rating is "Good" at 80 or more, "Watch" from 60 to 79, and "At risk" below 60.

Two worked examples, from the sample's best and worst suppliers:

- **Faisalabad Textile Mills, 96.53.** On-time 100% gives 40.00. Defect 1.27% gives 30 × 0.9873 = 29.62. Cost variance +1.03% gives a cost score of 0.7941, worth 11.91. Average late 0 days gives the full 15. Total 96.53, Good.
- **BrightGadgets Pvt, 56.52.** On-time 38.89% gives 15.56. Defect 9.84% gives 30 × 0.9016 = 27.05. Cost variance +4.08% gives a cost score of 0.1831, worth 2.75. Average late 1.28 days gives a lead score of 0.7444, worth 11.17. Total 56.52, At risk.

The same score formula is also computed for the overall total, each category, and each month, and stored in the JSON. The overall score is 86.12. Grocery scores 90.83 as a category and Electronics 78.17, which would rate Watch. These group scores are context. The rating decision is per supplier.

One thing the score does not include: fill rate. Short shipments are measured and shown next to every supplier, but they do not move the score. In this sample fill rate is 99.03% to 100% by supplier, so it barely separates anyone. On a real file with serious short shipments, the buyer should know the score ignores them. Section 12 states this plainly.

Lateness is also counted twice, on purpose but worth naming. A late order loses on-time points in the 40, and its late days also pull down the lead score in the 15. A supplier that is often a little late is punished in both places. That reflects how buyers feel about it, but it is a judgement in the weights, not a measurement.

### Rankings and trend

Suppliers are ranked by score, best first. The best is the first row and the worst is the last. Ranking is by score alone. Order count and spend sit beside every score, because a score on a small base means less. CottonCraft Suppliers ranks 11th of 12 at 69.20, but on only 13 orders, the smallest base in the file.

Categories are compared on defect rate for the headline: worst is the highest defect %, Electronics at 4.38%, and best is the lowest, Grocery at 1.91%. The category table also shows on-time %, where Electronics is again worst at 70.69% and Grocery again best at 90.32%.

Months carry the month-on-month change in on-time %, in points. January has no previous month, so its change is blank. The headline trend is June minus January: 80.49 − 70.73 = +9.76 points. The months in between are shown as measured, never smoothed. May breaks the improvement, falling 10.48 points to 80.43%, and the report shows that fall instead of hiding it.

### The three recommendations

The recommendations are built from the computed numbers, in this order:

1. **Put the worst supplier on notice first.** The lowest-scoring supplier, with its score, rating, on-time %, defect %, cost variance, and spend, and a suggestion to renegotiate or shift its volume to the best supplier. In the sample: BrightGadgets Pvt, 56.52, At risk, 38.89% on time, 9.84% defective, 4.08% over quote on PKR 864,213 of spend.
2. **Fix quality in the worst category.** The category with the highest defect rate, with its defective and received unit counts, against the best category. In the sample: Electronics at 4.38%, 58 defective units of 1,324 received, against 1.91% in Grocery.
3. **Stop paying over quote.** The overall cost variance and excess rupees, with the worst supplier's share of the excess. In the sample: 1.63% over quote, PKR 272,950 above the quoted value on PKR 17,036,230 of spend, with BrightGadgets Pvt alone accounting for PKR 33,913 of that excess. If a client file came in under quote overall, the title and wording flip to keeping the saving.

The titles and numbers are computed. Some advice wording around them is written for the sample, as sections 5 and 12 state.

### The same logic in the workbook

The workbook computes the same totals with live formulas. On the Orders sheet, the 8 derived columns are formulas: line value and quoted value as multiplications, lead and late days as date subtractions, the on-time flag as an `IF`, and fill, defect, and cost rates as guarded divisions. The Suppliers, By Category, and Monthly Trend sheets use `COUNTIF`, `COUNTIFS`, `SUMIFS`, and `AVERAGEIFS` over Orders for every measure, and the score and rating are formulas over those cells, using the same 40/30/15/15 weights and the same clamps. The Dashboard KPIs are `COUNTA`, `SUM`, and division formulas over Orders, with best and worst supplier found by `INDEX` and `MATCH` over the Suppliers scores. Best on-time % and worst defect % among suppliers with 10 or more orders use `MAXIFS`, written with the `_xlfn.` prefix so both Excel and LibreOffice calculate them. The plain form shows an error in LibreOffice.

## 8. Outputs

The project produces nine output files. Eight are in this repo. One is local-only. I state which is which for every file, so nobody clones the repo and wonders what is missing.

**In this repo:**

- **`outputs/supplier_report.pdf`** — the deliverable. 2 pages, A4, about 143 KB. It carries the SAMPLE warning, headline, ranked scorecard table, supplier scores chart, rating summary, category table, monthly table and chart, 3 recommendations, and method note. I confirmed the page count from the file itself.
- **`outputs/supplier_performance_report_SAMPLE.xlsx`** — the working report, about 50 KB. Six sheets, in this order:
  - *Dashboard* — 12 KPI formulas (total orders, spend, on-time %, late orders, defect %, fill %, average lead, cost variance %, excess cost, At-risk count, best supplier, worst supplier) with the best and worst scores beside the names, a monthly trend table with a total row, best on-time % and worst defect % cells using `_xlfn.MAXIFS`, and an on-time-%-by-month bar chart.
  - *Orders* — all 240 orders in 20 columns: the 12 input columns as values and the 8 derived columns as live formulas. Header row frozen.
  - *Suppliers* — one row per supplier in alphabetical order, with category, POs, on-time %, defect %, fill %, average lead and late days, cost variance %, spend, overall score, and rating, all live formulas except the name and category, plus a total row. Note the sheet is alphabetical, not ranked. The ranking lives in the PDF, the markdown, and the JSON.
  - *By Category* — 4 categories, same measure shape, live formulas, plus a total row.
  - *Monthly Trend* — 6 months, same shape, plus a total row.
  - *Method* — how to read the workbook, the definitions, the score weights and their limits, the `_xlfn.` note, and how to re-verify.
- **`outputs/supplier_report.md`** — the findings report as markdown. Headline, scorecard, category, and monthly tables, then the 3 recommendations. Every number is written by `src/analyze.py` from the data.
- **`outputs/summary.json`** — the machine-readable summary. Overall KPIs, suppliers, categories, months, best and worst, At-risk and Watch lists, weights, trend, and actions. The PDF is built from this file.
- **`outputs/monthly_performance.png`** — monthly on-time % bars with defect % as a line, 1200 × 480 pixels. The same chart is embedded in the PDF.
- **`outputs/supplier_scores.png`** — supplier scores ranked as horizontal bars, coloured by rating, 1200 × 630 pixels. The same chart is embedded in the PDF.
- **Four processed CSV files** in `data/processed/` — `purchase_orders_enriched.csv` (240 orders with derived columns), `supplier_summary.csv` (12 rows, ranked best-first), `category_summary.csv` (4 rows), and `monthly_summary.csv` (6 rows). These sit under `data/`, but they are outputs of the analysis, so I list them here as well as in the file structure.

**Built locally, not in this repo:**

- **`outputs/.recalc/supplier_performance_report_SAMPLE.xlsx`** — a LibreOffice-recalculated copy of the workbook. It exists only so the checks can read the calculated formula values. The `.gitignore` excludes it. It is a verification artefact, not a deliverable.

## 9. Data-quality checks

`src/checks.py` holds 193 checks. I ran it on the sample and all 193 pass. The expected values are recomputed from the raw CSV at the top of the script, and every other artefact is compared against that recompute. If the data changes, the checks fail loudly instead of silently disagreeing with the report.

The checks fall into seven groups.

**Raw file shape and integrity (16 checks).** 240 rows. Order dates span 2026-01-01 to 2026-06-30. Exactly 6 months, 12 suppliers, and 4 categories, matching the expected lists. Order IDs unique and in PO-#### form. Month matches the order-date prefix on every row. Actual and promised dates never before the order date. Received never above ordered, defective never above received. Both costs positive. Each supplier maps to exactly one category. Every supplier has at least 10 orders (the smallest has 13) and every month at least 30 (the smallest has 34), so no share rests on a tiny base.

**Recomputed headline numbers (33 checks).** On-time plus late equals the total. Overall on-time 82.92%, defect 2.5%, fill 99.82%, and cost variance 1.63% all recompute from their parts. Excess cost equals spend minus quoted value. The overall score recomputes from its parts. Best supplier is Faisalabad Textile Mills at 100% on time. Worst is BrightGadgets Pvt, rated At risk, scoring below 60. Exactly 1 supplier is At risk and 2 are on Watch. Supplier orders and spend sum to the totals. Worst category by defect is Electronics, best is Grocery. Category and monthly orders sum to 240. January is the worst month for on-time %. Each of the 12 supplier scores recomputes from its parts.

**JSON and processed CSV files (20 + 12 checks).** The JSON total, overall percentages, spend, best and worst supplier and scores, At-risk and Watch lists, weights, trend, and actions match the recompute. JSON suppliers, categories, and months match row by row. The enriched CSV has 240 rows, its first line value equals received × unit cost, and its on-time flags, late days, and lead days match the dates throughout. The supplier CSV has 12 rows with matching scores and BrightGadgets Pvt last. The category CSV has 4 rows with matching defect %. The monthly CSV has 6 rows with matching on-time %.

**Workbook formulas (39 checks, including the no-hardcoding regression).** The 6 sheet names in order. Orders has 241 rows including the header and 20 columns, starting at PO-0001. The derived-column formulas are the expected ones, on the first row and on every row. Dashboard KPI cells are the expected `COUNTA`, on-time, late, defect, and cost-variance formulas. The At-risk count, best and worst supplier lookups, and both `_xlfn.MAXIFS` cells are present. The Dashboard has a chart. Suppliers score and rating formulas are present on every row, and the total row sums orders. By Category and Monthly Trend formulas are present on every row. The Method sheet mentions the `_xlfn.` prefix and states the 40/30/15/15 weights. No formula anywhere contains an unexpanded placeholder. And the three downstream scripts hardcode no sample supplier or category names, so a real client's export runs unchanged.

**LibreOffice recalculated values (67 checks).** A recalculated copy of the workbook is read with values, not formulas. Dashboard totals are 240 orders, PKR 17,036,230 spend, 82.92% on time, 41 late, 2.5% defect, 99.82% fill, 9.55 days average lead, 1.63% cost variance, PKR 272,950 excess, 1 At-risk supplier, best Faisalabad Textile Mills, worst BrightGadgets Pvt, with matching scores. Best on-time % is 100% and worst defect % is BrightGadgets Pvt's 9.84%. January and June monthly on-time % match, and the monthly total row reconciles to 240 orders and the full spend. Every supplier's recalculated score, on-time %, and rating match the Python. Supplier, category, and monthly totals reconcile. Electronics defect % matches. Orders on-time flags sum to 199 and line values sum to the total spend. No cell in any sheet holds an error value.

**PDF agreement (6 checks).** The PDF exists, has exactly 2 pages, and its text contains the total orders, the best supplier, the worst supplier, and "At risk".

Beyond the script, I verified a few things by hand for this document. I rebuilt the whole project from a clean copy holding only the text files: generate, analyse, build the workbook, recalculate in LibreOffice, build the report. The regenerated raw CSV, all four processed CSV files, the JSON, and the markdown report came out byte-identical to the copies in the repo. All 193 checks passed in the clean copy too.

What the checks do not cover, I should state. They pin the SAMPLE's expected values, including supplier names, so on a real client's file they fail by design until the expected values are updated. They need the built files: without the workbook and PDF built first, the checks stop with an error instead of a clean failure, and without the LibreOffice recalc copy they run 126 checks instead of 193 and print a note saying the recalc checks were skipped. They check that the PDF exists, has 2 pages, and contains four key strings. They do not read every number in the PDF. And they cannot check whether the score weights are the right weights for a given buyer, because that is a judgement, not a calculation.

## 10. How to run / reproduce

From a fresh clone of this repo, five steps reproduce the sample:

1. Clone the repo and move into its folder: `git clone https://github.com/mhkh-stock/p19-supplier-vendor-performance-report` then `cd p19-supplier-vendor-performance-report`. The clone already contains the raw SAMPLE CSV, the processed CSV files, the JSON, the markdown report, the workbook, the charts, and the PDF. Only the LibreOffice recalc copy is missing, and step 4 builds it.
2. Install the pinned dependencies: `python3 -m pip install -r requirements.txt` (openpyxl 3.1.2, reportlab 5.0.1, matplotlib 3.8.4, verified with Python 3.12). The checks also use the `pdfinfo` and `pdftotext` command-line tools to inspect the PDF, so those must be installed.
3. Run the pipeline: `python3 src/analyze.py`, then `python3 src/build_workbook.py`, then `python3 src/build_report.py`. This rebuilds the processed files, the JSON, the markdown report, the 6-sheet workbook, both charts, and the 2-page PDF. To also regenerate the SAMPLE data itself, run `python3 src/generate_data.py` first. Seed 20261115 makes the CSV identical to the one in the repo.
4. Recalculate the workbook in LibreOffice, so the checks can read formula values: `python3 src/recalc.py`. Without this step the checks still pass, but they run 126 checks and skip the 67 recalc checks. The script needs LibreOffice installed and says so plainly if it is not.
5. Run the checks: `python3 src/checks.py`. Expect "193/193 checks passed". Then open `outputs/supplier_report.pdf`. The headline shows 240 purchase orders, 82.92% on time, and 2.5% defective.

For a real client, replace `data/raw/purchase_orders_SAMPLE.csv` with their purchase-order export in the same 12 columns and skip `generate_data.py`. The supplier, category, and month lists and the period are read from the file itself, so different suppliers, categories, and months run unchanged. Then update the written-in sample values before trusting the outputs: the buyer name "CityMart" in `src/analyze.py`, `src/build_workbook.py`, and `src/build_report.py`; the recommendation wording; and the expected values in `src/checks.py`. Until the checks' expected values are updated, they will fail on client data by design. That failure is the reminder to update them, not a sign the analysis is wrong. The workbook also needs care on a real file: its formula ranges cover exactly the rows the builder wrote, so new orders pasted below the data fall outside every range. The honest route is to rebuild the workbook from the new CSV.

## 11. Results

These results describe the SAMPLE data. They show what the analysis surfaces. They are not claims about any real buyer, and the generator was shaped so these patterns could appear, as section 4 states openly.

**One supplier is costing money on every axis at once.** BrightGadgets Pvt scores 56.52, the only At-risk rating of the 12 suppliers. It delivered on time on only 7 of its 18 orders (38.89%), so 11 orders arrived late. Nearly one unit in ten arrived defective: 43 of 437 received units, 9.84%. And it charged 4.08% over quote, PKR 33,913 of excess on PKR 864,213 of spend. A buyer watching only unit price would see none of this. That is recommendation 1, and it is first for a reason.

**The best supplier shows what good looks like.** Faisalabad Textile Mills scores 96.53. It delivered on time on all 25 orders, with 1.27% defective and 1.03% over quote, on PKR 2,478,046 of spend, the largest spend of any supplier. The gap between best and worst is 40.01 points. The next two suppliers, Punjab Rice Traders at 95.68 and KitchenKing Traders at 95.11, are close behind the best. The problem is not the whole supply base. It is the bottom of it.

**Two more suppliers need watching.** Cookware Centre scores 74.45 (68.42% on time, 5.19% defective, 3.10% over quote) and CottonCraft Suppliers scores 69.20 (53.85% on time, 5.01% defective, 2.46% over quote). CottonCraft also has the longest average lead time, 14.38 days, and the highest average late days, 1.15. But its base is the smallest in the file, 13 orders, so its score should be weighed with that in mind. The other 9 suppliers rate Good, from Fresh Foods Distributors at 83.27 up to the best at 96.53.

**Electronics is the problem category on both axes.** It has the lowest on-time rate, 70.69% (41 of 58 orders), and the highest defect rate, 4.38% (58 of 1,324 received units), on PKR 4,156,082 of spend. Grocery is the mirror image: 90.32% on time, 1.91% defective, and the fastest average lead at 5.77 days. Fashion is the slowest category at 12.46 days average lead but still 85.19% on time, because its suppliers promise longer and mostly keep the promise. Home & Kitchen carries the largest category spend, PKR 5,759,679, at 84.85% on time and 3.33% defective. Inspecting incoming Electronics goods before they reach the shelves is recommendation 2.

**The buyer is paying over quote everywhere.** Across all 240 orders, spend is PKR 17,036,230 against a quoted value of PKR 16,763,280. The excess is PKR 272,950, or 1.63%. Every one of the 12 suppliers charged over quote on a value-weighted basis, from Punjab Rice Traders at +0.60% to BrightGadgets Pvt at +4.08%. Even the best supplier is 1.03% over. That is recommendation 3: hold suppliers to the quoted price or re-quote before ordering. The excess is not one supplier's fault. It is a habit across the whole file.

**Delivery improved, with one bad month.** On-time delivery rose from 70.73% in January to 80.49% in June, a move of +9.76 points. February and March both reached 88.24%, and April was the best month at 90.91%. Then May fell 10.48 points to 80.43%, and June steadied at 80.49%. January was also the most expensive month against quote, at +2.16%, and June had the second-highest defect rate, 2.84%. The report shows May as measured. A buyer reading only January and June would think the improvement was smooth. It was not, and May is worth asking about.

**Fill rate says almost nothing here.** Overall fill is 99.82%, and by supplier it runs from 99.03% (Cookware Centre) to 100% for six suppliers. Only 10 orders arrived short, totalling 32 missing units of 17,309 ordered. In this sample, suppliers deliver the quantity and fail on timing, quality, and price instead. The workbook still shows fill next to every other metric, because on a real file it may matter more.

**The analysis held up two ways.** All 193 checks pass. The Python and the workbook formulas agree on every total, including after a LibreOffice recalculation. A clean rebuild from the repo files reproduced the data and every text output byte-identically.

If this were a real client's report, my reading would be: put BrightGadgets Pvt on notice first and check whether another Electronics supplier can take its volume, inspect incoming Electronics goods second, and renegotiate the over-quote habit across all suppliers third. The next question would be whether the May dip had a cause, like a supplier change or a seasonal rush. Purchase-order data alone cannot answer that, and I would not pretend it can.

## 12. Limitations & honest notes

I keep this section blunt. A client should know the edges before paying, not after.

- **SAMPLE data only.** CityMart is fictional. The 240 purchase orders are generated, seed 20261115, with supplier behaviour profiles built into the generator. The findings show the method working. They are not evidence about any real buyer or supplier.
- **The score weights are a judgement, not a law.** On-time 40, quality 30, cost 15, lead 15 is my weighting for a retail buyer. A buyer who cares more about quality than speed should raise the quality weight and re-rank. The weights are stated in the open so that argument can happen, but the ranking as shipped reflects my judgement.
- **Fill rate is not in the score.** Short shipments are measured and shown, but a supplier that delivers half of every order on time, defect-free, and at quote would still score near 100. In this sample fill is 99.03% to 100% by supplier, so it changes nothing. On a real file with serious short shipments, the score would need a fill component.
- **Lateness counts twice.** A late order loses on-time points and its late days also lower the lead score. That is deliberate, but it means the effective weight on lateness is more than the stated 40.
- **Lead time is judged on lateness, not speed.** A slow supplier who always keeps its promise scores well. Fashion averages 12.46 days lead and still rates well, while Grocery averages 5.77 days. If absolute speed matters, for example for fast-moving goods, this score does not capture it. Average lead days are shown beside the score so the buyer can see it.
- **On-time is binary.** One day late and 7 days late lose the same on-time points. Only the lead score separates them, and only through the average. A single very late order that empties a shelf is not singled out anywhere in the report.
- **Defects count received units only.** Units never shipped do not count as defects. They show up in fill rate, which is not in the score. Spend also includes defective units at full unit cost, because that is what was paid. The report does not net off refunds, replacements, return shipping, taxes, delivery charges, or payment terms. None of those are in the input file.
- **Cost score has a floor and a ceiling.** At 5% or more over quote the cost score is 0, so 5% over and 20% over score the same. At or below quote the cost score is 1, so charging under quote earns nothing extra. The actual cost variance % is shown beside the score, so the size of the problem is still visible.
- **Averages are per order, not per rupee or per unit.** On-time %, average lead, and average late treat a small order and a large order alike. Defect % and cost variance are weighted by units and value. A supplier late only on its biggest orders looks better here than it should.
- **Small bases can look extreme.** CottonCraft Suppliers ranks 11th on 13 orders. One or two orders either way would move its on-time % by about 8 points. Counts and spend sit beside every score so the buyer can weigh volume, but the ranking itself does not.
- **The first recommendation can cross categories.** It always suggests shifting the worst supplier's volume to the best supplier. In this sample that means shifting Electronics volume to Faisalabad Textile Mills, a Fashion supplier, which cannot supply it. The numbers in the recommendation are computed. The suggested destination needs a human check against what each supplier actually sells.
- **Buyer name and some wording are written into the scripts.** "CityMart" appears in the analysis, workbook, and report scripts, and the recommendation templates assume a retail buyer with shelves. Supplier, category, and month lists are read from the file, but the buyer name must be edited for a client.
- **One category per supplier is assumed.** A supplier's category is taken from its first order. A real supplier selling across categories would be labelled with one of them on the scorecard. Category totals stay correct because they group per order.
- **The month column is trusted.** Grouping uses the `month` value as given, not derived from the order date. A wrong month in a client export puts the order in the wrong month with no warning. The checks catch this on the sample only.
- **Input is assumed clean.** The analysis expects the exact 12 columns, valid dates, whole-number quantities, and positive quoted costs. It does not validate duplicates, negative quantities, or missing values. A messy client export needs cleaning first, which is a separate service.
- **Workbook ranges are fixed at build time.** Formulas cover exactly the rows the builder wrote, 240 orders in the sample. Orders pasted below the data fall outside every range, and a new supplier, category, or month pasted in does not get its own row. The Method sheet says pasting a real export rebuilds the report. That is true only within the existing rows and names. Rebuilding from the CSV is the honest route.
- **The Suppliers sheet is alphabetical, not ranked.** The ranking is in the PDF, markdown, and JSON. In the workbook the buyer must sort by score to see the ranking, and the Dashboard best/worst lookups return the first supplier on a tie.
- **Checks pin the sample and need the built files.** Expected values are the sample's numbers and names. The workbook and PDF must be built before the checks can run at all, and the full 193 need the LibreOffice recalc copy. Without it, 126 checks run and the rest are skipped with a printed note.
- **No supplier data collection.** The client exports their purchase orders from their system or accounting software. If the export is incomplete, the report is incomplete.
- **Supplier performance is one lens.** It says how suppliers delivered against promise, quality, and quote. It does not say whether the goods sold, what margin they carried, or whether the buyer ordered the right quantities. This report should sit beside sales and stock data, not replace them.
- **Pinned chart library.** `requirements.txt` pins matplotlib 3.8.4, the oldest 3.x release with a Python 3.12 wheel. Older pins fail to install on Python 3.12. The pin is deliberate and the file says why.

None of these limits break the core promise. The buyer learns which suppliers are costing money, by how much, in which category, and what to do first, with every number traceable to the purchase-order file. The limits mark where this project ends and a bigger engagement would begin.

## 13. File structure

The repo on GitHub holds 24 files, including this document. I checked the repo contents directly before writing this list. One more file exists in my local copy only: the LibreOffice recalculated workbook. It is a verification artefact, so it stays out of the repo, and `src/recalc.py` rebuilds it. I mark it local-only below so the list is honest about both places.

```text
p19-supplier-vendor-performance-report/
├── README.md                  Project summary, headline numbers,
│                              scorecard, and reproduce steps
├── DOCUMENTATION.md           This document
├── PACKAGE-NOTE.md            Service tiers and what is not included
├── LICENSE                    Licence file
├── requirements.txt           openpyxl, reportlab, matplotlib, pinned
├── .gitignore                 Python, database, and recalc-copy rules
├── data/
│   ├── README.md              Data dictionary and known quirks
│   ├── raw/
│   │   └── purchase_orders_SAMPLE.csv
│   │                          240 SAMPLE purchase orders,
│   │                          Jan–Jun 2026
│   └── processed/
│       ├── purchase_orders_enriched.csv
│       │                          All 240 orders with 8 derived
│       │                          columns attached
│       ├── supplier_summary.csv   12 supplier rows, ranked
│       │                          best-first by score
│       ├── category_summary.csv   4 category rows
│       └── monthly_summary.csv    6 month rows
├── outputs/
│   ├── supplier_report.pdf    The deliverable: 2-page report
│   ├── supplier_performance_report_SAMPLE.xlsx
│   │                          6-sheet live-formula workbook
│   ├── supplier_report.md     Findings report, all tables
│   ├── summary.json           Machine-readable summary
│   ├── monthly_performance.png
│   │                          Monthly on-time % vs defect %
│   │                          chart, 1200 × 480
│   ├── supplier_scores.png    Supplier scores ranked chart,
│   │                          1200 × 630
│   └── .recalc/
│       └── supplier_performance_report_SAMPLE.xlsx
│                              LibreOffice recalculated copy for
│                              the checks (local-only)
└── src/
    ├── generate_data.py       Writes the SAMPLE CSV, seed 20261115
    ├── analyze.py             Recomputes every number; writes the
    │                          processed CSVs, JSON, and markdown
    ├── build_workbook.py      Builds the 6-sheet workbook with
    │                          live formulas
    ├── build_report.py        Builds both charts and the 2-page
    │                          PDF from summary.json
    ├── recalc.py              LibreOffice recalc into
    │                          outputs/.recalc/ for the checks
    └── checks.py              193 checks over data, JSON, CSVs,
                               workbook formulas, recalc values,
                               and PDF
```
