#!/usr/bin/env python3
"""P19 — generate the SAMPLE purchase-order file for CityMart (SAMPLE).

Fictional Pakistani retail buyer, 6 months of purchase orders:
Thu 2026-01-01 -> Tue 2026-06-30 (181 days). Seeded, so the file is
reproducible. One file, one row per purchase order:

  data/raw/purchase_orders_SAMPLE.csv — grain: one purchase order
      (po_id, order_date, month, supplier, category, promised_date,
       actual_date, ordered_qty, received_qty, defective_qty,
       unit_cost, quoted_unit_cost)

How the demo data is built (and why the report can still find real
things in it): each supplier has a fixed behaviour profile — on-time
probability, defect rate, fill rate, promised lead time and a cost
bias — so the scorecard has a real best supplier, a real worst
supplier and a real cost story. BrightGadgets Pvt is the problem
supplier on purpose (late, defective, over-quoted); Faisalabad
Textile Mills is the reliable one. Delays, short shipments and defects
are drawn around those profiles with a seeded RNG, so every number
in the report is measured from the file, never asserted.

    python3 src/generate_data.py
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

PROJECT = Path(__file__).resolve().parent.parent
RAW = PROJECT / "data" / "raw"

SEED = 20261115
START = date(2026, 1, 1)
END = date(2026, 6, 30)
N_POS = 240

# supplier: (category, on-time prob, defect rate, fill prob,
#            promised lead days, cost-var mean, cost-var sd,
#            quoted unit cost PKR, ordered-qty range, volume weight)
SUPPLIERS = {
    "Punjab Rice Traders": ("Grocery", 0.96, 0.008, 0.99, 4,
                            0.005, 0.010, 380, (80, 200), 1.2),
    "Lahore Spice House": ("Grocery", 0.88, 0.020, 0.97, 5,
                           0.010, 0.012, 260, (80, 200), 1.0),
    "Fresh Foods Distributors": ("Grocery", 0.79, 0.035, 0.94, 6,
                                 0.020, 0.015, 300, (80, 200), 0.9),
    "Karachi Electronics Wholesale": ("Electronics", 0.90, 0.015, 0.98, 9,
                                      0.010, 0.012, 4500, (10, 40), 1.0),
    "TechZone Supplies": ("Electronics", 0.84, 0.028, 0.96, 10,
                          0.015, 0.015, 2800, (10, 40), 1.0),
    "BrightGadgets Pvt": ("Electronics", 0.45, 0.10, 0.88, 12,
                         0.050, 0.020, 1900, (10, 40), 1.1),
    "Faisalabad Textile Mills": ("Fashion", 0.93, 0.012, 0.99, 11,
                                 0.008, 0.010, 1200, (40, 120), 1.1),
    "StyleHub Garments": ("Fashion", 0.86, 0.022, 0.97, 12,
                          0.012, 0.012, 950, (40, 120), 1.0),
    "CottonCraft Suppliers": ("Fashion", 0.74, 0.045, 0.93, 13,
                              0.025, 0.018, 800, (40, 120), 0.9),
    "KitchenKing Traders": ("Home & Kitchen", 0.91, 0.018, 0.98, 8,
                            0.010, 0.012, 2100, (20, 80), 1.0),
    "HomeEssentials Wholesale": ("Home & Kitchen", 0.83, 0.030, 0.95, 9,
                                 0.018, 0.015, 1600, (20, 80), 1.0),
    "Cookware Centre": ("Home & Kitchen", 0.70, 0.050, 0.92, 10,
                        0.028, 0.018, 1400, (20, 80), 0.9),
}
CATEGORIES = ["Grocery", "Electronics", "Fashion", "Home & Kitchen"]
MONTHS = [f"2026-{m:02d}" for m in range(1, 7)]
# PO volume grows slightly through the half year
MONTH_WEIGHTS = [0.15, 0.15, 0.17, 0.17, 0.18, 0.18]


def main():
    rng = random.Random(SEED)
    names = list(SUPPLIERS)
    weights = [SUPPLIERS[n][9] for n in names]
    month_days = {}
    for m in range(1, 7):
        first = date(2026, m, 1)
        nxt = date(2026, m + 1, 1) if m < 6 else date(2026, 7, 1)
        month_days[f"2026-{m:02d}"] = (first, (nxt - first).days)

    rows = []
    for i in range(N_POS):
        mi = rng.choices(range(6), weights=MONTH_WEIGHTS)[0]
        mkey = MONTHS[mi]
        first, ndays = month_days[mkey]
        order = first + timedelta(days=rng.randrange(ndays))
        supplier = rng.choices(names, weights=weights)[0]
        (category, on_time_p, defect_r, fill_p, lead, cv_mean, cv_sd,
         quoted, qty_range, _w) = SUPPLIERS[supplier]
        promised = order + timedelta(days=lead + rng.randint(-1, 2))
        if rng.random() < on_time_p:
            actual = promised - timedelta(days=rng.choice([0, 0, 1]))
        else:
            actual = promised + timedelta(
                days=rng.choices([1, 2, 3, 4, 5, 6, 7],
                                 weights=[30, 25, 18, 12, 7, 5, 3])[0])
        ordered = rng.randint(*qty_range)
        if rng.random() < fill_p:
            received = ordered
        else:
            received = round(ordered * rng.uniform(0.85, 0.98))
        defective = min(received, max(
            0, round(received * defect_r * rng.uniform(0.5, 1.5))))
        cost_var = max(-0.02, min(0.08, rng.gauss(cv_mean, cv_sd)))
        unit_cost = round(quoted * (1 + cost_var), 2)
        rows.append({
            "po_id": f"PO-{i + 1:04d}",
            "order_date": order.isoformat(), "month": mkey,
            "supplier": supplier, "category": category,
            "promised_date": promised.isoformat(),
            "actual_date": actual.isoformat(),
            "ordered_qty": ordered, "received_qty": received,
            "defective_qty": defective,
            "unit_cost": unit_cost, "quoted_unit_cost": quoted,
        })

    rows.sort(key=lambda r: (r["order_date"], r["po_id"]))
    for i, r in enumerate(rows):
        r["po_id"] = f"PO-{i + 1:04d}"
    with open(RAW / "purchase_orders_SAMPLE.csv", "w", newline="",
              encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=[
            "po_id", "order_date", "month", "supplier", "category",
            "promised_date", "actual_date", "ordered_qty",
            "received_qty", "defective_qty", "unit_cost",
            "quoted_unit_cost"])
        w.writeheader()
        w.writerows(rows)

    n_late = sum(1 for r in rows if r["actual_date"] > r["promised_date"])
    spend = sum(r["received_qty"] * r["unit_cost"] for r in rows)
    print(f"wrote {len(rows)} purchase orders "
          f"({rows[0]['order_date']}..{rows[-1]['order_date']}), "
          f"late {n_late} ({round(100.0 * n_late / len(rows), 1)}%), "
          f"total spend PKR {spend:,.0f}")


if __name__ == "__main__":
    main()
