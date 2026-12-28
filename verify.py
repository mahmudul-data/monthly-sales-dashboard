"""Recomputes the totals from data/orders.csv without the workbook formulas and compares every result."""
import csv, collections as C
from pathlib import Path
import openpyxl
D = Path(__file__).parent; R = list(csv.DictReader(open(D / "data/orders.csv", encoding="utf8")))
wb = openpyxl.load_workbook(D / "Monthly_Sales_Dashboard.xlsx", data_only=True); n = 0
def eq(a, b, what):
    global n; n += 1
    assert (a == b) if isinstance(b, str) else abs(float(a) - b) < 0.006, (what, a, b)
half = lambda x: int(x * 100 + 0.5 + 1e-7) / 100
M = C.defaultdict(lambda: C.defaultdict(float)); B = C.defaultdict(lambda: C.defaultdict(float))
for r in R:
    q = int(r["qty"]); rev = half(q * float(r["unit_price"]) * (1 - float(r["discount"]))); cost = half(q * float(r["unit_cost"])); m = r["date"][:7]
    for k, v in (("rev", rev), ("ord", 1), ("units", q), ("cost", cost)): M[m][k] += v
    if m == "2026-11":
        for d in ("category", "region", "salesperson", "product"): B[d][r[d]] += rev
s = wb["Monthly"]
for row in range(5, 17):
    m = M[s.cell(row, 1).value.strftime("%Y-%m")]
    for col, v in ((2, m["rev"]), (3, m["ord"]), (4, m["units"]), (5, m["cost"]), (6, m["rev"] - m["cost"]), (7, 1 - m["cost"] / m["rev"])): eq(s.cell(row, col).value, v, (row, col))
eq(s["B17"].value, sum(m["rev"] for m in M.values()), "total"); eq(s["F19"].value, "OK", "check")
b = wb["Breakdown"]; row = 6
for d in ("category", "region", "salesperson", "product"):
    for name, v in sorted(B[d].items(), key=lambda x: -x[1]): eq(b.cell(row, 1).value, name, d); eq(b.cell(row, 2).value, v, name); row += 1
    row += 2
eq(wb["Dashboard"]["B7"].value, M["2026-11"]["rev"], "card")
errors = [(w.title, c.coordinate, c.value) for w in wb for l in w.iter_rows() for c in l if isinstance(c.value, str) and c.value.startswith("#")]
assert not errors, errors
print(f"OK: {n} values match, 0 formula errors, {len(R)} orders, revenue {s['B17'].value:,.2f}")
