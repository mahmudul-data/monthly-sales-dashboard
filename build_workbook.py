"""Builds Monthly_Sales_Dashboard.xlsx with live formulas (works in Excel and Google Sheets)."""
import csv, datetime as dt
from pathlib import Path
from sheet_kit import *
from generate_data import PRODUCTS, REGIONS
D = Path(__file__).parent; OUT = D / "Monthly_Sales_Dashboard.xlsx"
rows = list(csv.DictReader(open(D / "data/orders.csv", encoding="utf8")))
k = Kit(OUT, "Monthly Sales Dashboard"); END = 6000
rng = lambda c: f"Data!${c}$5:${c}${END}"
USD, USD2, PCT, MON = '"$"#,##0', '"$"#,##0.00', "0.0%", "mmm yyyy"
dash = k.sheet("Dashboard", [2] + [11.5] * 12 + [2], TEAL, 90); mon = k.sheet("Monthly", [13] + [12.5] * 9, NAVY)
br = k.sheet("Breakdown", [26] + [13] * 5, NAVY); da = k.sheet("Data", [11, 12, 25, 11, 10, 14, 8, 11, 10, 12, 10, 12, 12], GREY)

# ---- Data
k.title(da, "Orders", "One row per order. Paste new rows below the last one", 12)
k.header(da, 3, 0, ["Order ID", "Date", "Product", "Category", "Region", "Salesperson", "Qty", "Unit price", "Discount", "Revenue", "Unit cost", "Cost", "Profit"])
c, cd, c2, cp, cq = k.cell(), k.cell("yyyy-mm-dd"), k.cell("#,##0.00"), k.cell("0%"), k.cell("#,##0")
for i, r in enumerate(rows):
    e = i + 5; da.write(i+4, 0, r["order_id"], c); da.write_datetime(i+4, 1, dt.datetime.fromisoformat(r["date"]), cd)
    for j, n in enumerate(("product", "category", "region", "salesperson"), 2): da.write(i+4, j, r[n], c)
    da.write_number(i+4, 6, int(r["qty"]), cq); da.write_number(i+4, 7, float(r["unit_price"]), c2); da.write_number(i+4, 8, float(r["discount"]), cp)
    k.f(da, (i+4, 9), f"=ROUND(G{e}*H{e}*(1-I{e}),2)", c2); da.write_number(i+4, 10, float(r["unit_cost"]), c2)
    k.f(da, (i+4, 11), f"=ROUND(G{e}*K{e},2)", c2); k.f(da, (i+4, 12), f"=J{e}-L{e}", c2)
da.freeze_panes(4, 1); da.autofilter(3, 0, len(rows) + 3, 12)

# ---- Monthly
k.title(mon, "Monthly totals", "Blue targets are typed in, everything else is calculated", 9)
k.header(mon, 3, 0, ["Month", "Revenue", "Orders", "Units", "Cost", "Profit", "Margin", "Target", "vs target", "vs last month"])
TARGET = [30000, 21000, 22000, 25000, 27000, 28000, 27000, 26000, 29000, 31000, 33000, 38000]
for i in range(12):
    e = i + 5; m = dt.datetime(2025 + (11 + i) // 12, (11 + i) % 12 + 1, 1); w = f'{rng("B")},">="&$A{e},{rng("B")},"<"&EDATE($A{e},1)'
    mon.write_datetime(i+4, 0, m, k.cell(MON, align="left", bold=True))
    k.f(mon, f"B{e}", f'=SUMIFS({rng("J")},{w})', k.cell(USD)); k.f(mon, f"C{e}", f"=COUNTIFS({w})", k.cell("#,##0"))
    k.f(mon, f"D{e}", f'=SUMIFS({rng("G")},{w})', k.cell("#,##0")); k.f(mon, f"E{e}", f'=SUMIFS({rng("L")},{w})', k.cell(USD))
    k.f(mon, f"F{e}", f"=B{e}-E{e}", k.cell(USD)); k.f(mon, f"G{e}", f"=IF(B{e}=0,0,F{e}/B{e})", k.cell(PCT))
    mon.write_number(i+4, 7, TARGET[i], k.cell(USD, font_color=INPUT)); k.f(mon, f"I{e}", f"=IF(H{e}=0,0,B{e}/H{e}-1)", k.cell("+0.0%;-0.0%;0.0%"))
    k.f(mon, f"J{e}", '=""' if i == 0 else f"=IF(B{e-1}=0,\"\",B{e}/B{e-1}-1)", k.cell("+0.0%;-0.0%;0.0%", align="right"))
t = dict(bold=True, bg_color=LIGHT); mon.write("A17", "Total", k.cell(**t))
for col in "BCDEFH": k.f(mon, f"{col}17", f"=SUM({col}5:{col}16)", k.cell("#,##0" if col in "CD" else USD, **t))
k.f(mon, "G17", "=IF(B17=0,0,F17/B17)", k.cell(PCT, **t)); k.f(mon, "I17", "=IF(H17=0,0,B17/H17-1)", k.cell("+0.0%;-0.0%;0.0%", **t)); mon.write("J17", "", k.cell(**t))
mon.freeze_panes(4, 1)
mon.write("A19", "Check: total equals the sum of the Data sheet", k.fmt(font_color=GREY)); k.f(mon, "F19", f'=IF(ABS(B17-SUM({rng("J")}))<0.01,"OK","CHECK DATES")', k.fmt(bold=True, font_color=TEAL))

# ---- Breakdown for the month chosen on the dashboard
k.title(br, "Breakdown of the selected month", "Feeds the dashboard, sorted by revenue", 4)
lab = k.fmt(font_color=GREY)
br.write("A3", "Month row / start / end", lab); k.f(br, "B3", "=MATCH(Dashboard!$L$4,Monthly!$A$5:$A$16,0)"); k.f(br, "C3", "=Dashboard!$L$4", k.fmt(num_format="yyyy-mm-dd")); k.f(br, "D3", "=EDATE(C3,1)", k.fmt(num_format="yyyy-mm-dd"))
W = f'{rng("B")},">="&$C$3,{rng("B")},"<"&$D$3'
pos = {}
def block(r, name, keys, col):
    """Raw rows (columns G:J, hidden) and the same rows sorted by revenue (A:E)."""
    n = len(keys); a, z = r + 2, r + 1 + n; pos[name] = (a, z)
    k.header(br, r, 0, [name, "Revenue", "Profit", "Units", "Share"])
    for i, key in enumerate(keys):
        e = a + i; br.write(e-1, 6, key)
        k.f(br, f"H{e}", f'=SUMIFS({rng("J")},{rng(col)},$G{e},{W})'); k.f(br, f"I{e}", f'=SUMIFS({rng("M")},{rng(col)},$G{e},{W})')
        k.f(br, f"J{e}", f'=SUMIFS({rng("G")},{rng(col)},$G{e},{W})'); k.f(br, f"K{e}", f"=RANK(H{e},H${a}:H${z})+COUNTIF(H${a}:H{e},H{e})-1")
        q = f"MATCH({i+1},$K${a}:$K${z},0)"
        k.f(br, f"A{e}", f"=INDEX($G${a}:$G${z},{q})", k.cell())
        for o, s, nf in (("B", "H", USD), ("C", "I", USD), ("D", "J", "#,##0")): k.f(br, f"{o}{e}", f"=INDEX(${s}${a}:${s}${z},{q})", k.cell(nf))
        k.f(br, f"E{e}", f"=IF(SUM($H${a}:$H${z})=0,0,B{e}/SUM($H${a}:$H${z}))", k.cell(PCT))
    return r + n + 2
r = block(4, "Category", ["Kitchen", "Home", "Office", "Travel"], "D"); r = block(r, "Region", [a for a, _ in REGIONS], "E")
r = block(r, "Salesperson", ["A. Carter", "J. Mills", "L. Brooks", "R. Stone", "T. Hayes"], "F"); block(r, "Product", [p[0] for p in PRODUCTS], "C")
br.set_column("G:K", 10, None, {"hidden": True})

# ---- Dashboard
k.title(dash, "Northfield Trading: monthly sales dashboard", "Google Sheets / Excel", 13)
dash.set_row(2, 8); dash.set_row(3, 24)
k.merged(dash, 3, 8, 3, 10, "Choose a month  ", k.fmt(align="right", font_color=GREY))
k.merged(dash, 3, 11, 3, 12, "", k.fmt()); mf = k.fmt(num_format=MON, bold=True, align="center", bg_color="#FFF6E9", border=1, border_color=AMBER, font_size=13)
dash.write_blank(3, 12, None, mf); dash.write_datetime(3, 11, dt.datetime(2026, 11, 1), mf)
dash.data_validation("L4", {"validate": "list", "source": "=Monthly!$A$5:$A$16"})
g = lambda col: f"INDEX(Monthly!${col}$5:${col}$16,Breakdown!$B$3)"
A = lambda x, s: f'=IF({x}="","first month",IF({x}>=0,"up ","down ")&TEXT(ABS({x}),"0.0%")&"{s}")'
k.merged(dash, 3, 1, 3, 7, f'="Report for "&TEXT(L4,"mmmm yyyy")', k.fmt(bold=True, font_size=14, font_color=NAVY))
dash.set_row(4, 8)
k.card(dash, 5, 1, 3, "Revenue", "=" + g("B"), USD, A(g("J"), " on last month"))
k.card(dash, 5, 4, 3, "Orders", "=" + g("C"), "#,##0", f'="average order "&TEXT({g("B")}/MAX(1,{g("C")}),"$#,##0")')
k.card(dash, 5, 7, 3, "Gross profit", "=" + g("F"), USD, f'="margin "&TEXT({g("G")},"0.0%")')
k.card(dash, 5, 10, 3, "Against target", "=" + g("I"), "+0.0%;-0.0%;0.0%", f'="target "&TEXT({g("H")},"$#,##0")')
dash.set_row(8, 10)
k.merged(dash, 9, 1, 9, 12, f'="In short: best category is "&Breakdown!A{pos["Category"][0]}&" ("&TEXT(Breakdown!E{pos["Category"][0]},"0%")&" of revenue), best product is "&Breakdown!A{pos["Product"][0]}&", strongest region is "&Breakdown!A{pos["Region"][0]}&". The month is "&IF({g("I")}>=0,"above","below")&" target."',
         k.fmt(font_size=11, font_color=TEXT, bg_color="#E7F5F3", indent=1)); dash.set_row(9, 24); dash.set_row(10, 8)
ch = k.chart("column", "Revenue and target by month", [("Revenue", "=Monthly!$A$5:$A$16", "=Monthly!$B$5:$B$16", TEAL)], 1020, 270, USD, overlay=("Target", "=Monthly!$A$5:$A$16", "=Monthly!$H$5:$H$16", AMBER), legend=True)
dash.insert_chart("B12", ch, {"x_offset": 2})
def bar(name, title): a, z = pos[name]; return k.chart("bar", title, [("Revenue", f"=Breakdown!$A${a}:$A${z}", f"=Breakdown!$B${a}:$B${z}", TEAL)], 506, 200, USD, labels=True, gap=45)
dash.insert_chart("B24", bar("Category", "Revenue by category, selected month"), {"x_offset": 2}); dash.insert_chart("H24", bar("Region", "Revenue by region, selected month"), {"x_offset": 6})
R = 33
k.section(dash, R, 1, 6, "Top 5 products"); k.section(dash, R, 8, 12, "Sales team")
H = lambda c, s: k.merged(dash, R+1, c[0], R+1, c[1], s, k.fmt(font_color=GREY, font_size=10, align="left" if c[0] in (1, 8) else "right"))
for c_, s in (((1, 3), "Product"), ((8, 9), "Salesperson")): H(c_, s)
hd = k.fmt(font_color=GREY, font_size=10, align="right")
for c_, s in ((4, "Units"), (5, "Revenue"), (6, "Share"), (10, "Units"), (11, "Revenue"), (12, "Share")): dash.write(R+1, c_, s, hd)
def line(row, c1, c2, e):
    b = dict(bottom=1, bottom_color=LINE); k.merged(dash, row, c1, row, c2, f"=Breakdown!A{e}", k.fmt(**b))
    for o, s, nf in ((1, "D", "#,##0"), (2, "B", USD), (3, "E", "0%")): k.f(dash, (row, c2+o), f"=Breakdown!{s}{e}", k.fmt(num_format=nf, **b))
for i in range(5): line(R+2+i, 1, 3, pos["Product"][0]+i); line(R+2+i, 8, 9, pos["Salesperson"][0]+i)
dash.fit_to_pages(1, 1); dash.set_portrait(); dash.print_area(0, 0, R+7, 13)
k.guide([("1. Add orders", "Paste new orders at the bottom of the Data sheet. Copy the formulas in Revenue, Cost and Profit down, or use the menu Report > Refresh in Google Sheets."),
         ("2. Choose the month", "On the Dashboard click the orange month cell and pick a month. Every number and chart follows it."),
         ("3. Targets", "Type monthly targets in the blue column of the Monthly sheet."),
         ("4. New year", "Change the first dates in Monthly column A. Formulas read the Data sheet down to row 6000."),
         ("5. Email the report", "Google Sheets only: Extensions > Apps Script, paste Code.gs, set the address, then Report > Email PDF."),
         ("About the data", "Northfield Trading does not exist. All orders, names and amounts are made up for this sample.")])
dash.activate(); k.close(); print(OUT)
