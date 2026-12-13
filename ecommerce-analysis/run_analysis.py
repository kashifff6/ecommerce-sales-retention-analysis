"""Load the CSVs into SQLite, run queries.sql, and build the Excel dashboard."""
import re
import sqlite3
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill

ROOT = Path(__file__).parent
OUTFILE = ROOT / "Ecommerce_Analysis_Dashboard.xlsx"

# ------------------------------------------------------------------ 1. SQL
con = sqlite3.connect(":memory:")
for t in ["customers", "orders", "order_items", "products", "reviews"]:
    pd.read_csv(ROOT / "data" / f"{t}.csv").to_sql(t, con, index=False)

blocks = re.split(r"^-- name:\s*(\w+)\s*$", (ROOT / "queries.sql").read_text(), flags=re.M)
queries = dict(zip(blocks[1::2], [b.strip() for b in blocks[2::2]]))
con.executescript(queries.pop("setup"))
q = {name: pd.read_sql_query(sql, con) for name, sql in queries.items()}
for name, df in q.items():
    print(f"\n=== {name} ===\n{df.head(30).to_string(index=False)}")

# ------------------------------------------------------------------ 2. Excel helpers
NAVY, LIGHT = "1F3864", "EAF0FA"
INR, INT, PCT = '"₹"#,##0', "#,##0", "0.0%"


def put(ws, r, c, v=None, fmt=None, bold=False, color=None, size=10, fill=None, align=None):
    cell = ws.cell(r, c, v)
    cell.font = Font(name="Arial", size=size, bold=bold, color=color)
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = PatternFill("solid", fgColor=fill)
    if align:
        cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    return cell


def header(ws, labels, row=1):
    for i, h in enumerate(labels, 1):
        put(ws, row, i, h, bold=True, color="FFFFFF", fill=NAVY, align="center")
    ws.freeze_panes = ws.cell(row + 1, 1)


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = w


def style_chart(ch, title, x_title=None, y_title=None, y_fmt=None, legend=False):
    ch.title = title
    ch.title.overlay = False
    ch.roundedCorners = False
    if not legend:
        ch.legend = None
    else:
        ch.legend.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    if x_title:
        ch.x_axis.title = x_title
        ch.x_axis.title.overlay = False
    if y_title:
        ch.y_axis.title = y_title
        ch.y_axis.title.overlay = False
    if y_fmt:
        ch.y_axis.number_format = y_fmt
    ch.width, ch.height = 10.8, 7.6


wb = Workbook()
dash = wb.active
dash.title = "Dashboard"

# ------------------------------------------------------------------ 3. Data sheets
# Monthly revenue
m = q["monthly_revenue"]
nm = len(m)
ws_m = wb.create_sheet("Monthly Revenue")
header(ws_m, ["Month", "Orders", "Revenue (₹)", "Avg Order Value (₹)", "MoM Revenue Growth"])
for i, r in enumerate(m.itertuples(), 2):
    put(ws_m, i, 1, r.month)
    put(ws_m, i, 2, int(r.orders), INT)
    put(ws_m, i, 3, float(r.revenue), INR)
    put(ws_m, i, 4, f"=C{i}/B{i}", INR)
    put(ws_m, i, 5, f"=C{i}/C{i-1}-1" if i > 2 else None, PCT)
widths(ws_m, [12, 10, 16, 20, 20])
M_END = nm + 1

# Categories
c = q["category_revenue"]
nc = len(c)
ws_c = wb.create_sheet("Categories")
header(ws_c, ["Category", "Orders", "Units", "Revenue (₹)", "Share of Revenue"])
for i, r in enumerate(c.itertuples(), 2):
    put(ws_c, i, 1, r.category)
    put(ws_c, i, 2, int(r.orders), INT)
    put(ws_c, i, 3, int(r.units), INT)
    put(ws_c, i, 4, float(r.revenue), INR)
    put(ws_c, i, 5, f"=D{i}/SUM($D$2:$D${nc+1})", PCT)
widths(ws_c, [26, 10, 10, 16, 18])
C_END = nc + 1

# State delivery
s = q["state_delivery"]
ns = len(s)
ws_s = wb.create_sheet("State Delivery")
header(ws_s, ["State", "Orders", "Revenue (₹)", "Avg Delivery Days", "Late Orders", "Late Delivery %", "Avg Review"])
for i, r in enumerate(s.itertuples(), 2):
    put(ws_s, i, 1, r.state)
    put(ws_s, i, 2, int(r.orders), INT)
    put(ws_s, i, 3, float(r.revenue), INR)
    put(ws_s, i, 4, float(r.avg_delivery_days), "0.0")
    put(ws_s, i, 5, int(r.late_orders), INT)
    put(ws_s, i, 6, f"=E{i}/B{i}", PCT)
    put(ws_s, i, 7, float(r.avg_review), "0.00")
widths(ws_s, [18, 10, 16, 18, 12, 16, 12])
S_END = ns + 1

# Late vs reviews
lv = q["late_vs_reviews"]
ws_l = wb.create_sheet("Late vs Reviews")
header(ws_l, ["Delivery", "Reviews", "Avg Score", "% Low Reviews (1-2 stars)"])
for i, r in enumerate(lv.itertuples(), 2):
    put(ws_l, i, 1, r.delivery)
    put(ws_l, i, 2, int(r.reviews), INT)
    put(ws_l, i, 3, float(r.avg_score), "0.00")
    put(ws_l, i, 4, f"={float(r.pct_low_reviews)}/100", PCT)
widths(ws_l, [14, 10, 12, 26])

# RFM
f = q["rfm"]
nf = len(f)
ws_r = wb.create_sheet("RFM Segments")
header(ws_r, ["Segment", "Customers", "Avg Recency (days)", "Avg Orders", "Revenue (₹)",
              "% of Customers", "% of Revenue", "Revenue / Customer (₹)"])
for i, r in enumerate(f.itertuples(), 2):
    put(ws_r, i, 1, r.segment)
    put(ws_r, i, 2, int(r.customers), INT)
    put(ws_r, i, 3, float(r.avg_recency_days), INT)
    put(ws_r, i, 4, float(r.avg_orders), "0.00")
    put(ws_r, i, 5, float(r.revenue), INR)
    put(ws_r, i, 6, f"=B{i}/SUM($B$2:$B${nf+1})", PCT)
    put(ws_r, i, 7, f"=E{i}/SUM($E$2:$E${nf+1})", PCT)
    put(ws_r, i, 8, f"=E{i}/B{i}", INR)
widths(ws_r, [22, 12, 20, 12, 16, 16, 14, 22])
R_END = nf + 1

# Cohorts
co = q["cohort"]
cohorts = sorted(co.cohort.unique())
lookup = {(r.cohort, r.month_offset): r.active_customers for r in co.itertuples()}
MAXO = 6
ws_h = wb.create_sheet("Cohort Retention")
put(ws_h, 1, 1, "Active customers by cohort (cohort = month of first order)", bold=True, size=12)
for j, lab in enumerate(["Cohort"] + [f"M{o}" for o in range(MAXO + 1)], 1):
    put(ws_h, 3, j, lab, bold=True, color="FFFFFF", fill=NAVY, align="center")
for ci, coh in enumerate(cohorts):
    r = 4 + ci
    put(ws_h, r, 1, coh)
    for o in range(MAXO + 1):
        if ci + o <= len(cohorts) - 1:   # leave blank beyond the end of the data
            put(ws_h, r, 2 + o, int(lookup.get((coh, o), 0)), INT)
last_cnt = 3 + len(cohorts)
p_title = last_cnt + 3
put(ws_h, p_title, 1, "Retention % (customers active in month N ÷ cohort size)", bold=True, size=12)
for j, lab in enumerate(["Cohort"] + [f"M{o}" for o in range(MAXO + 1)], 1):
    put(ws_h, p_title + 2, j, lab, bold=True, color="FFFFFF", fill=NAVY, align="center")
p_first = p_title + 3
for ci, coh in enumerate(cohorts):
    r, rc = p_first + ci, 4 + ci
    put(ws_h, r, 1, coh)
    for o in range(MAXO + 1):
        col = ws_h.cell(rc, 2 + o).column_letter
        put(ws_h, r, 2 + o, f'=IF({col}{rc}="","",{col}{rc}/$B{rc})', "0%")
p_last = p_first + len(cohorts) - 1
put(ws_h, p_last + 1, 1, "Average", bold=True)
for o in range(MAXO + 1):
    col = ws_h.cell(1, 2 + o).column_letter
    put(ws_h, p_last + 1, 2 + o, f"=AVERAGE({col}{p_first}:{col}{p_last})", "0.0%", bold=True)
ws_h.conditional_formatting.add(
    f"C{p_first}:{ws_h.cell(1, 2 + MAXO).column_letter}{p_last}",
    ColorScaleRule(start_type="min", start_color="FFFFFF", end_type="max", end_color="2E75B6"),
)
widths(ws_h, [12] + [10] * (MAXO + 1))

# ------------------------------------------------------------------ 4. Dashboard
k = q["kpis"].iloc[0]
dash.sheet_view.showGridLines = False
put(dash, 1, 2, "E-commerce Sales & Customer Retention Dashboard", bold=True, size=18, color=NAVY)
put(dash, 2, 2, "Jan 2023 – 20 Dec 2024 · delivered orders only (cancellations excluded) · synthetic dataset · "
                "source: SQL queries in queries.sql", size=9, color="666666")

kpi_defs = [
    ("TOTAL REVENUE", f"=SUM('Monthly Revenue'!C2:C{M_END})", INR),
    ("TOTAL ORDERS", f"=SUM('Monthly Revenue'!B2:B{M_END})", INT),
    ("AVG ORDER VALUE", "=B5/C5", INR),
    ("CUSTOMERS", int(k.customers), INT),
    ("REPEAT CUSTOMER RATE", float(k.repeat_rate_pct) / 100, PCT),
    ("LATE DELIVERY RATE", f"=SUM('State Delivery'!E2:E{S_END})/SUM('State Delivery'!B2:B{S_END})", PCT),
]
for j, (lab, val, fmt) in enumerate(kpi_defs):
    col = 2 + j
    put(dash, 4, col, lab, bold=True, size=8, color="666666", fill=LIGHT, align="center")
    put(dash, 5, col, val, fmt, bold=True, size=16, color=NAVY, fill=LIGHT, align="center")
dash.row_dimensions[5].height = 32
for col in "BCDEFG":
    dash.column_dimensions[col].width = 19
dash.column_dimensions["A"].width = 3

# Chart 1: monthly revenue
ch = LineChart()
ch.add_data(Reference(ws_m, min_col=3, min_row=1, max_row=M_END), titles_from_data=True)
ch.set_categories(Reference(ws_m, min_col=1, min_row=2, max_row=M_END))
style_chart(ch, "Monthly Revenue (₹)", y_fmt='"₹"#,##0')
ch.x_axis.tickLblSkip = 3
ch.series[0].smooth = False
dash.add_chart(ch, "B8")

# Chart 2: category revenue
ch = BarChart()
ch.type = "bar"
ch.add_data(Reference(ws_c, min_col=4, min_row=1, max_row=C_END), titles_from_data=True)
ch.set_categories(Reference(ws_c, min_col=1, min_row=2, max_row=C_END))
style_chart(ch, "Revenue by Category (₹)", y_fmt='"₹"#,##0')
ch.x_axis.scaling.orientation = "maxMin"
dash.add_chart(ch, "E8")

# Chart 3: late delivery % by state
ch = BarChart()
ch.type = "col"
ch.add_data(Reference(ws_s, min_col=6, min_row=1, max_row=S_END), titles_from_data=True)
ch.set_categories(Reference(ws_s, min_col=1, min_row=2, max_row=S_END))
style_chart(ch, "Late Delivery % by State", y_fmt="0%")
dash.add_chart(ch, "B24")

# Chart 4: revenue by RFM segment
ch = BarChart()
ch.type = "col"
ch.add_data(Reference(ws_r, min_col=5, min_row=1, max_row=R_END), titles_from_data=True)
ch.set_categories(Reference(ws_r, min_col=1, min_row=2, max_row=R_END))
style_chart(ch, "Revenue by Customer Segment (RFM, ₹)", y_fmt='"₹"#,##0')
dash.add_chart(ch, "E24")

# Insights (formula-driven so they update with the data)
put(dash, 40, 2, "Key insights", bold=True, size=12, color=NAVY)
ins = [
    f'="Growth: 2024 revenue is "&TEXT(SUM(\'Monthly Revenue\'!C14:C25)/SUM(\'Monthly Revenue\'!C2:C13)-1,"0%")&" higher than 2023."',
    f'="Top category: "&INDEX(Categories!A2:A{C_END},MATCH(MAX(Categories!D2:D{C_END}),Categories!D2:D{C_END},0))&" brings "&TEXT(MAX(Categories!E2:E{C_END}),"0%")&" of revenue."',
    f'="Delivery gap: "&INDEX(\'State Delivery\'!A2:A{S_END},MATCH(MAX(\'State Delivery\'!F2:F{S_END}),\'State Delivery\'!F2:F{S_END},0))&" has "&TEXT(MAX(\'State Delivery\'!F2:F{S_END}),"0%")&" late deliveries vs "&TEXT(MIN(\'State Delivery\'!F2:F{S_END}),"0%")&" in "&INDEX(\'State Delivery\'!A2:A{S_END},MATCH(MIN(\'State Delivery\'!F2:F{S_END}),\'State Delivery\'!F2:F{S_END},0))&"."',
    '="Reviews: late orders average "&TEXT(\'Late vs Reviews\'!C2,"0.0")&" stars vs "&TEXT(\'Late vs Reviews\'!C3,"0.0")&" for on-time orders."',
    f'="Concentration: Champions are "&TEXT(INDEX(\'RFM Segments\'!F2:F{R_END},MATCH("Champions",\'RFM Segments\'!A2:A{R_END},0)),"0%")&" of customers but "&TEXT(INDEX(\'RFM Segments\'!G2:G{R_END},MATCH("Champions",\'RFM Segments\'!A2:A{R_END},0)),"0%")&" of revenue."',
    f'="Retention: on average only "&TEXT(\'Cohort Retention\'!C{p_last+1},"0.0%")&" of customers buy again in the month after their first order."',
]
for i, formula in enumerate(ins):
    put(dash, 41 + i, 2, formula, size=10)

dash.page_setup.orientation = "landscape"
dash.sheet_properties.pageSetUpPr.fitToPage = True
dash.page_setup.fitToWidth = 1
dash.page_setup.fitToHeight = 1

# ------------------------------------------------------------------ 5. About
ws_a = wb.create_sheet("About")
about = [
    ("About this workbook", True),
    ("Data: synthetic Indian e-commerce dataset (generate_data.py, seed 42) with an Olist-style schema.", False),
    ("Period: 1 Jan 2023 to 20 Dec 2024. Dec 2024 is a partial month, so ignore its dip.", False),
    ("Only delivered orders count toward revenue; cancelled orders are excluded.", False),
    ("Raw numbers on each sheet come from queries.sql (SQLite). Ratios, shares, growth and the dashboard KPIs are Excel formulas.", False),
    ("Customers and Repeat Customer Rate on the Dashboard are values from the 'kpis' SQL query.", False),
    ("RFM reference date is 2025-01-01. Recency/Monetary use quartiles; Frequency uses order-count bands.", False),
    ("Cohort retention: blank cells mean the cohort has not yet reached that month in the data.", False),
]
for i, (t, b) in enumerate(about, 1):
    put(ws_a, i, 1, t, bold=b, size=12 if b else 10)
ws_a.column_dimensions["A"].width = 120

wb.save(OUTFILE)
print("\nSaved", OUTFILE)
