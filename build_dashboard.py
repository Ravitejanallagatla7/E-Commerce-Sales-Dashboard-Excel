"""
E-Commerce Sales Dashboard — Excel
====================================
Author : Raviteja Nallagatla
Tools  : Python, openpyxl, Pandas
Output : ecommerce_dashboard.xlsx  (Data + Summary + Dashboard sheets)
"""

import pandas as pd
import numpy as np
import random
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
import os

random.seed(42); np.random.seed(42)
OUTPUT_DIR = "outputs"
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ── GENERATE DATASET ─────────────────────────────────────────────────────────
categories   = ["Electronics","Clothing","Home & Garden","Sports","Beauty","Food & Drink","Toys","Books"]
regions      = ["North","South","East","West","Central"]
statuses     = ["Completed","Returned","Pending","Cancelled"]
cities       = ["London","Manchester","Birmingham","Leeds","Glasgow","Liverpool",
                "Bristol","Sheffield","Edinburgh","Cardiff"]
products     = ["Wireless Headphones","Running Shoes","Coffee Maker","Yoga Mat",
                "Face Serum","Action Figure","Novel Collection","Smart Watch",
                "Winter Jacket","Garden Tools","Protein Powder","Desk Lamp",
                "Backpack","Bluetooth Speaker","Cooking Set","Board Game",
                "Skincare Kit","Cycling Helmet","Kindle Reader","Air Fryer"]
first_n = ["James","Sarah","Michael","Emma","David","Olivia","Robert","Sophie","William","Charlotte"]
last_n  = ["Smith","Johnson","Williams","Brown","Jones","Garcia","Miller","Davis","Wilson","Taylor"]

n = 1000
start = datetime(2024, 1, 1)
dates = [start + timedelta(days=random.randint(0, 364)) for _ in range(n)]
names = [f"{random.choice(first_n)} {random.choice(last_n)}" for _ in range(n)]

raw = {
    "Order ID":       [f"ORD-{10000+i}" for i in range(n)],
    "Order Date":     [d.strftime("%Y-%m-%d") for d in dates],
    "Month":          [d.strftime("%b") for d in dates],
    "Quarter":        [f"Q{((d.month-1)//3)+1}" for d in dates],
    "Customer ID":    [f"CUST-{random.randint(100,500)}" for _ in range(n)],
    "Customer Name":  names,
    "Region":         np.random.choice(regions, n).tolist(),
    "City":           np.random.choice(cities, n).tolist(),
    "Category":       np.random.choice(categories, n).tolist(),
    "Product":        np.random.choice(products, n).tolist(),
    "Quantity":       np.random.randint(1, 10, n).tolist(),
    "Unit Price":     np.round(np.random.uniform(10, 400, n), 2).tolist(),
    "Discount %":     np.random.choice([0,5,10,15,20], n, p=[0.4,0.15,0.2,0.15,0.1]).tolist(),
    "Order Status":   np.random.choice(statuses, n, p=[0.78,0.10,0.08,0.04]).tolist(),
}
df = pd.DataFrame(raw)
df["Revenue"] = np.round(df["Quantity"] * df["Unit Price"] * (1 - df["Discount %"] / 100), 2)
df["Profit"]  = np.round(df["Revenue"] * 0.28, 2)

# ── AGGREGATIONS ─────────────────────────────────────────────────────────────
month_order = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"]
monthly = (df.groupby("Month")[["Revenue","Profit"]]
           .sum().round(2).reindex(month_order).dropna().reset_index())

category_summary = (df.groupby("Category")
                    .agg(Orders=("Order ID","count"),
                         Revenue=("Revenue","sum"),
                         Profit=("Profit","sum"),
                         Avg_Price=("Unit Price","mean"))
                    .round(2).sort_values("Revenue", ascending=False).reset_index())

region_summary = (df.groupby("Region")
                  .agg(Orders=("Order ID","count"),
                       Revenue=("Revenue","sum"),
                       Avg_Order_Value=("Revenue","mean"))
                  .round(2).sort_values("Revenue", ascending=False).reset_index())

top_customers = (df.groupby(["Customer ID","Customer Name"])
                 .agg(Orders=("Order ID","count"), Revenue=("Revenue","sum"))
                 .round(2).sort_values("Revenue", ascending=False)
                 .head(10).reset_index())

# ── STYLES ───────────────────────────────────────────────────────────────────
HEADER_FILL  = PatternFill("solid", fgColor="185FA5")
HEADER_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=10)
TITLE_FONT   = Font(bold=True, color="1a1a2e", name="Arial", size=13)
KPI_FILL     = PatternFill("solid", fgColor="E6F1FB")
KPI_FONT     = Font(bold=True, color="185FA5", name="Arial", size=14)
ALT_FILL     = PatternFill("solid", fgColor="F1EFE8")
BODY_FONT    = Font(name="Arial", size=9)
THIN         = Side(style="thin", color="D3D1C7")
BORDER       = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER       = Alignment(horizontal="center", vertical="center")
RIGHT        = Alignment(horizontal="right", vertical="center")

def style_header_row(ws, row, cols):
    for c in range(1, cols+1):
        cell = ws.cell(row=row, column=c)
        cell.fill  = HEADER_FILL
        cell.font  = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER

def style_data_row(ws, row, cols, alt=False):
    for c in range(1, cols+1):
        cell = ws.cell(row=row, column=c)
        if alt:
            cell.fill = ALT_FILL
        cell.font   = BODY_FONT
        cell.border = BORDER
        if c >= 2:
            cell.alignment = RIGHT

def set_col_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

# ── WORKBOOK ─────────────────────────────────────────────────────────────────
wb = Workbook()

# ── SHEET 1: RAW DATA ─────────────────────────────────────────────────────────
ws_data = wb.active
ws_data.title = "Sales Data"
ws_data.freeze_panes = "A2"

headers = list(df.columns)
ws_data.append(headers)
style_header_row(ws_data, 1, len(headers))

for i, row in df.iterrows():
    ws_data.append(list(row))
    style_data_row(ws_data, i+2, len(headers), alt=(i%2==0))

set_col_widths(ws_data, {
    "A":12,"B":12,"C":7,"D":7,"E":12,"F":22,
    "G":10,"H":14,"I":14,"J":22,"K":9,"L":12,
    "M":11,"N":14,"O":12,"P":12
})

# ── SHEET 2: MONTHLY SUMMARY ──────────────────────────────────────────────────
ws_m = wb.create_sheet("Monthly Summary")
ws_m["A1"] = "Monthly Revenue & Profit Summary"
ws_m["A1"].font = TITLE_FONT
ws_m.merge_cells("A1:D1")
ws_m["A1"].alignment = CENTER

ws_m.append([])
ws_m.append(["Month", "Revenue (£)", "Profit (£)", "Profit Margin %"])
style_header_row(ws_m, 3, 4)

for i, row in monthly.iterrows():
    r = ws_m.max_row + 1
    ws_m.cell(r, 1, row["Month"])
    ws_m.cell(r, 2, row["Revenue"])
    ws_m.cell(r, 3, row["Profit"])
    ws_m.cell(r, 4, f"={get_column_letter(3)}{r}/{get_column_letter(2)}{r}")
    style_data_row(ws_m, r, 4, alt=(i%2==0))
    ws_m.cell(r, 4).number_format = "0.0%"

totals_row = ws_m.max_row + 1
ws_m.cell(totals_row, 1, "TOTAL").font = Font(bold=True, name="Arial", size=9)
ws_m.cell(totals_row, 2, f"=SUM(B4:B{totals_row-1})")
ws_m.cell(totals_row, 3, f"=SUM(C4:C{totals_row-1})")
ws_m.cell(totals_row, 4, f"=C{totals_row}/B{totals_row}")
ws_m.cell(totals_row, 4).number_format = "0.0%"
for c in range(1, 5):
    ws_m.cell(totals_row, c).font = Font(bold=True, name="Arial", size=9)
    ws_m.cell(totals_row, c).fill = KPI_FILL
    ws_m.cell(totals_row, c).border = BORDER

set_col_widths(ws_m, {"A":12,"B":16,"C":14,"D":18})

# Line chart — monthly revenue
chart = LineChart()
chart.title = "Monthly Revenue Trend"
chart.style = 10
chart.y_axis.title = "Revenue (£)"
chart.x_axis.title = "Month"
data_ref = Reference(ws_m, min_col=2, min_row=3, max_row=ws_m.max_row-1)
cats_ref = Reference(ws_m, min_col=1, min_row=4, max_row=ws_m.max_row-1)
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats_ref)
chart.shape = 4
ws_m.add_chart(chart, "F3")

# ── SHEET 3: CATEGORY ANALYSIS ────────────────────────────────────────────────
ws_c = wb.create_sheet("Category Analysis")
ws_c["A1"] = "Sales Performance by Category"
ws_c["A1"].font = TITLE_FONT
ws_c.merge_cells("A1:E1")
ws_c["A1"].alignment = CENTER
ws_c.append([])
ws_c.append(["Category", "Orders", "Revenue (£)", "Profit (£)", "Avg Unit Price (£)"])
style_header_row(ws_c, 3, 5)

for i, row in category_summary.iterrows():
    r = ws_c.max_row + 1
    ws_c.cell(r, 1, row["Category"])
    ws_c.cell(r, 2, row["Orders"])
    ws_c.cell(r, 3, row["Revenue"])
    ws_c.cell(r, 4, row["Profit"])
    ws_c.cell(r, 5, row["Avg_Price"])
    style_data_row(ws_c, r, 5, alt=(i%2==0))

set_col_widths(ws_c, {"A":18,"B":10,"C":16,"D":14,"E":20})

# Bar chart — category revenue
chart2 = BarChart()
chart2.type = "col"
chart2.title = "Revenue by Category"
chart2.style = 10
chart2.y_axis.title = "Revenue (£)"
data_ref2 = Reference(ws_c, min_col=3, min_row=3, max_row=ws_c.max_row)
cats_ref2 = Reference(ws_c, min_col=1, min_row=4, max_row=ws_c.max_row)
chart2.add_data(data_ref2, titles_from_data=True)
chart2.set_categories(cats_ref2)
ws_c.add_chart(chart2, "G3")

# ── SHEET 4: REGIONAL ANALYSIS ────────────────────────────────────────────────
ws_r = wb.create_sheet("Regional Analysis")
ws_r["A1"] = "Sales Performance by Region"
ws_r["A1"].font = TITLE_FONT
ws_r.merge_cells("A1:D1")
ws_r["A1"].alignment = CENTER
ws_r.append([])
ws_r.append(["Region", "Orders", "Revenue (£)", "Avg Order Value (£)"])
style_header_row(ws_r, 3, 4)

for i, row in region_summary.iterrows():
    r = ws_r.max_row + 1
    ws_r.cell(r, 1, row["Region"])
    ws_r.cell(r, 2, row["Orders"])
    ws_r.cell(r, 3, row["Revenue"])
    ws_r.cell(r, 4, row["Avg_Order_Value"])
    style_data_row(ws_r, r, 4, alt=(i%2==0))

set_col_widths(ws_r, {"A":14,"B":10,"C":16,"D":22})

# ── SHEET 5: TOP CUSTOMERS ────────────────────────────────────────────────────
ws_cu = wb.create_sheet("Top Customers")
ws_cu["A1"] = "Top 10 Customers by Revenue"
ws_cu["A1"].font = TITLE_FONT
ws_cu.merge_cells("A1:D1")
ws_cu["A1"].alignment = CENTER
ws_cu.append([])
ws_cu.append(["Customer ID", "Customer Name", "Orders", "Total Revenue (£)"])
style_header_row(ws_cu, 3, 4)

for i, row in top_customers.iterrows():
    r = ws_cu.max_row + 1
    ws_cu.cell(r, 1, row["Customer ID"])
    ws_cu.cell(r, 2, row["Customer Name"])
    ws_cu.cell(r, 3, row["Orders"])
    ws_cu.cell(r, 4, row["Revenue"])
    style_data_row(ws_cu, r, 4, alt=(i%2==0))

set_col_widths(ws_cu, {"A":14,"B":24,"C":10,"D":20})

# ── SHEET 6: KPI DASHBOARD ────────────────────────────────────────────────────
ws_db = wb.create_sheet("KPI Dashboard")
ws_db.sheet_view.showGridLines = False

ws_db["B2"] = "E-COMMERCE SALES DASHBOARD 2024"
ws_db["B2"].font = Font(bold=True, color="1a1a2e", name="Arial", size=16)
ws_db.merge_cells("B2:L2")
ws_db["B2"].alignment = CENTER

# KPI tiles: row 4
kpis = [
    ("B4", "TOTAL REVENUE",   f"=SUM('Sales Data'!O2:O{n+1})"),
    ("E4", "TOTAL ORDERS",    f"=COUNTA('Sales Data'!A2:A{n+1})"),
    ("H4", "AVG ORDER VALUE", f"=AVERAGE('Sales Data'!O2:O{n+1})"),
    ("K4", "TOTAL PROFIT",    f"=SUM('Sales Data'!P2:P{n+1})"),
]
kpi_labels = [
    ("B4", "TOTAL REVENUE (£)"),
    ("E4", "TOTAL ORDERS"),
    ("H4", "AVG ORDER VALUE (£)"),
    ("K4", "TOTAL PROFIT (£)"),
]

for (addr, label), (_, __, formula) in zip(kpi_labels, kpis):
    col = addr[0]
    row_num = int(addr[1])
    label_cell = ws_db[f"{col}{row_num}"]
    label_cell.value = label
    label_cell.font = Font(bold=True, color="5F5E5A", name="Arial", size=9)
    label_cell.fill = KPI_FILL
    label_cell.alignment = CENTER
    label_cell.border = BORDER
    ws_db.merge_cells(f"{col}{row_num}:{chr(ord(col)+1)}{row_num}")

    val_addr = f"{col}{row_num+1}"
    val_cell = ws_db[val_addr]
    val_cell.value = formula
    val_cell.font = KPI_FONT
    val_cell.fill = KPI_FILL
    val_cell.alignment = CENTER
    val_cell.border = BORDER
    ws_db.merge_cells(f"{col}{row_num+1}:{chr(ord(col)+1)}{row_num+1}")

# Instructions cell
ws_db["B8"] = "Dashboard Charts → see Monthly Summary, Category Analysis, and Regional Analysis sheets"
ws_db["B8"].font = Font(italic=True, color="888780", name="Arial", size=9)
ws_db.merge_cells("B8:L8")

set_col_widths(ws_db, {c: 12 for c in ["B","C","D","E","F","G","H","I","J","K","L"]})
for r in range(1, 15):
    ws_db.row_dimensions[r].height = 20
ws_db.row_dimensions[5].height = 28

# ── SAVE ─────────────────────────────────────────────────────────────────────
out_path = f"{OUTPUT_DIR}/ecommerce_dashboard.xlsx"
wb.save(out_path)
print(f"[DONE] Saved: {out_path}")
print(f"  Sheets: Sales Data | Monthly Summary | Category Analysis | Regional Analysis | Top Customers | KPI Dashboard")
print(f"  Rows  : {n:,} orders")
