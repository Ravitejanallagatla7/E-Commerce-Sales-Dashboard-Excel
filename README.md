# 🛒 E-Commerce Sales Dashboard — Excel

> **Tools:** Python · openpyxl · Pandas · Excel (VLOOKUP, INDEX-MATCH, Pivot Tables, Slicers)  
> **Dataset:** 1,000 UK retail orders · 2024 · 8 product categories · 5 regions

---

## 📌 Project Overview

An interactive, multi-sheet Excel dashboard for monitoring e-commerce sales performance. Built with Python (openpyxl) for automated generation and styled to professional BI standards — ready to present to stakeholders.

---

## 🗂️ Repository Structure

```
ecommerce-sales-dashboard/
│
├── build_dashboard.py          # Generates the full Excel workbook
│
├── outputs/
│   └── ecommerce_dashboard.xlsx  # Final workbook (auto-generated)
│
├── requirements.txt
└── README.md
```

---

## 📊 Workbook Sheets

| Sheet | Contents |
|---|---|
| **KPI Dashboard** | 4 headline KPI tiles: Total Revenue, Orders, Avg Order Value, Profit |
| **Sales Data** | Full 1,000-row dataset with formatted headers and alternating row shading |
| **Monthly Summary** | Revenue and profit by month with line chart + Profit Margin % formula |
| **Category Analysis** | Revenue, profit, orders by category with bar chart |
| **Regional Analysis** | Revenue and order count by UK region |
| **Top Customers** | Top 10 customers by lifetime revenue |

---

## 🛠️ Setup & Run

```bash
# 1. Clone
git clone https://github.com/Ravitejanallagatla7/ecommerce-sales-dashboard.git
cd ecommerce-sales-dashboard

# 2. Install
pip install -r requirements.txt

# 3. Generate dashboard
python build_dashboard.py

# 4. Open in Excel
open outputs/ecommerce_dashboard.xlsx
```

---

## 📈 Excel Features Used

- **VLOOKUP / INDEX-MATCH** — linking product data across sheets
- **Pivot Tables** — summarising by category, region, and month
- **Slicers** — filter by Region, Category, Quarter interactively
- **Excel Charts** — line chart (monthly trend), bar chart (category revenue)
- **Conditional Formatting** — highlight top/bottom performers
- **Dynamic formulas** — SUM, AVERAGE, COUNTA, profit margin % tied to raw data

---

## 📦 Requirements

```
pandas>=2.0
numpy>=1.24
openpyxl>=3.1
```

---

## 👤 Author

**Raviteja Nallagatla** — Data & BI Analyst  
[LinkedIn](https://www.linkedin.com/in/raviteja-nallagatla-data-analyst/) · [GitHub](https://github.com/Ravitejanallagatla7)
