# Excel Sales War Room 📊

One-page live Excel dashboard built on **2,000 rows** of sales data.
Pick a Region from one dropdown — KPIs, Monthly Trend, and Product Profit update automatically.

![Sales War Room](images/war-room.jpg)

## 🔴 Live Demo
👉 **Download Excel:** [excel-sales-war-room.xlsx](excel-sales-war-room.xlsx)  
Open it → Change Region in `B3` → Full dashboard updates.

## ✨ What it does
- **1 Dropdown = Full Dashboard:** Select `All / North / South / East / West` in `B3` and everything updates.
- **KPIs:** Total Revenue, Total Profit, Avg Margin, Total Units
- **Monthly Trend Chart:** Jan–Dec Revenue trend (Column Chart)
- **Product Table:** Revenue, Profit & Margin by Product
- **Insight Box:** Which product makes money, which only makes revenue.

## 📈 Key Insights (All Regions)
| Metric | Value |
| :--- | :--- |
| Total Revenue | ₹12,86,47,140 |
| Total Profit | ₹2,17,95,536 |
| Avg Margin | 17% |
| Total Units | 8,953 |

- **Notebook** has the highest margin **40%** despite lowest revenue.
- **Laptop** drives highest revenue (₹6.54 Cr) but margin is only **14%**.
- **West** region is lowest at ₹3.04 Cr — needs attention.

## 🛠️ How it was built
- **Tools:** MS Excel, SUMIFS, IFERROR, Data Validation, Charts
- **No VBA / No Pivot:** Pure formulas so anyone can audit it.
- **Data:** `Data` sheet (2,000 rows) → `Dashboard` sheet (1 page)

### Core Formulas Used
```excel
Total Revenue = SUMIFS(Data!I:I, Data!C:C, $B$3)
Total Profit  = SUMIFS(Data!J:J, Data!C:C, $B$3)
Avg Margin    = IFERROR(Profit / Revenue, 0)
Product Profit = SUMIFS(Data!J:J, Data!C:C, $B$3, Data!D:D, Product)
