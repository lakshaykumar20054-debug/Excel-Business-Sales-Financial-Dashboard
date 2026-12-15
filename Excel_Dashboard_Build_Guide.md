# Excel Dashboard Build Guide

The source dataset is `sales_data.csv`. Convert the imported range to an Excel Table named **Sales** (Ctrl+T).

## Calculated columns
Add these columns to the table:
- **Revenue:** `=[@Units]*[@Unit_Price]`
- **Total Cost:** `=[@Units]*[@Unit_Cost]`
- **Profit:** `=[@Revenue]-[@[Total Cost]]`
- **Profit Margin:** `=IFERROR([@Profit]/[@Revenue],0)`

## KPI formulas
- Total Revenue: `=SUM(Sales[Revenue])`
- Total Cost: `=SUM(Sales[Total Cost])`
- Total Profit: `=SUM(Sales[Profit])`
- Profit Margin: `=IFERROR(SUM(Sales[Profit])/SUM(Sales[Revenue]),0)`
- Units Sold: `=SUM(Sales[Units])`
- Order Count: `=COUNTA(Sales[Order_ID])`

## Dashboard layout
1. Add KPI cards for Revenue, Profit, Margin, Units Sold and Orders.
2. Add a clustered column chart: Revenue by Category.
3. Add a line chart: monthly Revenue (group Order_Date by Month).
4. Add a horizontal bar chart: Profit by Region.
5. Add slicers for Region, Category and Sales Channel (if added).

## Suggested insights
Compare category and regional contribution, identify monthly peaks, and compare profit margin rather than revenue alone. Do not claim a business cause unless the data supports it.

Dataset is synthetic and for learning use only. This guide is not an actual workbook/dashboard file.
