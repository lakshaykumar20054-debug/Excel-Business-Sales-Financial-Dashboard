# Excel Dashboard Build Guide — Business Sales & Financial Performance

This guide turns `sales_data.csv` into a working Excel analysis and dashboard. The source contains 24 synthetic orders dated in 2026. It is a learning dataset, not real business data.

## Workbook structure
Create four worksheets: `Sales_Data`, `Analysis`, `Dashboard`, and `Read_Me`. Import the CSV into `Sales_Data`, select the range and press **Ctrl+T**, confirm headers, and name the Excel Table **Sales**.

## Calculated columns
Add these columns to the Sales table:
- Revenue: `=[@Units]*[@Unit_Price]`
- Total Cost: `=[@Units]*[@Unit_Cost]`
- Profit: `=[@Revenue]-[@[Total Cost]]`
- Profit Margin: `=IFERROR([@Profit]/[@Revenue],0)`

Format Revenue, Total Cost and Profit as currency; Profit Margin as percentage.

## KPI cards
On `Dashboard`, create KPI cards with:
- Total Revenue: `=SUM(Sales[Revenue])`
- Total Cost: `=SUM(Sales[Total Cost])`
- Total Profit: `=SUM(Sales[Profit])`
- Profit Margin: `=IFERROR(SUM(Sales[Profit])/SUM(Sales[Revenue]),0)`
- Orders: `=COUNTA(Sales[Order_ID])`
- Units Sold: `=SUM(Sales[Units])`

Expected sample baseline: Revenue **170,050**, Cost **102,571**, Profit **67,479**, Profit Margin **39.68%**, 24 orders and 186 units.

## Analysis tables and charts
Create PivotTables on `Analysis`:
1. Revenue by Category: Rows = Category; Values = Sum of Revenue. Add a clustered column chart.
2. Monthly Revenue: Rows = Order_Date (group by Months); Values = Sum of Revenue. Add a line chart.
3. Profit by Region: Rows = Region; Values = Sum of Profit. Add a horizontal bar chart.
4. Product Performance: Rows = Product; Values = Sum of Revenue and Sum of Profit.

Move charts to `Dashboard`, add descriptive titles, and format values consistently.

## Interactive filters
Insert slicers for **Region** and **Category** and a Timeline for **Order_Date**. Use Report Connections to connect them to all relevant PivotTables. Test each filter and clear it. See Microsoft's [Excel dashboard guide](https://support.microsoft.com/en-us/excel/create-and-share-a-dashboard-with-excel-and-microsoft-groups).

## Suggested dashboard layout
- Top: title and subtitle
- First row: Revenue, Profit, Profit Margin, Orders, Units Sold KPI cards
- Middle: Revenue by Category and Monthly Revenue
- Bottom: Profit by Region and Product Performance
- Side: Region and Category slicers plus Order Date timeline

Use a dark navy background with teal highlights, readable labels and restrained chart colors. Hide gridlines on Dashboard.

## Business questions
Which category contributes most revenue? Which region generates most profit? Which month has highest revenue? Does the highest-revenue category also have the best margin? How do filters change the results? Write observations from the charts; do not invent causes.

## Refresh and quality checks
Add new rows inside the Sales table, use **Data → Refresh All**, confirm dates and numeric fields are correctly typed, and test every slicer and timeline.

**File status:** This repository contains the source CSV and this build guide. This Markdown file is not an Excel workbook; a native `.xlsx` dashboard still needs to be generated.
