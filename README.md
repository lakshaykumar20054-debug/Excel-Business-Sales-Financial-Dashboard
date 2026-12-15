# Business Sales & Financial Performance Dashboard

**Tool:** Microsoft Excel  
**Project type:** EXCEL DASHBOARD

## Overview
Analyze orders, revenue, cost, profit, margins and monthly sales trends with PivotTables, formulas and an interactive dashboard.

## Dataset
- File: `sales_data.csv`
- Records: 24 illustrative sample rows
- Fields: `Order_ID`, `Order_Date`, `Region`, `Category`, `Product`, `Units`, `Unit_Price`, `Unit_Cost`

> The dataset is synthetic and created for learning and portfolio demonstration. It does not contain real personal, employee, financial-account or patient records.

## Suggested workflow
1. Import the CSV into Microsoft Excel.
2. Check data types, missing values and duplicate records.
3. Create summary measures and group-level comparisons.
4. Explore trends, categories and outliers.
5. Build a clear dashboard or analytical report.
6. Write business observations and practical recommendations supported by the data.

## Preview
Open [the project page](index.html) to view the responsive HTML/CSS project overview.

## Repository structure
- `sales_data.csv` — sample dataset
- `index.html` — project overview page
- `styles.css` — responsive dark-theme styling
- Additional analysis guide or scripts are included where applicable.

## Author
Lakshay Kumar · [GitHub](https://github.com/lakshaykumar20054-debug) · [Portfolio](https://lakshaykumar20054-debug.github.io/)


## Excel dashboard build guide
See [Excel_Dashboard_Build_Guide.md](Excel_Dashboard_Build_Guide.md) for calculated columns, KPI formulas, recommended charts and slicers. The repository currently contains the source CSV and guide; the native Excel workbook file is still pending.



## Genuine public dataset (UCI Online Retail)
Use `data/online_retail_sample_1000.csv` as the project source dataset (first 1,000 rows of UCI's original 541,909-row dataset). Do not use the earlier synthetic `sales_data.csv` as real business data. Attribution, licence and sample scope are documented in `DATA_SOURCE.md`. The sample includes cancellations/negative quantities; preserve them in raw data and define whether a KPI reports net sales or excludes cancelled invoices.
