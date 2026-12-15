# Excel Dashboard Build Guide

Source: UCI Online Retail, https://archive.ics.uci.edu/dataset/352/online+retail
License: CC BY 4.0. Citation: Chen (2015), DOI 10.24432/C5BW33.

Import Online Retail.xlsx using Data > Get Data > From Workbook. Preserve the raw query. Set InvoiceDate to Date/Time, Quantity to Whole Number and UnitPrice to Decimal. Add IsCancellation based on InvoiceNo beginning with C. Add LineSales = Quantity * UnitPrice.

Create PivotTables:
1. Monthly sales by InvoiceDate.
2. Sales and order count by Country.
3. Top products by units and sales.
4. Cancellation value and count by month.

Dashboard KPIs: gross sales, distinct orders, identified customers and units sold. Add Country and Month slicers. Format sales as GBP.

Data caveat: UCI does not provide cost of goods sold. Do not calculate profit or margin from fabricated costs. The repository currently contains this build guide, not a completed XLSX workbook.