# Excel Dashboard Build Guide — UCI Online Retail Sales Analysis

## Genuine source data
Use `data/online_retail_sample_1000.csv`. This is the first 1,000 source rows from UCI's genuine Online Retail dataset, not fabricated data. The original UCI dataset contains 541,909 transaction line items. Attribution, licence and sample limitations are documented in `DATA_SOURCE.md`.

## Workbook structure
Create four sheets: `Raw_Data`, `Clean_Data`, `Analysis`, and `Dashboard`. Import the CSV into `Raw_Data` and convert it to an Excel Table named `RetailRaw`.

The source fields are `InvoiceNo`, `StockCode`, `Description`, `Quantity`, `InvoiceDate`, `UnitPrice`, `CustomerID`, and `Country`.

## Data preparation
- Preserve the original raw data unchanged.
- Create a separate `Clean_Data` table and document every cleaning decision.
- Convert InvoiceDate to a real Excel date/time and Quantity and UnitPrice to numeric fields.
- Flag cancellations where InvoiceNo begins with `C`; do not silently discard them.
- Keep negative quantities visible as returns/cancellations. For a net sales measure, retain the signed quantity.
- CustomerID can be blank; do not invent missing customer identifiers.
- Add a calculated `LineRevenue` column: `=[@Quantity]*[@UnitPrice]`.
- Optionally add `IsCancellation`: `=LEFT([@InvoiceNo],1)="C"`.

## KPI cards
Use formulas against the prepared table:
- **Net Revenue:** `=SUM(RetailClean[LineRevenue])`
- **Units (net):** `=SUM(RetailClean[Quantity])`
- **Invoices:** `=COUNTA(UNIQUE(RetailClean[InvoiceNo]))` (Excel 365; cancellation invoices remain visible)
- **Unique Products:** `=COUNTA(UNIQUE(RetailClean[StockCode]))`
- **Countries:** `=COUNTA(UNIQUE(RetailClean[Country]))`
- **Customers with ID:** `=COUNTA(UNIQUE(FILTER(RetailClean[CustomerID],RetailClean[CustomerID]<>"")))`

If reporting gross sales separately, define the cancellation/return exclusion rule clearly and calculate it as a separate measure. Never call the 1,000-row sample the full 541,909-row dataset.

## Analysis tables and charts
Build PivotTables:
1. Revenue by Country — Rows: Country; Values: Sum of LineRevenue.
2. Monthly Revenue — Rows: InvoiceDate grouped by month; Values: Sum of LineRevenue.
3. Top Products — Rows: Description or StockCode; Values: Sum of Quantity and Sum of LineRevenue.
4. Cancellation/Return Review — Rows: IsCancellation; Values: Count of InvoiceNo and Sum of Quantity.
5. Customer Purchase Summary — Rows: CustomerID; Values: Count of InvoiceNo and Sum of LineRevenue; filter out blank CustomerID only for this customer-level view.

Use a column chart for revenue by country, a line chart for monthly revenue, a horizontal bar chart for top products, and a small cancellation summary chart.

## Interactive dashboard
Add slicers for Country and StockCode/Product and a Timeline for InvoiceDate. Connect them to relevant PivotTables. Use a dark navy and teal design, hide gridlines, add clear chart titles and note that the source is a 2010–2011 UK retailer dataset.

## Business questions
- Which countries contribute the most net revenue?
- Which products account for the most quantity and revenue?
- How does monthly revenue change across the sample's date range?
- How many records are cancellation invoices or negative-quantity returns?
- How do results change when blank CustomerID records are excluded from customer-level analysis?

## Refresh and quality checks
Keep the raw sheet unchanged. Refresh all PivotTables after changing the clean table. Verify row counts, date parsing, blank CustomerID values, cancellation flags and signed quantities. Do not interpret the first 1,000 rows as a representative random sample.

**Status:** Genuine UCI source sample and provenance note are in this repository. This guide is an implementation plan; a finished native `.xlsx` dashboard has not yet been uploaded.
