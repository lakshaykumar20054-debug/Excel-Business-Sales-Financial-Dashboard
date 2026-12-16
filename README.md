# Business Sales & Financial Performance Dashboard

**Tools:** Microsoft Excel, Python, pandas, openpyxl, GitHub Actions  
**Dataset:** UCI Machine Learning Repository — Online Retail (CC BY 4.0)  
**Currency:** GBP (£)

[Download the finished Excel workbook](Business_Sales_Financial_Dashboard.xlsx) · [Open the project page](https://lakshaykumar20054-debug.github.io/Excel-Business-Sales-Financial-Dashboard/)

## Project objective
Analyze historical online-retail transactions and present a recruiter-friendly Excel dashboard covering sales performance, product contribution, country performance, monthly trends and cancellation activity.

## Workbook contents
The automated build produces `Business_Sales_Financial_Dashboard.xlsx` with:
- **Dashboard:** headline sales KPIs and charts for monthly revenue and leading countries.
- **Monthly Summary:** revenue, order count and units by month.
- **Country Summary:** revenue, unique orders and units by country.
- **Top Products:** leading products ranked by revenue.
- **Cancellations:** cancellation invoice lines and signed quantities, kept separate from sales KPIs.
- **Read Me:** source attribution and metric definitions.
- **Data Quality:** source row counts, missing-value checks, exclusions and dataset limitations.

## Data source and responsible use
- Original publisher: UCI Machine Learning Repository.
- Dataset: [Online Retail (ID 352)](https://archive.ics.uci.edu/dataset/352/online+retail).
- DOI: [10.24432/C5BW33](https://doi.org/10.24432/C5BW33).
- Licence: [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/).
- The source describes historical transactions from a UK non-store online retailer (2010–2011).
- The workflow downloads the original UCI workbook at build time. The small CSV in `data/` is only a source-row sample for quick inspection, not the full dataset.
- Customer IDs are used only for aggregate counts; no attempt is made to identify customers.

## Metric definitions
- **Revenue:** `Quantity × UnitPrice` for dated, non-cancelled lines with positive quantity and positive unit price.
- **Orders:** distinct invoice numbers within the valid sales lines.
- **Customers:** distinct non-blank CustomerID values within the valid sales lines.
- **Cancellations:** invoices beginning with `C`; excluded from sales KPIs and reviewed separately.
- **Profit and profit margin:** intentionally not calculated. The source does not contain cost-of-goods-sold or expense data, so reporting profit would be unsupported.

## Rebuild locally
1. Install dependencies: `python -m pip install -r requirements.txt`
2. Download the source: `python data/download_dataset.py`
3. Build the workbook: `python build_dashboard.py`

GitHub Actions rebuilds and publishes the workbook when changes are pushed to `main`. The workflow artifact is also retained for download.

## Interpretation limitation
This is a historical dataset from one UK online retailer, not a representative sample of all businesses or current market conditions. Results describe the available source records only.
