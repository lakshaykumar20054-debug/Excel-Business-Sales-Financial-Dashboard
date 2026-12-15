from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "data" / "Online Retail.xlsx"
OUT_DIR = ROOT / "outputs"
OUTPUT = OUT_DIR / "Excel_Business_Sales_Dashboard.xlsx"

def main():
    if not SOURCE.exists():
        raise FileNotFoundError(f"Dataset not found: {SOURCE}\nRun: python data/download_dataset.py")

    print("Reading the genuine UCI Online Retail dataset...")
    df = pd.read_excel(SOURCE, engine="openpyxl")
    original_rows = len(df)
    if original_rows != 541909:
        raise ValueError(
            f"Unexpected source row count: {original_rows:,}. "
            "The official UCI Online Retail release should contain 541,909 rows."
        )
    df.columns = [str(c).strip() for c in df.columns]

    required = ["InvoiceNo", "StockCode", "Description", "Quantity", "InvoiceDate", "UnitPrice", "CustomerID", "Country"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"Dataset columns missing: {missing}")

    df["InvoiceDate"] = pd.to_datetime(df["InvoiceDate"], errors="coerce")
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce")
    df["UnitPrice"] = pd.to_numeric(df["UnitPrice"], errors="coerce")
    df["Revenue"] = df["Quantity"] * df["UnitPrice"]

    # Keep completed sales lines only. Cancelled invoices and non-positive
    # quantity/price rows are excluded from sales KPIs, not silently altered.
    valid = (
        df["InvoiceDate"].notna()
        & df["Quantity"].gt(0)
        & df["UnitPrice"].gt(0)
        & ~df["InvoiceNo"].astype(str).str.startswith("C", na=False)
    )
    sales = df.loc[valid].copy()
    sales["Month"] = sales["InvoiceDate"].dt.to_period("M").astype(str)
    sales["Year"] = sales["InvoiceDate"].dt.year
    sales["OrderValue"] = sales["Revenue"]

    if sales.empty:
        raise ValueError("No valid sales rows were found after cleaning.")

    total_revenue = float(sales["Revenue"].sum())
    total_orders = int(sales["InvoiceNo"].nunique())
    total_customers = int(sales["CustomerID"].nunique())
    total_units = int(sales["Quantity"].sum())
    avg_order_value = total_revenue / total_orders if total_orders else 0

    monthly = (sales.groupby("Month", as_index=False)
               .agg(Revenue=("Revenue", "sum"), Orders=("InvoiceNo", "nunique"), Units_Sold=("Quantity", "sum"))
               .sort_values("Month"))
    countries = (sales.groupby("Country", as_index=False)
                 .agg(Revenue=("Revenue", "sum"), Orders=("InvoiceNo", "nunique"), Customers=("CustomerID", "nunique"))
                 .sort_values("Revenue", ascending=False))
    products = (sales.groupby(["StockCode", "Description"], dropna=False, as_index=False)
                .agg(Revenue=("Revenue", "sum"), Units_Sold=("Quantity", "sum"), Orders=("InvoiceNo", "nunique"))
                .sort_values("Revenue", ascending=False).head(20))
    quality = pd.DataFrame([
        ["Original rows", original_rows, "Rows read from the original UCI workbook"],
        ["Valid sales rows", len(sales), "Positive quantity and unit price; valid date; non-cancelled invoice"],
        ["Excluded rows", original_rows - len(sales), "Excluded from sales KPIs using the stated rule"],
        ["Missing customer IDs in valid sales", int(sales["CustomerID"].isna().sum()), "Retained in revenue calculations; customer KPI counts non-null IDs"],
        ["Cancelled invoice rows", int(df["InvoiceNo"].astype(str).str.startswith("C", na=False).sum()), "Excluded from sales KPIs"],
    ], columns=["Metric", "Value", "Definition"])

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    print("Writing workbook and analysis sheets...")
    with pd.ExcelWriter(OUTPUT, engine="openpyxl") as writer:
        monthly.to_excel(writer, sheet_name="Monthly Sales", index=False)
        countries.to_excel(writer, sheet_name="Country Analysis", index=False)
        products.to_excel(writer, sheet_name="Top Products", index=False)
        quality.to_excel(writer, sheet_name="Data Quality", index=False)
        sales[required + ["Revenue", "Month"]].to_excel(writer, sheet_name="Clean Sales Data", index=False)

        dashboard = pd.DataFrame([
            ["BUSINESS SALES DASHBOARD", ""],
            ["Metric", "Value"],
            ["Total Revenue", total_revenue],
            ["Unique Orders", total_orders],
            ["Unique Customers", total_customers],
            ["Units Sold", total_units],
            ["Average Order Value", avg_order_value],
            ["Data Source", "UCI Machine Learning Repository - Online Retail"],
            ["Dataset DOI", "https://doi.org/10.24432/C5BW33"],
            ["Revenue Definition", "Quantity × UnitPrice; this dataset does not include product cost or profit."],
            ["Sales Filter", "Positive quantity and unit price; valid invoice date; cancelled invoices excluded."],
        ], columns=["Dashboard Metric", "Result"])
        dashboard.to_excel(writer, sheet_name="Dashboard", index=False, header=False)

    wb = load_workbook(OUTPUT)
    navy = "14263D"
    teal = "16B8A6"
    pale = "E8F7F5"
    white = "FFFFFF"
    grey = "D9E2EC"
    thin = Side(style="thin", color=grey)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor=navy)
            cell.font = Font(color=white, bold=True)
            cell.alignment = Alignment(horizontal="center")
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.border = Border(bottom=thin)
                if cell.column == 1:
                    cell.font = Font(color=navy, bold=True)
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            max_len = min(max(len(str(c.value or "")) for c in col[:300]) + 2, 42)
            ws.column_dimensions[letter].width = max(12, max_len)

    # Dashboard styling and KPI tiles
    ws = wb["Dashboard"]
    ws.merge_cells("A1:B1")
    ws["A1"].font = Font(size=18, bold=True, color=white)
    ws["A1"].fill = PatternFill("solid", fgColor=navy)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 34
    for r in range(2, 7):
        ws.cell(r, 1).fill = PatternFill("solid", fgColor=pale)
        ws.cell(r, 2).fill = PatternFill("solid", fgColor="F3FAFC")
        ws.cell(r, 1).font = Font(bold=True, color=navy)
        ws.cell(r, 2).font = Font(bold=True, color=teal, size=12)
    ws["B3"].number_format = '"£"#,##0.00'
    ws["B7"].number_format = '"£"#,##0.00'
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 75
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A2:B6"

    # Put charts on a dedicated visible sheet. This avoids the earlier layout
    # problem where charts were positioned far to the right of the KPI table.
    charts_ws = wb.create_sheet("Dashboard Charts")
    charts_ws.sheet_view.showGridLines = False
    charts_ws["A1"] = "BUSINESS SALES — CHARTS"
    charts_ws["A1"].font = Font(size=18, bold=True, color=white)
    charts_ws["A1"].fill = PatternFill("solid", fgColor=navy)
    charts_ws.merge_cells("A1:P1")
    charts_ws.row_dimensions[1].height = 34
    charts_ws.column_dimensions["A"].width = 18

    # Monthly revenue trend chart
    mws = wb["Monthly Sales"]
    chart = LineChart()
    chart.title = "Monthly Revenue Trend"
    chart.y_axis.title = "Revenue (£)"
    chart.x_axis.title = "Month"
    chart.style = 13
    chart.height = 9
    chart.width = 22
    data = Reference(mws, min_col=2, min_row=1, max_row=mws.max_row)
    cats = Reference(mws, min_col=1, min_row=2, max_row=mws.max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    charts_ws.add_chart(chart, "A3")

    # Top 10 countries by revenue chart
    country_ws = wb["Country Analysis"]
    bar = BarChart()
    bar.type = "bar"
    bar.style = 10
    bar.title = "Top 10 Countries by Revenue"
    bar.x_axis.title = "Revenue (£)"
    bar.y_axis.title = "Country"
    bar.height = 11
    bar.width = 22
    data = Reference(country_ws, min_col=2, min_row=1, max_row=min(11, country_ws.max_row))
    cats = Reference(country_ws, min_col=1, min_row=2, max_row=min(11, country_ws.max_row))
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    charts_ws.add_chart(bar, "A22")

    # Make the dashboard the first sheet shown when the workbook opens.
    ws["A13"] = "Charts are on the 'Dashboard Charts' sheet."
    ws["A13"].font = Font(italic=True, color="526579")
    ws.sheet_view.zoomScale = 90
    charts_ws.sheet_view.zoomScale = 75
    wb.active = 0

    # Currency formatting for revenue columns
    for sheet, col in [("Monthly Sales", 2), ("Country Analysis", 2), ("Top Products", 3)]:
        sh = wb[sheet]
        for row in range(2, sh.max_row + 1):
            sh.cell(row, col).number_format = '"£"#,##0.00'
    wb.save(OUTPUT)

    # Re-open the saved file and verify the key sheets and embedded charts.
    check_wb = load_workbook(OUTPUT, read_only=False, data_only=False)
    expected_sheets = {"Dashboard", "Dashboard Charts", "Monthly Sales",
                       "Country Analysis", "Top Products", "Data Quality",
                       "Clean Sales Data"}
    missing_sheets = expected_sheets.difference(check_wb.sheetnames)
    if missing_sheets:
        raise RuntimeError(f"Workbook validation failed; missing sheets: {sorted(missing_sheets)}")
    if len(check_wb["Dashboard Charts"]._charts) != 2:
        raise RuntimeError("Workbook validation failed; expected 2 embedded charts.")
    if check_wb.active.title != "Dashboard":
        raise RuntimeError("Workbook validation failed; Dashboard is not the opening sheet.")
    check_wb.close()

    print("Workbook validation: PASS (7 sheets, 2 charts, Dashboard opens first)")
    print(f"SUCCESS: {OUTPUT}")
    print(f"Rows analysed: {len(sales):,} | Revenue: £{total_revenue:,.2f} | Orders: {total_orders:,}")
    print("Note: Revenue is not profit; the source dataset has no cost field.")

if __name__ == "__main__":
    main()
