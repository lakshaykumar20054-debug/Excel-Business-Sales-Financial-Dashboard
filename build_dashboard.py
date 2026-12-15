"""Build a formatted Excel sales dashboard from the official UCI Online Retail dataset."""
from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "data" / "Online Retail.xlsx"
OUT = ROOT / "Business_Sales_Financial_Dashboard.xlsx"
if not SOURCE.exists():
    raise FileNotFoundError("Run the workflow/source download first: data/Online Retail.xlsx")

df = pd.read_excel(SOURCE, engine="openpyxl")
df["InvoiceDate"] = pd.to_datetime(df["InvoiceDate"], errors="coerce")
df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce")
df["UnitPrice"] = pd.to_numeric(df["UnitPrice"], errors="coerce")
df["InvoiceNo"] = df["InvoiceNo"].astype(str)
df["IsCancellation"] = df["InvoiceNo"].str.startswith("C")
df["LineSales"] = df["Quantity"] * df["UnitPrice"]
valid = df[df["InvoiceDate"].notna() & ~df["IsCancellation"] & df["Quantity"].gt(0) & df["UnitPrice"].gt(0)].copy()
valid["Month"] = valid["InvoiceDate"].dt.to_period("M").astype(str)
monthly = valid.groupby("Month", as_index=False).agg(Revenue=("LineSales","sum"), Orders=("InvoiceNo","nunique"), Units=("Quantity","sum"))
country = valid.groupby("Country", as_index=False).agg(Revenue=("LineSales","sum"), Orders=("InvoiceNo","nunique"), Units=("Quantity","sum")).sort_values("Revenue",ascending=False)
products = valid.groupby(["StockCode","Description"],dropna=False,as_index=False).agg(Revenue=("LineSales","sum"), Units=("Quantity","sum"), Orders=("InvoiceNo","nunique")).sort_values("Revenue",ascending=False).head(20)
cancels = df[df["IsCancellation"]].groupby(df["InvoiceDate"].dt.to_period("M").astype(str)).agg(Cancellation_Lines=("InvoiceNo","size"), Cancellation_Quantity=("Quantity","sum")).reset_index(names="Month")
gross_sales=float(valid["LineSales"].sum())
orders=int(valid["InvoiceNo"].nunique())
customers=int(valid["CustomerID"].nunique())
units=int(valid["Quantity"].sum())

wb=Workbook()
dash=wb.active; dash.title="Dashboard"
navy="14243A"; teal="13B8A6"; pale="EAF3F6"; white="FFFFFF"; gray="526273"
dash.sheet_view.showGridLines=False
dash.merge_cells("A1:H1"); dash["A1"]="BUSINESS SALES & FINANCIAL DASHBOARD"; dash["A1"].font=Font(size=18,bold=True,color=white); dash["A1"].fill=PatternFill("solid",fgColor=navy); dash["A1"].alignment=Alignment(vertical="center"); dash.row_dimensions[1].height=34
dash.merge_cells("A2:H2"); dash["A2"]="Official UCI Online Retail transactions | Historical dataset | Currency: GBP"; dash["A2"].font=Font(italic=True,color=gray)
kpis=[("Gross Sales (£)",gross_sales),("Unique Orders",orders),("Identified Customers",customers),("Units Sold",units)]
for i,(label,value) in enumerate(kpis):
    col=1+i*2
    dash.merge_cells(start_row=4,start_column=col,end_row=4,end_column=col+1)
    dash.cell(4,col,label).font=Font(bold=True,color=white); dash.cell(4,col).fill=PatternFill("solid",fgColor=navy)
    dash.merge_cells(start_row=5,start_column=col,end_row=6,end_column=col+1)
    c=dash.cell(5,col,value); c.font=Font(size=16,bold=True,color=teal); c.number_format='"£"#,##0.00' if i==0 else '#,##0'; c.alignment=Alignment(horizontal="center",vertical="center")
def add_table(ws,title,frame):
    ws.sheet_view.showGridLines=False
    ws.append([title]); ws["A1"].font=Font(size=15,bold=True,color=white); ws["A1"].fill=PatternFill("solid",fgColor=navy)
    ws.append(list(frame.columns))
    for cell in ws[2]:
        cell.font=Font(bold=True,color=white); cell.fill=PatternFill("solid",fgColor=teal)
    for row in frame.itertuples(index=False,name=None): ws.append([None if pd.isna(v) else (v.item() if hasattr(v,"item") else v) for v in row])
    ws.freeze_panes="A3"; ws.auto_filter.ref=ws.dimensions
    for col in ws.columns:
        letter=get_column_letter(col[0].column)
        width=min(max(max(len(str(c.value or "")) for c in col)+2,12),34)
        ws.column_dimensions[letter].width=width
    for row in ws.iter_rows(min_row=3):
        for c in row:
            if isinstance(c.value,float): c.number_format='#,##0.00'
add_table(wb.create_sheet("Monthly Summary"),"MONTHLY SALES",monthly)
add_table(wb.create_sheet("Country Summary"),"COUNTRY SALES",country)
add_table(wb.create_sheet("Top Products"),"TOP 20 PRODUCTS BY REVENUE",products)
add_table(wb.create_sheet("Cancellations"),"CANCELLATION LINES (SEPARATE)",cancels)
# Charts use the summary tabs as their source.
line=LineChart(); line.title="Monthly Revenue (£)"; line.y_axis.title="Revenue (£)"; line.x_axis.title="Month"; line.height=7; line.width=15
ws=wb["Monthly Summary"]; line.add_data(Reference(ws,min_col=2,min_row=2,max_row=ws.max_row),titles_from_data=True); line.set_categories(Reference(ws,min_col=1,min_row=3,max_row=ws.max_row)); dash.add_chart(line,"A8")
bar=BarChart(); bar.type="bar"; bar.title="Top 10 Countries by Revenue (£)"; bar.x_axis.title="Revenue (£)"; bar.height=7; bar.width=15
ws=wb["Country Summary"]; bar.add_data(Reference(ws,min_col=2,min_row=2,max_row=min(ws.max_row,12)),titles_from_data=True); bar.set_categories(Reference(ws,min_col=1,min_row=3,max_row=min(ws.max_row,12))); dash.add_chart(bar,"I8")
meta=wb.create_sheet("Read Me")
notes=[
["DATA SOURCE","UCI Machine Learning Repository — Online Retail"],
["Dataset DOI","10.24432/C5BW33"],
["License","CC BY 4.0 — retain source attribution"],
["Source URL","https://archive.ics.uci.edu/dataset/352/online+retail"],
["Metric definition","Revenue = Quantity × UnitPrice for positive-quantity, positive-price non-cancelled lines."],
["Profit limitation","The source has no cost-of-goods-sold field. Profit and margin are intentionally not calculated."],
["Cancellation handling","Invoices beginning with C are excluded from sales KPIs and listed separately."],
["Data scope","Historical UK-based online retail transactions from 2010–2011."],
]
for r in notes: meta.append(r)
meta.column_dimensions["A"].width=25; meta.column_dimensions["B"].width=110
for c in meta[1]: c.font=Font(bold=True,color=white); c.fill=PatternFill("solid",fgColor=navy)
for row in meta.iter_rows(min_row=2):
    row[0].font=Font(bold=True,color=navy)
    row[1].alignment=Alignment(wrap_text=True)
wb.save(OUT)
print(f"Created {OUT.name}; source rows={len(df):,}; valid sales lines={len(valid):,}; gross sales=£{gross_sales:,.2f}")
