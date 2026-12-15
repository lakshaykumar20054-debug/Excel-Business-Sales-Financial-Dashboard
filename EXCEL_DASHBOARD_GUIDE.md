# Excel dashboard build guide

## Recommended KPIs
- Total Revenue = SUMPRODUCT(Units, Unit_Price)
- Total Cost = SUMPRODUCT(Units, Unit_Cost)
- Gross Profit = Revenue - Cost
- Profit Margin = Gross Profit / Revenue
- Units Sold = SUM(Units)

## Suggested formulas
Assuming the data is formatted as an Excel Table named Sales:
- Revenue column: `=[@Units]*[@Unit_Price]`
- Cost column: `=[@Units]*[@Unit_Cost]`
- Profit column: `=[@Revenue]-[@Cost]`
- Profit Margin: `=IFERROR([@Profit]/[@Revenue],0)`

For inventory: Stock Value = Stock_On_Hand * Unit_Cost; Reorder Flag = IF(Stock_On_Hand<=Reorder_Level,"REORDER","OK").

## Dashboard layout
KPI cards → monthly trend → region/category comparison → top products → slicers for year, region and category.

## Build
Import the CSV, convert it to a Table, add calculated columns, create PivotTables and PivotCharts, then connect slicers to all relevant PivotTables.
