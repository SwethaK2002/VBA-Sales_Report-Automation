# VBA Sales Report Automation

Automates a manual Excel reporting workflow end-to-end: imports raw CSV
sales data, cleans and standardizes it, builds a PivotTable and chart,
assembles a dynamic dashboard, and exports a timestamped PDF report —
all with a single click.

## What it does
- Imports raw CSV data
- Cleans it: removes duplicates, fixes inconsistent dates/casing,
  drops invalid rows
- Builds a PivotTable and chart summarizing sales by region/category
- Generates a dynamic one-page dashboard with live KPI formulas
- Auto-exports a timestamped PDF report
- Includes folder automation to batch-process multiple CSV files

## How to use it
1. Open `VBA_Sales_Automation.xlsm`
2. Place `Raw_Sales_Data.csv` in the same folder
3. Enable macros
4. Click the "Refresh Report" button

## Project structure
- `VBA_Modules/` — each module exported as readable `.bas` files
- `Raw_Sales_Data.csv` — sample raw data (with intentional messiness
  for the cleaning logic to handle)
- `screenshots/` — dashboard and output examples

## Skills demonstrated
VBA automation, data cleaning, PivotTables, dynamic dashboards,
performance optimization, error handling, file/folder automation
