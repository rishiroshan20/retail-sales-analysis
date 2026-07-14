# Retail Sales Analysis (Excel)

Excel project I built to practice cleaning messy order data and putting together a dashboard from scratch, no Power Query, just formulas.

## What's in here

- `retail_sales_analysis.xlsx` - the actual workbook
- `retail_orders.csv` - the raw order data on its own, in case you just want the numbers

## Data

The order data is generated, not pulled from a real company - I wanted something with the same kind of messiness you'd actually run into (inconsistent capitalization, a few blanks, some duplicate rows) without dealing with an NDA. 310 orders across 2024-2025, four US regions, three product categories.

## Workbook structure

| Tab | What it does |
|---|---|
| Raw Data | The export as-is. Left messy on purpose - mixed casing in Region, blank Categories, 10 exact duplicate rows. |
| Cleaned Data | Formulas only (`TRIM`, `PROPER`, `DATEVALUE`) pulling from Raw Data. Flags duplicates instead of deleting them, so nothing gets double-counted but the original rows stay intact. |
| Summary Tables | `SUMIFS` / `AVERAGEIFS` / `LARGE` + `INDEX MATCH` rollups by region, category, month, and top customers. |
| Dashboard | KPI cards and four charts, all pointing at Summary Tables. |
| Insights | Notes on what I found and what I'd still want to check. |

There's also a hidden sheet (`Customer Calcs`) doing the per-customer totals behind the Top 10 list - right-click any tab and unhide if you want to see it.

## Dashboard

![Dashboard screenshot](dashboard.png)

## Why formulas instead of PivotTables

Wanted everything to recalculate the second you touch Raw Data, no manual refresh. Next step for me is redoing the same summaries with real native PivotTables + slicers, mostly because that's what most people will assume/ask about in an interview.

## Skills this covers

`SUMIFS` / `AVERAGEIFS` · `INDEX` / `MATCH` · `TRIM` / `PROPER` for text cleanup · deduping without deleting rows · chart building · basic dashboard layout
