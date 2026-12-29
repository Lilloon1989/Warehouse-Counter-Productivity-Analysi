# Warehouse Counter Productivity Analysis

An Excel-based warehouse operations reporting portfolio project demonstrating how raw cycle-count activity can be organized into counter-level productivity reporting.

> **Data privacy:** The public project uses entirely synthetic demonstration records. No employer, customer, associate, SKU, warehouse-location, or operational source data is included. The portfolio workbook was recreated as a safe demonstration and is not the original company workbook.

## Project overview

This project models a reporting workflow used in warehouse inventory operations:
- Organize count activity by date, completion time, task type, and counter.
- Separate reactive counts from ABC counts.
- Summarize activity by counter.
- Highlight variance events and synthetic variance value.
- Present key metrics and charts on an Excel dashboard.

## Workbook contents

| Worksheet | Purpose |
|---|---|
| Dashboard | KPI cards, counter performance table, and charts |
| Sample Data | 1,200 synthetic count records |
| Counter Summary | Formula-driven counter totals and variance metrics |
| Data Dictionary | Definitions for the demonstration fields |

## Excel techniques demonstrated

- `COUNTIFS` for task-type and counter-level count totals
- `SUMIFS` for variance and value aggregation
- Structured Excel tables and filters
- Conditional formatting
- Dashboard KPI formulas
- Bar charts for counter productivity comparisons

## Files

- `generate_report.py` — Python script that creates the synthetic workbook.
- `docs/PROJECT_OVERVIEW.md` — business context, workflow, and limitations.
- `docs/DATA_DICTIONARY.md` — field definitions and synthetic-data notes.

## Recreate the workbook

1. Install Python 3.10 or newer.
2. Install the dependency: `pip install openpyxl`.
3. Run: `python generate_report.py`.
4. Open `warehouse_counter_productivity_report.xlsx` in Microsoft Excel.

The workbook recalculates formulas when opened in Excel.

## Professional context

The reporting concept reflects practical warehouse inventory-control work: turning count activity into a structured view of workload, count mix, and inventory exceptions. The public workbook is an independently recreated demonstration using synthetic data; it does not reproduce or disclose an employer's internal records or systems.

## Limitations

- All associates, SKUs, locations, dates, quantities, and costs are fictional.
- Synthetic variance values are for demonstrating calculations only.
- This is an Excel reporting demonstration, not a live WMS integration.
