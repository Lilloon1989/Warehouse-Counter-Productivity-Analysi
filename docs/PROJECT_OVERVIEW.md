# Project Overview

## Business problem

Warehouse inventory teams need a consistent way to understand count workload, task mix, and inventory exceptions. A raw activity export is difficult to interpret quickly without grouping and summary reporting.

## Demonstration solution

This project creates an Excel report with:
- KPI cards for total, reactive, ABC, and variance-event counts.
- Counter-level activity totals.
- A breakdown of reactive and ABC count work.
- Variance-event and synthetic variance-value summaries.
- A searchable sample-data table and field definitions.

## Workflow

1. Generate a fictional count-activity dataset.
2. Store the records in a structured Excel table.
3. Use COUNTIFS and SUMIFS to aggregate activity by counter and task type.
4. Display the resulting metrics and charts on a dashboard.
5. Review the data dictionary to understand each field.

## Privacy and scope

The workbook is a fresh portfolio recreation using synthetic data. It is not a copy of any employer workbook and does not contain actual employee names, customer information, inventory records, SKU values, locations, or costs.

## What this demonstrates

- Translating an operational reporting need into a repeatable workbook.
- Organizing raw activity data.
- Building formula-driven summaries.
- Comparing workload across counters.
- Communicating operational information through a dashboard.

## Limitations

The sample is static and synthetic. It is not connected to a live warehouse management system, and the synthetic values should not be interpreted as actual operational performance.
