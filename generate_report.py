"""
Generate a warehouse counter productivity report using synthetic data only.
Dependency: pip install openpyxl
Run: python generate_report.py
"""
import random
from datetime import date, datetime, time, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule

random.seed(20261229)
OUTPUT = "warehouse_counter_productivity_report.xlsx"
COUNTERS = [f"COUNTER_{i:02d}" for i in range(1, 9)]
AREAS = ["ZONE_A", "ZONE_B", "ZONE_C", "ZONE_D", "ZONE_E"]
TASKS = ["3A - Reactive Count", "7A - ABC Count"]
HEADERS = [
    "Count Date", "Time Completed", "Location ID", "Status",
    "Business Unit", "SKU", "Velocity", "Unit Cost (Synthetic)",
    "System Qty", "Counted Qty", "Qty Variance",
    "Variance Value (Synthetic)", "Outcome", "Empty Location",
    "Task Type", "Counter ID", "Location Area"
]

def build_records(n=1200):
    records = []
    start = date(2026, 11, 2)
    for _ in range(n):
        d = start + timedelta(days=random.randrange(7))
        t = time(random.choice(range(5, 24)), random.randrange(60), random.randrange(60))
        counter = random.choice(COUNTERS)
        area = random.choice(AREAS)
        system_qty = random.randint(0, 45)
        delta = random.choices([0, 1, 2, 3, 4, 5], [82, 9, 5, 2, 1, 1])[0]
        counted_qty = max(0, system_qty + random.choice([-1, 1]) * delta) if delta else system_qty
        variance = abs(counted_qty - system_qty)
        unit_cost = round(random.uniform(1.25, 220), 2)
        records.append([
            d, t, f"{area}-{random.randint(1,20):02d}-{random.randint(1,8):02d}",
            "Complete", area, f"SKU-{random.randint(10000,99999)}",
            random.choice(["A", "B", "C", "X"]), unit_cost, system_qty,
            counted_qty, variance, round(variance * unit_cost, 2),
            "Variance" if variance else "No Variance",
            "Yes" if system_qty == 0 else "No", random.choice(TASKS),
            counter, area
        ])
    return records

def style_header(ws, row=1):
    for cell in ws[row]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17365D")
        cell.alignment = Alignment(wrap_text=True, vertical="center")

def main():
    records = build_records()
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    data = wb.create_sheet("Sample Data")
    summary = wb.create_sheet("Counter Summary")
    dictionary = wb.create_sheet("Data Dictionary")

    data.append(HEADERS)
    for record in records:
        data.append(record)
    style_header(data)
    data.freeze_panes = "A2"
    data.auto_filter.ref = f"A1:Q{len(records)+1}"
    for row in range(2, len(records)+2):
        data.cell(row, 1).number_format = "mmm d, yyyy"
        data.cell(row, 2).number_format = "h:mm:ss AM/PM"
        data.cell(row, 8).number_format = '$#,##0.00'
        data.cell(row, 12).number_format = '$#,##0.00'
    widths = [14,16,18,18,16,16,12,22,12,12,14,26,18,16,24,16,18]
    for col, width in enumerate(widths, 1):
        data.column_dimensions[chr(64+col)].width = width
    table = Table(displayName="SyntheticCountData", ref=f"A1:Q{len(records)+1}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    data.add_table(table)

    summary.append(["Counter ID","Reactive Counts","ABC Counts","Total Counts",
                    "Variance Events","Units Variance","Variance Value (Synthetic)","Share of Total"])
    for r, counter in enumerate(COUNTERS, 2):
        summary.cell(r, 1, counter)
        summary.cell(r, 2, f'=COUNTIFS(\'Sample Data\'!$P:$P,$A{r},\'Sample Data\'!$O:$O,"3A*")')
        summary.cell(r, 3, f'=COUNTIFS(\'Sample Data\'!$P:$P,$A{r},\'Sample Data\'!$O:$O,"7A*")')
        summary.cell(r, 4, f"=B{r}+C{r}")
        summary.cell(r, 5, f'=COUNTIFS(\'Sample Data\'!$P:$P,$A{r},\'Sample Data\'!$M:$M,"Variance")')
        summary.cell(r, 6, f'=SUMIFS(\'Sample Data\'!$K:$K,\'Sample Data\'!$P:$P,$A{r})')
        summary.cell(r, 7, f'=SUMIFS(\'Sample Data\'!$L:$L,\'Sample Data\'!$P:$P,$A{r})')
        summary.cell(r, 8, f"=IFERROR(D{r}/SUM($D$2:$D$9),0)")
        summary.cell(r, 7).number_format = '$#,##0.00'
        summary.cell(r, 8).number_format = '0.0%'
    style_header(summary)
    summary.freeze_panes = "A2"
    for col, width in enumerate([18,18,16,16,18,16,26,18], 1):
        summary.column_dimensions[chr(64+col)].width = width
    st = Table(displayName="CounterSummary", ref="A1:H9")
    st.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    summary.add_table(st)

    dash.sheet_view.showGridLines = False
    dash.merge_cells("A1:H2")
    dash["A1"] = "WAREHOUSE COUNTER PRODUCTIVITY REPORT"
    dash["A1"].font = Font(size=20, bold=True, color="FFFFFF")
    dash["A1"].fill = PatternFill("solid", fgColor="17365D")
    dash["A1"].alignment = Alignment(vertical="center")
    dash.merge_cells("A3:H3")
    dash["A3"] = "Portfolio demonstration | All records and values are synthetic"
    dash["A3"].font = Font(italic=True, color="5B6573")
    cards = [
        ("A5:B5","A6:B7","TOTAL COUNTS","=SUM('Counter Summary'!D2:D9)"),
        ("C5:D5","C6:D7","REACTIVE COUNTS","=SUM('Counter Summary'!B2:B9)"),
        ("E5:F5","E6:F7","ABC COUNTS","=SUM('Counter Summary'!C2:C9)"),
        ("G5:H5","G6:H7","VARIANCE EVENTS",'=COUNTIF(\'Sample Data\'!M2:M1201,"Variance")')
    ]
    for header_range, value_range, label, formula in cards:
        dash.merge_cells(header_range); dash.merge_cells(value_range)
        h = dash[header_range.split(":")[0]]
        v = dash[value_range.split(":")[0]]
        h.value = label; h.font = Font(bold=True, color="FFFFFF")
        h.fill = PatternFill("solid", fgColor="0F6B78")
        h.alignment = Alignment(horizontal="center")
        v.value = formula; v.font = Font(bold=True, size=22, color="17365D")
        v.fill = PatternFill("solid", fgColor="EAF2F8")
        v.alignment = Alignment(horizontal="center", vertical="center")
    dash["A9"] = "COUNTER PERFORMANCE"
    for cell in dash[9][:8]:
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    dash["A9"].font = Font(bold=True, color="FFFFFF")
    labels = ["Counter ID","Reactive","ABC","Total","Variance Events","Units Variance","Variance Value","Share"]
    for col, label in enumerate(labels, 1):
        c = dash.cell(10, col, label)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="17365D")
        c.alignment = Alignment(wrap_text=True)
    for i in range(8):
        r, sr = 11+i, 2+i
        for col, letter in enumerate("ABCDEFGH", 1):
            dash.cell(r, col, f"='Counter Summary'!{letter}{sr}")
        dash.cell(r, 7).number_format = '$#,##0.00'
        dash.cell(r, 8).number_format = '0.0%'
    dash.conditional_formatting.add("D11:D18", ColorScaleRule(
        start_type="min", start_color="FCE4D6", mid_type="percentile",
        mid_value=50, mid_color="FFF2CC", end_type="max", end_color="E2F0D9"))
    chart = BarChart()
    chart.type = "bar"; chart.style = 10
    chart.title = "Total Counts by Counter"
    chart.add_data(Reference(dash, min_col=4, min_row=10, max_row=18), titles_from_data=True)
    chart.set_categories(Reference(dash, min_col=1, min_row=11, max_row=18))
    chart.height = 7; chart.width = 13; chart.legend = None
    dash.add_chart(chart, "A21")
    mix = BarChart()
    mix.type = "col"; mix.style = 11
    mix.title = "Reactive vs. ABC Counts"
    mix.add_data(Reference(dash, min_col=2, max_col=3, min_row=10, max_row=18), titles_from_data=True)
    mix.set_categories(Reference(dash, min_col=1, min_row=11, max_row=18))
    mix.height = 7; mix.width = 13
    dash.add_chart(mix, "E21")
    for col in "ABCDEFGH":
        dash.column_dimensions[col].width = 18
    dash.freeze_panes = "A10"

    dictionary.append(["Field","Description"])
    descriptions = [
        ("Count Date","Synthetic date the count was completed."),
        ("Time Completed","Synthetic completion time."),
        ("Location ID","Fictional warehouse location identifier."),
        ("Status","Synthetic count completion status."),
        ("Business Unit","Fictional operational grouping."),
        ("SKU","Fictional stock keeping unit."),
        ("Velocity","Synthetic inventory velocity category."),
        ("Unit Cost (Synthetic)","Randomized demonstration value, not a real product cost."),
        ("System Qty","Synthetic system quantity before count."),
        ("Counted Qty","Synthetic physical count quantity."),
        ("Qty Variance","Absolute difference between system and counted quantity."),
        ("Variance Value (Synthetic)","Synthetic unit cost multiplied by quantity variance."),
        ("Outcome","No Variance or Variance."),
        ("Empty Location","Whether the synthetic system quantity is zero."),
        ("Task Type","3A Reactive Count or 7A ABC Count."),
        ("Counter ID","Fictional counter identifier."),
        ("Location Area","Fictional warehouse zone.")
    ]
    for item in descriptions:
        dictionary.append(item)
    style_header(dictionary)
    dictionary.column_dimensions["A"].width = 30
    dictionary.column_dimensions["B"].width = 90
    dictionary.freeze_panes = "A2"

    wb.properties.title = "Warehouse Counter Productivity Report - Synthetic Portfolio"
    wb.properties.subject = "Warehouse operations reporting demonstration"
    wb.properties.creator = "Portfolio Demonstration"
    wb.properties.description = "Synthetic data only; no employer or employee records."
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
    wb.save(OUTPUT)
    print(f"Created {OUTPUT} with {len(records)} synthetic records.")

if __name__ == "__main__":
    main()
