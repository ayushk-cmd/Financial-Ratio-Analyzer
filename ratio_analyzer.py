"""
Financial Ratio Analyzer
--------------------------
Takes a small business's income statement + balance sheet line items
(across one or more years) and produces an automated ratio analysis
report covering liquidity, profitability, leverage, and efficiency —
the kind of analysis an accountant or analyst would normally build
by hand in Excel.

Usage:
    python ratio_analyzer.py financial_data.csv report.xlsx

Input CSV format: one row per line item, one column per year.
See financial_data.csv for an example.
"""

import sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import LineChart, Reference

HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
BODY_FONT = Font(name="Arial")
GOOD_FILL = PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid")
WARN_FILL = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
POOR_FILL = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")

BENCHMARKS = {
    "Current Ratio":       {"good": 2.0, "warn": 1.0, "higher_is_better": True},
    "Quick Ratio":         {"good": 1.0, "warn": 0.5, "higher_is_better": True},
    "Gross Margin %":      {"good": 40,  "warn": 20,  "higher_is_better": True},
    "Net Margin %":        {"good": 10,  "warn": 5,   "higher_is_better": True},
    "Return on Equity %":  {"good": 15,  "warn": 8,   "higher_is_better": True},
    "Return on Assets %":  {"good": 8,   "warn": 4,   "higher_is_better": True},
    "Debt-to-Equity":      {"good": 1.0, "warn": 2.0, "higher_is_better": False},
    "Debt Ratio":          {"good": 0.4, "warn": 0.6, "higher_is_better": False},
    "Asset Turnover":      {"good": 1.0, "warn": 0.5, "higher_is_better": True},
}


def rate(ratio_name, value):
    b = BENCHMARKS[ratio_name]
    if value is None:
        return "N/A", None
    if b["higher_is_better"]:
        if value >= b["good"]:
            return "Strong", GOOD_FILL
        elif value >= b["warn"]:
            return "Average", WARN_FILL
        else:
            return "Weak", POOR_FILL
    else:
        if value <= b["good"]:
            return "Strong", GOOD_FILL
        elif value <= b["warn"]:
            return "Average", WARN_FILL
        else:
            return "Weak", POOR_FILL


def load_data(path):
    return pd.read_csv(path, index_col="Line Item")


def compute_ratios(df):
    years = df.columns.tolist()
    results = {}

    for year in years:
        d = df[year]
        revenue = d.get("Revenue", 0)
        cogs = d.get("Cost of Goods Sold", 0)
        net_income = d.get("Net Income", 0)
        current_assets = d.get("Current Assets", 0)
        inventory = d.get("Inventory", 0)
        current_liabilities = d.get("Current Liabilities", 0)
        total_assets = d.get("Total Assets", 0)
        total_liabilities = d.get("Total Liabilities", 0)
        equity = d.get("Shareholders Equity", 0)

        gross_profit = revenue - cogs

        ratios = {
            "Current Ratio": current_assets / current_liabilities if current_liabilities else None,
            "Quick Ratio": (current_assets - inventory) / current_liabilities if current_liabilities else None,
            "Gross Margin %": (gross_profit / revenue * 100) if revenue else None,
            "Net Margin %": (net_income / revenue * 100) if revenue else None,
            "Return on Equity %": (net_income / equity * 100) if equity else None,
            "Return on Assets %": (net_income / total_assets * 100) if total_assets else None,
            "Debt-to-Equity": (total_liabilities / equity) if equity else None,
            "Debt Ratio": (total_liabilities / total_assets) if total_assets else None,
            "Asset Turnover": (revenue / total_assets) if total_assets else None,
        }
        results[year] = ratios

    return results


def build_report(df, ratios, output_path):
    wb = Workbook()
    years = df.columns.tolist()

    ws_data = wb.active
    ws_data.title = "Financial Data"
    ws_data.cell(row=1, column=1, value="Line Item").font = HEADER_FONT
    ws_data.cell(row=1, column=1).fill = HEADER_FILL
    for c, year in enumerate(years, start=2):
        cell = ws_data.cell(row=1, column=c, value=year)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    for r, (item, row) in enumerate(df.iterrows(), start=2):
        ws_data.cell(row=r, column=1, value=item).font = BODY_FONT
        for c, year in enumerate(years, start=2):
            cell = ws_data.cell(row=r, column=c, value=float(row[year]))
            cell.font = BODY_FONT
            cell.number_format = '$#,##0'

    ws_data.column_dimensions["A"].width = 26
    for c in range(2, len(years) + 2):
        ws_data.column_dimensions[chr(64 + c)].width = 14

    ws = wb.create_sheet("Ratio Analysis")
    headers = ["Ratio"] + [str(y) for y in years] + ["Assessment (latest yr)"]
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")

    latest_year = years[-1]
    r = 2
    for ratio_name in BENCHMARKS.keys():
        ws.cell(row=r, column=1, value=ratio_name).font = BODY_FONT
        for c, year in enumerate(years, start=2):
            val = ratios[year][ratio_name]
            cell = ws.cell(row=r, column=c, value=round(val, 2) if val is not None else "N/A")
            cell.font = BODY_FONT
            cell.alignment = Alignment(horizontal="center")

        latest_val = ratios[latest_year][ratio_name]
        label, fill = rate(ratio_name, latest_val)
        assess_cell = ws.cell(row=r, column=len(years) + 2, value=label)
        assess_cell.font = Font(name="Arial", bold=True)
        assess_cell.alignment = Alignment(horizontal="center")
        if fill:
            assess_cell.fill = fill
        r += 1

    ws.column_dimensions["A"].width = 24
    for c in range(2, len(years) + 3):
        ws.column_dimensions[chr(64 + c)].width = 16

    note_row = r + 1
    ws.cell(row=note_row, column=1,
            value="Note: benchmarks are general-purpose guidelines, not industry-specific. "
                  "Adjust thresholds for the client's actual industry before presenting to them.").font = \
        Font(name="Arial", italic=True, size=9)

    if len(years) >= 2:
        ws_chart = wb.create_sheet("Trend Chart")
        ws_chart["A1"] = "Ratio"
        for c, year in enumerate(years, start=2):
            ws_chart.cell(row=1, column=c, value=str(year))

        key_ratios = ["Net Margin %", "Return on Equity %", "Current Ratio"]
        for i, name in enumerate(key_ratios, start=2):
            ws_chart.cell(row=i, column=1, value=name).font = BODY_FONT
            for c, year in enumerate(years, start=2):
                val = ratios[year][name]
                ws_chart.cell(row=i, column=c, value=round(val, 2) if val is not None else None)

        chart = LineChart()
        chart.title = "Key Ratio Trends"
        chart.style = 12
        chart.y_axis.title = "Value"
        chart.x_axis.title = "Year"
        data = Reference(ws_chart, min_col=1, max_col=len(years) + 1, min_row=1, max_row=1 + len(key_ratios))
        chart.add_data(data, titles_from_data=True, from_rows=True)
        chart.width = 20
        chart.height = 11
        ws_chart.add_chart(chart, "A7")

    wb.save(output_path)


if __name__ == "__main__":
    input_path = sys.argv[1] if len(sys.argv) > 1 else "financial_data.csv"
    output_path = sys.argv[2] if len(sys.argv) > 2 else "ratio_report.xlsx"

    df = load_data(input_path)
    ratios = compute_ratios(df)
    build_report(df, ratios, output_path)

    print(f"Report generated: {output_path}")
    latest = df.columns[-1]
    print(f"\nRatio summary for {latest}:")
    for name, val in ratios[latest].items():
        print(f"  {name}: {round(val, 2) if val is not None else 'N/A'}")
