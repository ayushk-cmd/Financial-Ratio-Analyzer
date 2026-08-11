# Financial Ratio Analyzer

Takes a small business's income statement and balance sheet line items across one or more years and produces an automated financial ratio analysis report — covering liquidity, profitability, leverage, and efficiency. Built as a demonstration of the kind of financial analysis and automation I offer small business clients.

## The problem it solves

Small businesses have financial statements containing valuable information about their financial health, but analysing them manually is usually:

* Time-consuming, especially when comparing multiple years
* Repetitive to calculate and recalculate financial ratios
* Easy to make calculation errors in
* Difficult to quickly interpret without structured benchmarks

Doing this by hand every year is tedious and makes it harder to identify financial strengths and weaknesses. This script calculates the ratios in seconds and produces a structured Excel report that can be rerun with new financial data.

## What it does

Given financial statement data in a CSV, it produces a formatted Excel workbook with three sheets:

1. **Financial Data** — the income statement and balance sheet line items organized across each available year
2. **Ratio Analysis** — calculates 9 key financial ratios across all years and assesses the latest year's results as Strong, Average, or Weak using general-purpose benchmarks
3. **Trend Chart** — visualizes the trends of key ratios including Net Margin, Return on Equity, and Current Ratio when multiple years are provided

The analysis covers:

* **Liquidity** — Current Ratio, Quick Ratio
* **Profitability** — Gross Margin %, Net Margin %, Return on Equity %, Return on Assets %
* **Leverage** — Debt-to-Equity, Debt Ratio
* **Efficiency** — Asset Turnover

## Example

Tested using a multi-year financial dataset containing income statement and balance sheet line items:

```text
Report generated: ratio_report.xlsx

Ratio summary for 2025:
  Current Ratio: 1.71
  Quick Ratio: 1.25
  Gross Margin %: 42.0
  Net Margin %: 13.53
  Return on Equity %: 36.32
  Return on Assets %: 19.3
  Debt-to-Equity: 0.88
  Debt Ratio: 0.47
  Asset Turnover: 1.43
```

See `financial_data.csv` (input) and `ratio_report.xlsx` (output) in this repo for the full analysis.

## Usage

```bash
pip install pandas openpyxl
python ratio_analyzer.py financial_data.csv ratio_report.xlsx
```

## Customization

Financial ratio benchmarks are defined at the top of the script, making them easy to tailor to a specific client's industry:

```python
BENCHMARKS = {
    "Current Ratio": {"good": 2.0, "warn": 1.0, "higher_is_better": True},
    "Quick Ratio": {"good": 1.0, "warn": 0.5, "higher_is_better": True},
    ...
}
```

The benchmarks classify the latest year's ratios as **Strong**, **Average**, or **Weak**. They are general-purpose guidelines and should be adjusted to reflect the client's actual industry before presenting the analysis.

## Tech used

Python, pandas (financial data processing and ratio calculations), openpyxl (Excel generation, formatting, and charts)

## About

Built by Ayush Kumar — BCom (International Accountancy and Finance) student, ACCA candidate, and freelance finance/automation support for small businesses.
