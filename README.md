# Automated Sales Report Generator

A Python script that reads raw sales data from an Excel file and generates a formatted, multi-sheet summary report.

## Features
- Total sales and profit by category and by region
- Average sales and profit per category and region
- Formatted Excel output: titles, colored headers, borders, auto-fitted columns

## Input
`input/sales.xlsx` with columns: Order_ID, Date, Region, Category, Sales, Profit

## Output
`output/sales_summary_report.xlsx` with four sheets:
- Sales Category Report
- Profit Category Report
- Sales Region Report
- Profit Region Report

## Technologies
Python, pandas, openpyxl

## How to Run
```bash
pip install -r requirements.txt
python sales_report.py
```

## Project Structure
```
├── input/sales.xlsx
├── output/sales_summary_report.xlsx
├── sales_report.py
├── requirements.txt
└── README.md
```

## Business Value
Replaces repetitive manual Excel work with consistent, ready-to-share sales and profit reports.
