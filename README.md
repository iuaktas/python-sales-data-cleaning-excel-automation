# Python Sales Data Cleaning & Excel Automation

A Python-based data cleaning, analysis, and Excel reporting automation project built with **Pandas** and **openpyxl**.

The project processes raw sales CSV files, detects data-quality problems, cleans invalid records, combines sales data with product and customer information, performs revenue analysis, and generates a formatted Excel report with a summary dashboard.

## Features

* Reads multiple CSV files automatically
* Detects duplicate records
* Detects invalid dates
* Detects missing customer and product IDs
* Detects missing prices
* Detects zero or negative quantities
* Separates problematic records into a `Data Issues` report
* Removes unusable records before analysis
* Merges sales, product, and customer datasets
* Calculates total sales revenue
* Calculates average order value
* Identifies top products, customers, and categories
* Generates product, customer, and category revenue reports
* Creates a formatted Excel workbook
* Adds a summary dashboard and category revenue chart
* Automatically formats dates, currency values, filters, and column widths
* Handles locked Excel files with a user-friendly error message

## Project Workflow

```text
Raw CSV Data
     ↓
Data Validation
     ↓
Data Cleaning
     ↓
Data Issues Report
     ↓
Dataset Merge
     ↓
Sales Analysis
     ↓
Excel Report
     ↓
Summary Dashboard
```

## Example Dataset

The included synthetic dataset contains:

* 500 raw sales records
* 50 customers
* 20 products
* Multiple product categories
* Intentionally inserted data-quality issues for testing

During the example run:

* 500 raw records were processed
* 15 invalid records were removed
* 485 valid records were analyzed
* Problematic rows were retained separately for auditing

All customer names, emails, and transactions in the example data are synthetic.

## Excel Output

The generated `sales_report.xlsx` contains:

* `Summary`
* `Sales`
* `Products`
* `Customers`
* `Final Data`
* `Data Issues`
* `Product Revenue`
* `Customer Revenue`
* `Category Revenue`

The Summary worksheet includes key sales KPIs and a revenue-by-category chart.

## Technologies

* Python
* Pandas
* openpyxl
* Excel
* CSV

## Installation

Clone the repository and install the required packages:

```bash
pip install -r requirements.txt
```

## Usage

Run:

```bash
python csv_to_excel.py
```

The generated Excel report will be saved to:

```text
output/sales_report.xlsx
```

## Skills Demonstrated

This project demonstrates practical skills relevant to freelance data-analysis and automation work:

* Data cleaning
* Data validation
* Pandas DataFrames
* Dataset merging
* Data aggregation
* Business KPI calculation
* Excel automation
* Automated reporting
* Error handling
* Reusable Python project structure
