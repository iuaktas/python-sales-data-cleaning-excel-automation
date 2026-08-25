from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter


# --------------------------------------------------
# FILE PATHS
# --------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_FILE = OUTPUT_DIR / "sales_report.xlsx"


# --------------------------------------------------
# LOAD DATA
# --------------------------------------------------

def load_data():
    sales_file = DATA_DIR / "sales_dirty.csv"
    products_file = DATA_DIR / "products.csv"
    customers_file = DATA_DIR / "customers.csv"

    required_files = [
        sales_file,
        products_file,
        customers_file
    ]

    for file in required_files:
        if not file.exists():
            raise FileNotFoundError(
                f"Required file not found: {file}"
            )

    sales = pd.read_csv(sales_file)
    products = pd.read_csv(products_file)
    customers = pd.read_csv(customers_file)

    return sales, products, customers


# --------------------------------------------------
# VALIDATE AND CLEAN SALES DATA
# --------------------------------------------------

def validate_and_clean_sales(sales):
    sales = sales.copy()

    original_rows = len(sales)

    # Convert date values safely.
    sales["date"] = pd.to_datetime(
        sales["date"],
        errors="coerce"
    )

    # Convert numeric columns safely.
    sales["quantity"] = pd.to_numeric(
        sales["quantity"],
        errors="coerce"
    )

    sales["unit_price"] = pd.to_numeric(
        sales["unit_price"],
        errors="coerce"
    )

    # Validation masks.
    duplicate_mask = sales.duplicated(keep=False)
    invalid_date_mask = sales["date"].isna()
    missing_customer_mask = sales["customer_id"].isna()
    missing_product_mask = sales["product_id"].isna()
    missing_price_mask = sales["unit_price"].isna()

    invalid_quantity_mask = (
        sales["quantity"].isna()
        | (sales["quantity"] <= 0)
    )

    invalid_rows_mask = (
        duplicate_mask
        | invalid_date_mask
        | missing_customer_mask
        | missing_product_mask
        | missing_price_mask
        | invalid_quantity_mask
    )

    # Keep problematic records for audit/reporting.
    data_issues = sales[invalid_rows_mask].copy()

    def get_issue_reason(row):
        issues = []

        if duplicate_mask.loc[row.name]:
            issues.append("Duplicate record")

        if pd.isna(row["date"]):
            issues.append("Invalid date")

        if pd.isna(row["customer_id"]):
            issues.append("Missing customer ID")

        if pd.isna(row["product_id"]):
            issues.append("Missing product ID")

        if pd.isna(row["unit_price"]):
            issues.append("Missing price")

        if pd.isna(row["quantity"]) or row["quantity"] <= 0:
            issues.append("Invalid quantity")

        return ", ".join(issues)

    data_issues["issue_reason"] = data_issues.apply(
        get_issue_reason,
        axis=1
    )

    # Validation statistics.
    stats = {
        "original_rows": original_rows,
        "duplicate_rows": int(sales.duplicated().sum()),
        "invalid_dates": int(invalid_date_mask.sum()),
        "missing_customer_ids": int(
            missing_customer_mask.sum()
        ),
        "missing_product_ids": int(
            missing_product_mask.sum()
        ),
        "missing_prices": int(
            missing_price_mask.sum()
        ),
        "invalid_quantities": int(
            invalid_quantity_mask.sum()
        )
    }

    # Remove duplicate records.
    clean_sales = sales.drop_duplicates()

    # Remove unusable rows.
    clean_sales = clean_sales.dropna(
        subset=[
            "date",
            "customer_id",
            "product_id",
            "quantity",
            "unit_price"
        ]
    )

    # Remove zero or negative quantities.
    clean_sales = clean_sales[
        clean_sales["quantity"] > 0
    ]

    clean_sales = clean_sales.reset_index(drop=True)

    # Calculate revenue.
    clean_sales["total_amount"] = (
        clean_sales["quantity"]
        * clean_sales["unit_price"]
    )

    stats["clean_rows"] = len(clean_sales)
    stats["removed_rows"] = (
        original_rows - len(clean_sales)
    )
    stats["issue_rows"] = len(data_issues)

    return clean_sales, data_issues, stats


# --------------------------------------------------
# MERGE DATA
# --------------------------------------------------

def merge_data(sales, products, customers):
    sales_products = sales.merge(
        products,
        on="product_id",
        how="left",
        validate="many_to_one"
    )

    final_data = sales_products.merge(
        customers,
        on="customer_id",
        how="left",
        validate="many_to_one"
    )

    return final_data


# --------------------------------------------------
# ANALYZE DATA
# --------------------------------------------------

def analyze_data(final_data, stats):
    if final_data.empty:
        raise ValueError(
            "No valid sales records remain after cleaning."
        )

    total_revenue = final_data["total_amount"].sum()

    product_revenue = (
        final_data
        .groupby("product_name")["total_amount"]
        .sum()
        .sort_values(ascending=False)
    )

    customer_revenue = (
        final_data
        .groupby("customer_name")["total_amount"]
        .sum()
        .sort_values(ascending=False)
    )

    category_revenue = (
        final_data
        .groupby("category")["total_amount"]
        .sum()
        .sort_values(ascending=False)
    )

    total_units = final_data["quantity"].sum()
    valid_orders = len(final_data)

    average_order_value = (
        total_revenue / valid_orders
    )

    top_product = product_revenue.index[0]
    top_customer = customer_revenue.index[0]
    top_category = category_revenue.index[0]

    summary_data = pd.DataFrame({
        "Metric": [
            "Total Revenue",
            "Valid Orders",
            "Rejected Records",
            "Units Sold",
            "Average Order Value",
            "Top Product",
            "Top Customer",
            "Top Category"
        ],
        "Value": [
            total_revenue,
            valid_orders,
            stats["removed_rows"],
            int(total_units),
            average_order_value,
            top_product,
            top_customer,
            top_category
        ]
    })

    analysis = {
        "total_revenue": total_revenue,
        "product_revenue": product_revenue,
        "customer_revenue": customer_revenue,
        "category_revenue": category_revenue,
        "summary_data": summary_data,
        "top_product": top_product,
        "top_customer": top_customer,
        "top_category": top_category
    }

    return analysis


# --------------------------------------------------
# CREATE EXCEL REPORT
# --------------------------------------------------

def create_excel_report(
    sales,
    products,
    customers,
    final_data,
    data_issues,
    analysis
):
    OUTPUT_DIR.mkdir(exist_ok=True)

    with pd.ExcelWriter(
        OUTPUT_FILE,
        engine="openpyxl"
    ) as writer:

        analysis["summary_data"].to_excel(
            writer,
            sheet_name="Summary",
            index=False
        )

        sales.to_excel(
            writer,
            sheet_name="Sales",
            index=False
        )

        products.to_excel(
            writer,
            sheet_name="Products",
            index=False
        )

        customers.to_excel(
            writer,
            sheet_name="Customers",
            index=False
        )

        final_data.to_excel(
            writer,
            sheet_name="Final Data",
            index=False
        )

        data_issues.to_excel(
            writer,
            sheet_name="Data Issues",
            index=False
        )

        analysis["product_revenue"].reset_index().to_excel(
            writer,
            sheet_name="Product Revenue",
            index=False
        )

        analysis["customer_revenue"].reset_index().to_excel(
            writer,
            sheet_name="Customer Revenue",
            index=False
        )

        analysis["category_revenue"].reset_index().to_excel(
            writer,
            sheet_name="Category Revenue",
            index=False
        )


# --------------------------------------------------
# EXCEL FORMATTING
# --------------------------------------------------

def format_excel_report():
    workbook = load_workbook(OUTPUT_FILE)

    # General sheet formatting.
    for worksheet in workbook.worksheets:

        for cell in worksheet[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(
                horizontal="center"
            )

        for column_cells in worksheet.columns:
            max_length = 0

            column_letter = get_column_letter(
                column_cells[0].column
            )

            for cell in column_cells:
                if cell.value is not None:
                    cell_length = len(
                        str(cell.value)
                    )

                    max_length = max(
                        max_length,
                        cell_length
                    )

            worksheet.column_dimensions[
                column_letter
            ].width = min(max_length + 2, 40)

        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = (
            worksheet.dimensions
        )

    # Date formatting.
    for sheet_name in [
        "Sales",
        "Final Data",
        "Data Issues"
    ]:
        worksheet = workbook[sheet_name]

        for cell in worksheet["B"][1:]:
            cell.number_format = "dd.mm.yyyy"

    # Currency formatting for Sales.
    sales_sheet = workbook["Sales"]

    for cell in sales_sheet["F"][1:]:
        cell.number_format = '#,##0.00 "TL"'

    for cell in sales_sheet["G"][1:]:
        cell.number_format = '#,##0.00 "TL"'

    # Currency formatting for revenue sheets.
    for sheet_name in [
        "Product Revenue",
        "Customer Revenue",
        "Category Revenue"
    ]:
        worksheet = workbook[sheet_name]

        for cell in worksheet["B"][1:]:
            cell.number_format = '#,##0.00 "TL"'

    # --------------------------------------------------
    # SUMMARY DASHBOARD
    # --------------------------------------------------

    summary_sheet = workbook["Summary"]

    summary_sheet.insert_rows(1, amount=2)

    summary_sheet.merge_cells("A1:B1")
    summary_sheet["A1"] = "SALES REPORT"

    summary_sheet["A1"].font = Font(
        bold=True,
        size=18
    )

    summary_sheet["A1"].alignment = Alignment(
        horizontal="center"
    )

    for cell in summary_sheet[3]:
        cell.font = Font(
            bold=True,
            size=12
        )

        cell.alignment = Alignment(
            horizontal="center"
        )

    for row in range(4, 12):
        summary_sheet[f"A{row}"].font = Font(
            bold=True
        )

    # Total Revenue
    summary_sheet["B4"].number_format = (
        '#,##0.00 "TL"'
    )

    # Average Order Value
    summary_sheet["B8"].number_format = (
        '#,##0.00 "TL"'
    )

    summary_sheet.column_dimensions["A"].width = 24
    summary_sheet.column_dimensions["B"].width = 24

    summary_sheet.row_dimensions[1].height = 30
    summary_sheet.row_dimensions[3].height = 22

    summary_sheet.freeze_panes = "A4"
    summary_sheet.auto_filter.ref = "A3:B11"

    # --------------------------------------------------
    # CATEGORY REVENUE CHART
    # --------------------------------------------------

    category_sheet = workbook[
        "Category Revenue"
    ]

    chart = BarChart()

    chart.title = "Revenue by Category"
    chart.y_axis.title = "Revenue (TL)"
    chart.x_axis.title = "Category"

    chart.height = 8
    chart.width = 14

    data = Reference(
        category_sheet,
        min_col=2,
        min_row=1,
        max_row=category_sheet.max_row
    )

    categories = Reference(
        category_sheet,
        min_col=1,
        min_row=2,
        max_row=category_sheet.max_row
    )

    chart.add_data(
        data,
        titles_from_data=True
    )

    chart.set_categories(categories)

    chart.legend = None

    summary_sheet.add_chart(
        chart,
        "D3"
    )

    workbook.save(OUTPUT_FILE)


# --------------------------------------------------
# TERMINAL SUMMARY
# --------------------------------------------------

def print_results(stats, analysis):
    print("\n--- DATA VALIDATION ---")
    print(
        f"Original rows: "
        f"{stats['original_rows']}"
    )
    print(
        f"Duplicate rows: "
        f"{stats['duplicate_rows']}"
    )
    print(
        f"Invalid dates: "
        f"{stats['invalid_dates']}"
    )
    print(
        f"Missing customer IDs: "
        f"{stats['missing_customer_ids']}"
    )
    print(
        f"Missing product IDs: "
        f"{stats['missing_product_ids']}"
    )
    print(
        f"Missing prices: "
        f"{stats['missing_prices']}"
    )
    print(
        f"Invalid quantities: "
        f"{stats['invalid_quantities']}"
    )

    print(
        f"Clean rows: "
        f"{stats['clean_rows']}"
    )

    print(
        f"Removed rows: "
        f"{stats['removed_rows']}"
    )

    print(
        f"Rows listed in Data Issues: "
        f"{stats['issue_rows']}"
    )

    print("\n--- SALES SUMMARY ---")

    print(
        f"Total Revenue: "
        f"{analysis['total_revenue']:.2f} TL"
    )

    print(
        f"Top Product: "
        f"{analysis['top_product']} - "
        f"{analysis['product_revenue'].iloc[0]:.2f} TL"
    )

    print(
        f"Top Customer: "
        f"{analysis['top_customer']} - "
        f"{analysis['customer_revenue'].iloc[0]:.2f} TL"
    )

    print(
        f"Top Category: "
        f"{analysis['top_category']}"
    )


# --------------------------------------------------
# MAIN
# --------------------------------------------------

def main():
    try:
        sales, products, customers = load_data()

        sales, data_issues, stats = (
            validate_and_clean_sales(sales)
        )

        final_data = merge_data(
            sales,
            products,
            customers
        )

        analysis = analyze_data(
            final_data,
            stats
        )

        create_excel_report(
            sales,
            products,
            customers,
            final_data,
            data_issues,
            analysis
        )

        format_excel_report()

        print_results(
            stats,
            analysis
        )

        print(
            f"\nExcel report created successfully:"
            f"\n{OUTPUT_FILE}"
        )

    except PermissionError:
        print(
            "\nERROR: sales_report.xlsx dosyası açık. "
            "Excel dosyasını kapatıp programı "
            "tekrar çalıştır."
        )

    except FileNotFoundError as error:
        print(f"\nERROR: {error}")

    except Exception as error:
        print(
            f"\nUnexpected error: {error}"
        )


if __name__ == "__main__":
    main()