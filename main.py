from pathlib import Path
import pandas as pd
import sys

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


# =========================
# Project directories
# =========================

if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).parent
else:
    BASE_DIR = Path(__file__).resolve().parent

input_folder = BASE_DIR / "input"
output_folder = BASE_DIR / "output"

output_folder.mkdir(exist_ok=True)

output_file = output_folder / "report.xlsx"


# =========================
# Find CSV files
# =========================

csv_files = list(input_folder.glob("*.csv"))

if not csv_files:
    print("No CSV files found in the input folder.")
    input("Press Enter to exit...")
    sys.exit()


print("CSV files found:")
for file in csv_files:
    print(f"- {file.name}")


# =========================
# Read CSV files
# =========================

dataframes = []

for file in csv_files:
    df = pd.read_csv(file)
    dataframes.append(df)


# =========================
# Combine data
# =========================

all_data = pd.concat(dataframes, ignore_index=True)


# =========================
# Clean data
# =========================

all_data = all_data.drop_duplicates().reset_index(drop=True)

all_data["quantity"] = pd.to_numeric(
    all_data["quantity"],
    errors="coerce"
)

all_data["price"] = pd.to_numeric(
    all_data["price"],
    errors="coerce"
)

all_data["total"] = (
    all_data["quantity"] *
    all_data["price"]
)


# =========================
# Sales analysis
# =========================

total_revenue = all_data["total"].sum()
total_units = all_data["quantity"].sum()
average_sale = all_data["total"].mean()

best_product = (
    all_data.groupby("product")["quantity"]
    .sum()
    .idxmax()
)


# =========================
# Terminal summary
# =========================

print("\n--- Sales Data ---")
print(all_data)

print("\n--- Sales Summary ---")

print(f"Total Revenue: {total_revenue:,.2f}")
print(f"Total Units Sold: {total_units:,.0f}")
print(f"Average Sale: {average_sale:,.2f}")
print(f"Best Selling Product: {best_product}")


# =========================
# Create Excel file
# =========================

all_data.to_excel(
    output_file,
    index=False,
    sheet_name="Sales Data"
)

workbook = load_workbook(output_file)

worksheet = workbook["Sales Data"]


# =========================
# Format Sales Data sheet
# =========================

# Bold headers
for cell in worksheet[1]:
    cell.font = Font(bold=True)


# Number formatting
for row in worksheet.iter_rows(min_row=2):

    row[3].number_format = '#,##0.00'
    row[4].number_format = '#,##0.00'


# Auto column width
for column in worksheet.columns:

    max_length = 0
    column_letter = get_column_letter(column[0].column)

    for cell in column:

        if cell.value is not None:

            value = str(cell.value)

            if (
                cell.number_format == '#,##0.00'
                and isinstance(cell.value, (int, float))
            ):
                value = f"{cell.value:,.2f}"

            max_length = max(
                max_length,
                len(value)
            )

    worksheet.column_dimensions[
        column_letter
    ].width = max_length + 2


# =========================
# Create Summary sheet
# =========================

summary = workbook.create_sheet(
    "Summary",
    0
)

summary["A1"] = "Sales Report"

summary["A1"].font = Font(
    bold=True,
    size=16
)


summary["A3"] = "Total Revenue"
summary["B3"] = total_revenue

summary["A4"] = "Total Units Sold"
summary["B4"] = total_units

summary["A5"] = "Average Sale"
summary["B5"] = average_sale

summary["A6"] = "Best Selling Product"
summary["B6"] = best_product


# Bold labels
for cell in summary["A"]:

    if cell.row >= 3:
        cell.font = Font(bold=True)


# Summary number formatting
summary["B3"].number_format = '#,##0.00'
summary["B4"].number_format = '#,##0'
summary["B5"].number_format = '#,##0.00'


# Summary column widths
summary.column_dimensions["A"].width = 25
summary.column_dimensions["B"].width = 25


# =========================
# Save report
# =========================

workbook.save(output_file)

print(f"\nReport saved to: {output_file}")

input("\nPress Enter to exit...")