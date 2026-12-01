# Shopify Low Stock Report

Reads a Shopify inventory CSV export and creates an Excel report
of products below a stock threshold.

## What it does
- Reads the inventory export file
- Skips items with no tracked stock
- Flags each product: OUT OF STOCK (0), CRITICAL (1-4), LOW (5+)
- Writes an Excel file with auto-sized columns

## How to use
1. Export your inventory from Shopify (Products > Inventory > Export)
2. Put `inventory_export.csv` in the same folder as the script
3. Run: `python low_stock_report.py`
4. Open `low_stock_report.xlsx`

## Settings
Change `THRESHOLD` at the top of the script (default 20).

## Requirements
Python 3, openpyxl (`pip install openpyxl`)