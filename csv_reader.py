import csv
from openpyxl import Workbook
from openpyxl.styles import Font

INPUT_FILE = "inventory_export.csv"
OUTPUT_FILE = "low_stock_report.xlsx"

THRESHOLD = 20

book = Workbook()

sheet = book.active

sheet.append(["PRODUCT", "SKU", "LOCATION", "QTY", "STATUS"])

for cell in sheet[1]:
  
    cell.font = Font(bold=True)

found = 0
try:
    with open (INPUT_FILE,encoding="utf-8",newline="") as file:
        reader = csv.DictReader(file)

        for s in reader:

            qty = s["Available (not editable)"]

            try:
                qty = int(qty)
            except ValueError:
                continue
       
            if qty < THRESHOLD:
            
                if qty == 0:
                    status = "OUT OF STOCK"
           
                elif qty < 5:
                    status = "CRITICAL"
                else:
                    status = "LOW"
            
                sheet.append([s["Title"], s["SKU"], s["Location"], qty, status])
                found = found + 1

except FileNotFoundError:
    print(INPUT_FILE,"Not found. Place the file in this folder and run it again.")
    exit()
except KeyError as miss:
    print("The expected column is missing in the CSV file.",miss)
    print("Use the Shopify Inventory export file.")
    exit()

for character in ["A", "B", "C", "D", "E"]:
    longest = 0

    for cell in sheet[character]:
        length = len(str(cell.value))
        if length > longest:
            longest = length

    sheet.column_dimensions[character].width = longest + 2

if found == 0:
    print("No low stock products found.")

book.save(OUTPUT_FILE)