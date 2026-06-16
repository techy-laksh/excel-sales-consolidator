import openpyxl
import os

# Create a folder on your computer to hold the store files
if not os.path.exists("Store_Data"):
    os.makedirs("Store_Data")

# Dummy data for 3 different stores
stores_data = {
    "Store_A.xlsx": [["2026-06-15", "Milk", 10, 40], ["2026-06-15", "Bread", 15, 30]],
    "Store_B.xlsx": [["2026-06-15", "Eggs", 5, 60], ["2026-06-15", "Milk", 12, 40]],
    "Store_C.xlsx": [["2026-06-15", "Bread", 8, 30], ["2026-06-15", "Butter", 20, 50]]
}

# Create the 3 excel files
for file_name, rows in stores_data.items():
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.append(["Date", "Item", "Quantity", "Price"]) # Headers
    for r in rows:
        sheet.append(r)
    wb.save(os.path.join("Store_Data", file_name))

print("Created 'Store_Data' folder with 3 store files!")
