import os
import openpyxl

master_wb = openpyxl.Workbook()
sheet = master_wb.active
sheet.title = "Combined Sales"

# Setup master report layout
headers = ["Date", "Item", "Quantity", "Price", "Total Revenue", "Source Store"]
sheet.append(headers)

folder = "Store_Data"
for file_name in os.listdir(folder):
    if not file_name.endswith(".xlsx"):
        continue
        
    wb = openpyxl.load_workbook(os.path.join(folder, file_name))
    src_sheet = wb.active
    
    # Process rows skipping header
    for row in src_sheet.iter_rows(min_row=2, values_only=True):
        date, item, qty, price = row
        total_rev = qty * price
        store_name = file_name.replace(".xlsx", "")
        
        sheet.append([date, item, qty, price, total_rev, store_name])

master_wb.save("Final_Master_Sales.xlsx")
