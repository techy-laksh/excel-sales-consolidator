# Multi-Store Excel Data Consolidator

A lightweight Python automation tool built with `openpyxl` to eliminate manual data entry. It automatically scans a directory of individual retail branch spreadsheets, processes transaction math, and compiles everything into a single, formatted master report.

## The Business Problem
A retail business owner with multiple storefronts receives separate daily sales spreadsheets from every branch manager. Manually opening, copy-pasting, and calculating totals for these sheets takes hours every week and is highly prone to human error.

## The Solution
This script completely automates the workflow in under 2 seconds:
1. Loops through a designated folder (`Store_Data/`) and identifies all Excel files.
2. Reads the sales rows while automatically bypassing the header configurations.
3. Generates a calculated `Total Revenue` column (`Quantity * Price`) on the fly.
4. Tags each row with its source branch name so the owner knows exactly where the sale came from.
5. Appends all data cleanly into a brand new `Final_Master_Sales.xlsx` workbook.

## Tech Stack Used
* Python 3.x
* openpyxl (Excel File Manipulation)
* os (File System Navigation)

## How to Run It

1. Clone this repository or download the script files.
2. Install the required Excel library:
   ```bash
   pip install openpyxl

3.Run the generator script to create sample store files:
python generate_mock_data.py

4.Run the main automation script to merge everything:
python merge_sales.py