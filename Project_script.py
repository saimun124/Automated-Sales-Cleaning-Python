# Automated Sales Data Cleaning and Reporting

## Overview
This Python script automates the cleaning, transformation, and reporting of messy sales data. It reads raw Excel records, fixes formatting issues, calculates financial metrics, and exports a structured multi-sheet Excel report.

## Key Features
1. Deduplication: Removes duplicate order records based on Order_ID.
2. Data Standardization: Trims extra spaces and standardizes Region names to title case.
3. Date Processing: Parses mixed date formats into standard dates and extracts the YYYY-MM Month period.
4. Missing Value Handling: Fills missing Quantity values with 1 and converts them to integers.
5. Metric Calculation: Computes Total_Revenue and Total_Profit for each transaction.
6. Automated Summaries: Generates region-wise and product-wise performance tables sorted by total revenue.
7. Multi-Sheet Export: Saves Clean_Data, Regional_Summary, and Top_Products into a single Excel workbook.

## Tools Used
- Python
- pandas
- openpyxl

## Files in This Repository
- Raw_Messy_Sales.xlsx: Input file containing uncleaned sales records.
- Project_script.py: Python script for automated data cleaning and aggregation.
- Clean_Sales_Report.xlsx: Output Excel report with three organized sheets.
- README.md: Project documentation.

## How to Run
1. Install required libraries using pip install pandas openpyxl.
2. Place Raw_Messy_Sales.xlsx and Project_script.py in the same folder.
3. Run python Project_script.py to generate Clean_Sales_Report.xlsx.
