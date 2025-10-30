#!/usr/bin/env python3
"""
Script to create sample XLSX files for testing the diff tool
"""

import pandas as pd
from pathlib import Path

# Create samples directory
samples_dir = Path('samples')
samples_dir.mkdir(exist_ok=True)

# Sample 1 - Original file
print("Creating sample1.xlsx...")

# Sheet 1: Employee Data
employees1 = pd.DataFrame({
    'ID': [1, 2, 3, 4, 5],
    'Name': ['John Doe', 'Jane Smith', 'Bob Johnson', 'Alice Williams', 'Charlie Brown'],
    'Department': ['Engineering', 'Marketing', 'Sales', 'Engineering', 'HR'],
    'Salary': [75000, 65000, 55000, 80000, 60000],
    'Start Date': ['2020-01-15', '2019-03-20', '2021-06-10', '2018-11-05', '2020-09-01']
})

# Sheet 2: Sales Data
sales1 = pd.DataFrame({
    'Month': ['January', 'February', 'March', 'April'],
    'Revenue': [50000, 55000, 60000, 58000],
    'Expenses': [30000, 32000, 35000, 33000],
    'Profit': [20000, 23000, 25000, 25000]
})

# Sheet 3: Inventory
inventory1 = pd.DataFrame({
    'Product': ['Widget A', 'Widget B', 'Widget C', 'Widget D'],
    'Quantity': [100, 150, 75, 200],
    'Price': [10.99, 15.99, 8.99, 12.99]
})

# Write to Excel with multiple sheets
with pd.ExcelWriter(samples_dir / 'sample1.xlsx', engine='openpyxl') as writer:
    employees1.to_excel(writer, sheet_name='Employees', index=False)
    sales1.to_excel(writer, sheet_name='Sales', index=False)
    inventory1.to_excel(writer, sheet_name='Inventory', index=False)

print("✓ Created sample1.xlsx")

# Sample 2 - Modified file with various changes
print("Creating sample2.xlsx...")

# Sheet 1: Employee Data (with changes)
employees2 = pd.DataFrame({
    'ID': [1, 2, 3, 4, 5, 6],  # Added employee 6
    'Name': ['John Doe', 'Jane Smith', 'Bob Johnson', 'Alice Williams', 'Charlie Brown', 'David Lee'],
    'Department': ['Engineering', 'Sales', 'Sales', 'Engineering', 'HR', 'Marketing'],  # Jane changed department
    'Salary': [78000, 65000, 55000, 85000, 60000, 70000],  # John and Alice got raises
    'Start Date': ['2020-01-15', '2019-03-20', '2021-06-10', '2018-11-05', '2020-09-01', '2023-01-10']
})

# Sheet 2: Sales Data (with changes)
sales2 = pd.DataFrame({
    'Month': ['January', 'February', 'March', 'April', 'May'],  # Added May
    'Revenue': [50000, 58000, 60000, 58000, 62000],  # February revenue increased
    'Expenses': [30000, 32000, 35000, 33000, 36000],
    'Profit': [20000, 26000, 25000, 25000, 26000]  # Recalculated profits
})

# Sheet 3: Inventory (with changes)
inventory2 = pd.DataFrame({
    'Product': ['Widget A', 'Widget B', 'Widget C', 'Widget E'],  # Widget D replaced with Widget E
    'Quantity': [120, 150, 60, 180],  # Quantities updated
    'Price': [10.99, 17.99, 8.99, 14.99]  # Widget B price increased
})

# Sheet 4: New sheet - Marketing Campaigns (not in sample1)
campaigns = pd.DataFrame({
    'Campaign': ['Summer Sale', 'Holiday Promo', 'Spring Launch'],
    'Budget': [10000, 15000, 8000],
    'ROI': [1.5, 2.1, 1.8]
})

# Write to Excel with multiple sheets (note: missing some sheets from sample1)
with pd.ExcelWriter(samples_dir / 'sample2.xlsx', engine='openpyxl') as writer:
    employees2.to_excel(writer, sheet_name='Employees', index=False)
    sales2.to_excel(writer, sheet_name='Sales', index=False)
    inventory2.to_excel(writer, sheet_name='Inventory', index=False)
    campaigns.to_excel(writer, sheet_name='Campaigns', index=False)

print("✓ Created sample2.xlsx")

print("\nSample files created successfully!")
print("\nDifferences between the files:")
print("- Employees sheet: Added 1 employee, salary changes, department change")
print("- Sales sheet: Added May data, revenue changes")
print("- Inventory sheet: Product changes, quantity and price updates")
print("- Campaigns sheet: New sheet in sample2")
print("\nTest the tool with:")
print("  docker-compose run --rm xlsx-diff samples/sample1.xlsx samples/sample2.xlsx")
