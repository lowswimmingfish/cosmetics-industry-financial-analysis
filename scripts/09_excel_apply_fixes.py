"""
09 Excel Apply Fixes
Cosmetics Industry Financial Data - Verification Scripts
Total scripts in this file: 2
"""

# ======================================================================
# Script 1: Backup original Excel file
# Session: b5a136bc, Line: 60
# ======================================================================

import shutil
import os

# Backup original file
src = '/Users/joon/Desktop/Cosmetics_Industry_Analysis/Cosmetics_Industry_Financial_Data.xlsx'
dst = '/Users/joon/Desktop/Cosmetics_Industry_Analysis/Cosmetics_Industry_Financial_Data_BACKUP.xlsx'
shutil.copy2(src, dst)
print(f"Backup created: {dst}")
print(f"Original size: {os.path.getsize(src)} bytes")


# ======================================================================
# Script 2: Verify final updated values
# Session: b5a136bc, Line: 355
# ======================================================================

import openpyxl
wb = openpyxl.load_workbook('/Users/joon/Desktop/Cosmetics_Industry_Analysis/Cosmetics_Industry_Financial_Data.xlsx', data_only=True)
ws = wb['Financial Data']

print("=== UPDATED L'Oréal EUR ===")
for r, lbl in {2:'Source', 18:'IntExp'}.items():
    vals = [ws.cell(row=r, column=c).value for c in range(1, 7)]
    print(f"Row {r} ({lbl}): {vals}")

print("\n=== UPDATED Shiseido JPY ===")
print(f"Row 181 (Source): {ws.cell(row=181, column=1).value}")
labels = {184:'Cash', 185:'AR', 186:'Inv', 187:'TCA', 188:'TA', 189:'TCL', 190:'LTD', 191:'TL', 192:'TE',
          194:'Rev', 195:'COGS', 196:'NI', 197:'IntExp', 199:'Shares', 200:'Price', 201:'DPS', 202:'EPS'}
for r, lbl in labels.items():
    vals = [ws.cell(row=r, column=c).value for c in range(2, 7)]
    print(f"Row {r} ({lbl}): {vals}")


