"""
05 Excel Structure
Cosmetics Industry Financial Data - Verification Scripts
Total scripts in this file: 5
"""

# ======================================================================
# Script 1: Map all key rows in Excel
# Session: b5a136bc, Line: 45
# ======================================================================

import pandas as pd
import numpy as np

xlsx_path = '/Users/joon/Desktop/Cosmetics_Industry_Analysis/Cosmetics_Industry_Financial_Data.xlsx'
df = pd.read_excel(xlsx_path, sheet_name='Financial Data', header=None)

# Print all company start rows
for i in range(len(df)):
    val = str(df.iloc[i,0])
    if 'Cash' in val and 'Equiv' in val:
        print(f"Row {i}: {val}")
    if 'Stock Price' in val:
        print(f"Row {i}: {val} | vals={[df.iloc[i,j] for j in range(1,6)]}")
    if 'Shares' in val:
        print(f"Row {i}: {val} | vals={[df.iloc[i,j] for j in range(1,6)]}")
    if 'EPS' in val:
        print(f"Row {i}: {val} | vals={[df.iloc[i,j] for j in range(1,6)]}")
    if 'DPS' in val:
        print(f"Row {i}: {val} | vals={[df.iloc[i,j] for j in range(1,6)]}")
    if 'Interest' in val:
        print(f"Row {i}: {val} | vals={[df.iloc[i,j] for j in range(1,6)]}")
    if 'Long-term' in val:
        print(f"Row {i}: {val} | vals={[df.iloc[i,j] for j in range(1,6)]}")
    if 'Total Liabilities' == val.strip():
        print(f"Row {i}: {val} | vals={[df.iloc[i,j] for j in range(1,6)]}")
    if 'Total Equity' == val.strip():
        print(f"Row {i}: {val} | vals={[df.iloc[i,j] for j in range(1,6)]}")
    if 'Net Income' == val.strip():
        print(f"Row {i}: {val} | vals={[df.iloc[i,j] for j in range(1,6)]}")
    if 'COGS' == val.strip():
        print(f"Row {i}: {val} | vals={[df.iloc[i,j] for j in range(1,6)]}")


# ======================================================================
# Script 2: Check data sources in Excel
# Session: b5a136bc, Line: 138
# ======================================================================

import pandas as pd

xlsx_path = '/Users/joon/Desktop/Cosmetics_Industry_Analysis/Cosmetics_Industry_Financial_Data.xlsx'
df = pd.read_excel(xlsx_path, sheet_name='Financial Data', header=None)

# Print all source rows
print("=== 각 기업 데이터 소스 ===\n")
for i in range(len(df)):
    val = str(df.iloc[i, 0])
    if 'Source' in val or 'source' in val:
        print(f"Row {i}: {val}")
    # Also company name headers
    if any(name in val for name in ["L'Oréal", "Estée", "Coty", "e.l.f.", "Inter Parfums", "Nu Skin", "Shiseido", "Amorepacific"]):
        if 'USD' not in val and 'Auto' not in val and 'Formulas' not in val:
            print(f"Row {i}: {val}")

# Also check Data Sources sheet
print("\n\n=== Data Sources 시트 ===\n")
ds = pd.read_excel(xlsx_path, sheet_name='Data Sources', header=None)
for i in range(len(ds)):
    row_vals = [str(ds.iloc[i, j]) for j in range(ds.shape[1]) if str(ds.iloc[i, j]) != 'nan']
    if row_vals:
        print(f"Row {i}: {' | '.join(row_vals)}")


# ======================================================================
# Script 3: Read Data Sources sheet content
# Session: b5a136bc, Line: 347
# ======================================================================

import openpyxl

filepath = '/Users/joon/Desktop/Cosmetics_Industry_Analysis/Cosmetics_Industry_Financial_Data.xlsx'
wb = openpyxl.load_workbook(filepath)
ds = wb['Data Sources']

# Check current content of L'Oréal and Shiseido rows
for r in [4, 10]:
    for c in range(1, 8):
        v = ds.cell(row=r, column=c).value
        if v:
            print(f"Row {r} Col {c}: {v}")
    print()


# ======================================================================
# Script 4: Update Data Sources sheet for L'Oréal and Shiseido
# Session: b5a136bc, Line: 349
# ======================================================================

import openpyxl

filepath = '/Users/joon/Desktop/Cosmetics_Industry_Analysis/Cosmetics_Industry_Financial_Data.xlsx'
wb = openpyxl.load_workbook(filepath)
ds = wb['Data Sources']

# Update L'Oréal data source
ds.cell(row=4, column=2).value = "L'Oréal Universal Registration Documents (AMF filings); Annual Results Press Releases (FY2021-2025)"
ds.cell(row=4, column=3).value = "https://www.loreal-finance.com/eng/results"

# Update Shiseido data source  
ds.cell(row=10, column=2).value = "Shiseido Annual Securities Reports (EDINET filings, IFRS); Consolidated Settlement of Accounts (FY2021-2025)"
ds.cell(row=10, column=3).value = "https://corp.shiseido.com/en/ir/library/financial_statements/"

wb.save(filepath)
print("Data Sources sheet updated:")
print(f"  L'Oréal: AMF/URD/Annual Results")
print(f"  Shiseido: EDINET/IFRS Annual Securities Reports")


# ======================================================================
# Script 5: Check Amorepacific source citation row
# Session: b5a136bc, Line: 535
# ======================================================================

from openpyxl import load_workbook
wb = load_workbook('Cosmetics_Industry_Financial_Data.xlsx')
ws = wb['Financial Data']

# Check current source citation for Amorepacific (row 230 area)
for row in range(228, 235):
    val = ws.cell(row=row, column=1).value
    val2 = ws.cell(row=row, column=2).value
    if val or val2:
        print(f"Row {row}: A={val}, B={val2}")

# Also check row 232 which might be the source row
source_row = 232
for col in range(1, 8):
    v = ws.cell(row=source_row, column=col).value
    if v:
        print(f"Row {source_row}, Col {col}: {v}")


