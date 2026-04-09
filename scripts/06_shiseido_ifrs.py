"""
06 Shiseido Ifrs
Cosmetics Industry Financial Data - Verification Scripts
Total scripts in this file: 2
"""

# ======================================================================
# Script 1: Compare Excel vs official Shiseido data
# Session: b5a136bc, Line: 323
# ======================================================================

# Compile all Shiseido IFRS data for comparison

print("=== SHISEIDO OFFICIAL IFRS DATA vs EXCEL (¥ Billions) ===")
print()

# From FY2022 financial statements (FY2021 and FY2022)
# Balance sheet: IFRS transition (Jan 1 2021) | Dec 2021 | Dec 2022
# The 3 columns for BS: IFRS transition | 2021 | 2022

# ASSETS - Dec 2021 | Dec 2022 (from FY2022 FS)
# Cash: 156,503 | 119,036
# AR: 158,791 | 182,069
# Inv: 134,147 | 130,942
# TCA: 512,922 | 524,229 (including assets held for sale)
# TA: 1,300,979 | 1,307,661

# LIABILITIES - Dec 2021 | Dec 2022
# TCL: 413,561 | 389,562 (including liabilities for sale)
# Non-current liabilities: 325,237 | 292,344
# Total liabilities: 738,799 | 681,907

# EQUITY - Dec 2021 | Dec 2022
# Equity attr to owners: 540,695 | 604,259
# Total equity: 562,179 | 625,754

# Bonds+borrowings:
# Dec 2021 Current: 15,730 | Non-current: 145,915 => Total: 161,645
# Dec 2022 Current: 25,990 | Non-current: 140,000 => Total: 165,990

# INCOME STATEMENT - FY2021 | FY2022
# Revenue: 1,009,966 | 1,067,355
# COGS: 271,808 | 323,191
# NI (to owners): 46,909 | 34,202
# Finance costs: 3,829 | 3,627
# EPS: 117.43 | 85.60

# FY2023 (from FY2024 ASR comparatives)
# Revenue: 973,038, COGS: 259,674, NI: 21,749, Finance: 7,574
# TA: 1,255,497, TCL: 368,345, Non-current liabilities: 246,758, TL: 615,104
# Equity attr to owners: 618,748, Total equity: 640,392
# Cash: 104,685, AR: ?, Inv: ?, TCA: ?
# Bonds current: 50,000, Non-current: 110,559
# EPS: 54.43

# FY2024 (from FY2024 ASR)  
# Revenue: 990,586, COGS: 237,394, NI: -10,813, Finance: 6,402
# TA: 1,331,848, TCL: 398,562, Non-current: 278,642, TL: 677,205
# Equity attr to owners: 632,474, Total equity: 654,643
# Cash: 98,479, AR: 154,305, Inv: 160,507
# Bonds current: 107,000, Non-current: 131,620
# EPS: -27.06

# FY2025 (from FY2025 consolidated settlement)
# Revenue: 969,992, COGS: 226,989, NI: -40,680, Finance: 6,284
# TA: 1,267,256, TCL: 344,989, Non-current: 300,996, TL: 645,985
# Equity attr to owners: 600,756, Total equity: 621,270
# Cash: 91,839, AR: 163,329, Inv: 147,135, TCA: 471,514
# Bonds current: 30,000, Non-current: 181,617
# EPS: -101.83

# EXCEL DATA (¥ Billions):
excel = {
    'Cash': [172.1, 119, 104.7, 98.5, 91.8],
    'AR': [147.1, 182.1, 149.7, 154.3, 163.3],
    'Inv': [143.8, 130.9, 149.6, 160.5, 147.1],
    'TCA': [521.5, 524.2, 470, 477.8, 471.5],
    'TA': [1179.4, 1307.7, 1255.5, 1331.8, 1267.3],
    'TCL': [384, 388, 368.3, 398.6, 345],
    'LTD': [264.8, 250, 211.6, 237.4, 275],
    'TL': [611.9, 681.9, 615.1, 677.2, 646],
    'TE': [546.1, 604.3, 618.7, 632.5, 600.8],
    'Rev': [1035.2, 1067.4, 973, 990.6, 970],
    'COGS': [263, 323.2, 259.7, 237.4, 227],
    'NI': [42.4, 34.2, 21.7, -10.8, -40.7],
    'IntExp': [2.4, 2.6, 3, 4.1, 6.3],
    'Shares': [400, 400, 400, 400, 400],
    'Price': [6414, 6471, 4252, 2787, 2278],
    'DPS': [50, 100, 60, 40, 40],
    'EPS': [106.2, 85.6, 54.4, -27.1, -101.8]
}

# OFFICIAL IFRS DATA (¥ Millions -> converted to Billions for comparison)
official = {
    'Cash': [156503, 119036, 104685, 98479, 91839],
    'AR': [158791, 182069, None, 154305, 163329],  # FY2023 AR not available from current data
    'Inv': [134147, 130942, None, 160507, 147135],
    'TCA': [512922, 524229, None, None, 471514],  # Only FY2021 and FY2022 available
    'TA': [1300979, 1307661, 1255497, 1331848, 1267256],
    'TCL': [413561, 389562, 368345, 398562, 344989],
    'TL': [738799, 681907, 615104, 677205, 645985],
    'TE': [540695, 604259, 618748, 632474, 600756],  # equity attr to owners
    'Rev': [1009966, 1067355, 973038, 990586, 969992],
    'COGS': [271808, 323191, 259674, 237394, 226989],
    'NI': [46909, 34202, 21749, -10813, -40680],
    'IntExp': [3829, 3627, 7574, 6402, 6284],  # Finance costs
    'EPS': [117.43, 85.60, 54.43, -27.06, -101.83],
}

years = ['2021', '2022', '2023', '2024', '2025']

for item in ['Cash', 'AR', 'Inv', 'TCA', 'TA', 'TCL', 'TL', 'TE', 'Rev', 'COGS', 'NI', 'IntExp', 'EPS']:
    for i, yr in enumerate(years):
        ex_val = excel[item][i]
        off_val = official[item][i]
        if off_val is None:
            continue
        if item == 'EPS':
            off_b = off_val
        else:
            off_b = round(off_val / 1000, 1) if abs(off_val) >= 100 else off_val
        
        if item == 'EPS':
            diff = abs(ex_val - off_b)
            if diff > 0.1:
                print(f"** {item} {yr}: Excel={ex_val}, Official={off_b} → CHANGE")
        else:
            diff_pct = abs(ex_val - off_b) / max(abs(ex_val), 0.001) * 100
            if diff_pct > 1:
                print(f"** {item} {yr}: Excel={ex_val}B, Official={off_b}B → CHANGE ({diff_pct:.1f}%)")


# ======================================================================
# Script 2: Apply all Shiseido IFRS and L'Oréal source changes to Excel
# Session: b5a136bc, Line: 344
# ======================================================================

import openpyxl

filepath = '/Users/joon/Desktop/Cosmetics_Industry_Analysis/Cosmetics_Industry_Financial_Data.xlsx'
wb = openpyxl.load_workbook(filepath)
ws = wb['Financial Data']

changes = []

def update_cell(row, col, old_val, new_val, label):
    cell = ws.cell(row=row, column=col)
    current = cell.value
    if current != old_val:
        print(f"WARNING: {label} Row {row} Col {col} expected {old_val} but found {current}")
    cell.value = new_val
    changes.append(f"{label}: {old_val} → {new_val}")

# ============================================
# SHISEIDO FY2021 (Col B=2) - JGAAP → IFRS
# ============================================
# Row mapping: openpyxl row = pandas row + 1
# Cash=184, AR=185, Inv=186, TCA=187, TA=188, TCL=189, LTD=190, TL=191, TE=192
# Rev=194, COGS=195, NI=196, IntExp=197, Shares=199, Price=200, DPS=201, EPS=202

col_2021 = 2  # Column B

# Balance Sheet - FY2021 IFRS (from FY2022 consolidated financial statements)
update_cell(184, col_2021, 172.1, 156.5, "Shiseido Cash 2021")
update_cell(185, col_2021, 147.1, 158.8, "Shiseido AR 2021")
update_cell(186, col_2021, 143.8, 134.1, "Shiseido Inv 2021")
update_cell(187, col_2021, 521.5, 512.9, "Shiseido TCA 2021")
update_cell(188, col_2021, 1179.4, 1301.0, "Shiseido TA 2021")
update_cell(189, col_2021, 384, 413.6, "Shiseido TCL 2021")
# LTD stays at 264.8 (matches IFRS: bonds 145.9 + leases 118.9 = 264.8)
update_cell(191, col_2021, 611.9, 738.8, "Shiseido TL 2021")
update_cell(192, col_2021, 546.1, 540.7, "Shiseido TE 2021")

# Income Statement - FY2021 IFRS
update_cell(194, col_2021, 1035.2, 1010.0, "Shiseido Rev 2021")
update_cell(195, col_2021, 263, 271.8, "Shiseido COGS 2021")
update_cell(196, col_2021, 42.4, 46.9, "Shiseido NI 2021")
update_cell(197, col_2021, 2.4, 3.8, "Shiseido IntExp 2021")

# EPS - FY2021 IFRS
update_cell(202, col_2021, 106.2, 117.4, "Shiseido EPS 2021")

# ============================================
# SHISEIDO FY2022-2024 IntExp (Finance costs)
# ============================================
update_cell(197, 3, 2.6, 3.6, "Shiseido IntExp 2022")   # Col C = 2022
update_cell(197, 4, 3, 7.6, "Shiseido IntExp 2023")     # Col D = 2023
update_cell(197, 5, 4.1, 6.4, "Shiseido IntExp 2024")   # Col E = 2024
# FY2025 IntExp=6.3 → Official=6.284 ≈ 6.3, matches

# ============================================
# SHISEIDO LTD (non-current bonds + leases) - update FY2022-2025
# ============================================
update_cell(190, 3, 250, 247.4, "Shiseido LTD 2022")    # Col C
update_cell(190, 4, 211.6, 209.1, "Shiseido LTD 2023")  # Col D
update_cell(190, 5, 237.4, 234.9, "Shiseido LTD 2024")  # Col E
update_cell(190, 6, 275, 273.0, "Shiseido LTD 2025")    # Col F

# ============================================
# L'ORÉAL IntExp 2024 - Net Finance Costs
# ============================================
update_cell(18, 5, 265, 261, "L'Oréal IntExp 2024")  # Row 18 Col E (2024)

# ============================================
# SOURCE CITATIONS
# ============================================

# L'Oréal source (Row 2, Column 1)
old_source_lor = ws.cell(row=2, column=1).value
print(f"L'Oréal old source: {old_source_lor}")
ws.cell(row=2, column=1).value = "Source: L'Oréal Universal Registration Documents (AMF/loreal-finance.com); FY2021-2025 Annual Results Press Releases"
changes.append("L'Oréal source citation updated to AMF/URD")

# Shiseido source (Row 181, Column 1)
old_source_shi = ws.cell(row=181, column=1).value
print(f"Shiseido old source: {old_source_shi}")
ws.cell(row=181, column=1).value = "Source: Shiseido Annual Securities Reports (EDINET/corp.shiseido.com/en/ir/); Consolidated Settlement of Accounts (IFRS)"
changes.append("Shiseido source citation updated to EDINET/Shiseido IR")

# Also check if there's a Data Sources sheet
if 'Data Sources' in wb.sheetnames:
    ds = wb['Data Sources']
    print("\nData Sources sheet exists, checking for L'Oréal and Shiseido rows...")
    for r in range(1, 20):
        val = ds.cell(row=r, column=1).value
        if val:
            print(f"  Row {r}: {val}")

wb.save(filepath)

print(f"\n=== TOTAL CHANGES: {len(changes)} ===")
for c in changes:
    print(f"  • {c}")


