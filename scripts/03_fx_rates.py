"""
03 Fx Rates
Cosmetics Industry Financial Data - Verification Scripts
Total scripts in this file: 5
"""

# ======================================================================
# Script 1: Verify FX rates using ECB-based frankfurter.app API
# Session: b5a136bc, Line: 111
# ======================================================================

import json, urllib.request, ssl

ctx = ssl.create_default_context()
ctx.check_hostname = False
ctx.verify_mode = ssl.CERT_NONE

# ============================================================
# Verify FX rates using exchangerate.host (free, no key needed)
# ============================================================
print("=" * 60)
print("FX RATE VERIFICATION (12/31 year-end)")
print("=" * 60)

# Try open.er-api.com or frankfurter.app (ECB-based, free)
for year in [2021, 2022, 2023, 2024, 2025]:
    date = f"{year}-12-31"
    # frankfurter.app uses ECB data (free, no API key)
    url = f"https://api.frankfurter.app/{date}?from=USD&to=EUR,JPY,KRW"
    try:
        req = urllib.request.Request(url)
        with urllib.request.urlopen(req, context=ctx, timeout=10) as resp:
            data = json.loads(resp.read())
        
        rates = data.get('rates', {})
        # API gives USD→X rates. We need EUR/USD (how many $ per €) and JPY/USD (how many ¥ per $)
        eur_per_usd = rates.get('EUR', None)  # This is USD→EUR
        jpy_per_usd = rates.get('JPY', None)  # This is USD→JPY  
        krw_per_usd = rates.get('KRW', None)  # This is USD→KRW
        
        # EUR/USD rate in our context means €1 = $x, so we need 1/eur_per_usd
        eur_usd = round(1 / eur_per_usd, 2) if eur_per_usd else None
        
        actual_date = data.get('date', date)
        print(f"\n{year} (actual date: {actual_date}):")
        print(f"  EUR/USD (€1=$x): {eur_usd}")
        print(f"  JPY/USD (¥x=$1): {jpy_per_usd}")
        print(f"  KRW/USD (₩x=$1): {krw_per_usd}")
    except Exception as e:
        print(f"\n{year}: Error - {e}")


# ======================================================================
# Script 2: Find FX rates in Excel
# Session: b5a136bc, Line: 573
# ======================================================================

from openpyxl import load_workbook
wb = load_workbook('Cosmetics_Industry_Financial_Data.xlsx', data_only=True)
ws = wb['Financial Data']

# Find FX rate rows - search for EUR, JPY, KRW patterns
print("Searching for FX rates in the sheet...")
for row in range(1, 280):
    a_val = ws.cell(row=row, column=1).value
    if a_val and ('EUR' in str(a_val) or 'JPY' in str(a_val) or 'KRW' in str(a_val) or 'FX' in str(a_val) or 'Exchange' in str(a_val) or 'exchange' in str(a_val)):
        vals = [ws.cell(row=row, column=c).value for c in range(1,7)]
        print(f"Row {row}: {vals}")

# Also check the conversion formula rows for Shiseido USD and Amorepacific USD
print("\n--- Shiseido USD section (rows 205-210) ---")
for row in range(205, 212):
    vals = [ws.cell(row=row, column=c).value for c in range(1,7)]
    print(f"Row {row}: {vals}")

print("\n--- Amorepacific USD section (rows 254-260) ---")
for row in range(254, 262):
    vals = [ws.cell(row=row, column=c).value for c in range(1,7)]
    print(f"Row {row}: {vals}")

wb.close()


# ======================================================================
# Script 3: Find FX rate formulas in Excel
# Session: b5a136bc, Line: 576
# ======================================================================

from openpyxl import load_workbook

# Check with formulas (not data_only)
wb = load_workbook('Cosmetics_Industry_Financial_Data.xlsx')
ws = wb['Financial Data']

# Check L'Oréal USD formula rows to find FX reference
print("--- L'Oréal USD formulas (rows 27-35) ---")
for row in range(25, 50):
    a_val = ws.cell(row=row, column=1).value
    b_val = ws.cell(row=row, column=2).value
    if a_val or b_val:
        print(f"Row {row}: A={a_val}, B={b_val}")

# Check all sheet names
print(f"\nSheets: {wb.sheetnames}")

# Check if there's a separate FX sheet
for sheet_name in wb.sheetnames:
    if 'fx' in sheet_name.lower() or 'rate' in sheet_name.lower() or 'exchange' in sheet_name.lower():
        print(f"Found FX sheet: {sheet_name}")

wb.close()


# ======================================================================
# Script 4: Read FX Rates sheet
# Session: b5a136bc, Line: 579
# ======================================================================

from openpyxl import load_workbook
wb = load_workbook('Cosmetics_Industry_Financial_Data.xlsx', data_only=True)
ws = wb['FX Rates']

print("=== FX Rates Sheet (all data) ===")
for row in range(1, 20):
    vals = []
    for col in range(1, 8):
        v = ws.cell(row=row, column=col).value
        vals.append(v)
    if any(v is not None for v in vals):
        print(f"Row {row}: {vals}")

wb.close()


# ======================================================================
# Script 5: Update FX rates to ECB values
# Session: b5a136bc, Line: 594
# ======================================================================

from openpyxl import load_workbook
wb = load_workbook('Cosmetics_Industry_Financial_Data.xlsx')
ws = wb['FX Rates']

# Current values for reference
print("=== BEFORE ===")
for row in range(3, 7):
    vals = [ws.cell(row=row, column=c).value for c in range(1, 7)]
    print(f"Row {row}: {vals}")

# ECB API fresh values (from frankfurter.dev):
# EUR per USD: 2021=0.88292, 2022=0.93756, 2023=0.90498, 2024=0.96256, 2025=0.85106
# JPY per USD: 2021=115.12, 2022=131.88, 2023=141.48, 2024=156.95, 2025=156.67
# KRW per USD: 2021=1188.75, 2022=1260.16, 2023=1297.43, 2024=1474.78, 2025=1444.20

# EUR/USD row 4: "€1 = $x" format → 1 / (EUR per USD)
eur_usd = {
    2: round(1/0.88292, 4),  # 2021 = 1.1326
    3: round(1/0.93756, 4),  # 2022 = 1.0666
    4: round(1/0.90498, 4),  # 2023 = 1.1050
    5: round(1/0.96256, 4),  # 2024 = 1.0389
    6: round(1/0.85106, 4),  # 2025 = 1.1750
}

# JPY/USD row 5: "¥x = $1" format → direct
jpy_usd = {
    2: 115.12,   # 2021
    3: 131.88,   # 2022
    4: 141.48,   # 2023
    5: 156.95,   # 2024
    6: 156.67,   # 2025
}

# KRW/USD row 6: "₩x = $1" format → direct
krw_usd = {
    2: 1188.75,  # 2021
    3: 1260.16,  # 2022
    4: 1297.43,  # 2023
    5: 1474.78,  # 2024
    6: 1444.20,  # 2025
}

changes = []
for col, val in eur_usd.items():
    old = ws.cell(row=4, column=col).value
    ws.cell(row=4, column=col).value = val
    year = 2019 + col
    changes.append(f"EUR/USD {year}: {old} → {val}")

for col, val in jpy_usd.items():
    old = ws.cell(row=5, column=col).value
    ws.cell(row=5, column=col).value = val
    year = 2019 + col
    changes.append(f"JPY/USD {year}: {old} → {val}")

for col, val in krw_usd.items():
    old = ws.cell(row=6, column=col).value
    ws.cell(row=6, column=col).value = val
    year = 2019 + col
    changes.append(f"KRW/USD {year}: {old} → {val}")

# Update source note
ws.cell(row=2, column=1).value = "Source: ECB reference rates via frankfurter.dev API (year-end or last business day)"

wb.save('Cosmetics_Industry_Financial_Data.xlsx')

print("\n=== CHANGES ===")
for c in changes:
    print(c)

print(f"\nTotal: {len(changes)} rates updated")


