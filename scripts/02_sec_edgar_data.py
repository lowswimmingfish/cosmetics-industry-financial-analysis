"""
02 Sec Edgar Data
Cosmetics Industry Financial Data - Verification Scripts
Total scripts in this file: 10
"""

# ======================================================================
# Script 1: Pull shares data from SEC EDGAR API
# Session: b5a136bc, Line: 84
# ======================================================================

import json, urllib.request, ssl

# Bypass SSL verification for older Python
ctx = ssl.create_default_context()
ctx.check_hostname = False
ctx.verify_mode = ssl.CERT_NONE

headers = {'User-Agent': 'Mozilla/5.0 (research@example.com)'}

# ============================================================
# 1. SEC EDGAR - Get shares outstanding for US companies
# ============================================================
print("=" * 70)
print("SEC EDGAR - Shares Outstanding (US Companies)")
print("=" * 70)

# SEC EDGAR CIK lookup and company facts API
us_companies = {
    'Estee Lauder': {'cik': '0000858470', 'ticker': 'EL'},
    'Coty': {'cik': '0001024305', 'ticker': 'COTY'},
    'e.l.f. Beauty': {'cik': '0001385613', 'ticker': 'ELF'},
    'Inter Parfums': {'cik': '0000806592', 'ticker': 'IPAR'},
    'Nu Skin': {'cik': '0000070502', 'ticker': 'NUS'},
}

for name, info in us_companies.items():
    cik = info['cik']
    url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
    req = urllib.request.Request(url, headers=headers)
    
    try:
        with urllib.request.urlopen(req, context=ctx, timeout=15) as resp:
            data = json.loads(resp.read())
        
        facts = data.get('facts', {})
        us_gaap = facts.get('us-gaap', {})
        
        # Look for shares outstanding
        shares_keys = [
            'CommonStockSharesOutstanding',
            'CommonStockSharesIssued', 
            'WeightedAverageNumberOfShareOutstandingBasicAndDiluted',
            'WeightedAverageNumberOfDilutedSharesOutstanding',
            'WeightedAverageNumberOfSharesOutstandingBasic',
        ]
        
        print(f"\n--- {name} (CIK: {cik}) ---")
        for key in shares_keys:
            if key in us_gaap:
                units = us_gaap[key].get('shares', [])
                # Get annual (10-K) filings
                annual = [u for u in units if u.get('form') == '10-K']
                if annual:
                    print(f"  {key}:")
                    for entry in annual[-7:]:  # last 7 entries
                        end_date = entry.get('end', '')
                        val = entry.get('val', 0)
                        filed = entry.get('filed', '')
                        print(f"    {end_date}: {val:,.0f} (filed: {filed})")
    except Exception as e:
        print(f"\n--- {name}: Error - {e}")


# ======================================================================
# Script 2: Find correct CIK numbers from SEC
# Session: b5a136bc, Line: 87
# ======================================================================

import json, urllib.request, ssl

ctx = ssl.create_default_context()
ctx.check_hostname = False
ctx.verify_mode = ssl.CERT_NONE
headers = {'User-Agent': 'research-bot research@example.com'}

# First, find correct CIKs using ticker lookup
tickers = ['EL', 'COTY', 'ELF', 'IPAR', 'NUS']
url = "https://efts.sec.gov/LATEST/search-index?q=%22&dateRange=custom&startdt=2024-01-01&enddt=2024-12-31&forms=10-K"

# Use the company tickers JSON file
url = "https://www.sec.gov/files/company_tickers.json"
req = urllib.request.Request(url, headers=headers)
with urllib.request.urlopen(req, context=ctx, timeout=15) as resp:
    data = json.loads(resp.read())

for idx, entry in data.items():
    if entry.get('ticker') in tickers:
        cik = str(entry['cik_str']).zfill(10)
        print(f"{entry['ticker']}: CIK={cik}, Name={entry['title']}")


# ======================================================================
# Script 3: Pull shares from SEC EDGAR with correct CIKs
# Session: b5a136bc, Line: 89
# ======================================================================

import json, urllib.request, ssl

ctx = ssl.create_default_context()
ctx.check_hostname = False
ctx.verify_mode = ssl.CERT_NONE
headers = {'User-Agent': 'research-bot research@example.com'}

us_companies = {
    'Estee Lauder': '0001001250',
    'Coty': '0001024305',
    'e.l.f. Beauty': '0001600033',
    'Inter Parfums': '0000822663',
    'Nu Skin': '0001021561',
}

for name, cik in us_companies.items():
    url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
    req = urllib.request.Request(url, headers=headers)
    
    try:
        with urllib.request.urlopen(req, context=ctx, timeout=15) as resp:
            data = json.loads(resp.read())
        
        us_gaap = data.get('facts', {}).get('us-gaap', {})
        
        print(f"\n{'='*60}")
        print(f"{name} (CIK: {cik})")
        print(f"{'='*60}")
        
        shares_keys = [
            'CommonStockSharesOutstanding',
            'WeightedAverageNumberOfDilutedSharesOutstanding',
            'WeightedAverageNumberOfSharesOutstandingBasic',
            'CommonStockSharesIssued',
            'EntityCommonStockSharesOutstanding',
        ]
        
        for key in shares_keys:
            if key in us_gaap:
                units = us_gaap[key].get('shares', [])
                annual = [u for u in units if u.get('form') in ('10-K', '10-K/A')]
                if annual:
                    print(f"\n  {key} (10-K filings):")
                    for entry in annual[-8:]:
                        end_date = entry.get('end', '')
                        val = entry.get('val', 0)
                        print(f"    {end_date}: {val/1e6:.1f}M")
        
        # Also check dei namespace
        dei = data.get('facts', {}).get('dei', {})
        if 'EntityCommonStockSharesOutstanding' in dei:
            units = dei['EntityCommonStockSharesOutstanding'].get('shares', [])
            annual = [u for u in units if u.get('form') in ('10-K', '10-K/A')]
            if annual:
                print(f"\n  dei:EntityCommonStockSharesOutstanding (10-K):")
                for entry in annual[-8:]:
                    end_date = entry.get('end', '')
                    val = entry.get('val', 0)
                    print(f"    {end_date}: {val/1e6:.1f}M")
                    
    except Exception as e:
        print(f"\n{name}: Error - {e}")


# ======================================================================
# Script 4: Explore available share data keys in EDGAR
# Session: b5a136bc, Line: 92
# ======================================================================

import json, urllib.request, ssl

ctx = ssl.create_default_context()
ctx.check_hostname = False  
ctx.verify_mode = ssl.CERT_NONE
headers = {'User-Agent': 'research-bot research@example.com'}

# Check EL first - see what keys are available
cik = '0001001250'
url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
req = urllib.request.Request(url, headers=headers)

with urllib.request.urlopen(req, context=ctx, timeout=15) as resp:
    data = json.loads(resp.read())

# List all namespaces and keys that contain "share" (case insensitive)
for namespace, facts in data.get('facts', {}).items():
    for key in facts:
        if 'share' in key.lower() or 'stock' in key.lower():
            units_dict = facts[key]
            for unit_type, entries in units_dict.items():
                if unit_type == 'shares':
                    annual = [e for e in entries if e.get('form') in ('10-K', '10-K/A')]
                    if annual:
                        print(f"{namespace}:{key} [{unit_type}] - {len(annual)} annual entries")
                        for e in annual[-5:]:
                            print(f"  {e.get('end')}: {e.get('val', 0)/1e6:.1f}M")


# ======================================================================
# Script 5: List all share-related EDGAR keys for EL
# Session: b5a136bc, Line: 94
# ======================================================================

import json, urllib.request, ssl

ctx = ssl.create_default_context()
ctx.check_hostname = False  
ctx.verify_mode = ssl.CERT_NONE
headers = {'User-Agent': 'research-bot research@example.com'}

cik = '0001001250'
url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
req = urllib.request.Request(url, headers=headers)

with urllib.request.urlopen(req, context=ctx, timeout=15) as resp:
    data = json.loads(resp.read())

# Print all available namespaces and first few keys
for namespace, facts in data.get('facts', {}).items():
    keys = list(facts.keys())
    print(f"\nNamespace: {namespace} ({len(keys)} keys)")
    # Show share-related keys
    share_keys = [k for k in keys if 'share' in k.lower() or 'Share' in k or 'stock' in k.lower()]
    print(f"  Share-related keys: {share_keys[:20]}")
    
    # Check specifically
    for key in share_keys[:10]:
        units_dict = facts[key]
        for unit_type, entries in units_dict.items():
            if entries:
                print(f"    {key} [{unit_type}]: {len(entries)} entries, last: {entries[-1].get('end')}: {entries[-1].get('val')}")


# ======================================================================
# Script 6: Get EPS and shares data from SEC EDGAR
# Session: b5a136bc, Line: 96
# ======================================================================

import json, urllib.request, ssl

ctx = ssl.create_default_context()
ctx.check_hostname = False  
ctx.verify_mode = ssl.CERT_NONE
headers = {'User-Agent': 'research-bot research@example.com'}

us_companies = {
    'Estee Lauder': '0001001250',
    'Coty': '0001024305',
    'e.l.f. Beauty': '0001600033',
    'Inter Parfums': '0000822663',
    'Nu Skin': '0001021561',
}

for name, cik in us_companies.items():
    url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
    req = urllib.request.Request(url, headers=headers)
    
    with urllib.request.urlopen(req, context=ctx, timeout=15) as resp:
        data = json.loads(resp.read())
    
    us_gaap = data.get('facts', {}).get('us-gaap', {})
    
    print(f"\n{'='*60}")
    print(f"{name}")
    print(f"{'='*60}")
    
    # Get EPS (Basic and Diluted) and Shares
    for key in ['EarningsPerShareBasic', 'EarningsPerShareDiluted', 
                'WeightedAverageNumberOfSharesOutstandingBasic',
                'WeightedAverageNumberOfDilutedSharesOutstanding',
                'CommonStockSharesOutstanding', 'CommonStockSharesIssued']:
        if key in us_gaap:
            unit_dict = us_gaap[key]
            for unit_type, entries in unit_dict.items():
                if isinstance(entries, list):
                    annual = [e for e in entries if isinstance(e, dict) and e.get('form') in ('10-K', '10-K/A')]
                    if annual:
                        print(f"\n  {key} ({unit_type}):")
                        for e in annual[-6:]:
                            val = e.get('val', 0)
                            end = e.get('end', '')
                            if unit_type == 'shares':
                                print(f"    {end}: {val/1e6:.1f}M")
                            else:
                                print(f"    {end}: {val}")
    
    # Also check CommonStockDividendsPerShareDeclared
    if 'CommonStockDividendsPerShareDeclared' in us_gaap:
        unit_dict = us_gaap['CommonStockDividendsPerShareDeclared']
        for unit_type, entries in unit_dict.items():
            if isinstance(entries, list):
                annual = [e for e in entries if isinstance(e, dict) and e.get('form') in ('10-K', '10-K/A')]
                if annual:
                    print(f"\n  DPS Declared ({unit_type}):")
                    for e in annual[-6:]:
                        print(f"    {e.get('end')}: {e.get('val')}")


# ======================================================================
# Script 7: Debug SEC EDGAR API response structure
# Session: b5a136bc, Line: 99
# ======================================================================

import json, urllib.request, ssl

ctx = ssl.create_default_context()
ctx.check_hostname = False  
ctx.verify_mode = ssl.CERT_NONE
headers = {'User-Agent': 'research-bot research@example.com'}

# Debug: check raw structure for EL
cik = '0001001250'
url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
req = urllib.request.Request(url, headers=headers)

with urllib.request.urlopen(req, context=ctx, timeout=15) as resp:
    data = json.loads(resp.read())

us_gaap = data.get('facts', {}).get('us-gaap', {})

# Check EarningsPerShareDiluted structure
key = 'EarningsPerShareDiluted'
if key in us_gaap:
    item = us_gaap[key]
    print(f"Type of item: {type(item)}")
    if isinstance(item, dict):
        print(f"Keys: {list(item.keys())}")
        for unit_type, entries in item.items():
            print(f"\n  Unit: {unit_type}, type: {type(entries)}")
            if isinstance(entries, list) and entries:
                print(f"  Count: {len(entries)}")
                # Show last 3
                for e in entries[-3:]:
                    print(f"    {e}")
            elif isinstance(entries, dict):
                print(f"  Dict keys: {list(entries.keys())[:5]}")
    elif isinstance(item, str):
        print(f"String value: {item[:200]}")
else:
    print(f"Key not found. Available keys with 'Earning': {[k for k in us_gaap if 'Earning' in k]}")

# Also check CommonStockSharesOutstanding
key2 = 'CommonStockSharesOutstanding'
if key2 in us_gaap:
    item = us_gaap[key2]
    print(f"\n\n{key2} type: {type(item)}")
    if isinstance(item, dict):
        for unit_type, entries in item.items():
            print(f"  Unit: {unit_type}")
            if isinstance(entries, list):
                annual = [e for e in entries if isinstance(e, dict) and e.get('form') in ('10-K',)]
                print(f"  10-K entries: {len(annual)}")
                for e in annual[-3:]:
                    print(f"    {e}")
else:
    # Search for any key with "outstanding" or "shares"
    found = [k for k in us_gaap if 'Outstanding' in k and 'Share' in k]
    print(f"\nKeys with 'Share' and 'Outstanding': {found}")


# ======================================================================
# Script 8: Get EPS, shares, DPS from SEC EDGAR with correct structure
# Session: b5a136bc, Line: 101
# ======================================================================

import json, urllib.request, ssl

ctx = ssl.create_default_context()
ctx.check_hostname = False  
ctx.verify_mode = ssl.CERT_NONE
headers = {'User-Agent': 'research-bot research@example.com'}

us_companies = {
    'Estee Lauder': '0001001250',
    'Coty': '0001024305',
    'e.l.f. Beauty': '0001600033',
    'Inter Parfums': '0000822663',
    'Nu Skin': '0001021561',
}

for name, cik in us_companies.items():
    url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
    req = urllib.request.Request(url, headers=headers)
    
    with urllib.request.urlopen(req, context=ctx, timeout=15) as resp:
        data = json.loads(resp.read())
    
    us_gaap = data.get('facts', {}).get('us-gaap', {})
    dei = data.get('facts', {}).get('dei', {})
    
    print(f"\n{'='*60}")
    print(f"{name}")
    print(f"{'='*60}")
    
    # The structure is: item -> {label, description, units -> {unit_type -> [entries]}}
    target_keys = {
        'EarningsPerShareDiluted': 'USD/shares',
        'EarningsPerShareBasic': 'USD/shares',
        'WeightedAverageNumberOfDilutedSharesOutstanding': 'shares',
        'WeightedAverageNumberOfSharesOutstandingBasic': 'shares',
        'CommonStockDividendsPerShareCashPaid': 'USD/shares',
        'CommonStockDividendsPerShareDeclared': 'USD/shares',
    }
    
    for key, unit_type in target_keys.items():
        item = us_gaap.get(key, {})
        units = item.get('units', {})
        entries = units.get(unit_type, [])
        annual = [e for e in entries if e.get('form') in ('10-K', '10-K/A')]
        if annual:
            print(f"\n  {key}:")
            for e in annual[-6:]:
                val = e.get('val', 0)
                end = e.get('end', '')
                fp = e.get('fp', '')
                if unit_type == 'shares':
                    print(f"    {end} (FP:{fp}): {val/1e6:.1f}M")
                else:
                    print(f"    {end} (FP:{fp}): ${val:.2f}")
    
    # dei shares
    for key in ['EntityCommonStockSharesOutstanding']:
        item = dei.get(key, {})
        units = item.get('units', {})
        entries = units.get('shares', [])
        annual = [e for e in entries if e.get('form') in ('10-K', '10-K/A')]
        if annual:
            print(f"\n  dei:{key}:")
            for e in annual[-6:]:
                print(f"    {e.get('end')}: {e.get('val')/1e6:.1f}M")


# ======================================================================
# Script 9: Check NI/EPS pattern across all years
# Session: b5a136bc, Line: 525
# ======================================================================

from openpyxl import load_workbook
wb = load_workbook('Cosmetics_Industry_Financial_Data.xlsx', data_only=True)
ws = wb['Financial Data']

print("Amorepacific NI & EPS across all years")
print(f"{'Year':<6} {'NI':>8} {'EPS':>8} {'NI/Shares*1e8/69e6':>12}")
for col_idx, year in [(2,2021),(3,2022),(4,2023),(5,2024),(6,2025)]:
    ni = ws.cell(row=245, column=col_idx).value
    eps = ws.cell(row=251, column=col_idx).value
    shares = ws.cell(row=248, column=col_idx).value
    calc_eps = round(ni * 100000000 / (shares * 1000000)) if ni and shares else None
    print(f"{year:<6} {ni:>8} {eps:>8} {calc_eps:>12}")

wb.close()


# ======================================================================
# Script 10: Fix Amorepacific FY2021 NI and EPS
# Session: b5a136bc, Line: 529
# ======================================================================

from openpyxl import load_workbook
wb = load_workbook('Cosmetics_Industry_Financial_Data.xlsx')
ws = wb['Financial Data']

# Fix FY2021 NI: 1809 → 1937 (NI to parent, consistent with FY2022-2025)
old_ni = ws.cell(row=245, column=2).value
ws.cell(row=245, column=2).value = 1937
print(f"NI FY2021: {old_ni} → 1937")

# Fix FY2021 EPS: 2633 → 2820 (official basic EPS)
old_eps = ws.cell(row=251, column=2).value
ws.cell(row=251, column=2).value = 2820
print(f"EPS FY2021: {old_eps} → 2820")

wb.save('Cosmetics_Industry_Financial_Data.xlsx')
print("Saved successfully")


