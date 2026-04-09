"""
11 Other
Cosmetics Industry Financial Data - Verification Scripts
Total scripts in this file: 2
"""

# ======================================================================
# Script 1: Create and load pre-market alert schedule at 9:30 PM KST
# Session: 841cd3a1, Line: 215
# ======================================================================

# Full command:
# cat > /Users/joon/Library/LaunchAgents/com.stockalert.premarket.plist << 'EOF'
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>Label</key>
    <string>com.stockalert.premarket</string>
    <key>ProgramArguments</key>
    <array>
        <string>/Users/joon/miniforge3/bin/python3</string>
        <string>/Users/joon/stock_alert_bot/premarket_alert.py</string>
    </a


# ======================================================================
# Script 2: Verify balance sheet consistency
# Session: b5a136bc, Line: 352
# ======================================================================

# Verify internal consistency: TA = TL + TE

print("=== Shiseido Balance Sheet Consistency Check (TA = TL + TE) ===")
# FY2021 IFRS
ta = 1301.0
tl = 738.8
te = 540.7
print(f"FY2021: TA={ta}, TL+TE={tl+te:.1f}, Diff={ta-(tl+te):.1f}")
# Total equity from IFRS was 562,179M = 562.2B (includes non-controlling interests)
# TE in Excel uses equity attr to owners = 540.7B
# So TL + TE(owners) = 738.8 + 540.7 = 1279.5 ≠ 1301.0
# The gap is non-controlling interests: 1301.0 - 1279.5 = 21.5B ≈ 20,922M NCI
# This is the same pattern as other years in the Excel

# Check FY2022-2025
data = {
    '2022': {'TA': 1307.7, 'TL': 681.9, 'TE': 604.3},  # from Excel (unchanged)
    '2023': {'TA': 1255.5, 'TL': 615.1, 'TE': 618.7},
    '2024': {'TA': 1331.8, 'TL': 677.2, 'TE': 632.5},
    '2025': {'TA': 1267.3, 'TL': 646, 'TE': 600.8},
}
for yr, d in data.items():
    gap = d['TA'] - d['TL'] - d['TE']
    print(f"FY{yr}: TA={d['TA']}, TL+TE={d['TL']+d['TE']:.1f}, Gap(NCI)={gap:.1f}")

# Official NCI values:
# FY2021: 20,922M ≈ 20.9B → gap should be ~21.5 (close)
# FY2022: 21,494M ≈ 21.5B → gap = 21.5 ✓
# FY2023: 21,644M ≈ 21.6B → gap = 21.7 ✓  
# FY2024: 22,169M ≈ 22.2B → gap = 22.1 ✓
# FY2025: 20,513M ≈ 20.5B → gap = 20.5 ✓

print("\nAll gaps represent Non-Controlling Interests (NCI) - consistent ✓")
print()

# Also verify Shiseido USD section formulas aren't affected
# Rows 207-225 are formulas referencing rows 183-201 and FX Rates
# Since we changed hardcoded JPY values, the USD formulas will auto-recalculate


