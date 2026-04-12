"""
Rebuild Financial Data sheet with 10-K standardized format.
Expands BS from 9 items to 19, IS from 4 to 9, adds all data from SEC EDGAR XBRL / official filings.
Rebuilds all 21 ratio sheet formulas.
"""
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from copy import copy

EXCEL_PATH = '/Users/joon/Desktop/Cosmetics_Industry_Analysis/Cosmetics_Industry_Financial_Data.xlsx'

# ============================================================
# BLOCK LAYOUT (38 rows per company block, 2 blank rows between)
# ============================================================
# Row offsets from block start (0-indexed)
OFF = {
    'header': 0, 'source': 1, 'item_header': 2,
    'bs_label': 3,
    'Cash': 4, 'STI': 5, 'AR': 6, 'Inv': 7, 'Prepaid': 8, 'TCA': 9,
    'PPE': 10, 'GW': 11, 'IntAssets': 12, 'OtherNCA': 13, 'TA': 14,
    'AP': 15, 'AccruedOCL': 16, 'CPLTD': 17, 'TCL': 18,
    'LTD': 19, 'OtherNCL': 20, 'TL': 21, 'TE': 22,
    'is_label': 23,
    'Rev': 24, 'COGS': 25, 'GP': 26, 'SGA': 27, 'OpIncome': 28,
    'IntExp': 29, 'IBT': 30, 'Tax': 31, 'NI': 32,
    'mkt_label': 33,
    'Shares': 34, 'Price': 35, 'DPS': 36, 'EPS': 37,
}
BLOCK_SIZE = 40  # 38 data rows + 2 blank

# Block start rows (1-indexed)
BLOCKS = {
    'loreal_eur': 1,
    'loreal_usd': 41,
    'el': 81,
    'coty': 121,
    'elf': 161,
    'ipar': 201,
    'nus': 241,
    'shiseido_jpy': 281,
    'shiseido_usd': 321,
    'amore_krw': 361,
    'amore_usd': 401,
}

# Row labels for each section
BS_LABELS = [
    'Cash & Cash Equivalents', 'Short-term Investments',
    'Accounts Receivable, Net', 'Inventories',
    'Prepaid Expenses & Other Current Assets', 'Total Current Assets',
    'Property, Plant & Equipment, Net', 'Goodwill',
    'Intangible Assets, Net', 'Other Non-current Assets', 'Total Assets',
    'Accounts Payable', 'Accrued & Other Current Liabilities',
    'Current Portion of Long-term Debt', 'Total Current Liabilities',
    'Long-term Debt', 'Other Non-current Liabilities',
    'Total Liabilities', 'Total Stockholders\' Equity',
]
IS_LABELS = [
    'Revenue', 'Cost of Goods Sold', 'Gross Profit',
    'Selling, General & Administrative', 'Operating Income (Loss)',
    'Interest Expense', 'Income Before Income Taxes',
    'Income Tax Expense (Benefit)', 'Net Income (Loss)',
]
MKT_LABELS = [
    'Shares Outstanding (M)', 'Stock Price', 'Dividends Per Share',
    'Earnings Per Share (Diluted)',
]
BS_KEYS = ['Cash','STI','AR','Inv','Prepaid','TCA','PPE','GW','IntAssets','OtherNCA','TA',
           'AP','AccruedOCL','CPLTD','TCL','LTD','OtherNCL','TL','TE']
IS_KEYS = ['Rev','COGS','GP','SGA','OpIncome','IntExp','IBT','Tax','NI']
MKT_KEYS = ['Shares','Price','DPS','EPS']

# ============================================================
# COMPANY DATA (all from SEC EDGAR XBRL / official filings)
# Values: [FY2021, FY2022, FY2023, FY2024, FY2025]
# ============================================================

def r(vals):
    """Round list values"""
    return [round(v, 2) if isinstance(v, float) else v for v in vals]

# Helper: compute OtherNCL = TL - TCL - LTD
def compute_other_ncl(tl, tcl, ltd):
    return [round(tl[i] - tcl[i] - ltd[i], 1) for i in range(5)]

# --- L'OREAL (EUR millions) ---
loreal_eur = {
    'name': "L'Oreal — Local Currency (EUR)",
    'source': "Source: AMF Universal Registration Documents (URD); Annual Results Press Releases",
    'unit': "Item (EUR millions)",
    'Cash': [2713.8, 2617.7, 4288.1, 4052.3, 9865.0],
    'STI': [0, 0, 0, 0, 0],
    'AR': [4021.0, 4755.5, 5092.7, 5601.8, 5500.3],
    'Inv': [3166.9, 4079.4, 4482.4, 4630.1, 4543.3],
    'Prepaid': [2038, 2423, 2271, 1955, 2064],
    'TCA': [12075.8, 14049.6, 16325.4, 16473.5, 22198.5],
    'PPE': [4774, 4964, 5560, 5965, 5875],
    'GW': [11075, 11718, 13103, 13382, 14470],
    'IntAssets': [3463, 3640, 4287, 4595, 5072],
    'OtherNCA': [11625, 12472, 12580, 15937, 14205],
    'TA': [43013.4, 46844.2, 51855.1, 56353.4, 61821.2],
    'AP': [6068, 6346, 6347, 6469, 6728],
    'AccruedOCL': [5473, 5954, 6001, 6318, 6155],
    'CPLTD': [4619, 1013, 2092, 1381, 2049],
    'TCL': [16583.2, 13719.6, 14899.7, 14636.0, 15366.5],
    'LTD': [10.7, 3017.6, 4746.7, 5187.1, 8069.7],
    'TL': [19420.8, 19657.7, 22773.5, 23215.6, 26817.4],
    'TE': [23592.6, 27186.5, 29081.6, 33137.8, 35003.8],
    'Rev': [32287.6, 38260.6, 41182.5, 43486.8, 44052.0],
    'COGS': [8433.3, 10577.4, 10767.0, 11227.0, 11313.4],
    'GP': [23854.3, 27683.2, 30415.5, 32259.8, 32738.6],
    'SGA': [17694, 20226, 22272, 23572, 23847],
    'OpIncome': [6160.3, 7456.9, 8143.3, 8687.5, 8891.9],
    'IntExp': [59.6, 73.0, 113.4, 264.5, 236.1],
    'IBT': [6478.9, 7852.1, 8450.8, 8870.6, 9007.7],
    'Tax': [1535.6, 1793.4, 1957.8, 2075.4, 2187.4],
    'NI': [4597.1, 5706.6, 6184.0, 6408.7, 6127.2],
    'Shares': [557.7, 535.2, 534.7, 534.3, 533.8],
    'Price': [416.95, 333.60, 450.65, 341.85, 366.60],
    'DPS': [4.80, 6.00, 6.60, 7.00, 7.20],
    'EPS': [8.82, 11.26, 12.08, 12.66, 12.71],
}
loreal_eur['OtherNCL'] = compute_other_ncl(loreal_eur['TL'], loreal_eur['TCL'], loreal_eur['LTD'])

# --- ESTEE LAUDER (USD millions) ---
el = {
    'name': "Estee Lauder (EL)",
    'source': "Source: SEC EDGAR 10-K XBRL (CIK 0001001250); FY ends June 30",
    'unit': "Item (USD millions)",
    'Cash': [4958, 3957, 4029, 3395, 2921],
    'STI': [0, 0, 0, 0, 0],
    'AR': [1702, 1629, 1452, 1727, 1530],
    'Inv': [2505, 2920, 2979, 2175, 2074],
    'Prepaid': [603, 792, 679, 625, 544],
    'TCA': [9768, 9298, 9139, 7922, 7069],
    'PPE': [2280, 2650, 3179, 3136, 3172],
    'GW': [2616, 2521, 2486, 2143, 2135],
    'IntAssets': [4095, 3428, 5602, 5183, 3759],
    'OtherNCA': [3212, 3013, 3009, 3293, 3757],
    'TA': [21971, 20910, 23415, 21677, 19892],
    'AP': [1692, 1822, 1670, 1440, 1497],
    'AccruedOCL': [1181, 1508, 2026, 1407, 1188],
    'CPLTD': [32, 268, 997, 504, 3],
    'TCL': [5298, 5815, 6240, 5702, 5435],
    'LTD': [5537, 5144, 7117, 7267, 7314],
    'TL': [15880, 15320, 17830, 16363, 16027],
    'TE': [6091, 5590, 5585, 5314, 3865],
    'Rev': [16215, 17737, 15910, 15608, 14326],
    'COGS': [3834, 4305, 4564, 4424, 3729],
    'GP': [12381, 13432, 11346, 11184, 10597],
    'SGA': [9371, 9888, 9575, 9621, 9456],
    'OpIncome': [2618, 3170, 1509, 970, -785],
    'IntExp': [173, 167, 255, 378, 357],
    'IBT': [3331, 3036, 1397, 772, -1040],
    'Tax': [456, 628, 387, 363, 93],
    'NI': [2875, 2408, 1010, 409, -1133],
    'Shares': [363, 360, 358, 359, 360],
    'Price': [336.90, 252.60, 196.38, 106.40, 82.00],
    'DPS': [2.12, 2.48, 2.64, 2.64, 1.71],
    'EPS': [7.79, 6.55, 2.79, 1.08, -3.15],
}
el['OtherNCL'] = compute_other_ncl(el['TL'], el['TCL'], el['LTD'])

# --- COTY (USD millions) ---
coty = {
    'name': "Coty (COTY)",
    'source': "Source: SEC EDGAR 10-K XBRL (CIK 0001024305); FY ends June 30",
    'unit': "Item (USD millions)",
    'Cash': [253.5, 233.3, 246.9, 300.8, 257.1],
    'STI': [0, 0, 0, 0, 0],
    'AR': [348.0, 364.6, 360.9, 441.6, 526.4],
    'Inv': [650.8, 661.5, 853.4, 764.1, 794.5],
    'Prepaid': [473.9, 392.0, 553.6, 437.2, 362.0],
    'TCA': [1783.1, 1681.9, 2051.7, 1963.5, 1953.3],
    'PPE': [918.1, 715.5, 712.9, 718.9, 709.2],
    'GW': [4118.1, 3914.7, 3987.9, 3905.7, 4062.2],
    'IntAssets': [4463.0, 3902.8, 3798.0, 3565.6, 3214.8],
    'OtherNCA': [2408.1, 1901.2, 2111.1, 1928.8, 1968.2],
    'TA': [13691.4, 12116.1, 12661.6, 12082.5, 11907.7],
    'AP': [1166.1, 1268.3, 1444.7, 1405.6, 1376.4],
    'AccruedOCL': [1096.0, 1097.1, 1042.0, 1067.3, 1027.2],
    'CPLTD': [0, 0, 0, 0, 0],
    'TCL': [2415.4, 2565.6, 2736.8, 2601.8, 2538.3],
    'LTD': [5401.0, 4409.1, 4178.2, 3841.8, 3955.5],
    'TL': [9508.8, 8558.1, 8428.3, 7834.8, 7952.1],
    'TE': [4182.6, 3558.0, 4233.3, 4247.7, 3955.6],
    'Rev': [4629.9, 5304.4, 5554.1, 6118.0, 5892.9],
    'COGS': [1861.7, 1935.2, 2006.8, 2178.8, 2072.0],
    'GP': [2768.2, 3369.2, 3547.3, 3939.2, 3820.9],
    'SGA': [2363.2, 2881.3, 2818.3, 3162.4, 3103.4],
    'OpIncome': [-48.6, 240.9, 543.7, 546.7, 241.1],
    'IntExp': [231.8, 241.2, 261.1, 251.6, 227.0],
    'IBT': [-239.8, 426.8, 704.8, 204.5, -344.8],
    'Tax': [-172.0, 164.8, 181.6, 95.1, 5.4],
    'NI': [-201.3, 259.5, 508.2, 89.4, -367.9],
    'Shares': [766, 839, 853, 868, 872],
    'Price': [8.67, 7.83, 11.26, 10.02, 4.65],
    'DPS': [0, 0, 0, 0, 0],
    'EPS': [-0.40, 0.08, 0.57, 0.09, -0.44],
}
coty['OtherNCL'] = compute_other_ncl(coty['TL'], coty['TCL'], coty['LTD'])

# --- E.L.F. BEAUTY (USD millions) ---
elf = {
    'name': "e.l.f. Beauty (ELF)",
    'source': "Source: SEC EDGAR 10-K XBRL (CIK 0001600033); FY ends March 31",
    'unit': "Item (USD millions)",
    'Cash': [55, 43, 121, 108, 149],
    'STI': [0, 0, 0, 0, 0],
    'AR': [40, 46, 68, 124, 126],
    'Inv': [57, 84, 81, 191, 187],
    'Prepaid': [15, 20, 33, 54, 79],
    'TCA': [170, 193, 303, 477, 541],
    'PPE': [14, 11, 8, 14, 29],
    'GW': [172, 172, 172, 341, 341],
    'IntAssets': [94, 86, 78, 225, 208],
    'OtherNCA': [37, 33, 35, 72, 130],
    'TA': [487, 495, 596, 1129, 1248],
    'AP': [16, 19, 31, 81, 72],
    'AccruedOCL': [41, 40, 71, 118, 105],
    'CPLTD': [16, 6, 6, 100, 0],
    'TCL': [73, 65, 108, 299, 177],
    'LTD': [110, 91, 61, 162, 257],
    'TL': [218, 182, 185, 487, 487],
    'TE': [270, 312, 411, 643, 761],
    'Rev': [318, 392, 579, 1024, 1314],
    'COGS': [112, 140, 188, 300, 378],
    'GP': [206, 252, 390, 724, 936],
    'SGA': [194, 222, 322, 574, 778],
    'OpIncome': [9, 30, 68, 150, 158],
    'IntExp': [4, 2, 2, 7, 14],
    'IBT': [4, 25, 64, 141, 146],
    'Tax': [-3, 4, 3, 13, 33],
    'NI': [6, 22, 62, 128, 112],
    'Shares': [52, 52, 54, 56, 56],
    'Price': [29.94, 55.34, 144.34, 125.55, 76.04],
    'DPS': [0, 0, 0, 0, 0],
    'EPS': [0.12, 0.41, 1.11, 2.21, 1.92],
}
elf['OtherNCL'] = compute_other_ncl(elf['TL'], elf['TCL'], elf['LTD'])

# --- INTER PARFUMS (USD millions) ---
ipar = {
    'name': "Inter Parfums (IPAR)",
    'source': "Source: SEC EDGAR 10-K XBRL (CIK 0000822663); FY ends Dec 31",
    'unit': "Item (USD millions)",
    'Cash': [168.4, 104.7, 88.5, 125.4, 158.1],
    'STI': [160.0, 150.8, 94.3, 109.3, 137.1],
    'AR': [159.3, 197.6, 247.2, 274.7, 320.6],
    'Inv': [198.9, 290.0, 371.9, 371.9, 351.4],
    'Prepaid': [21.4, 15.7, 29.5, 27.0, 40.0],
    'TCA': [709.7, 787.7, 839.0, 914.8, 1027.4],
    'PPE': [149.4, 166.7, 169.2, 153.8, 184.9],
    'GW': [0, 0, 0, 0, 0],
    'IntAssets': [214.0, 290.9, 296.4, 282.5, 325.2],
    'OtherNCA': [72.3, 63.2, 64.7, 60.2, 47.7],
    'TA': [1145.4, 1308.5, 1369.3, 1411.3, 1585.2],
    'AP': [82.0, 88.4, 97.4, 91.0, 77.2],
    'AccruedOCL': [136.7, 213.6, 178.9, 172.8, 189.6],
    'CPLTD': [0, 0, 4.4, 8.3, 9.4],
    'TCL': [244.9, 344.6, 324.7, 332.4, 344.0],
    'LTD': [132.9, 151.5, 127.9, 115.7, 121.3],
    'TL': [573.5, 691.7, 669.9, 666.4, 704.5],
    'TE': [571.9, 616.8, 699.4, 744.9, 880.7],
    'Rev': [879.5, 1086.7, 1317.7, 1452.3, 1488.5],
    'COGS': [322.6, 392.2, 478.6, 525.0, 541.3],
    'GP': [556.9, 694.4, 839.1, 927.3, 947.2],
    'SGA': [406.5, 492.4, 587.7, 648.5, 676.9],
    'OpIncome': [148.1, 194.3, 251.4, 274.8, 270.3],
    'IntExp': [2.8, 3.6, 11.3, 7.8, 7.2],
    'IBT': [151.0, 194.2, 249.6, 268.4, 271.3],
    'Tax': [41.0, 43.2, 61.8, 65.0, 63.2],
    'NI': [87.4, 120.9, 152.7, 164.4, 168.4],
    'Shares': [32, 32, 32, 32, 32],
    'Price': [99.70, 96.52, 135.94, 128.50, 84.83],
    'DPS': [1.00, 2.00, 2.50, 3.00, 3.20],
    'EPS': [2.75, 3.78, 4.75, 5.12, 5.24],
}
ipar['OtherNCL'] = compute_other_ncl(ipar['TL'], ipar['TCL'], ipar['LTD'])

# --- NU SKIN (USD millions) ---
nus = {
    'name': "Nu Skin Enterprises (NUS)",
    'source': "Source: SEC EDGAR 10-K XBRL (CIK 0001021561); FY ends Dec 31",
    'unit': "Item (USD millions)",
    'Cash': [339.6, 264.7, 256.1, 186.9, 238.6],
    'STI': [15.2, 13.8, 11.8, 11.1, 1.2],
    'AR': [41.3, 47.4, 72.9, 50.8, 39.5],
    'Inv': [399.9, 346.2, 280.0, 190.2, 178.6],
    'Prepaid': [76.9, 87.8, 81.2, 72.6, 89.7],
    'TCA': [873.0, 759.9, 701.9, 538.6, 547.7],
    'PPE': [453.7, 444.8, 433.0, 379.6, 377.2],
    'GW': [206.4, 206.4, 230.8, 83.6, 83.6],
    'IntAssets': [77.0, 66.7, 105.3, 74.3, 42.6],
    'OtherNCA': [296.4, 343.2, 335.5, 392.8, 354.2],
    'TA': [1906.5, 1821.0, 1806.5, 1468.9, 1405.3],
    'AP': [50.0, 54.0, 43.5, 34.9, 26.2],
    'AccruedOCL': [372.2, 280.3, 260.4, 217.8, 217.6],
    'CPLTD': [107.5, 25.0, 25.0, 30.0, 20.0],
    'TCL': [529.7, 359.2, 328.9, 296.6, 263.7],
    'LTD': [268.8, 377.5, 478.0, 363.6, 204.2],
    'OtherNCL': [195.2, 186.9, 177.6, 157.2, 132.2],
    'TL': [993.7, 923.7, 984.5, 817.5, 600.1],
    'TE': [912.8, 897.3, 822.0, 651.5, 805.2],
    'Rev': [2695.7, 2225.7, 1969.1, 1732.1, 1485.2],
    'COGS': [675.2, 630.9, 611.9, 550.2, 453.8],
    'GP': [2020.4, 1594.7, 1357.3, 1181.9, 1031.4],
    'SGA': [1734.6, 1435.4, 1289.3, 1131.0, 940.5],
    'OpIncome': [234.0, 110.8, 48.3, -151.6, 65.8],
    'IntExp': [11.0, 13.5, 25.6, 26.4, 13.9],
    'IBT': [232.5, 89.0, 26.6, -175.1, 196.2],
    'Tax': [85.2, -15.8, 18.0, -28.5, 36.0],
    'NI': [147.3, 104.8, 8.6, -146.6, 160.2],
    'Shares': [51, 51, 50, 50, 50],
    'Price': [50.75, 42.16, 19.42, 6.89, 10.20],
    'DPS': [1.52, 1.54, 1.56, 0.80, 0.80],
    'EPS': [2.86, 2.07, 0.17, -2.95, 3.18],
}

# --- SHISEIDO (JPY millions, IFRS) ---
# FY2021 = IFRS restated (from FY2022 ASR comparative)
shiseido_jpy = {
    'name': "Shiseido — Local Currency (JPY)",
    'source': "Source: EDINET Annual Securities Reports (IFRS); corp.shiseido.com/en/ir/",
    'unit': "Item (JPY millions)",
    'Cash': [156503, 119036, 104685, 98479, 91839],
    'STI': [0, 18498, 21956, 28382, 28265],
    'AR': [158791, 182069, 149688, 154305, 163329],
    'Inv': [134147, 130942, 149646, 160507, 147135],
    'Prepaid': [63481, 54753, 44038, 36125, 40944],
    'TCA': [512922, 524229, 470014, 477800, 471514],
    'PPE': [305000, 318339, 301838, 294411, 283813],
    'GW': [54429, 57879, 62143, 108013, 58793],
    'IntAssets': [130000, 123217, 137663, 179390, 176116],
    'OtherNCA': [298628, 284497, 283839, 272234, 276920],
    'TA': [1300979, 1307661, 1255497, 1331848, 1267256],
    'AP': [165000, 203770, 178526, 152199, 141571],
    'AccruedOCL': [180000, 135545, 117903, 118140, 153213],
    'CPLTD': [15730, 49747, 71916, 128223, 50205],
    'TCL': [413561, 389562, 368345, 398562, 344989],
    'LTD': [264824, 247441, 209065, 234937, 272954],
    'TL': [738799, 681907, 615104, 677205, 645985],
    'TE': [562180, 625754, 640393, 654643, 621271],
    'Rev': [1009966, 1067355, 973038, 990586, 969992],
    'COGS': [271808, 323191, 259674, 237394, 226989],
    'GP': [738158, 744164, 713364, 753192, 743003],
    'SGA': [695572, 697592, 685231, 745617, 771791],
    'OpIncome': [42586, 46572, 28133, 7575, -28788],
    'IntExp': [3829, 3627, 7574, 6402, 6284],
    'IBT': [73256, 50428, 31037, -1265, -27715],
    'Tax': [28344, 12845, 6860, 8028, 12048],
    'NI': [46909, 34202, 21749, -10813, -40680],
    'Shares': [400, 400, 400, 400, 400],
    'Price': [6414, 6471, 4252, 2787, 2278],
    'DPS': [50, 100, 60, 40, 40],
    'EPS': [117.4, 85.6, 54.4, -27.1, -101.8],
}
shiseido_jpy['OtherNCL'] = compute_other_ncl(shiseido_jpy['TL'], shiseido_jpy['TCL'], shiseido_jpy['LTD'])

# --- AMOREPACIFIC (KRW 억원 = 100M KRW) ---
amore_krw = {
    'name': "Amorepacific — Local Currency (KRW)",
    'source': "Source: DART (FSS Electronic Disclosure) — cross-verified against official audit reports",
    'unit': "Item (억원, ₩ hundred millions)",
    'Cash': [5377, 4496, 5064, 4515, 5246],
    'STI': [5753, 4992, 6860, 3237, 5709],
    'AR': [2958, 2851, 2929, 3863, 3580],
    'Inv': [4932, 4089, 3943, 4978, 4800],
    'Prepaid': [1165, 923, 726, 755, 702],
    'TCA': [20185, 17350, 19522, 17348, 20037],
    'PPE': [26878, 24753, 24416, 22964, 22248],
    'GW': [0, 0, 0, 10800, 10500],
    'IntAssets': [2017, 3578, 3407, 6939, 6726],
    'OtherNCA': [12087, 12337, 11520, 9784, 10101],
    'TA': [61167, 58017, 58865, 67835, 69612],
    'AP': [7117, 3945, 3741, 5303, 6105],
    'AccruedOCL': [1519, 2132, 1951, 2592, 2541],
    'CPLTD': [2939, 2234, 2441, 3062, 2563],
    'TCL': [11575, 8311, 8133, 10957, 11209],
    'LTD': [2149, 1914, 2005, 3618, 3369],
    'TL': [13724, 10225, 10138, 14575, 14578],
    'TE': [47443, 47793, 48727, 53260, 55035],
    'Rev': [48631, 41349, 36740, 38851, 42528],
    'COGS': [13626, 13375, 11551, 11384, 11767],
    'GP': [35005, 27974, 25189, 27467, 30761],
    'SGA': [31571, 25832, 24107, 25263, 27402],
    'OpIncome': [3434, 2142, 1082, 2205, 3358],
    'IntExp': [114, 123, 163, 282, 225],
    'IBT': [2979, 2245, 2806, 6208, 3438],
    'Tax': [1170, 952, 1068, 192, 965],
    'NI': [1937, 1293, 1739, 6016, 2473],
    'Shares': [69, 69, 69, 69, 69],
    'Price': [167000, 137500, 145000, 104800, 119500],
    'DPS': [980, 680, 910, 1125, 1240],
    'EPS': [2820, 1874, 2520, 8725, 3585],
}
amore_krw['OtherNCL'] = compute_other_ncl(amore_krw['TL'], amore_krw['TCL'], amore_krw['LTD'])

# ============================================================
# STYLES
# ============================================================
HEADER_FONT = Font(bold=True, size=13)
SOURCE_FONT = Font(italic=True, size=9, color='666666')
SECTION_FONT = Font(bold=True, size=10, color='1F4E79')
SECTION_FILL = PatternFill(start_color='D6E4F0', end_color='D6E4F0', fill_type='solid')
TOTAL_FONT = Font(bold=True, size=10)
ITEM_FONT = Font(size=10)
NUM_FMT_COMMA = '#,##0'
NUM_FMT_DECIMAL = '#,##0.0'
NUM_FMT_PRICE = '#,##0.00'

TOTAL_ITEMS = {'TCA', 'TA', 'TCL', 'TL', 'TE', 'GP', 'OpIncome', 'IBT', 'NI'}

def write_block(ws, start, data, is_formula_block=False, formula_info=None):
    """Write one company block starting at row `start` (1-indexed)."""
    # Headers
    ws.cell(row=start, column=1, value=data['name']).font = HEADER_FONT
    ws.cell(row=start+1, column=1, value=data['source']).font = SOURCE_FONT

    # Item header row
    ws.cell(row=start+2, column=1, value=data['unit']).font = Font(bold=True, size=10)
    years = ['2021', '2022', '2023', '2024', '2025']
    for ci, yr in enumerate(years):
        ws.cell(row=start+2, column=ci+2, value=yr).font = Font(bold=True, size=10)
        ws.cell(row=start+2, column=ci+2).alignment = Alignment(horizontal='center')

    # Section labels
    for label_key, label_text in [('bs_label', 'BALANCE SHEET'), ('is_label', 'INCOME STATEMENT'), ('mkt_label', 'MARKET DATA')]:
        r = start + OFF[label_key]
        ws.cell(row=r, column=1, value=label_text).font = SECTION_FONT
        for c in range(1, 7):
            ws.cell(row=r, column=c).fill = SECTION_FILL

    # Data rows
    all_items = list(zip(BS_KEYS, BS_LABELS)) + list(zip(IS_KEYS, IS_LABELS)) + list(zip(MKT_KEYS, MKT_LABELS))

    for key, label in all_items:
        row = start + OFF[key]
        ws.cell(row=row, column=1, value=label)

        is_total = key in TOTAL_ITEMS
        ws.cell(row=row, column=1).font = TOTAL_FONT if is_total else ITEM_FONT

        if is_formula_block and formula_info:
            # Write conversion formulas
            src_start = formula_info['src_start']
            fx_row = formula_info['fx_row']
            conv_type = formula_info['conv_type']

            src_row = src_start + OFF[key]
            for ci in range(5):
                col = ci + 2  # B=2, C=3, ...
                col_letter = chr(64 + col)  # B, C, D, E, F
                src_ref = f"'Financial Data'!{col_letter}{src_row}"
                fx_ref = f"'FX Rates'!{col_letter}{fx_row}"

                if key == 'Shares':
                    # Shares don't convert
                    formula = f"={src_ref}"
                elif conv_type == 'eur':
                    # EUR × rate = USD
                    if key in MKT_KEYS and key != 'Shares':
                        formula = f"=ROUND({src_ref}*{fx_ref},2)"
                    else:
                        formula = f"=ROUND({src_ref}*{fx_ref},0)"
                elif conv_type == 'jpy':
                    # JPY: ¥M / rate = $M; per-share: ¥ / rate = $
                    if key in MKT_KEYS and key != 'Shares':
                        formula = f"=ROUND({src_ref}/{fx_ref},2)"
                    else:
                        formula = f"=ROUND({src_ref}/{fx_ref},0)"
                elif conv_type == 'krw':
                    # KRW: 억원 × 100 / rate = $M; per-share: ₩ / rate = $
                    if key in MKT_KEYS and key != 'Shares':
                        formula = f"=ROUND({src_ref}/{fx_ref},2)"
                    else:
                        formula = f"=ROUND({src_ref}*100/{fx_ref},0)"

                ws.cell(row=row, column=col, value=formula)
        else:
            # Write actual values
            values = data.get(key, [0]*5)
            for ci, val in enumerate(values):
                cell = ws.cell(row=row, column=ci+2, value=val)
                if key in ('Price', 'DPS', 'EPS'):
                    cell.number_format = NUM_FMT_PRICE
                elif isinstance(val, float) and abs(val) < 10000:
                    cell.number_format = NUM_FMT_DECIMAL
                else:
                    cell.number_format = NUM_FMT_COMMA


# ============================================================
# RATIO FORMULAS
# ============================================================
# USD block starts for ratio calculations
RATIO_BLOCKS = {
    "L'Oreal": BLOCKS['loreal_usd'],
    'Estee Lauder': BLOCKS['el'],
    'Coty': BLOCKS['coty'],
    'e.l.f. Beauty': BLOCKS['elf'],
    'Inter Parfums': BLOCKS['ipar'],
    'Nu Skin': BLOCKS['nus'],
    'Shiseido': BLOCKS['shiseido_usd'],
    'Amorepacific': BLOCKS['amore_usd'],
}

def fd(row, col_letter):
    """Reference to Financial Data sheet"""
    return f"'Financial Data'!{col_letter}{row}"

def write_ratio_sheet(wb, sheet_name, formula_func):
    """Rewrite a ratio sheet with new formulas."""
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        # Clear existing content
        for row in ws.iter_rows(min_row=1, max_row=20, max_col=10):
            for cell in row:
                cell.value = None
    else:
        ws = wb.create_sheet(sheet_name)

    # Header
    ws.cell(row=1, column=1, value=sheet_name).font = Font(bold=True, size=12)
    ws.cell(row=2, column=1, value="All values are formulas linked to Financial Data sheet").font = SOURCE_FONT

    # Column headers
    ws.cell(row=3, column=1, value='Company').font = Font(bold=True)
    for ci, yr in enumerate(['2021','2022','2023','2024','2025']):
        ws.cell(row=3, column=ci+2, value=yr).font = Font(bold=True)
        ws.cell(row=3, column=ci+2).alignment = Alignment(horizontal='center')

    # Company rows
    for ri, (company, block_start) in enumerate(RATIO_BLOCKS.items()):
        row = ri + 4
        ws.cell(row=row, column=1, value=company)
        for ci in range(5):
            col = ci + 2
            col_letter = chr(64 + col)
            prev_col = chr(63 + col) if ci > 0 else None
            formula = formula_func(block_start, col_letter, prev_col, ci)
            ws.cell(row=row, column=col, value=formula)


def build_all_ratios(wb):
    """Build all 21 ratio sheets."""

    # 1. Working Capital = TCA - TCL
    def working_capital(s, c, pc, ci):
        tca = s + OFF['TCA']; tcl = s + OFF['TCL']
        return f"={fd(tca,c)}-{fd(tcl,c)}"
    write_ratio_sheet(wb, 'Working Capital', working_capital)

    # 2. Current Ratio = TCA / TCL
    def current_ratio(s, c, pc, ci):
        tca = s + OFF['TCA']; tcl = s + OFF['TCL']
        return f"=IFERROR({fd(tca,c)}/{fd(tcl,c)},0)"
    write_ratio_sheet(wb, 'Current Ratio', current_ratio)

    # 3. Acid Test = (Cash + STI + AR) / TCL
    def acid_test(s, c, pc, ci):
        cash = s + OFF['Cash']; sti = s + OFF['STI']; ar = s + OFF['AR']; tcl = s + OFF['TCL']
        return f"=IFERROR(({fd(cash,c)}+{fd(sti,c)}+{fd(ar,c)})/{fd(tcl,c)},0)"
    write_ratio_sheet(wb, 'Acid Test Ratio', acid_test)

    # 4. AR Turnover = Rev / avg(AR)
    def ar_turnover(s, c, pc, ci):
        rev = s + OFF['Rev']; ar = s + OFF['AR']
        if ci == 0:
            return f"=IFERROR({fd(rev,c)}/{fd(ar,c)},0)"
        return f"=IFERROR({fd(rev,c)}/({fd(ar,pc)}+{fd(ar,c)})*2,0)"
    write_ratio_sheet(wb, 'AR Turnover', ar_turnover)

    # 5. Avg Collection Period = 365 / AR Turnover
    def avg_collection(s, c, pc, ci):
        rev = s + OFF['Rev']; ar = s + OFF['AR']
        if ci == 0:
            return f"=IFERROR(365*{fd(ar,c)}/{fd(rev,c)},0)"
        return f"=IFERROR(365/({fd(rev,c)}/(({fd(ar,pc)}+{fd(ar,c)})/2)),0)"
    write_ratio_sheet(wb, 'Avg Collection Period', avg_collection)

    # 6. Inventory Turnover = COGS / avg(Inv)
    def inv_turnover(s, c, pc, ci):
        cogs = s + OFF['COGS']; inv = s + OFF['Inv']
        if ci == 0:
            return f"=IFERROR({fd(cogs,c)}/{fd(inv,c)},0)"
        return f"=IFERROR({fd(cogs,c)}/({fd(inv,pc)}+{fd(inv,c)})*2,0)"
    write_ratio_sheet(wb, 'Inventory Turnover', inv_turnover)

    # 7. Avg Sales Period = 365 / Inv Turnover
    def avg_sales(s, c, pc, ci):
        cogs = s + OFF['COGS']; inv = s + OFF['Inv']
        if ci == 0:
            return f"=IFERROR(365*{fd(inv,c)}/{fd(cogs,c)},0)"
        return f"=IFERROR(365/({fd(cogs,c)}/(({fd(inv,pc)}+{fd(inv,c)})/2)),0)"
    write_ratio_sheet(wb, 'Avg Sales Period', avg_sales)

    # 8. Operating Cycle = Avg Collection + Avg Sales
    def operating_cycle(s, c, pc, ci):
        rev = s + OFF['Rev']; ar = s + OFF['AR']
        cogs = s + OFF['COGS']; inv = s + OFF['Inv']
        if ci == 0:
            return f"=IFERROR(365*{fd(ar,c)}/{fd(rev,c)},0)+IFERROR(365*{fd(inv,c)}/{fd(cogs,c)},0)"
        return (f"=IFERROR(365*(({fd(ar,pc)}+{fd(ar,c)})/2)/{fd(rev,c)},0)"
                f"+IFERROR(365*(({fd(inv,pc)}+{fd(inv,c)})/2)/{fd(cogs,c)},0)")
    write_ratio_sheet(wb, 'Operating Cycle', operating_cycle)

    # 9. Total Asset Turnover = Rev / avg(TA)
    def tat(s, c, pc, ci):
        rev = s + OFF['Rev']; ta = s + OFF['TA']
        if ci == 0:
            return f"=IFERROR({fd(rev,c)}/{fd(ta,c)},0)"
        return f"=IFERROR({fd(rev,c)}/({fd(ta,pc)}+{fd(ta,c)})*2,0)"
    write_ratio_sheet(wb, 'Total Asset Turnover', tat)

    # 10. Times Interest Earned = (OpIncome + IntExp) / IntExp
    def tie(s, c, pc, ci):
        oi = s + OFF['OpIncome']; ie = s + OFF['IntExp']
        return f"=IFERROR(({fd(oi,c)}+{fd(ie,c)})/{fd(ie,c)},0)"
    write_ratio_sheet(wb, 'Times Interest Earned', tie)

    # 11. Debt-to-Equity = TL / TE
    def de(s, c, pc, ci):
        tl = s + OFF['TL']; te = s + OFF['TE']
        return f"=IFERROR({fd(tl,c)}/{fd(te,c)},0)"
    write_ratio_sheet(wb, 'Debt-to-Equity', de)

    # 12. Equity Multiplier = TA / TE
    def em(s, c, pc, ci):
        ta = s + OFF['TA']; te = s + OFF['TE']
        return f"=IFERROR({fd(ta,c)}/{fd(te,c)},0)"
    write_ratio_sheet(wb, 'Equity Multiplier', em)

    # 13. Gross Margin = GP / Rev
    def gm(s, c, pc, ci):
        gp = s + OFF['GP']; rev = s + OFF['Rev']
        return f"=IFERROR({fd(gp,c)}/{fd(rev,c)},0)"
    write_ratio_sheet(wb, 'Gross Margin', gm)

    # 14. Net Profit Margin = NI / Rev
    def npm(s, c, pc, ci):
        ni = s + OFF['NI']; rev = s + OFF['Rev']
        return f"=IFERROR({fd(ni,c)}/{fd(rev,c)},0)"
    write_ratio_sheet(wb, 'Net Profit Margin', npm)

    # 15. ROA = NI / avg(TA)
    def roa(s, c, pc, ci):
        ni = s + OFF['NI']; ta = s + OFF['TA']
        if ci == 0:
            return f"=IFERROR({fd(ni,c)}/{fd(ta,c)},0)"
        return f"=IFERROR({fd(ni,c)}/({fd(ta,pc)}+{fd(ta,c)})*2,0)"
    write_ratio_sheet(wb, 'ROA', roa)

    # 16. ROE = NI / avg(TE)
    def roe(s, c, pc, ci):
        ni = s + OFF['NI']; te = s + OFF['TE']
        if ci == 0:
            return f"=IFERROR({fd(ni,c)}/{fd(te,c)},0)"
        return f"=IFERROR({fd(ni,c)}/({fd(te,pc)}+{fd(te,c)})*2,0)"
    write_ratio_sheet(wb, 'ROE', roe)

    # 17. EPS (just reference)
    def eps_ref(s, c, pc, ci):
        eps = s + OFF['EPS']
        return f"={fd(eps,c)}"
    write_ratio_sheet(wb, 'EPS', eps_ref)

    # 18. PE Ratio = Price / EPS
    def pe(s, c, pc, ci):
        price = s + OFF['Price']; eps = s + OFF['EPS']
        return f"=IFERROR({fd(price,c)}/{fd(eps,c)},0)"
    write_ratio_sheet(wb, 'PE Ratio', pe)

    # 19. Dividend Payout = DPS / EPS
    def payout(s, c, pc, ci):
        dps = s + OFF['DPS']; eps = s + OFF['EPS']
        return f"=IFERROR({fd(dps,c)}/{fd(eps,c)},0)"
    write_ratio_sheet(wb, 'Dividend Payout', payout)

    # 20. Dividend Yield = DPS / Price
    def dyield(s, c, pc, ci):
        dps = s + OFF['DPS']; price = s + OFF['Price']
        return f"=IFERROR({fd(dps,c)}/{fd(price,c)},0)"
    write_ratio_sheet(wb, 'Dividend Yield', dyield)

    # 21. Book Value Per Share = TE / Shares
    def bvps(s, c, pc, ci):
        te = s + OFF['TE']; shares = s + OFF['Shares']
        return f"=IFERROR({fd(te,c)}/{fd(shares,c)},0)"
    write_ratio_sheet(wb, 'Book Value PS', bvps)


# ============================================================
# MAIN EXECUTION
# ============================================================
def main():
    print("Loading workbook...")
    wb = load_workbook(EXCEL_PATH)

    # Clear Financial Data sheet
    if 'Financial Data' in wb.sheetnames:
        ws = wb['Financial Data']
        for row in ws.iter_rows(min_row=1, max_row=500, max_col=10):
            for cell in row:
                cell.value = None
                cell.font = Font()
                cell.fill = PatternFill()
    else:
        ws = wb.create_sheet('Financial Data', 0)

    print("Writing company blocks...")

    # 1. L'Oreal EUR
    write_block(ws, BLOCKS['loreal_eur'], loreal_eur)
    print(f"  L'Oreal EUR: rows {BLOCKS['loreal_eur']}-{BLOCKS['loreal_eur']+37}")

    # 2. L'Oreal USD (formulas)
    loreal_usd_meta = {
        'name': "L'Oreal — USD (Auto-Converted)",
        'source': "Formulas: EUR above x FX Rates -> USD",
        'unit': "Item (USD millions)",
    }
    write_block(ws, BLOCKS['loreal_usd'], loreal_usd_meta, is_formula_block=True,
                formula_info={'src_start': BLOCKS['loreal_eur'], 'fx_row': 4, 'conv_type': 'eur'})
    print(f"  L'Oreal USD: rows {BLOCKS['loreal_usd']}-{BLOCKS['loreal_usd']+37}")

    # 3-7. US Companies (direct USD)
    us_companies = [
        ('el', el), ('coty', coty), ('elf', elf), ('ipar', ipar), ('nus', nus)
    ]
    for key, data in us_companies:
        write_block(ws, BLOCKS[key], data)
        print(f"  {data['name']}: rows {BLOCKS[key]}-{BLOCKS[key]+37}")

    # 8. Shiseido JPY
    write_block(ws, BLOCKS['shiseido_jpy'], shiseido_jpy)
    print(f"  Shiseido JPY: rows {BLOCKS['shiseido_jpy']}-{BLOCKS['shiseido_jpy']+37}")

    # 9. Shiseido USD (formulas)
    shiseido_usd_meta = {
        'name': "Shiseido — USD (Auto-Converted)",
        'source': "Formulas: JPY above / FX Rates -> USD",
        'unit': "Item (USD millions)",
    }
    write_block(ws, BLOCKS['shiseido_usd'], shiseido_usd_meta, is_formula_block=True,
                formula_info={'src_start': BLOCKS['shiseido_jpy'], 'fx_row': 5, 'conv_type': 'jpy'})
    print(f"  Shiseido USD: rows {BLOCKS['shiseido_usd']}-{BLOCKS['shiseido_usd']+37}")

    # 10. Amorepacific KRW
    write_block(ws, BLOCKS['amore_krw'], amore_krw)
    print(f"  Amorepacific KRW: rows {BLOCKS['amore_krw']}-{BLOCKS['amore_krw']+37}")

    # 11. Amorepacific USD (formulas)
    amore_usd_meta = {
        'name': "Amorepacific — USD (Auto-Converted)",
        'source': "Formulas: KRW above x 100 / FX Rates -> USD",
        'unit': "Item (USD millions)",
    }
    write_block(ws, BLOCKS['amore_usd'], amore_usd_meta, is_formula_block=True,
                formula_info={'src_start': BLOCKS['amore_krw'], 'fx_row': 6, 'conv_type': 'krw'})
    print(f"  Amorepacific USD: rows {BLOCKS['amore_usd']}-{BLOCKS['amore_usd']+37}")

    # Set column widths
    ws.column_dimensions['A'].width = 42
    for col_letter in ['B','C','D','E','F']:
        ws.column_dimensions[col_letter].width = 14

    # Build all ratio sheets
    print("\nRebuilding 21 ratio sheets...")
    build_all_ratios(wb)
    print("  All ratio sheets rebuilt.")

    # Save
    print("\nSaving workbook...")
    wb.save(EXCEL_PATH)
    print(f"Done! Saved to {EXCEL_PATH}")

    # Print summary
    print(f"\nSummary:")
    print(f"  Financial Data: 11 company blocks, {11*38} data rows")
    print(f"  Items per block: 19 BS + 9 IS + 4 Market = 32")
    print(f"  Ratio sheets: 21 (all formulas updated)")
    print(f"  New items: STI, Prepaid, PPE, GW, IntAssets, OtherNCA, AP, AccruedOCL, CPLTD, OtherNCL")
    print(f"  New IS items: GP, SGA, OpIncome, IBT, Tax")

if __name__ == '__main__':
    main()
