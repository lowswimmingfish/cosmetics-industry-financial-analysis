"""
10 Notion Upload
Cosmetics Industry Financial Data - Verification Scripts
Total scripts in this file: 1
"""

# ======================================================================
# Script 1: Read all companies' data from Excel
# Session: b5a136bc, Line: 466
# ======================================================================

import openpyxl

filepath = '/Users/joon/Desktop/Cosmetics_Industry_Analysis/Cosmetics_Industry_Financial_Data.xlsx'
wb = openpyxl.load_workbook(filepath, data_only=True)
ws = wb['Financial Data']

# Read ALL companies' data
companies = {
    "L'Oréal (EUR €M)": {
        'rows': {'Cash':5,'AR':6,'Inv':7,'TCA':8,'TA':9,'TCL':10,'LTD':11,'TL':12,'TE':13,
                 'Rev':15,'COGS':16,'NI':17,'IntExp':18,'Shares':20,'Price':21,'DPS':22,'EPS':23},
    },
    "Estée Lauder (USD $M)": {
        'rows': {'Cash':54,'MktSec':55,'AR':56,'Inv':57,'TCA':58,'TA':59,'TCL':60,'LTD':61,'TL':62,'TE':63,
                 'Rev':65,'COGS':66,'NI':67,'IntExp':68,'Shares':70,'Price':71,'DPS':72,'EPS':73},
    },
    "Coty (USD $M)": {
        'rows': {'Cash':80,'MktSec':81,'AR':82,'Inv':83,'TCA':84,'TA':85,'TCL':86,'LTD':87,'TL':88,'TE':89,
                 'Rev':91,'COGS':92,'NI':93,'IntExp':94,'Shares':96,'Price':97,'DPS':98,'EPS':99},
    },
    "e.l.f. Beauty (USD $M)": {
        'rows': {'Cash':106,'MktSec':107,'AR':108,'Inv':109,'TCA':110,'TA':111,'TCL':112,'LTD':113,'TL':114,'TE':115,
                 'Rev':117,'COGS':118,'NI':119,'IntExp':120,'Shares':122,'Price':123,'DPS':124,'EPS':125},
    },
    "Inter Parfums (USD $M)": {
        'rows': {'Cash':132,'MktSec':133,'AR':134,'Inv':135,'TCA':136,'TA':137,'TCL':138,'LTD':139,'TL':140,'TE':141,
                 'Rev':143,'COGS':144,'NI':145,'IntExp':146,'Shares':148,'Price':149,'DPS':150,'EPS':151},
    },
    "Nu Skin (USD $M)": {
        'rows': {'Cash':158,'MktSec':159,'AR':160,'Inv':161,'TCA':162,'TA':163,'TCL':164,'LTD':165,'TL':166,'TE':167,
                 'Rev':169,'COGS':170,'NI':171,'IntExp':172,'Shares':174,'Price':175,'DPS':176,'EPS':177},
    },
    "Shiseido (JPY ¥B)": {
        'rows': {'Cash':184,'AR':185,'Inv':186,'TCA':187,'TA':188,'TCL':189,'LTD':190,'TL':191,'TE':192,
                 'Rev':194,'COGS':195,'NI':196,'IntExp':197,'Shares':199,'Price':200,'DPS':201,'EPS':202},
    },
    "Amorepacific (KRW ₩B)": {
        'rows': {'Cash':233,'AR':234,'Inv':235,'TCA':236,'TA':237,'TCL':238,'LTD':239,'TL':240,'TE':241,
                 'Rev':243,'COGS':244,'NI':245,'IntExp':246,'Shares':248,'Price':249,'DPS':250,'EPS':251},
    },
}

years = ['2021','2022','2023','2024','2025']

for name, info in companies.items():
    print(f"### {name}")
    for item, row in info['rows'].items():
        vals = []
        for c in range(2, 7):
            v = ws.cell(row=row, column=c).value
            vals.append(v)
        print(f"{item}: {vals}")
    print()


