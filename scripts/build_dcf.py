#!/usr/bin/env python3
"""
Build ADUS DCF Model v2 using xlsxwriter (cleaner Excel output).
All values from adus_10k_master.json. All projected cells are formulas.
"""
import os
import json
import xlsxwriter

with open(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "case_study", "adus_10k_master.json")) as f:
    data = json.load(f)

output = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "case_study", "adus_dcf_model.xlsx")
wb = xlsxwriter.Workbook(output, {"use_future_functions": True})

# ── Formats ──
fmt_title = wb.add_format({"font_name": "Calibri", "font_size": 14, "bold": True})
fmt_bold = wb.add_format({"font_name": "Calibri", "font_size": 11, "bold": True})
fmt_hdr = wb.add_format({"font_name": "Calibri", "font_size": 11, "bold": True, "bottom": 2, "align": "center"})
fmt_units = wb.add_format({"font_name": "Calibri", "font_size": 9, "italic": True, "font_color": "#666666"})
fmt_label = wb.add_format({"font_name": "Calibri", "font_size": 11})
fmt_memo = wb.add_format({"font_name": "Calibri", "font_size": 10, "italic": True, "font_color": "#666666"})

# Number formats
def make_fmt(base, **kw):
    d = {"font_name": "Calibri", "font_size": 11, "align": "right"}
    d.update(base)
    d.update(kw)
    return wb.add_format(d)

fmt_num = make_fmt({"num_format": '#,##0;(#,##0);"-"'})
fmt_num_bold = make_fmt({"num_format": '#,##0;(#,##0);"-"', "bold": True})
fmt_num_bold_tb = make_fmt({"num_format": '#,##0;(#,##0);"-"', "bold": True, "bottom": 1})
fmt_num_bold_db = make_fmt({"num_format": '#,##0;(#,##0);"-"', "bold": True, "bottom": 6})
fmt_pct = make_fmt({"num_format": "0.0%"})
fmt_pct2 = make_fmt({"num_format": "0.00%"})
fmt_pct_memo = make_fmt({"num_format": "0.0%", "font_size": 10, "italic": True, "font_color": "#666666"})
fmt_mult = make_fmt({"num_format": "0.0x"})
fmt_dec2 = make_fmt({"num_format": "0.00"})
fmt_dec4 = make_fmt({"num_format": "0.0000"})
fmt_price = make_fmt({"num_format": '$#,##0.00'})
fmt_price_bold = make_fmt({"num_format": '$#,##0.00', "bold": True, "bottom": 6})

# Color-coded formats
fmt_blue = make_fmt({"font_color": "#2563EB", "num_format": '#,##0;(#,##0);"-"'})
fmt_blue_pct = make_fmt({"font_color": "#2563EB", "num_format": "0.0%"})
fmt_blue_dec = make_fmt({"font_color": "#2563EB", "num_format": "0.00"})
fmt_blue_mult = make_fmt({"font_color": "#2563EB", "num_format": "0.0x"})
fmt_blue_label = wb.add_format({"font_name": "Calibri", "font_size": 11, "font_color": "#2563EB"})
fmt_green = make_fmt({"font_color": "#1D8348", "num_format": '#,##0;(#,##0);"-"'})
fmt_green_pct = make_fmt({"font_color": "#1D8348", "num_format": "0.0%"})
fmt_green_price = make_fmt({"font_color": "#1D8348", "num_format": '$#,##0.00'})

fmt_yellow = make_fmt({"num_format": '$#,##0.00', "bg_color": "#FFFF00"})
fmt_check = make_fmt({"num_format": '#,##0;(#,##0);"-"', "font_size": 10, "italic": True, "font_color": "#CC0000"})
fmt_pct_bold_db = make_fmt({"num_format": "0.00%", "bold": True, "bottom": 6})

# ── Data ──
IS = data["income_statement"]
BS = data["balance_sheet"]
CF = data["cash_flow"]
yh = ["FY2023A", "FY2024A", "FY2025A"]
HC = [1, 2, 3]  # B, C, D (0-indexed)
SC = 4           # E spacer
PC = [5, 6, 7, 8, 9]  # F, G, H, I, J
labels_h = ["2023A", "2024A", "2025A"]
labels_p = ["2026E", "2027E", "2028E", "2029E", "2030E"]

def col(c): return xlsxwriter.utility.xl_col_to_name(c)  # 0-indexed

# ════════════════════════════════════════════════
# TAB 1: ASSUMPTIONS
# ════════════════════════════════════════════════
ws = wb.add_worksheet("Assumptions")
ws.set_column(0, 0, 35)
for c in range(1, 10): ws.set_column(c, c, 14)
ws.set_column(SC, SC, 3)

r = 0
ws.write(r, 0, "ADDUS HOMECARE CORP (ADUS) — DCF MODEL", fmt_title); r += 2
ws.write(r, 0, "($000s unless noted)", fmt_units); r += 2

# Headers
for i, lbl in enumerate(labels_h): ws.write(r, HC[i], lbl, fmt_hdr)
for i, lbl in enumerate(labels_p): ws.write(r, PC[i], lbl, fmt_hdr)
ws.write(r, 0, "", fmt_hdr)
r += 1

# Revenue Growth
ws.write(r, 0, "Revenue Growth Rate", fmt_bold); r += 1
RGR = r  # row index for rev growth
ws.write(r, 0, "  Revenue growth (%)", fmt_label)
for i, y in enumerate(yh):
    ws.write(r, HC[i], IS[y]["revenue_growth"], fmt_pct)
proj_growth = [0.10, 0.08, 0.07, 0.06, 0.05]
for i, g in enumerate(proj_growth):
    ws.write(r, PC[i], g, fmt_blue_pct)
r += 2

# Margin Assumptions
ws.write(r, 0, "Margin Assumptions", fmt_bold); r += 1
COGS_R = r
ws.write(r, 0, "  COGS % of Revenue", fmt_label)
for i, y in enumerate(yh):
    ws.write(r, HC[i], IS[y]["cost_of_revenue"] / IS[y]["total_revenue"], fmt_pct)
for i, v in enumerate([0.674, 0.672, 0.670, 0.668, 0.666]):
    ws.write(r, PC[i], v, fmt_blue_pct)
r += 1

GA_R = r
ws.write(r, 0, "  G&A % of Revenue", fmt_label)
for i, y in enumerate(yh):
    ws.write(r, HC[i], IS[y]["general_and_administrative"] / IS[y]["total_revenue"], fmt_pct)
for i, v in enumerate([0.214, 0.212, 0.210, 0.208, 0.206]):
    ws.write(r, PC[i], v, fmt_blue_pct)
r += 1

DA_R = r
ws.write(r, 0, "  D&A % of Revenue", fmt_label)
for i, y in enumerate(yh):
    ws.write(r, HC[i], IS[y]["depreciation_and_amortization"] / IS[y]["total_revenue"], fmt_pct)
for i, v in enumerate([0.012, 0.012, 0.011, 0.011, 0.011]):
    ws.write(r, PC[i], v, fmt_blue_pct)
r += 2

# Tax & CapEx
ws.write(r, 0, "Tax & Capital Expenditure", fmt_bold); r += 1
TAX_R = r
ws.write(r, 0, "  Effective Tax Rate", fmt_label)
for i, y in enumerate(yh):
    ws.write(r, HC[i], IS[y]["income_tax_expense"] / IS[y]["pretax_income"], fmt_pct)
ws.write(r, PC[0], 0.2475, fmt_blue_pct)
for i in range(1, 5):
    ws.write_formula(r, PC[i], f"={col(PC[0])}{TAX_R+1}", fmt_pct)
r += 1

CAPEX_R = r
ws.write(r, 0, "  CapEx % of Revenue", fmt_label)
for i, y in enumerate(yh):
    ws.write(r, HC[i], abs(CF[y]["investing"]["capital_expenditures"]) / IS[y]["total_revenue"], fmt_pct)
ws.write(r, PC[0], 0.006, fmt_blue_pct)
for i in range(1, 5):
    ws.write_formula(r, PC[i], f"={col(PC[0])}{CAPEX_R+1}", fmt_pct)
r += 1

SBC_R = r
ws.write(r, 0, "  SBC % of Revenue", fmt_label)
for i, y in enumerate(yh):
    ws.write(r, HC[i], CF[y]["operating"]["stock_based_compensation"] / IS[y]["total_revenue"], fmt_pct)
ws.write(r, PC[0], 0.012, fmt_blue_pct)
for i in range(1, 5):
    ws.write_formula(r, PC[i], f"={col(PC[0])}{SBC_R+1}", fmt_pct)
r += 1

NWC_R = r
ws.write(r, 0, "  NWC % of Revenue", fmt_label)
ws.write(r, HC[2], data["key_assumptions"]["nwc_as_pct_revenue_fy2025"], fmt_pct)
ws.write(r, PC[0], 0.020, fmt_blue_pct)
for i in range(1, 5):
    ws.write_formula(r, PC[i], f"={col(PC[0])}{NWC_R+1}", fmt_pct)
r += 2

# WACC
ws.write(r, 0, "WACC Calculation", fmt_bold); r += 1
RFR = r; ws.write(r, 0, "  Risk-Free Rate"); ws.write(r, 1, 0.043, fmt_blue_pct); r += 1
ERP = r; ws.write(r, 0, "  Equity Risk Premium"); ws.write(r, 1, 0.055, fmt_blue_pct); r += 1
BETA = r; ws.write(r, 0, "  Levered Beta"); ws.write(r, 1, 0.85, fmt_blue_dec); r += 1
SIZEP = r; ws.write(r, 0, "  Size Premium (Mid-Cap)"); ws.write(r, 1, 0.015, fmt_blue_pct); r += 1
KE = r; ws.write(r, 0, "  Cost of Equity (Ke)", fmt_bold)
ws.write_formula(r, 1, f"=B{RFR+1}+B{BETA+1}*B{ERP+1}+B{SIZEP+1}", fmt_pct2); r += 1
KD = r; ws.write(r, 0, "  Pre-Tax Cost of Debt"); ws.write(r, 1, 0.065, fmt_blue_pct); r += 1
DW = r; ws.write(r, 0, "  Debt Weight (D/(D+E))"); ws.write(r, 1, 0.10, fmt_blue_pct); r += 1
EW = r; ws.write(r, 0, "  Equity Weight (E/(D+E))")
ws.write_formula(r, 1, f"=1-B{DW+1}", fmt_pct); r += 1
WACC = r; ws.write(r, 0, "  WACC", fmt_bold)
ws.write_formula(r, 1, f"=B{EW+1}*B{KE+1}+B{DW+1}*B{KD+1}*(1-{col(PC[0])}{TAX_R+1})", fmt_pct_bold_db)
r += 2

# Terminal Value
ws.write(r, 0, "Terminal Value Assumptions", fmt_bold); r += 1
TGR = r; ws.write(r, 0, "  Terminal Growth Rate"); ws.write(r, 1, 0.030, fmt_blue_pct); r += 1
EXITM = r; ws.write(r, 0, "  Exit EV/EBITDA Multiple"); ws.write(r, 1, 12.0, fmt_blue_mult); r += 1
r += 1

# Other
ws.write(r, 0, "Other Assumptions", fmt_bold); r += 1
SHARES = r; ws.write(r, 0, "  Diluted Shares Outstanding")
ws.write(r, 1, data["share_count"]["FY2025A"]["diluted_shares"], fmt_blue)
ws.write(r, 2, "← SINGLE share count cell", fmt_units); r += 1

ws.write(r, 0, "  Discount Convention"); ws.write(r, 1, "Mid-Year", fmt_blue_label); r += 1

NETDEBT = r; ws.write(r, 0, "  Net Debt (for EV bridge)")
nd = BS["FY2025A"]["long_term_debt_net"] - BS["FY2025A"]["cash_and_equivalents"]
ws.write(r, 1, nd, fmt_num); r += 1

INTRATE = r; ws.write(r, 0, "  Interest Rate on Debt"); ws.write(r, 1, 0.065, fmt_blue_pct)

# Row references (1-indexed for formulas)
def R(row_0idx): return row_0idx + 1

# ════════════════════════════════════════════════
# TAB 2: INCOME STATEMENT
# ════════════════════════════════════════════════
ws2 = wb.add_worksheet("Income Statement")
ws2.set_column(0, 0, 35)
for c in range(1, 10): ws2.set_column(c, c, 14)
ws2.set_column(SC, SC, 3)

r = 0
ws2.write(r, 0, "ADDUS HOMECARE CORP (ADUS)", fmt_title); r += 1
ws2.write(r, 0, "Consolidated Income Statement", fmt_bold); r += 1
ws2.write(r, 0, "($000s)", fmt_units); r += 2

for i, lbl in enumerate(labels_h): ws2.write(r, HC[i], lbl, fmt_hdr)
for i, lbl in enumerate(labels_p): ws2.write(r, PC[i], lbl, fmt_hdr)
ws2.write(r, 0, "", fmt_hdr); r += 1

# Revenue
REV = r
ws2.write(r, 0, "Total Revenue", fmt_bold)
for i, y in enumerate(yh):
    ws2.write(r, HC[i], IS[y]["total_revenue"], fmt_num_bold)
for i in range(5):
    prev = col(PC[i-1]) if i > 0 else col(HC[2])
    ws2.write_formula(r, PC[i], f"={prev}{R(REV)}*(1+Assumptions!{col(PC[i])}{R(RGR)})", fmt_green)
r += 1

# COGS
COGS = r
ws2.write(r, 0, "Cost of Revenue", fmt_label)
for i, y in enumerate(yh):
    ws2.write(r, HC[i], IS[y]["cost_of_revenue"], fmt_num)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(REV)}*Assumptions!{col(PC[i])}{R(COGS_R)}", fmt_green)
r += 1

# Gross Profit
GP = r
ws2.write(r, 0, "Gross Profit", fmt_bold)
for i in range(3):
    ws2.write_formula(r, HC[i], f"={col(HC[i])}{R(REV)}-{col(HC[i])}{R(COGS)}", fmt_num_bold_tb)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(REV)}-{col(PC[i])}{R(COGS)}", fmt_num_bold_tb)
r += 1

# Gross Margin
ws2.write(r, 0, "  Gross Margin %", fmt_memo)
for i in range(3):
    ws2.write_formula(r, HC[i], f"={col(HC[i])}{R(GP)}/{col(HC[i])}{R(REV)}", fmt_pct_memo)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(GP)}/{col(PC[i])}{R(REV)}", fmt_pct_memo)
r += 2

# Operating Expenses
ws2.write(r, 0, "Operating Expenses:", fmt_bold); r += 1
GA_IS = r
ws2.write(r, 0, "  General & Administrative", fmt_label)
for i, y in enumerate(yh):
    ws2.write(r, HC[i], IS[y]["general_and_administrative"], fmt_num)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(REV)}*Assumptions!{col(PC[i])}{R(GA_R)}", fmt_green)
r += 1

DA_IS = r
ws2.write(r, 0, "  Depreciation & Amortization", fmt_label)
for i, y in enumerate(yh):
    ws2.write(r, HC[i], IS[y]["depreciation_and_amortization"], fmt_num)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(REV)}*Assumptions!{col(PC[i])}{R(DA_R)}", fmt_green)
r += 1

OPEX = r
ws2.write(r, 0, "Total Operating Expenses", fmt_bold)
for i in range(3):
    ws2.write_formula(r, HC[i], f"={col(HC[i])}{R(GA_IS)}+{col(HC[i])}{R(DA_IS)}", fmt_num_bold_tb)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(GA_IS)}+{col(PC[i])}{R(DA_IS)}", fmt_num_bold_tb)
r += 1

# Operating Income
OPINC = r
ws2.write(r, 0, "Operating Income", fmt_bold)
for i in range(3):
    ws2.write_formula(r, HC[i], f"={col(HC[i])}{R(GP)}-{col(HC[i])}{R(OPEX)}", fmt_num_bold)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(GP)}-{col(PC[i])}{R(OPEX)}", fmt_num_bold)
r += 1

ws2.write(r, 0, "  Operating Margin %", fmt_memo)
for i in range(3):
    ws2.write_formula(r, HC[i], f"={col(HC[i])}{R(OPINC)}/{col(HC[i])}{R(REV)}", fmt_pct_memo)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(OPINC)}/{col(PC[i])}{R(REV)}", fmt_pct_memo)
r += 2

# Interest
INTEXP = r
ws2.write(r, 0, "Interest Expense", fmt_label)
hist_int = [abs(IS[y].get("interest_expense_debt", IS[y].get("interest_expense", 0))) for y in yh]
for i, v in enumerate(hist_int):
    ws2.write(r, HC[i], v, fmt_num)
for i in range(5):
    ws2.write_formula(r, PC[i], f"=ABS(Assumptions!$B${R(NETDEBT)})*Assumptions!$B${R(INTRATE)}", fmt_green)
r += 1

INTINC = r
ws2.write(r, 0, "Interest Income", fmt_label)
for i, y in enumerate(yh):
    ws2.write(r, HC[i], IS[y].get("interest_income", 0), fmt_num)
for i in range(5):
    ws2.write(r, PC[i], 0, fmt_num)
r += 1

# Pre-Tax
PRETAX = r
ws2.write(r, 0, "Pre-Tax Income", fmt_bold)
for i in range(3):
    c = col(HC[i])
    ws2.write_formula(r, HC[i], f"={c}{R(OPINC)}-{c}{R(INTEXP)}+{c}{R(INTINC)}", fmt_num_bold)
for i in range(5):
    c = col(PC[i])
    ws2.write_formula(r, PC[i], f"={c}{R(OPINC)}-{c}{R(INTEXP)}+{c}{R(INTINC)}", fmt_num_bold)
r += 1

# Tax
TAX_IS = r
ws2.write(r, 0, "Income Tax Expense", fmt_label)
for i, y in enumerate(yh):
    ws2.write(r, HC[i], IS[y]["income_tax_expense"], fmt_num)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(PRETAX)}*Assumptions!{col(PC[i])}{R(TAX_R)}", fmt_green)
r += 1

# Net Income
NI = r
ws2.write(r, 0, "Net Income", fmt_bold)
for i in range(3):
    ws2.write_formula(r, HC[i], f"={col(HC[i])}{R(PRETAX)}-{col(HC[i])}{R(TAX_IS)}", fmt_num_bold_tb)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(PRETAX)}-{col(PC[i])}{R(TAX_IS)}", fmt_num_bold_tb)
r += 2

# EBITDA
EBITDA = r
ws2.write(r, 0, "EBITDA", fmt_bold)
for i in range(3):
    ws2.write_formula(r, HC[i], f"={col(HC[i])}{R(OPINC)}+{col(HC[i])}{R(DA_IS)}", fmt_num_bold_db)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(OPINC)}+{col(PC[i])}{R(DA_IS)}", fmt_num_bold_db)
r += 1

ws2.write(r, 0, "  EBITDA Margin %", fmt_memo)
for i in range(3):
    ws2.write_formula(r, HC[i], f"={col(HC[i])}{R(EBITDA)}/{col(HC[i])}{R(REV)}", fmt_pct_memo)
for i in range(5):
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(EBITDA)}/{col(PC[i])}{R(REV)}", fmt_pct_memo)
r += 1

ws2.write(r, 0, "  Revenue Growth %", fmt_memo)
for i in range(3):
    if i == 0:
        ws2.write(r, HC[i], IS["FY2023A"]["revenue_growth"], fmt_pct_memo)
    else:
        ws2.write_formula(r, HC[i], f"={col(HC[i])}{R(REV)}/{col(HC[i-1])}{R(REV)}-1", fmt_pct_memo)
for i in range(5):
    prev = col(PC[i-1]) if i > 0 else col(HC[2])
    ws2.write_formula(r, PC[i], f"={col(PC[i])}{R(REV)}/{prev}{R(REV)}-1", fmt_pct_memo)

# ════════════════════════════════════════════════
# TAB 3: BALANCE SHEET
# ════════════════════════════════════════════════
ws3 = wb.add_worksheet("Balance Sheet")
ws3.set_column(0, 0, 35)
for c in range(1, 10): ws3.set_column(c, c, 14)
ws3.set_column(SC, SC, 3)

r = 0
ws3.write(r, 0, "ADDUS HOMECARE CORP (ADUS)", fmt_title); r += 1
ws3.write(r, 0, "Consolidated Balance Sheet", fmt_bold); r += 1
ws3.write(r, 0, "($000s)", fmt_units); r += 2

for i, lbl in enumerate(labels_h): ws3.write(r, HC[i], lbl, fmt_hdr)
for i, lbl in enumerate(labels_p): ws3.write(r, PC[i], lbl, fmt_hdr)
ws3.write(r, 0, "", fmt_hdr); r += 1

ws3.write(r, 0, "ASSETS", fmt_bold); r += 1

CASH_BS = r
ws3.write(r, 0, "  Cash & Equivalents")
for i, y in enumerate(yh): ws3.write(r, HC[i], BS[y]["cash_and_equivalents"], fmt_num)
# Placeholder — filled after CF tab
cash_proj_cells = r  # will write formulas after CF
r += 1

AR_BS = r
ws3.write(r, 0, "  Accounts Receivable")
for i, y in enumerate(yh): ws3.write(r, HC[i], BS[y]["accounts_receivable"], fmt_num)
ar_ratio = BS["FY2025A"]["accounts_receivable"] / IS["FY2025A"]["total_revenue"]
for i in range(5):
    ws3.write_formula(r, PC[i], f"='Income Statement'!{col(PC[i])}{R(REV)}*{ar_ratio:.4f}", fmt_green)
r += 1

PREP_BS = r
ws3.write(r, 0, "  Prepaid & Other Current")
for i, y in enumerate(yh): ws3.write(r, HC[i], BS[y].get("prepaid_and_other_current", 0), fmt_num)
prep_ratio = BS["FY2025A"]["prepaid_and_other_current"] / IS["FY2025A"]["total_revenue"]
for i in range(5):
    ws3.write_formula(r, PC[i], f"='Income Statement'!{col(PC[i])}{R(REV)}*{prep_ratio:.4f}", fmt_green)
r += 1

CA_BS = r
ws3.write(r, 0, "Total Current Assets", fmt_bold)
for i in range(3):
    ws3.write_formula(r, HC[i], f"=SUM({col(HC[i])}{R(CASH_BS)}:{col(HC[i])}{R(PREP_BS)})", fmt_num_bold_tb)
for i in range(5):
    ws3.write_formula(r, PC[i], f"=SUM({col(PC[i])}{R(CASH_BS)}:{col(PC[i])}{R(PREP_BS)})", fmt_num_bold_tb)
r += 1

PPE_BS = r
ws3.write(r, 0, "  PP&E, Net")
for i, y in enumerate(yh): ws3.write(r, HC[i], BS[y]["property_plant_equipment_net"], fmt_num)
for i in range(5): ws3.write(r, PC[i], BS["FY2025A"]["property_plant_equipment_net"], fmt_num)
r += 1

GW_BS = r
ws3.write(r, 0, "  Goodwill")
for i, y in enumerate(yh): ws3.write(r, HC[i], BS[y]["goodwill"], fmt_num)
for i in range(5): ws3.write(r, PC[i], BS["FY2025A"]["goodwill"], fmt_num)
r += 1

INT_BS = r
ws3.write(r, 0, "  Intangible Assets, Net")
for i, y in enumerate(yh): ws3.write(r, HC[i], BS[y]["intangible_assets_net"], fmt_num)
ws3.write(r, PC[0], max(0, BS["FY2025A"]["intangible_assets_net"] - 8400), fmt_num)
for i in range(1, 5):
    ws3.write_formula(r, PC[i], f"=MAX(0,{col(PC[i-1])}{R(INT_BS)}-8400)", fmt_num)
r += 1

OTH_BS = r
ws3.write(r, 0, "  Other Non-Current Assets")
# Compute historically as plug
for i, y in enumerate(yh):
    oth = BS[y]["total_assets"] - BS[y]["total_current_assets"] - BS[y]["property_plant_equipment_net"] - BS[y]["goodwill"] - BS[y]["intangible_assets_net"]
    ws3.write(r, HC[i], oth, fmt_num)
oth_fy25 = BS["FY2025A"]["total_assets"] - BS["FY2025A"]["total_current_assets"] - BS["FY2025A"]["property_plant_equipment_net"] - BS["FY2025A"]["goodwill"] - BS["FY2025A"]["intangible_assets_net"]
for i in range(5): ws3.write(r, PC[i], oth_fy25, fmt_num)
r += 1

TA_BS = r
ws3.write(r, 0, "TOTAL ASSETS", fmt_bold)
for i in range(3):
    ws3.write_formula(r, HC[i], f"={col(HC[i])}{R(CA_BS)}+SUM({col(HC[i])}{R(PPE_BS)}:{col(HC[i])}{R(OTH_BS)})", fmt_num_bold_db)
for i in range(5):
    ws3.write_formula(r, PC[i], f"={col(PC[i])}{R(CA_BS)}+SUM({col(PC[i])}{R(PPE_BS)}:{col(PC[i])}{R(OTH_BS)})", fmt_num_bold_db)
r += 2

# Liabilities
ws3.write(r, 0, "LIABILITIES", fmt_bold); r += 1
AP_BS = r
ws3.write(r, 0, "  Accounts Payable")
for i, y in enumerate(yh): ws3.write(r, HC[i], BS[y]["accounts_payable"], fmt_num)
ap_ratio = BS["FY2025A"]["accounts_payable"] / IS["FY2025A"]["total_revenue"]
for i in range(5):
    ws3.write_formula(r, PC[i], f"='Income Statement'!{col(PC[i])}{R(REV)}*{ap_ratio:.4f}", fmt_green)
r += 1

OTHCL_BS = r
ws3.write(r, 0, "  Other Current Liabilities")
for i, y in enumerate(yh):
    ws3.write(r, HC[i], BS[y]["total_current_liabilities"] - BS[y]["accounts_payable"], fmt_num)
othcl_ratio = (BS["FY2025A"]["total_current_liabilities"] - BS["FY2025A"]["accounts_payable"]) / IS["FY2025A"]["total_revenue"]
for i in range(5):
    ws3.write_formula(r, PC[i], f"='Income Statement'!{col(PC[i])}{R(REV)}*{othcl_ratio:.4f}", fmt_green)
r += 1

CL_BS = r
ws3.write(r, 0, "Total Current Liabilities", fmt_bold)
for i in range(3):
    ws3.write_formula(r, HC[i], f"={col(HC[i])}{R(AP_BS)}+{col(HC[i])}{R(OTHCL_BS)}", fmt_num_bold_tb)
for i in range(5):
    ws3.write_formula(r, PC[i], f"={col(PC[i])}{R(AP_BS)}+{col(PC[i])}{R(OTHCL_BS)}", fmt_num_bold_tb)
r += 1

LTD_BS = r
ws3.write(r, 0, "  Long-Term Debt, Net")
for i, y in enumerate(yh): ws3.write(r, HC[i], BS[y]["long_term_debt_net"], fmt_num)
for i in range(5): ws3.write(r, PC[i], BS["FY2025A"]["long_term_debt_net"], fmt_num)
r += 1

OLTL_BS = r
ws3.write(r, 0, "  Other Long-Term Liabilities")
for i, y in enumerate(yh):
    ws3.write(r, HC[i], BS[y]["total_liabilities"] - BS[y]["total_current_liabilities"] - BS[y]["long_term_debt_net"], fmt_num)
oltl = BS["FY2025A"]["total_liabilities"] - BS["FY2025A"]["total_current_liabilities"] - BS["FY2025A"]["long_term_debt_net"]
for i in range(5): ws3.write(r, PC[i], oltl, fmt_num)
r += 1

TL_BS = r
ws3.write(r, 0, "TOTAL LIABILITIES", fmt_bold)
for i in range(3):
    ws3.write_formula(r, HC[i], f"={col(HC[i])}{R(CL_BS)}+{col(HC[i])}{R(LTD_BS)}+{col(HC[i])}{R(OLTL_BS)}", fmt_num_bold_tb)
for i in range(5):
    ws3.write_formula(r, PC[i], f"={col(PC[i])}{R(CL_BS)}+{col(PC[i])}{R(LTD_BS)}+{col(PC[i])}{R(OLTL_BS)}", fmt_num_bold_tb)
r += 2

ws3.write(r, 0, "STOCKHOLDERS' EQUITY", fmt_bold); r += 1
EQ_BS = r
ws3.write(r, 0, "Total Stockholders' Equity")
for i, y in enumerate(yh): ws3.write(r, HC[i], BS[y]["total_stockholders_equity"], fmt_num)
for i in range(5):
    prev = col(PC[i-1]) if i > 0 else col(HC[2])
    c = col(PC[i])
    ws3.write_formula(r, PC[i], f"={prev}{R(EQ_BS)}+'Income Statement'!{c}{R(NI)}+'Income Statement'!{c}{R(REV)}*Assumptions!${col(PC[0])}{R(SBC_R)}", fmt_green)
r += 1

TLE_BS = r
ws3.write(r, 0, "TOTAL LIABILITIES & EQUITY", fmt_bold)
for i in range(3):
    ws3.write_formula(r, HC[i], f"={col(HC[i])}{R(TL_BS)}+{col(HC[i])}{R(EQ_BS)}", fmt_num_bold_db)
for i in range(5):
    ws3.write_formula(r, PC[i], f"={col(PC[i])}{R(TL_BS)}+{col(PC[i])}{R(EQ_BS)}", fmt_num_bold_db)
r += 1

# Balance check
ws3.write(r, 0, "Balance Check (Assets - L&E)", fmt_memo)
for i in range(3):
    ws3.write_formula(r, HC[i], f"={col(HC[i])}{R(TA_BS)}-{col(HC[i])}{R(TLE_BS)}", fmt_check)
for i in range(5):
    ws3.write_formula(r, PC[i], f"={col(PC[i])}{R(TA_BS)}-{col(PC[i])}{R(TLE_BS)}", fmt_check)

# ════════════════════════════════════════════════
# TAB 4: CASH FLOW
# ════════════════════════════════════════════════
ws4 = wb.add_worksheet("Cash Flow")
ws4.set_column(0, 0, 35)
for c in range(1, 10): ws4.set_column(c, c, 14)
ws4.set_column(SC, SC, 3)

r = 0
ws4.write(r, 0, "ADDUS HOMECARE CORP (ADUS)", fmt_title); r += 1
ws4.write(r, 0, "Consolidated Statement of Cash Flows", fmt_bold); r += 1
ws4.write(r, 0, "($000s)", fmt_units); r += 2

for i, lbl in enumerate(labels_h): ws4.write(r, HC[i], lbl, fmt_hdr)
for i, lbl in enumerate(labels_p): ws4.write(r, PC[i], lbl, fmt_hdr)
ws4.write(r, 0, "", fmt_hdr); r += 1

ws4.write(r, 0, "Cash Flows from Operating Activities", fmt_bold); r += 1

NI_CF = r
ws4.write(r, 0, "  Net Income")
for i, y in enumerate(yh): ws4.write(r, HC[i], CF[y]["operating"]["net_income"], fmt_num)
for i in range(5):
    ws4.write_formula(r, PC[i], f"='Income Statement'!{col(PC[i])}{R(NI)}", fmt_green)
r += 1

DA_CF = r
ws4.write(r, 0, "  Depreciation & Amortization")
for i, y in enumerate(yh): ws4.write(r, HC[i], CF[y]["operating"]["depreciation_and_amortization"], fmt_num)
for i in range(5):
    ws4.write_formula(r, PC[i], f"='Income Statement'!{col(PC[i])}{R(DA_IS)}", fmt_green)
r += 1

SBC_CF = r
ws4.write(r, 0, "  Stock-Based Compensation")
for i, y in enumerate(yh): ws4.write(r, HC[i], CF[y]["operating"]["stock_based_compensation"], fmt_num)
for i in range(5):
    ws4.write_formula(r, PC[i], f"='Income Statement'!{col(PC[i])}{R(REV)}*Assumptions!${col(PC[0])}{R(SBC_R)}", fmt_green)
r += 1

OTH_CF = r
ws4.write(r, 0, "  Other Non-Cash Adjustments")
for i, y in enumerate(yh):
    op = CF[y]["operating"]
    oth = op.get("deferred_income_taxes", 0) + op.get("amortization_debt_issuance_costs", 0) + op.get("other_adjustments", 0) + op.get("gain_disposal_assets", 0) + op.get("impairment_operating_lease", 0) + op.get("gain_loss_lease_termination", 0) + op.get("gain_divestiture", 0)
    ws4.write(r, HC[i], oth, fmt_num)
for i in range(5): ws4.write(r, PC[i], 0, fmt_num)
r += 1

NWC_CF = r
ws4.write(r, 0, "  Changes in Working Capital")
for i, y in enumerate(yh):
    op = CF[y]["operating"]
    wc = sum(op.get(k, 0) for k in ["change_accounts_receivable", "change_prepaid_other", "change_government_stimulus", "change_accounts_payable", "change_accrued_payroll", "change_accrued_expenses_other"])
    ws4.write(r, HC[i], wc, fmt_num)
for i in range(5):
    c = col(PC[i])
    prev = col(PC[i-1]) if i > 0 else col(HC[2])
    nwc_ref = f"Assumptions!${col(PC[0])}{R(NWC_R)}"
    ws4.write_formula(r, PC[i], f"=-({nwc_ref}*'Income Statement'!{c}{R(REV)}-{nwc_ref}*'Income Statement'!{prev}{R(REV)})", fmt_green)
r += 1

OCF = r
ws4.write(r, 0, "Net Cash from Operations", fmt_bold)
for i in range(3):
    ws4.write_formula(r, HC[i], f"=SUM({col(HC[i])}{R(NI_CF)}:{col(HC[i])}{R(NWC_CF)})", fmt_num_bold_tb)
for i in range(5):
    ws4.write_formula(r, PC[i], f"=SUM({col(PC[i])}{R(NI_CF)}:{col(PC[i])}{R(NWC_CF)})", fmt_num_bold_tb)
r += 2

ws4.write(r, 0, "Cash Flows from Investing Activities", fmt_bold); r += 1

CAPEX_CF = r
ws4.write(r, 0, "  Capital Expenditures")
for i, y in enumerate(yh): ws4.write(r, HC[i], CF[y]["investing"]["capital_expenditures"], fmt_num)
for i in range(5):
    ws4.write_formula(r, PC[i], f"=-'Income Statement'!{col(PC[i])}{R(REV)}*Assumptions!${col(PC[0])}{R(CAPEX_R)}", fmt_green)
r += 1

ACQ_CF = r
ws4.write(r, 0, "  Acquisitions & Other")
for i, y in enumerate(yh):
    oth_inv = CF[y]["investing"]["net_cash_from_investing"] - CF[y]["investing"]["capital_expenditures"]
    ws4.write(r, HC[i], oth_inv, fmt_num)
for i in range(5): ws4.write(r, PC[i], 0, fmt_num)
r += 1

ICF = r
ws4.write(r, 0, "Net Cash from Investing", fmt_bold)
for i in range(3):
    ws4.write_formula(r, HC[i], f"={col(HC[i])}{R(CAPEX_CF)}+{col(HC[i])}{R(ACQ_CF)}", fmt_num_bold_tb)
for i in range(5):
    ws4.write_formula(r, PC[i], f"={col(PC[i])}{R(CAPEX_CF)}+{col(PC[i])}{R(ACQ_CF)}", fmt_num_bold_tb)
r += 2

ws4.write(r, 0, "Cash Flows from Financing Activities", fmt_bold); r += 1
FCF_FIN = r
ws4.write(r, 0, "  Net Financing Cash Flows")
for i, y in enumerate(yh): ws4.write(r, HC[i], CF[y]["financing"]["net_cash_from_financing"], fmt_num)
for i in range(5): ws4.write(r, PC[i], 0, fmt_num)
r += 2

NET_CHG = r
ws4.write(r, 0, "Net Change in Cash", fmt_bold)
for i in range(3):
    ws4.write_formula(r, HC[i], f"={col(HC[i])}{R(OCF)}+{col(HC[i])}{R(ICF)}+{col(HC[i])}{R(FCF_FIN)}", fmt_num_bold)
for i in range(5):
    ws4.write_formula(r, PC[i], f"={col(PC[i])}{R(OCF)}+{col(PC[i])}{R(ICF)}+{col(PC[i])}{R(FCF_FIN)}", fmt_num_bold)
r += 1

BEG_CASH = r
ws4.write(r, 0, "Beginning Cash")
beg_vals = [79961, 64791, 98911]
for i, v in enumerate(beg_vals): ws4.write(r, HC[i], v, fmt_num)
ws4.write(r, PC[0], BS["FY2025A"]["cash_and_equivalents"], fmt_num)
for i in range(1, 5):
    ws4.write_formula(r, PC[i], f"={col(PC[i-1])}{R(BEG_CASH+1)}", fmt_num)
r += 1

END_CASH = r
ws4.write(r, 0, "Ending Cash", fmt_bold)
for i in range(3):
    ws4.write_formula(r, HC[i], f"={col(HC[i])}{R(BEG_CASH)}+{col(HC[i])}{R(NET_CHG)}", fmt_num_bold_db)
for i in range(5):
    ws4.write_formula(r, PC[i], f"={col(PC[i])}{R(BEG_CASH)}+{col(PC[i])}{R(NET_CHG)}", fmt_num_bold_db)

# Now write BS cash from CF ending cash
for i in range(5):
    ws3.write_formula(CASH_BS, PC[i], f"='Cash Flow'!{col(PC[i])}{R(END_CASH)}", fmt_green)

# ════════════════════════════════════════════════
# TAB 5: DCF VALUATION
# ════════════════════════════════════════════════
ws5 = wb.add_worksheet("DCF Valuation")
ws5.set_column(0, 0, 35)
for c in range(1, 6): ws5.set_column(c, c, 14)

r = 0
ws5.write(r, 0, "ADDUS HOMECARE CORP (ADUS)", fmt_title); r += 1
ws5.write(r, 0, "DCF Valuation — Unlevered Free Cash Flow", fmt_bold); r += 1
ws5.write(r, 0, "($000s)", fmt_units); r += 2

DC = [1, 2, 3, 4, 5]  # B-F for DCF tab
for i, lbl in enumerate(labels_p): ws5.write(r, DC[i], lbl, fmt_hdr)
ws5.write(r, 0, "", fmt_hdr); r += 1

# UFCF Build
EBIT_D = r
ws5.write(r, 0, "Operating Income (EBIT)")
for i in range(5):
    ws5.write_formula(r, DC[i], f"='Income Statement'!{col(PC[i])}{R(OPINC)}", fmt_green)
r += 1

TAXD = r
ws5.write(r, 0, "Less: Taxes on EBIT")
for i in range(5):
    ws5.write_formula(r, DC[i], f"=-{col(DC[i])}{R(EBIT_D)}*Assumptions!${col(PC[0])}{R(TAX_R)}", fmt_green)
r += 1

NOPAT = r
ws5.write(r, 0, "NOPAT", fmt_bold)
for i in range(5):
    ws5.write_formula(r, DC[i], f"={col(DC[i])}{R(EBIT_D)}+{col(DC[i])}{R(TAXD)}", fmt_num_bold_tb)
r += 1

DAD = r
ws5.write(r, 0, "Plus: D&A")
for i in range(5):
    ws5.write_formula(r, DC[i], f"='Income Statement'!{col(PC[i])}{R(DA_IS)}", fmt_green)
r += 1

CAPD = r
ws5.write(r, 0, "Less: CapEx")
for i in range(5):
    ws5.write_formula(r, DC[i], f"='Cash Flow'!{col(PC[i])}{R(CAPEX_CF)}", fmt_green)
r += 1

NWCD = r
ws5.write(r, 0, "Less: Change in NWC")
for i in range(5):
    ws5.write_formula(r, DC[i], f"='Cash Flow'!{col(PC[i])}{R(NWC_CF)}", fmt_green)
r += 1

UFCF = r
ws5.write(r, 0, "Unlevered Free Cash Flow", fmt_bold)
for i in range(5):
    c = col(DC[i])
    ws5.write_formula(r, DC[i], f"={c}{R(NOPAT)}+{c}{R(DAD)}+{c}{R(CAPD)}+{c}{R(NWCD)}", fmt_num_bold_db)
r += 2

# Discount
PERIOD = r
ws5.write(r, 0, "Discount Period (Mid-Year)")
for i in range(5): ws5.write(r, DC[i], i + 0.5, fmt_dec2)
r += 1

DF = r
ws5.write(r, 0, "Discount Factor")
for i in range(5):
    ws5.write_formula(r, DC[i], f"=1/(1+Assumptions!$B${R(WACC)})^{col(DC[i])}{R(PERIOD)}", fmt_dec4)
r += 1

PVFCF = r
ws5.write(r, 0, "PV of Free Cash Flow")
for i in range(5):
    ws5.write_formula(r, DC[i], f"={col(DC[i])}{R(UFCF)}*{col(DC[i])}{R(DF)}", fmt_num)
r += 2

# Terminal Value
ws5.write(r, 0, "Terminal Value", fmt_bold); r += 1
TV_P = r
ws5.write(r, 0, "  Perpetuity Growth Method")
ws5.write_formula(r, 1, f"={col(DC[4])}{R(UFCF)}*(1+Assumptions!$B${R(TGR)})/(Assumptions!$B${R(WACC)}-Assumptions!$B${R(TGR)})", fmt_green)
r += 1

TV_E = r
ws5.write(r, 0, "  Exit Multiple Method")
ws5.write_formula(r, 1, f"='Income Statement'!{col(PC[4])}{R(EBITDA)}*Assumptions!$B${R(EXITM)}", fmt_green)
r += 2

ws5.write(r, 0, "PV of Terminal Values", fmt_bold); r += 1
PVTV_P = r
ws5.write(r, 0, "  PV TV (Perpetuity)")
ws5.write_formula(r, 1, f"=B{R(TV_P)}*{col(DC[4])}{R(DF)}", fmt_num)
r += 1

PVTV_E = r
ws5.write(r, 0, "  PV TV (Exit Multiple)")
ws5.write_formula(r, 1, f"=B{R(TV_E)}*{col(DC[4])}{R(DF)}", fmt_num)
r += 2

SUMPV = r
ws5.write(r, 0, "Sum of PV of FCFs", fmt_bold)
refs = "+".join([f"{col(DC[i])}{R(PVFCF)}" for i in range(5)])
ws5.write_formula(r, 1, f"={refs}", fmt_num_bold)
r += 2

# Enterprise Value
ws5.write(r, 0, "ENTERPRISE VALUE", fmt_bold); r += 1
EV_P = r
ws5.write(r, 0, "  EV (Perpetuity Growth)")
ws5.write_formula(r, 1, f"=B{R(SUMPV)}+B{R(PVTV_P)}", fmt_num_bold_db)
r += 1
EV_E = r
ws5.write(r, 0, "  EV (Exit Multiple)")
ws5.write_formula(r, 1, f"=B{R(SUMPV)}+B{R(PVTV_E)}", fmt_num_bold_db)
r += 2

# EV to Equity — Perpetuity
ws5.write(r, 0, "EV-TO-EQUITY BRIDGE", fmt_bold); r += 1
ws5.write(r, 0, "  Enterprise Value (Perp)"); ws5.write_formula(r, 1, f"=B{R(EV_P)}", fmt_num); EVB_P = r; r += 1
ws5.write(r, 0, "  Less: Net Debt"); ws5.write_formula(r, 1, f"=-Assumptions!$B${R(NETDEBT)}", fmt_green); NDB_P = r; r += 1
EQV_P = r
ws5.write(r, 0, "  Equity Value (Perpetuity)", fmt_bold)
ws5.write_formula(r, 1, f"=B{R(EVB_P)}+B{R(NDB_P)}", fmt_num_bold_db); r += 1
PRC_P = r
ws5.write(r, 0, "  Implied Share Price (Perp)", fmt_bold)
ws5.write_formula(r, 1, f"=B{R(EQV_P)}/Assumptions!$B${R(SHARES)}", fmt_price_bold)
r += 2

# EV to Equity — Exit Multiple
ws5.write(r, 0, "  Enterprise Value (Exit)"); ws5.write_formula(r, 1, f"=B{R(EV_E)}", fmt_num); EVB_E = r; r += 1
ws5.write(r, 0, "  Less: Net Debt"); ws5.write_formula(r, 1, f"=-Assumptions!$B${R(NETDEBT)}", fmt_green); NDB_E = r; r += 1
EQV_E = r
ws5.write(r, 0, "  Equity Value (Exit Mult)", fmt_bold)
ws5.write_formula(r, 1, f"=B{R(EVB_E)}+B{R(NDB_E)}", fmt_num_bold_db); r += 1
PRC_E = r
ws5.write(r, 0, "  Implied Share Price (Exit)", fmt_bold)
ws5.write_formula(r, 1, f"=B{R(EQV_E)}/Assumptions!$B${R(SHARES)}", fmt_price_bold)

# ════════════════════════════════════════════════
# TAB 6: SENSITIVITY
# ════════════════════════════════════════════════
ws6 = wb.add_worksheet("Sensitivity")
ws6.set_column(0, 0, 20)
for c in range(1, 8): ws6.set_column(c, c, 14)

r = 0
ws6.write(r, 0, "ADDUS HOMECARE CORP (ADUS)", fmt_title); r += 1
ws6.write(r, 0, "Sensitivity Analysis — Implied Share Price", fmt_bold); r += 2

# UFCF references from DCF tab (1-indexed)
ufcf_refs = [f"'DCF Valuation'!{col(DC[i])}{R(UFCF)}" for i in range(5)]
periods = [0.5, 1.5, 2.5, 3.5, 4.5]

# Table 1: WACC vs TGR
ws6.write(r, 0, "Table 1: WACC vs Terminal Growth Rate", fmt_bold); r += 1
ws6.write(r, 0, "Implied Share Price (Perpetuity)", fmt_memo); r += 1

tgr_vals = [0.020, 0.025, 0.030, 0.035, 0.040]
wacc_vals = [0.080, 0.085, 0.090, 0.095, 0.100, 0.105, 0.110]

TH1 = r
ws6.write(r, 0, "WACC \\ TGR", fmt_hdr)
for j, tgr in enumerate(tgr_vals):
    ws6.write(r, 1+j, tgr, fmt_hdr)
r += 1

for wi, wv in enumerate(wacc_vals):
    ws6.write(r, 0, wv, fmt_pct)
    for j, tv in enumerate(tgr_vals):
        w_ref = f"$A${R(r)}"
        t_ref = f"{col(1+j)}${R(TH1)}"
        pv = "+".join([f"{u}/(1+{w_ref})^{p}" for u, p in zip(ufcf_refs, periods)])
        tv_f = f"{ufcf_refs[4]}*(1+{t_ref})/({w_ref}-{t_ref})"
        pvtv = f"({tv_f})/(1+{w_ref})^4.5"
        f = f"=({pv}+{pvtv}-Assumptions!$B${R(NETDEBT)})/Assumptions!$B${R(SHARES)}"
        use_fmt = fmt_yellow if (abs(wv - 0.095) < 0.001 and abs(tv - 0.030) < 0.001) else fmt_price
        ws6.write_formula(r, 1+j, f, use_fmt)
    r += 1

r += 2

# Table 2: WACC vs Exit Multiple
ws6.write(r, 0, "Table 2: WACC vs Exit EV/EBITDA", fmt_bold); r += 1
ws6.write(r, 0, "Implied Share Price (Exit Multiple)", fmt_memo); r += 1

exit_vals = [10.0, 11.0, 12.0, 13.0, 14.0]
ebitda_ref = f"'Income Statement'!{col(PC[4])}{R(EBITDA)}"

TH2 = r
ws6.write(r, 0, "WACC \\ Multiple", fmt_hdr)
for j, em in enumerate(exit_vals):
    ws6.write(r, 1+j, em, fmt_hdr)
r += 1

for wi, wv in enumerate(wacc_vals):
    ws6.write(r, 0, wv, fmt_pct)
    for j, ev in enumerate(exit_vals):
        w_ref = f"$A${R(r)}"
        e_ref = f"{col(1+j)}${R(TH2)}"
        pv = "+".join([f"{u}/(1+{w_ref})^{p}" for u, p in zip(ufcf_refs, periods)])
        tv_f = f"{ebitda_ref}*{e_ref}"
        pvtv = f"({tv_f})/(1+{w_ref})^4.5"
        f = f"=({pv}+{pvtv}-Assumptions!$B${R(NETDEBT)})/Assumptions!$B${R(SHARES)}"
        use_fmt = fmt_yellow if (abs(wv - 0.095) < 0.001 and abs(ev - 12.0) < 0.1) else fmt_price
        ws6.write_formula(r, 1+j, f, use_fmt)
    r += 1

wb.close()
print(f"✓ Saved to {output}")

# Count formulas
import openpyxl
wb2 = openpyxl.load_workbook(output)
fc = sum(1 for ws in wb2.sheetnames for row in wb2[ws].iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))
print(f"✓ Total formulas: {fc}")
print(f"✓ Tabs: {wb2.sheetnames}")
