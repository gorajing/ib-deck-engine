#!/usr/bin/env python3
"""
Build ADUS LBO Model from adus_10k_master.json using xlsxwriter.
References SAME source data as DCF. Tax rate = 21% statutory (documented).
"""
import os
import json
import xlsxwriter

with open(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "case_study", "adus_10k_master.json")) as f:
    data = json.load(f)

output = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "case_study", "adus_lbo_model.xlsx")
wb = xlsxwriter.Workbook(output)

# ── Formats ──
fmt_title = wb.add_format({"font_name": "Calibri", "font_size": 14, "bold": True})
fmt_bold = wb.add_format({"font_name": "Calibri", "font_size": 11, "bold": True})
fmt_hdr = wb.add_format({"font_name": "Calibri", "font_size": 11, "bold": True, "bottom": 2, "align": "center"})
fmt_units = wb.add_format({"font_name": "Calibri", "font_size": 9, "italic": True, "font_color": "#666666"})
fmt_label = wb.add_format({"font_name": "Calibri", "font_size": 11})
fmt_memo = wb.add_format({"font_name": "Calibri", "font_size": 10, "italic": True, "font_color": "#666666"})
fmt_note = wb.add_format({"font_name": "Calibri", "font_size": 9, "italic": True, "font_color": "#999999", "text_wrap": True})

def mf(base_kw):
    d = {"font_name": "Calibri", "font_size": 11, "align": "right"}
    d.update(base_kw)
    return wb.add_format(d)

N = '#,##0;(#,##0);"-"'
fmt_num = mf({"num_format": N})
fmt_nb = mf({"num_format": N, "bold": True})
fmt_nb_tb = mf({"num_format": N, "bold": True, "bottom": 1})
fmt_nb_db = mf({"num_format": N, "bold": True, "bottom": 6})
fmt_pct = mf({"num_format": "0.0%"})
fmt_pct2 = mf({"num_format": "0.00%"})
fmt_mult = mf({"num_format": "0.00x"})
fmt_mult_db = mf({"num_format": "0.00x", "bold": True, "bottom": 6})
fmt_irr_db = mf({"num_format": "0.0%", "bold": True, "bottom": 6})
fmt_blue = mf({"font_color": "#2563EB", "num_format": N})
fmt_blue_pct = mf({"font_color": "#2563EB", "num_format": "0.0%"})
fmt_blue_mult = mf({"font_color": "#2563EB", "num_format": "0.0x"})
fmt_green = mf({"font_color": "#1D8348", "num_format": N})
fmt_check = mf({"num_format": N, "font_color": "#CC0000", "bold": True})
fmt_check_ok = mf({"num_format": N, "font_color": "#006600", "bold": True})
fmt_pct_memo = mf({"num_format": "0.0%", "font_size": 10, "italic": True, "font_color": "#666666"})
fmt_yellow = mf({"num_format": "0.00x", "bg_color": "#FFFF00"})
fmt_yellow_pct = mf({"num_format": "0.0%", "bg_color": "#FFFF00"})

IS = data["income_statement"]
BS = data["balance_sheet"]
CF = data["cash_flow"]

def R(r0): return r0 + 1  # 0-indexed to 1-indexed for formulas
def C(c0): return xlsxwriter.utility.xl_col_to_name(c0)

# Base year data
base_rev = IS["FY2025A"]["total_revenue"]
base_ebitda = IS["FY2025A"]["ebitda"]
base_da = IS["FY2025A"]["depreciation_and_amortization"]

# ════════════════════════════════════════════════
# TAB 1: TRANSACTION ASSUMPTIONS
# ════════════════════════════════════════════════
ws = wb.add_worksheet("Transaction")
ws.set_column(0, 0, 35); ws.set_column(1, 1, 16); ws.set_column(2, 2, 16); ws.set_column(3, 3, 40)

r = 0
ws.write(r, 0, "ADDUS HOMECARE CORP (ADUS) — LBO MODEL", fmt_title); r += 2
ws.write(r, 0, "($000s)", fmt_units); r += 2

# Entry Assumptions
ws.write(r, 0, "ENTRY ASSUMPTIONS", fmt_bold); r += 1
BASE_EBITDA_R = r
ws.write(r, 0, "  LTM EBITDA (FY2025A)"); ws.write(r, 1, base_ebitda, fmt_num)
ws.write(r, 3, f"Source: adus_10k_master.json = OpInc {IS['FY2025A']['operating_income']:,} + D&A {base_da:,}", fmt_note)
r += 1
ENTRY_MULT_R = r
ws.write(r, 0, "  Entry EV/EBITDA Multiple"); ws.write(r, 1, 12.0, fmt_blue_mult); r += 1
ENTRY_EV_R = r
ws.write(r, 0, "  Entry Enterprise Value", fmt_bold)
ws.write_formula(r, 1, f"=B{R(BASE_EBITDA_R)}*B{R(ENTRY_MULT_R)}", fmt_nb_db); r += 2

# Fee Assumptions
ws.write(r, 0, "FEE ASSUMPTIONS", fmt_bold); r += 1
ADV_PCT_R = r
ws.write(r, 0, "  Advisory Fees (% of EV)"); ws.write(r, 1, 0.015, fmt_blue_pct); r += 1
ADV_FEE_R = r
ws.write(r, 0, "  Advisory Fees ($)")
ws.write_formula(r, 1, f"=B{R(ENTRY_EV_R)}*B{R(ADV_PCT_R)}", fmt_num); r += 1
FIN_PCT_R = r
ws.write(r, 0, "  Financing Fees (% of Debt)"); ws.write(r, 1, 0.020, fmt_blue_pct); r += 1
FIN_FEE_R = r
ws.write(r, 0, "  Financing Fees ($)")  # will write formula after TLB is defined
r += 2

# Capital Structure
ws.write(r, 0, "CAPITAL STRUCTURE", fmt_bold); r += 1
ws.write(r, 0, "  Target Leverage (x EBITDA)"); ws.write(r, 1, 4.5, fmt_blue_mult)
ws.write(r, 3, "4.5x is typical for sponsor-backed healthcare services", fmt_note); r += 1

REVOLVER_CAP_R = r
ws.write(r, 0, "  Revolver Capacity"); ws.write(r, 1, 100000, fmt_blue); r += 1
REVOLVER_DRAW_R = r
ws.write(r, 0, "  Revolver Drawn at Close"); ws.write(r, 1, 0, fmt_blue)
ws.write(r, 3, "Sized for working capital; undrawn at close", fmt_note); r += 1
TLB_R = r
ws.write(r, 0, "  Term Loan B"); ws.write(r, 1, 700000, fmt_blue); r += 1
TOTAL_DEBT_R = r
ws.write(r, 0, "  Total Debt at Close", fmt_bold)
ws.write_formula(r, 1, f"=B{R(REVOLVER_DRAW_R)}+B{R(TLB_R)}", fmt_nb_tb); r += 1
LEVERAGE_CHECK_R = r
ws.write(r, 0, "  Entry Leverage (x)")
ws.write_formula(r, 1, f"=B{R(TOTAL_DEBT_R)}/B{R(BASE_EBITDA_R)}", fmt_mult); r += 2

# Debt Terms
ws.write(r, 0, "DEBT TERMS", fmt_bold); r += 1
TLB_RATE_R = r
ws.write(r, 0, "  TLB Interest Rate"); ws.write(r, 1, 0.0975, fmt_blue_pct)
ws.write(r, 3, "SOFR (~5.25%) + 4.50% spread", fmt_note); r += 1
TLB_AMORT_R = r
ws.write(r, 0, "  TLB Mandatory Amort (% of orig)"); ws.write(r, 1, 0.01, fmt_blue_pct)
ws.write(r, 3, "1% of ORIGINAL face per year. FLAT. Not declining balance.", fmt_note); r += 1
REVOLVER_RATE_R = r
ws.write(r, 0, "  Revolver Interest Rate"); ws.write(r, 1, 0.085, fmt_blue_pct); r += 1
SWEEP_PCT_R = r
ws.write(r, 0, "  Cash Sweep (% of excess CF)"); ws.write(r, 1, 0.50, fmt_blue_pct)
ws.write(r, 3, "50% of excess LFCF after mandatory amort sweeps to TLB", fmt_note); r += 2

# Now write financing fees formula (references TLB)
ws.write_formula(FIN_FEE_R, 1, f"=B{R(TOTAL_DEBT_R)}*B{R(FIN_PCT_R)}", fmt_num)

# Operating Assumptions
ws.write(r, 0, "OPERATING ASSUMPTIONS (PE PLAN)", fmt_bold); r += 1
ws.write(r, 3, "Differences from DCF documented below", fmt_note); r += 1

LBO_GROWTH_R = r
ws.write(r, 0, "  Revenue Growth Rates", fmt_label)
lbo_growth = [0.08, 0.07, 0.06, 0.06, 0.05]
for i, g in enumerate(lbo_growth):
    ws.write(r, 2+i, g, fmt_blue_pct)
ws.write(r+1, 0, "  (DCF uses: 10/8/7/6/5%)", fmt_note)
ws.write(r+1, 3, "LBO assumes slightly lower growth (conservative PE underwriting)", fmt_note)
r += 2

LBO_COGS_R = r
ws.write(r, 0, "  COGS % of Revenue")
lbo_cogs = [0.672, 0.668, 0.665, 0.662, 0.660]
for i, v in enumerate(lbo_cogs):
    ws.write(r, 2+i, v, fmt_blue_pct)
ws.write(r+1, 0, "  (DCF: 67.4→66.6%)", fmt_note)
ws.write(r+1, 3, "PE buyer assumes faster margin improvement via operational efficiencies", fmt_note)
r += 2

LBO_GA_R = r
ws.write(r, 0, "  G&A % of Revenue")
lbo_ga = [0.210, 0.205, 0.200, 0.198, 0.195]
for i, v in enumerate(lbo_ga):
    ws.write(r, 2+i, v, fmt_blue_pct)
ws.write(r+1, 0, "  (DCF: 21.4→20.6%)", fmt_note)
ws.write(r+1, 3, "PE playbook: corporate overhead reduction, shared services", fmt_note)
r += 2

LBO_DA_R = r
ws.write(r, 0, "  D&A % of Revenue")
lbo_da = [0.012, 0.012, 0.011, 0.011, 0.011]
for i, v in enumerate(lbo_da):
    ws.write(r, 2+i, v, fmt_blue_pct)
r += 1

LBO_CAPEX_R = r
ws.write(r, 0, "  CapEx % of Revenue"); ws.write(r, 1, 0.006, fmt_blue_pct)
ws.write(r, 3, "Same as DCF", fmt_note); r += 1

LBO_NWC_R = r
ws.write(r, 0, "  NWC % of Revenue"); ws.write(r, 1, 0.020, fmt_blue_pct)
ws.write(r, 3, "Same as DCF", fmt_note); r += 1

LBO_TAX_R = r
ws.write(r, 0, "  Tax Rate (Statutory)"); ws.write(r, 1, 0.21, fmt_blue_pct)
ws.write(r, 3, "LBO uses 21% statutory. DCF uses 24.75% effective. Tax credits may not survive buyout.", fmt_note)
r += 2

# Exit Assumptions
ws.write(r, 0, "EXIT ASSUMPTIONS", fmt_bold); r += 1
HOLD_R = r
ws.write(r, 0, "  Holding Period (years)"); ws.write(r, 1, 5, fmt_blue); r += 1
EXIT_MULT_R = r
ws.write(r, 0, "  Exit EV/EBITDA Multiple"); ws.write(r, 1, 12.0, fmt_blue_mult)
ws.write(r, 3, "Same as entry = no multiple expansion assumed", fmt_note); r += 1

SHARES_R = r
ws.write(r, 0, "  Diluted Shares Outstanding"); ws.write(r, 1, data["share_count"]["FY2025A"]["diluted_shares"], fmt_blue)
ws.write(r, 3, "Same as DCF Assumptions!B36", fmt_note); r += 2

# Sources & Uses
ws.write(r, 0, "SOURCES & USES", fmt_bold); r += 1
ws.write(r, 0, "", fmt_hdr); ws.write(r, 1, "Uses", fmt_hdr); ws.write(r, 2, "Sources", fmt_hdr); r += 1

SU_EV_R = r
ws.write(r, 0, "  Enterprise Value"); ws.write_formula(r, 1, f"=B{R(ENTRY_EV_R)}", fmt_num); r += 1
SU_ADV_R = r
ws.write(r, 0, "  Advisory Fees"); ws.write_formula(r, 1, f"=B{R(ADV_FEE_R)}", fmt_num); r += 1
SU_FIN_R = r
ws.write(r, 0, "  Financing Fees"); ws.write_formula(r, 1, f"=B{R(FIN_FEE_R)}", fmt_num); r += 1

SU_TLB_R = r
ws.write(r, 0, "  Term Loan B"); ws.write_formula(r, 2, f"=B{R(TLB_R)}", fmt_num); r += 1
SU_REV_R = r
ws.write(r, 0, "  Revolver"); ws.write_formula(r, 2, f"=B{R(REVOLVER_DRAW_R)}", fmt_num); r += 1
SU_EQ_R = r
ws.write(r, 0, "  Sponsor Equity")
# Equity = Total Uses - Total Debt
ws.write_formula(r, 2, f"=B{R(SU_EV_R)}+B{R(SU_ADV_R)}+B{R(SU_FIN_R)}-C{R(SU_TLB_R)}-C{R(SU_REV_R)}", fmt_num)
r += 1

SU_TOTAL_USES_R = r
ws.write(r, 0, "  Total Uses", fmt_bold)
ws.write_formula(r, 1, f"=B{R(SU_EV_R)}+B{R(SU_ADV_R)}+B{R(SU_FIN_R)}", fmt_nb_tb); r += 1
SU_TOTAL_SRC_R = r
ws.write(r, 0, "  Total Sources", fmt_bold)
ws.write_formula(r, 2, f"=C{R(SU_TLB_R)}+C{R(SU_REV_R)}+C{R(SU_EQ_R)}", fmt_nb_tb); r += 1
SU_CHECK_R = r
ws.write(r, 0, "  Balance Check (S-U)", fmt_bold)
ws.write_formula(r, 1, f"=C{R(SU_TOTAL_SRC_R)}-B{R(SU_TOTAL_USES_R)}", fmt_check_ok)
ws.write(r, 3, "MUST be exactly 0", fmt_note)

ENTRY_EQ_R = SU_EQ_R  # Sponsor equity = entry equity for MOIC calc

# ════════════════════════════════════════════════
# TAB 2: OPERATING MODEL
# ════════════════════════════════════════════════
ws2 = wb.add_worksheet("Operating Model")
ws2.set_column(0, 0, 35)
for c in range(1, 7): ws2.set_column(c, c, 14)

r = 0
ws2.write(r, 0, "ADDUS HOMECARE CORP (ADUS) — LBO Operating Model", fmt_title); r += 1
ws2.write(r, 0, "($000s)", fmt_units); r += 2

# Cols: A=label, B=Base(2025A), C-G=2026E-2030E
OC = [2, 3, 4, 5, 6]  # projected columns
ws2.write(r, 0, "", fmt_hdr); ws2.write(r, 1, "2025A", fmt_hdr)
for i, lbl in enumerate(labels_p := ["2026E", "2027E", "2028E", "2029E", "2030E"]):
    ws2.write(r, OC[i], lbl, fmt_hdr)
r += 1

# Revenue
OP_REV = r
ws2.write(r, 0, "Total Revenue", fmt_bold)
ws2.write(r, 1, base_rev, fmt_num)
for i in range(5):
    prev = C(OC[i-1]) if i > 0 else "B"
    ws2.write_formula(r, OC[i], f"={prev}{R(OP_REV)}*(1+Transaction!{C(2+i)}{R(LBO_GROWTH_R)})", fmt_green)
r += 1

# Growth
ws2.write(r, 0, "  Revenue Growth %", fmt_memo)
for i in range(5):
    ws2.write_formula(r, OC[i], f"=Transaction!{C(2+i)}{R(LBO_GROWTH_R)}", fmt_pct_memo)
r += 1

# COGS
OP_COGS = r
ws2.write(r, 0, "Cost of Revenue")
ws2.write(r, 1, IS["FY2025A"]["cost_of_revenue"], fmt_num)
for i in range(5):
    ws2.write_formula(r, OC[i], f"={C(OC[i])}{R(OP_REV)}*Transaction!{C(2+i)}{R(LBO_COGS_R)}", fmt_green)
r += 1

# Gross Profit
OP_GP = r
ws2.write(r, 0, "Gross Profit", fmt_bold)
ws2.write_formula(r, 1, f"=B{R(OP_REV)}-B{R(OP_COGS)}", fmt_nb_tb)
for i in range(5):
    ws2.write_formula(r, OC[i], f"={C(OC[i])}{R(OP_REV)}-{C(OC[i])}{R(OP_COGS)}", fmt_nb_tb)
r += 1

ws2.write(r, 0, "  Gross Margin %", fmt_memo)
ws2.write_formula(r, 1, f"=B{R(OP_GP)}/B{R(OP_REV)}", fmt_pct_memo)
for i in range(5):
    ws2.write_formula(r, OC[i], f"={C(OC[i])}{R(OP_GP)}/{C(OC[i])}{R(OP_REV)}", fmt_pct_memo)
r += 2

# G&A
OP_GA = r
ws2.write(r, 0, "  General & Administrative")
ws2.write(r, 1, IS["FY2025A"]["general_and_administrative"], fmt_num)
for i in range(5):
    ws2.write_formula(r, OC[i], f"={C(OC[i])}{R(OP_REV)}*Transaction!{C(2+i)}{R(LBO_GA_R)}", fmt_green)
r += 1

# D&A
OP_DA = r
ws2.write(r, 0, "  Depreciation & Amortization")
ws2.write(r, 1, base_da, fmt_num)
for i in range(5):
    ws2.write_formula(r, OC[i], f"={C(OC[i])}{R(OP_REV)}*Transaction!{C(2+i)}{R(LBO_DA_R)}", fmt_green)
r += 1

# Total OpEx
OP_OPEX = r
ws2.write(r, 0, "Total Operating Expenses", fmt_bold)
ws2.write_formula(r, 1, f"=B{R(OP_GA)}+B{R(OP_DA)}", fmt_nb_tb)
for i in range(5):
    ws2.write_formula(r, OC[i], f"={C(OC[i])}{R(OP_GA)}+{C(OC[i])}{R(OP_DA)}", fmt_nb_tb)
r += 1

# Operating Income
OP_OPINC = r
ws2.write(r, 0, "Operating Income (EBIT)", fmt_bold)
ws2.write_formula(r, 1, f"=B{R(OP_GP)}-B{R(OP_OPEX)}", fmt_nb)
for i in range(5):
    ws2.write_formula(r, OC[i], f"={C(OC[i])}{R(OP_GP)}-{C(OC[i])}{R(OP_OPEX)}", fmt_nb)
r += 2

# EBITDA
OP_EBITDA = r
ws2.write(r, 0, "EBITDA", fmt_bold)
ws2.write_formula(r, 1, f"=B{R(OP_OPINC)}+B{R(OP_DA)}", fmt_nb_db)
for i in range(5):
    ws2.write_formula(r, OC[i], f"={C(OC[i])}{R(OP_OPINC)}+{C(OC[i])}{R(OP_DA)}", fmt_nb_db)
r += 1

ws2.write(r, 0, "  EBITDA Margin %", fmt_memo)
ws2.write_formula(r, 1, f"=B{R(OP_EBITDA)}/B{R(OP_REV)}", fmt_pct_memo)
for i in range(5):
    ws2.write_formula(r, OC[i], f"={C(OC[i])}{R(OP_EBITDA)}/{C(OC[i])}{R(OP_REV)}", fmt_pct_memo)

# ════════════════════════════════════════════════
# TAB 3: DEBT SCHEDULE
# ════════════════════════════════════════════════
ws3 = wb.add_worksheet("Debt Schedule")
ws3.set_column(0, 0, 35)
for c in range(1, 7): ws3.set_column(c, c, 14)

r = 0
ws3.write(r, 0, "ADDUS HOMECARE CORP (ADUS) — Debt Schedule", fmt_title); r += 1
ws3.write(r, 0, "($000s)", fmt_units); r += 2

ws3.write(r, 0, "", fmt_hdr); ws3.write(r, 1, "Close", fmt_hdr)
for i, lbl in enumerate(labels_p):
    ws3.write(r, OC[i], lbl, fmt_hdr)
r += 1

# TLB Schedule
ws3.write(r, 0, "TERM LOAN B", fmt_bold); r += 1

TLB_OPEN = r
ws3.write(r, 0, "  Opening Balance")
ws3.write_formula(r, 1, f"=Transaction!B{R(TLB_R)}", fmt_green)
for i in range(5):
    if i == 0:
        ws3.write_formula(r, OC[i], f"=B{R(TLB_OPEN)}", fmt_num)
    else:
        ws3.write_formula(r, OC[i], f"={C(OC[i-1])}{R(TLB_OPEN+3)}", fmt_num)  # prior closing
r += 1

TLB_MAND = r
ws3.write(r, 0, "  Mandatory Amortization")
# 1% of ORIGINAL face — FLAT every year
for i in range(5):
    ws3.write_formula(r, OC[i], f"=-Transaction!$B${R(TLB_R)}*Transaction!$B${R(TLB_AMORT_R)}", fmt_num)
ws3.write(r, 1, "", fmt_label)  # no amort at close
r += 1

TLB_SWEEP = r
ws3.write(r, 0, "  Cash Sweep Prepayment")
# Will reference Cash Flow tab — placeholder, filled after CF tab
r += 1

TLB_CLOSE = r
ws3.write(r, 0, "  Closing Balance", fmt_bold)
ws3.write_formula(r, 1, f"=B{R(TLB_OPEN)}", fmt_nb_tb)
for i in range(5):
    c = C(OC[i])
    ws3.write_formula(r, OC[i], f"=MAX(0,{c}{R(TLB_OPEN)}+{c}{R(TLB_MAND)}+{c}{R(TLB_SWEEP)})", fmt_nb_tb)
r += 2

# Interest
TLB_INT = r
ws3.write(r, 0, "  TLB Interest Expense")
for i in range(5):
    ws3.write_formula(r, OC[i], f"={C(OC[i])}{R(TLB_OPEN)}*Transaction!$B${R(TLB_RATE_R)}", fmt_num)
r += 2

# Revolver (simplified — undrawn)
ws3.write(r, 0, "REVOLVER", fmt_bold); r += 1
REV_BAL = r
ws3.write(r, 0, "  Revolver Balance")
for i in range(5):
    ws3.write(r, OC[i], 0, fmt_num)
ws3.write(r, 1, 0, fmt_num)
r += 2

# Total Debt
TOT_DEBT = r
ws3.write(r, 0, "TOTAL DEBT", fmt_bold)
ws3.write_formula(r, 1, f"=B{R(TLB_CLOSE)}+B{R(REV_BAL)}", fmt_nb_db)
for i in range(5):
    ws3.write_formula(r, OC[i], f"={C(OC[i])}{R(TLB_CLOSE)}+{C(OC[i])}{R(REV_BAL)}", fmt_nb_db)
r += 1

# Total Interest
TOT_INT = r
ws3.write(r, 0, "TOTAL INTEREST EXPENSE", fmt_bold)
for i in range(5):
    ws3.write_formula(r, OC[i], f"={C(OC[i])}{R(TLB_INT)}", fmt_nb_tb)
r += 1

# Leverage check
ws3.write(r, 0, "  Net Leverage (x)", fmt_memo)
for i in range(5):
    ws3.write_formula(r, OC[i], f"={C(OC[i])}{R(TOT_DEBT)}/'Operating Model'!{C(OC[i])}{R(OP_EBITDA)}", fmt_mult)

# ════════════════════════════════════════════════
# TAB 4: CASH FLOW / RETURNS
# ════════════════════════════════════════════════
ws4 = wb.add_worksheet("Cash Flow")
ws4.set_column(0, 0, 35)
for c in range(1, 7): ws4.set_column(c, c, 14)

r = 0
ws4.write(r, 0, "ADDUS HOMECARE CORP (ADUS) — Levered Cash Flow", fmt_title); r += 1
ws4.write(r, 0, "($000s)", fmt_units); r += 2

ws4.write(r, 0, "", fmt_hdr)
for i, lbl in enumerate(labels_p):
    ws4.write(r, OC[i], lbl, fmt_hdr)
r += 1

# EBITDA
CF_EBITDA = r
ws4.write(r, 0, "EBITDA", fmt_bold)
for i in range(5):
    ws4.write_formula(r, OC[i], f"='Operating Model'!{C(OC[i])}{R(OP_EBITDA)}", fmt_green)
r += 1

# Less: Cash Interest
CF_INT = r
ws4.write(r, 0, "Less: Cash Interest")
for i in range(5):
    ws4.write_formula(r, OC[i], f"=-'Debt Schedule'!{C(OC[i])}{R(TOT_INT)}", fmt_green)
r += 1

# Less: Cash Taxes = statutory rate × (EBITDA - D&A - Interest)
CF_TAX = r
ws4.write(r, 0, "Less: Cash Taxes")
for i in range(5):
    c = C(OC[i])
    ebitda_ref = f"'Operating Model'!{c}{R(OP_EBITDA)}"
    da_ref = f"'Operating Model'!{c}{R(OP_DA)}"
    int_ref = f"'Debt Schedule'!{c}{R(TOT_INT)}"
    ws4.write_formula(r, OC[i], f"=-MAX(0,({ebitda_ref}-{da_ref}-{int_ref})*Transaction!$B${R(LBO_TAX_R)})", fmt_green)
r += 1

# Less: CapEx
CF_CAPEX = r
ws4.write(r, 0, "Less: CapEx")
for i in range(5):
    ws4.write_formula(r, OC[i], f"=-'Operating Model'!{C(OC[i])}{R(OP_REV)}*Transaction!$B${R(LBO_CAPEX_R)}", fmt_green)
r += 1

# Less: Change in NWC
CF_NWC = r
ws4.write(r, 0, "Less: Change in NWC")
for i in range(5):
    c = C(OC[i])
    prev = C(OC[i-1]) if i > 0 else "B"
    nwc_ref = f"Transaction!$B${R(LBO_NWC_R)}"
    ws4.write_formula(r, OC[i], f"=-({nwc_ref}*'Operating Model'!{c}{R(OP_REV)}-{nwc_ref}*'Operating Model'!{prev}{R(OP_REV)})", fmt_green)
r += 1

# Levered FCF
LFCF = r
ws4.write(r, 0, "Levered Free Cash Flow", fmt_bold)
for i in range(5):
    c = C(OC[i])
    ws4.write_formula(r, OC[i], f"=SUM({c}{R(CF_EBITDA)}:{c}{R(CF_NWC)})", fmt_nb_db)
r += 2

# Debt Paydown
ws4.write(r, 0, "DEBT PAYDOWN", fmt_bold); r += 1
CF_MAND = r
ws4.write(r, 0, "  Less: Mandatory Amortization")
for i in range(5):
    ws4.write_formula(r, OC[i], f"='Debt Schedule'!{C(OC[i])}{R(TLB_MAND)}", fmt_green)
r += 1

CF_AVAIL = r
ws4.write(r, 0, "  Cash Available for Sweep", fmt_bold)
for i in range(5):
    c = C(OC[i])
    ws4.write_formula(r, OC[i], f"={c}{R(LFCF)}+{c}{R(CF_MAND)}", fmt_nb_tb)
    # Note: LFCF is positive, mand amort is negative, so this subtracts amort from LFCF
r += 1

CF_SWEEP = r
ws4.write(r, 0, "  Cash Sweep (50% of available)")
for i in range(5):
    c = C(OC[i])
    ws4.write_formula(r, OC[i], f"=-MAX(0,{c}{R(CF_AVAIL)})*Transaction!$B${R(SWEEP_PCT_R)}", fmt_num)
r += 1

CF_TOT_PAYDOWN = r
ws4.write(r, 0, "  Total Debt Paydown", fmt_bold)
for i in range(5):
    c = C(OC[i])
    ws4.write_formula(r, OC[i], f"={c}{R(CF_MAND)}+{c}{R(CF_SWEEP)}", fmt_nb_tb)
r += 1

# Excess Cash (retained)
CF_EXCESS = r
ws4.write(r, 0, "  Excess Cash (Retained)")
for i in range(5):
    c = C(OC[i])
    ws4.write_formula(r, OC[i], f"={c}{R(LFCF)}+{c}{R(CF_TOT_PAYDOWN)}", fmt_num)

# Now go back to Debt Schedule and fill in sweep formulas
for i in range(5):
    ws3.write_formula(TLB_SWEEP, OC[i], f"='Cash Flow'!{C(OC[i])}{R(CF_SWEEP)}", fmt_green)

# ════════════════════════════════════════════════
# TAB 5: RETURNS ANALYSIS
# ════════════════════════════════════════════════
ws5 = wb.add_worksheet("Returns")
ws5.set_column(0, 0, 35); ws5.set_column(1, 1, 16); ws5.set_column(2, 2, 40)

r = 0
ws5.write(r, 0, "ADDUS HOMECARE CORP (ADUS) — Returns Analysis", fmt_title); r += 1
ws5.write(r, 0, "($000s)", fmt_units); r += 2

ws5.write(r, 0, "EXIT VALUATION", fmt_bold); r += 1
RET_EXIT_EBITDA = r
ws5.write(r, 0, "  Exit Year EBITDA (Year 5)")
ws5.write_formula(r, 1, f"='Operating Model'!{C(OC[4])}{R(OP_EBITDA)}", fmt_green); r += 1
RET_EXIT_MULT = r
ws5.write(r, 0, "  Exit EV/EBITDA Multiple")
ws5.write_formula(r, 1, f"=Transaction!B{R(EXIT_MULT_R)}", fmt_mult); r += 1
RET_EXIT_EV = r
ws5.write(r, 0, "  Exit Enterprise Value", fmt_bold)
ws5.write_formula(r, 1, f"=B{R(RET_EXIT_EBITDA)}*B{R(RET_EXIT_MULT)}", fmt_nb_db); r += 2

ws5.write(r, 0, "EXIT EQUITY BRIDGE", fmt_bold); r += 1
RET_NET_DEBT = r
ws5.write(r, 0, "  Less: Net Debt at Exit")
ws5.write_formula(r, 1, f"=-'Debt Schedule'!{C(OC[4])}{R(TOT_DEBT)}", fmt_num); r += 1
# No excess cash modeled (simplified)
RET_EXIT_EQ = r
ws5.write(r, 0, "  Exit Equity Value", fmt_bold)
ws5.write_formula(r, 1, f"=B{R(RET_EXIT_EV)}+B{R(RET_NET_DEBT)}", fmt_nb_db); r += 2

ws5.write(r, 0, "SPONSOR RETURNS", fmt_bold); r += 1
RET_ENTRY_EQ = r
ws5.write(r, 0, "  Entry Equity")
ws5.write_formula(r, 1, f"=Transaction!C{R(ENTRY_EQ_R)}", fmt_green); r += 1
ws5.write(r, 0, "  Exit Equity")
ws5.write_formula(r, 1, f"=B{R(RET_EXIT_EQ)}", fmt_num); r += 1

RET_MOIC = r
ws5.write(r, 0, "  MOIC", fmt_bold)
ws5.write_formula(r, 1, f"=B{R(RET_EXIT_EQ)}/B{R(RET_ENTRY_EQ)}", fmt_mult_db); r += 1
RET_IRR = r
ws5.write(r, 0, "  IRR", fmt_bold)
ws5.write_formula(r, 1, f"=B{R(RET_MOIC)}^(1/Transaction!B{R(HOLD_R)})-1", fmt_irr_db)
ws5.write(r, 2, "Simplified. For precision, use XIRR in a live model.", fmt_note)
r += 2

# VALUE CREATION BRIDGE
ws5.write(r, 0, "VALUE CREATION BRIDGE", fmt_bold); r += 1

VCB_START = r
ws5.write(r, 0, "  Entry Equity")
ws5.write_formula(r, 1, f"=B{R(RET_ENTRY_EQ)}", fmt_num); r += 1

# Revenue Growth contribution = (Exit Rev - Entry Rev) × Entry EBITDA Margin
VCB_REV = r
ws5.write(r, 0, "  + Revenue Growth")
ws5.write_formula(r, 1,
    f"=('Operating Model'!{C(OC[4])}{R(OP_REV)}-'Operating Model'!B{R(OP_REV)})"
    f"*(Transaction!B{R(BASE_EBITDA_R)}/'Operating Model'!B{R(OP_REV)})", fmt_num)
ws5.write(r, 2, "= (Exit Rev - Entry Rev) × Entry EBITDA Margin", fmt_note)
r += 1

# Margin Expansion = Exit Rev × (Exit EBITDA Margin - Entry EBITDA Margin)
VCB_MARGIN = r
ws5.write(r, 0, "  + Margin Expansion")
ws5.write_formula(r, 1,
    f"='Operating Model'!{C(OC[4])}{R(OP_REV)}"
    f"*('Operating Model'!{C(OC[4])}{R(OP_EBITDA)}/'Operating Model'!{C(OC[4])}{R(OP_REV)}"
    f"-Transaction!B{R(BASE_EBITDA_R)}/'Operating Model'!B{R(OP_REV)})", fmt_num)
ws5.write(r, 2, "= Exit Rev × (Exit Margin - Entry Margin)", fmt_note)
r += 1

# Multiple Expansion = (Exit Mult - Entry Mult) × ENTRY EBITDA
VCB_MULT = r
ws5.write(r, 0, "  + Multiple Expansion")
ws5.write_formula(r, 1,
    f"=(Transaction!B{R(EXIT_MULT_R)}-Transaction!B{R(ENTRY_MULT_R)})*Transaction!B{R(BASE_EBITDA_R)}", fmt_num)
ws5.write(r, 2, "= (Exit Mult - Entry Mult) × ENTRY EBITDA", fmt_note)
r += 1

# Debt Paydown = sum of all paydown over holding period
VCB_DEBT = r
ws5.write(r, 0, "  + Debt Paydown")
paydown_refs = "+".join([f"'Cash Flow'!{C(OC[i])}{R(CF_TOT_PAYDOWN)}" for i in range(5)])
ws5.write_formula(r, 1, f"=-({paydown_refs})", fmt_num)
ws5.write(r, 2, "= Total debt repaid (positive = value created)", fmt_note)
r += 1

# Less: Fees
VCB_FEES = r
ws5.write(r, 0, "  - Fees")
ws5.write_formula(r, 1, f"=-(Transaction!B{R(ADV_FEE_R)}+Transaction!B{R(FIN_FEE_R)})", fmt_num)
ws5.write(r, 2, "Advisory + financing fees deducted explicitly", fmt_note)
r += 1

VCB_TOTAL = r
ws5.write(r, 0, "  = Exit Equity (Bridge)", fmt_bold)
ws5.write_formula(r, 1,
    f"=B{R(VCB_START)}+B{R(VCB_REV)}+B{R(VCB_MARGIN)}+B{R(VCB_MULT)}+B{R(VCB_DEBT)}+B{R(VCB_FEES)}",
    fmt_nb_db)
r += 1

VCB_CHECK = r
ws5.write(r, 0, "  Bridge Check (vs actual Exit Eq)", fmt_bold)
ws5.write_formula(r, 1, f"=B{R(VCB_TOTAL)}-B{R(RET_EXIT_EQ)}", fmt_check)
ws5.write(r, 2, "MUST be exactly 0", fmt_note)

# ════════════════════════════════════════════════
# TAB 6: SENSITIVITY
# ════════════════════════════════════════════════
ws6 = wb.add_worksheet("Sensitivity")
ws6.set_column(0, 0, 20)
for c in range(1, 8): ws6.set_column(c, c, 14)

r = 0
ws6.write(r, 0, "ADDUS HOMECARE CORP (ADUS)", fmt_title); r += 1
ws6.write(r, 0, "LBO Sensitivity Analysis", fmt_bold); r += 2

# For LBO sensitivity, we need to compute returns from first principles
# because we can't use Excel data tables programmatically.
# We'll use a simplified approach:
# Exit Equity = Exit_EBITDA * Exit_Mult - Remaining_Debt
# MOIC = Exit_Equity / Entry_Equity

# Precompute references needed
# Exit EBITDA from Operating Model
exit_ebitda_ref = f"'Operating Model'!{C(OC[4])}{R(OP_EBITDA)}"
# Remaining debt at exit from Debt Schedule
exit_debt_ref = f"'Debt Schedule'!{C(OC[4])}{R(TOT_DEBT)}"
# Entry equity from Transaction
entry_eq_ref = f"Transaction!C{R(ENTRY_EQ_R)}"

# Table 1: Entry Multiple vs Exit Multiple → MOIC
ws6.write(r, 0, "Table 1: Entry vs Exit Multiple → MOIC", fmt_bold); r += 1

entry_mults = [10.0, 11.0, 12.0, 13.0, 14.0]
exit_mults = [10.0, 11.0, 12.0, 13.0, 14.0]

TH1 = r
ws6.write(r, 0, "Entry \\ Exit", fmt_hdr)
for j, em in enumerate(exit_mults):
    ws6.write(r, 1+j, em, fmt_hdr)
r += 1

for wi, entry_m in enumerate(entry_mults):
    ws6.write(r, 0, entry_m, mf({"num_format": "0.0x"}))
    for j, exit_m in enumerate(exit_mults):
        entry_ref = f"$A${R(r)}"
        exit_ref = f"{C(1+j)}${R(TH1)}"
        # Entry EV = entry_mult * base_ebitda
        # Entry Equity = Entry EV + fees - debt
        # Simplified: entry_equity = entry_mult*base_ebitda + adv_pct*entry_mult*base_ebitda + fin_pct*debt - debt
        # Exit Equity = exit_mult * exit_ebitda - remaining_debt
        entry_ev = f"{entry_ref}*Transaction!$B${R(BASE_EBITDA_R)}"
        adv = f"Transaction!$B${R(ADV_PCT_R)}*{entry_ev}"
        fin = f"Transaction!$B${R(FIN_PCT_R)}*Transaction!$B${R(TOTAL_DEBT_R)}"
        entry_eq = f"({entry_ev}+{adv}+{fin}-Transaction!$B${R(TOTAL_DEBT_R)})"
        exit_eq = f"({exit_ref}*{exit_ebitda_ref}-{exit_debt_ref})"
        moic_formula = f"={exit_eq}/{entry_eq}"
        use_fmt = fmt_yellow if (abs(entry_m - 12.0) < 0.1 and abs(exit_m - 12.0) < 0.1) else fmt_mult
        ws6.write_formula(r, 1+j, moic_formula, use_fmt)
    r += 1

r += 2

# Table 2: Entry Multiple vs Exit Multiple → IRR
ws6.write(r, 0, "Table 2: Entry vs Exit Multiple → IRR", fmt_bold); r += 1

TH2 = r
ws6.write(r, 0, "Entry \\ Exit", fmt_hdr)
for j, em in enumerate(exit_mults):
    ws6.write(r, 1+j, em, fmt_hdr)
r += 1

for wi, entry_m in enumerate(entry_mults):
    ws6.write(r, 0, entry_m, mf({"num_format": "0.0x"}))
    for j, exit_m in enumerate(exit_mults):
        entry_ref = f"$A${R(r)}"
        exit_ref = f"{C(1+j)}${R(TH2)}"
        entry_ev = f"{entry_ref}*Transaction!$B${R(BASE_EBITDA_R)}"
        adv = f"Transaction!$B${R(ADV_PCT_R)}*{entry_ev}"
        fin = f"Transaction!$B${R(FIN_PCT_R)}*Transaction!$B${R(TOTAL_DEBT_R)}"
        entry_eq = f"({entry_ev}+{adv}+{fin}-Transaction!$B${R(TOTAL_DEBT_R)})"
        exit_eq = f"({exit_ref}*{exit_ebitda_ref}-{exit_debt_ref})"
        moic = f"({exit_eq}/{entry_eq})"
        irr_formula = f"={moic}^(1/Transaction!$B${R(HOLD_R)})-1"
        use_fmt = fmt_yellow_pct if (abs(entry_m - 12.0) < 0.1 and abs(exit_m - 12.0) < 0.1) else fmt_pct
        ws6.write_formula(r, 1+j, irr_formula, use_fmt)
    r += 1

wb.close()
print(f"✓ Saved to {output}")

# Audit
import openpyxl
wb2 = openpyxl.load_workbook(output)
fc = sum(1 for ws in wb2.sheetnames for row in wb2[ws].iter_rows() for c in row if isinstance(c.value, str) and c.value.startswith("="))
print(f"✓ Total formulas: {fc}")
print(f"✓ Tabs: {wb2.sheetnames}")

# Check S&U balance
ws_t = wb2["Transaction"]
for row in ws_t.iter_rows():
    for cell in row:
        if cell.value and "Balance Check" in str(ws_t.cell(row=cell.row, column=1).value or ""):
            print(f"✓ S&U Balance Check at: Transaction!{cell.coordinate}")

# Check TLB amort is formula referencing original face
ws_d = wb2["Debt Schedule"]
amort_formulas = set()
for row in ws_d.iter_rows():
    for cell in row:
        if isinstance(cell.value, str) and "Amort" in str(ws_d.cell(row=cell.row, column=1).value or ""):
            if isinstance(cell.value, str) and cell.value.startswith("="):
                amort_formulas.add(cell.value)
if amort_formulas:
    print(f"✓ TLB amort formula (should be flat): {amort_formulas.pop()}")
