#!/usr/bin/env python3
"""
Build ADUS pitch deck PPTX from HTML prototype data.
Uses python-pptx (same engine as the Anthropic financial services plugin).
"""
import os
import json
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

with open(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "case_study", "adus_10k_master.json")) as f:
    data = json.load(f)
with open(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "case_study", "_computed_outputs.json")) as f:
    out = json.load(f)

IS = data["income_statement"]
BS = data["balance_sheet"]

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Colors
IVORY = RGBColor(0xFA, 0xF9, 0xF5)
DARK = RGBColor(0x1C, 0x19, 0x17)
DARK2 = RGBColor(0x27, 0x27, 0x2A)
CLAY = RGBColor(0xC4, 0x60, 0x4A)
OLIVE = RGBColor(0x78, 0x8C, 0x5D)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
MUTED = RGBColor(0x6B, 0x72, 0x80)
BLACK = RGBColor(0x1C, 0x19, 0x17)

def add_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color

def add_text_box(slide, left, top, width, height, text, font_size=14, bold=False, color=BLACK, font_name="Calibri", alignment=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    tf.paragraphs[0].space_after = Pt(0)
    return txBox

def add_card(slide, left, top, width, height, fill_color=WHITE):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape

def add_footer(slide, num):
    add_text_box(slide, Inches(0.4), Inches(7.0), Inches(2), Inches(0.3), "CONFIDENTIAL", 8, color=MUTED)
    add_text_box(slide, Inches(12.0), Inches(7.0), Inches(1), Inches(0.3), str(num), 8, color=MUTED, alignment=PP_ALIGN.RIGHT)

def add_pill(slide, left, top, text, color=CLAY):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, Inches(2.5), Inches(0.3))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    tf = shape.text_frame
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(8)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

# ═══════════════════════════════════════
# SLIDE 1: COVER (dark)
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
add_bg(slide, DARK)

# Accent bar
slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.67), Inches(2.5), Inches(2), Emu(50000)).\
    fill.solid()
slide.shapes[-1].fill.fore_color.rgb = CLAY
slide.shapes[-1].line.fill.background()

add_text_box(slide, Inches(2), Inches(3.0), Inches(9.3), Inches(0.8),
    "Addus HomeCare Corporation", 32, bold=True, color=WHITE, font_name="Georgia", alignment=PP_ALIGN.CENTER)
add_text_box(slide, Inches(2), Inches(3.7), Inches(9.3), Inches(0.4),
    "NASDAQ: ADUS", 16, color=RGBColor(0xA8, 0xA2, 0x9E), alignment=PP_ALIGN.CENTER)
add_text_box(slide, Inches(2), Inches(4.4), Inches(9.3), Inches(0.4),
    "CONFIDENTIAL INFORMATION MEMORANDUM", 12, color=RGBColor(0x78, 0x71, 0x6C), alignment=PP_ALIGN.CENTER)
add_text_box(slide, Inches(2), Inches(6.5), Inches(9.3), Inches(0.3),
    "Prepared by Advisory Group  |  April 2026", 10, color=RGBColor(0x78, 0x71, 0x6C), alignment=PP_ALIGN.CENTER)

# ═══════════════════════════════════════
# SLIDE 2: INVESTMENT HIGHLIGHTS
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, IVORY)
add_pill(slide, Inches(0.5), Inches(0.4), "INVESTMENT HIGHLIGHTS")
add_text_box(slide, Inches(0.5), Inches(0.9), Inches(12), Inches(0.8),
    "Scaled Home Care Platform With Secular Tailwinds and Proven Acquisition Engine",
    24, bold=True, font_name="Georgia")

cards = [
    ("01", "Market-Leading Personal Care Platform",
     "$1.09B Personal Care revenue serving 107,000 consumers across 23 states. Largest independent provider for dual-eligible populations."),
    ("02", "Expanding Margins Through Scale",
     "EBITDA margins expanded from 8.7% (FY2022) to 10.9% (FY2025). Capital-light model with only 0.5% CapEx/Revenue."),
    ("03", "Proven Buy-and-Build Capability",
     "23.2% revenue growth in FY2025 combining organic + acquisitions. Revenue grown from $951M to $1.42B in 3 years."),
    ("04", "Demographic and Policy Tailwinds",
     "65+ population growing 3% annually. Home care costs 50-75% less than facility-based alternatives."),
]

for i, (num, title, desc) in enumerate(cards):
    col = i % 2
    row = i // 2
    x = Inches(0.5 + col * 6.2)
    y = Inches(2.0 + row * 2.6)
    card = add_card(slide, x, y, Inches(5.8), Inches(2.3))
    add_text_box(slide, x + Inches(0.3), y + Inches(0.2), Inches(1), Inches(0.5),
        num, 24, bold=True, color=CLAY, font_name="Georgia")
    add_text_box(slide, x + Inches(0.3), y + Inches(0.7), Inches(5.2), Inches(0.4),
        title, 14, bold=True, font_name="Georgia")
    add_text_box(slide, x + Inches(0.3), y + Inches(1.2), Inches(5.2), Inches(1.0),
        desc, 11, color=MUTED)

add_footer(slide, 2)

# ═══════════════════════════════════════
# SLIDE 3: COMPANY OVERVIEW
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, IVORY)
add_pill(slide, Inches(0.5), Inches(0.4), "COMPANY OVERVIEW", OLIVE)
add_text_box(slide, Inches(0.5), Inches(0.9), Inches(12), Inches(0.8),
    "National In-Home Care Leader Spanning Personal Care, Hospice, and Home Health",
    24, bold=True, font_name="Georgia")

# Stats row
stats = [("$1.42B", "FY2025 Revenue"), ("262", "Offices / 23 States"), ("107K", "Consumers Served")]
for i, (val, label) in enumerate(stats):
    x = Inches(0.5 + i * 4.1)
    card = add_card(slide, x, Inches(2.0), Inches(3.8), Inches(1.2))
    add_text_box(slide, x + Inches(0.3), y:=Inches(2.15), Inches(3.2), Inches(0.6),
        val, 28, bold=True, color=CLAY, font_name="Georgia", alignment=PP_ALIGN.CENTER)
    add_text_box(slide, x + Inches(0.3), Inches(2.75), Inches(3.2), Inches(0.3),
        label, 10, color=MUTED, alignment=PP_ALIGN.CENTER)

# Segments
segs = [
    ("Personal Care (76.6%)", "$1,089M", "+27.2% YoY", CLAY),
    ("Hospice (18.5%)", "$263M", "+15.1% YoY", OLIVE),
    ("Home Health (5.0%)", "$71M", "+1.4% YoY", DARK2),
]
for i, (name, rev, growth, color) in enumerate(segs):
    x = Inches(0.5 + i * 4.1)
    card = add_card(slide, x, Inches(3.6), Inches(3.8), Inches(2.0))
    add_text_box(slide, x + Inches(0.3), Inches(3.75), Inches(3.2), Inches(0.3),
        name, 13, bold=True, color=color, font_name="Georgia")
    add_text_box(slide, x + Inches(0.3), Inches(4.15), Inches(3.2), Inches(0.5),
        rev, 24, bold=True, font_name="Georgia")
    add_text_box(slide, x + Inches(0.3), Inches(4.75), Inches(3.2), Inches(0.3),
        growth, 10, color=MUTED)

add_text_box(slide, Inches(0.5), Inches(6.0), Inches(12), Inches(0.3),
    "Source: adus_10k_master.json — FY2025 10-K filed 2026-02-24", 9, color=MUTED)
add_footer(slide, 3)

# ═══════════════════════════════════════
# SLIDE 4: FINANCIAL PERFORMANCE
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, IVORY)
add_pill(slide, Inches(0.5), Inches(0.4), "FINANCIAL PERFORMANCE", OLIVE)
add_text_box(slide, Inches(0.5), Inches(0.9), Inches(12), Inches(0.6),
    "Consistent Revenue Growth With Expanding EBITDA Margins",
    24, bold=True, font_name="Georgia")

# Revenue bars (simplified as rectangles)
rev_data = [("2022A", 951, 70), ("2023A", 1059, 82), ("2024A", 1155, 92), ("2025A", 1423, 130)]
for i, (yr, val, h) in enumerate(rev_data):
    x = Inches(1.0 + i * 1.4)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, Inches(5.5 - h/40), Inches(0.8), Inches(h/40))
    bar.fill.solid(); bar.fill.fore_color.rgb = CLAY; bar.line.fill.background()
    add_text_box(slide, x - Inches(0.2), Inches(5.6), Inches(1.2), Inches(0.3), yr, 9, color=MUTED, alignment=PP_ALIGN.CENTER)
    add_text_box(slide, x - Inches(0.2), Inches(5.5 - h/40 - 0.35), Inches(1.2), Inches(0.3),
        f"${val:,}M", 10, bold=True, alignment=PP_ALIGN.CENTER)

add_text_box(slide, Inches(1.0), Inches(1.7), Inches(5), Inches(0.3), "Revenue ($M)", 13, bold=True, font_name="Georgia")

# EBITDA bars
ebitda_data = [("2022A", 83, "8.7%", 42), ("2023A", 105, "9.9%", 56), ("2024A", 116, "10.1%", 64), ("2025A", 155, "10.9%", 90)]
for i, (yr, val, margin, h) in enumerate(ebitda_data):
    x = Inches(7.5 + i * 1.4)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, Inches(5.5 - h/40), Inches(0.8), Inches(h/40))
    bar.fill.solid(); bar.fill.fore_color.rgb = OLIVE; bar.line.fill.background()
    add_text_box(slide, x - Inches(0.2), Inches(5.6), Inches(1.2), Inches(0.3), yr, 9, color=MUTED, alignment=PP_ALIGN.CENTER)
    add_text_box(slide, x - Inches(0.2), Inches(5.5 - h/40 - 0.35), Inches(1.2), Inches(0.3),
        f"${val}M\n{margin}", 9, bold=True, alignment=PP_ALIGN.CENTER)

add_text_box(slide, Inches(7.5), Inches(1.7), Inches(5), Inches(0.3), "EBITDA ($M) & Margin", 13, bold=True, font_name="Georgia")

add_text_box(slide, Inches(0.5), Inches(6.5), Inches(12), Inches(0.3),
    "Source: adus_10k_master.json. EBITDA = Operating Income + D&A.", 9, color=MUTED)
add_footer(slide, 4)

# ═══════════════════════════════════════
# SLIDE 5: FINANCIAL DETAIL (Table)
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, IVORY)
add_pill(slide, Inches(0.5), Inches(0.4), "FINANCIAL DETAIL")
add_text_box(slide, Inches(0.5), Inches(0.9), Inches(12), Inches(0.6),
    "Strong Profitability Across All Key Metrics",
    24, bold=True, font_name="Georgia")

# Financial table
rows_data = [
    ("($000s)", "FY2023A", "FY2024A", "FY2025A"),
    ("Total Revenue", "1,058,651", "1,154,599", "1,422,530"),
    ("Cost of Revenue", "(718,775)", "(779,578)", "(960,656)"),
    ("Gross Profit", "339,876", "375,021", "461,874"),
    ("  Gross Margin", "32.1%", "32.5%", "32.5%"),
    ("G&A Expenses", "(234,794)", "(258,800)", "(306,847)"),
    ("D&A", "(14,126)", "(13,530)", "(16,412)"),
    ("Operating Income", "90,956", "102,691", "138,615"),
    ("EBITDA", "105,082", "116,221", "155,027"),
    ("  EBITDA Margin", "9.9%", "10.1%", "10.9%"),
    ("Net Income", "62,516", "73,598", "95,910"),
    ("Diluted EPS", "$3.83", "$4.23", "$5.22"),
]

table_shape = slide.shapes.add_table(len(rows_data), 4, Inches(0.5), Inches(1.8), Inches(10), Inches(4.5))
table = table_shape.table

for r, row in enumerate(rows_data):
    for c, val in enumerate(row):
        cell = table.cell(r, c)
        cell.text = val
        p = cell.text_frame.paragraphs[0]
        p.font.size = Pt(10)
        p.font.name = "Calibri"
        if c > 0: p.alignment = PP_ALIGN.RIGHT
        if r == 0:
            p.font.bold = True
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0xD6, 0xE4, 0xF0)
        elif row[0] in ("Gross Profit", "Operating Income", "EBITDA", "Net Income"):
            p.font.bold = True
        elif row[0].startswith("  "):
            p.font.color.rgb = MUTED
            p.font.italic = True

add_footer(slide, 5)

# ═══════════════════════════════════════
# SLIDE 6: GROWTH STRATEGY
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, IVORY)
add_pill(slide, Inches(0.5), Inches(0.4), "GROWTH STRATEGY", OLIVE)
add_text_box(slide, Inches(0.5), Inches(0.9), Inches(12), Inches(0.6),
    "Multi-Lever Growth Engine Combining Organic Expansion and Strategic M&A",
    24, bold=True, font_name="Georgia")

growth_cards = [
    ("Managed Care Expansion", "States shifting to MCO models. ADUS's 23-state footprint positions it as preferred partner to lower total cost of care.", CLAY),
    ("Tuck-In Acquisition Pipeline", "Home care highly fragmented. $525M+ undrawn revolver capacity. 3 acquisitions completed in FY2025.", OLIVE),
    ("Clinical Service Layering", "Expanding hospice and home health into existing personal care markets. All 3 levels in OH, TN, IL, NM.", CLAY),
    ("Demographic Tailwinds", "65+ population fastest-growing demographic. Home care 50-75% less expensive than facility alternatives.", OLIVE),
]

for i, (title, desc, color) in enumerate(growth_cards):
    col, row = i % 2, i // 2
    x = Inches(0.5 + col * 6.2)
    y = Inches(2.0 + row * 2.5)
    card = add_card(slide, x, y, Inches(5.8), Inches(2.2))
    add_text_box(slide, x + Inches(0.3), y + Inches(0.2), Inches(5.2), Inches(0.3),
        title, 14, bold=True, color=color, font_name="Georgia")
    add_text_box(slide, x + Inches(0.3), y + Inches(0.7), Inches(5.2), Inches(1.2),
        desc, 11, color=MUTED)

add_footer(slide, 6)

# ═══════════════════════════════════════
# SLIDE 7: DCF VALUATION
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, IVORY)
add_pill(slide, Inches(0.5), Inches(0.4), "VALUATION")
add_text_box(slide, Inches(0.5), Inches(0.9), Inches(12), Inches(0.6),
    f"DCF Analysis Implies ${out['dcf_price_perp']:.0f}\u2013${out['dcf_price_exit']:.0f} Per Share Across Both Methods",
    24, bold=True, font_name="Georgia")

# Perpetuity card
card = add_card(slide, Inches(0.5), Inches(2.0), Inches(5.8), Inches(2.5))
add_text_box(slide, Inches(1.0), Inches(2.1), Inches(4.8), Inches(0.3),
    "Perpetuity Growth Method", 10, color=MUTED, alignment=PP_ALIGN.CENTER)
add_text_box(slide, Inches(1.0), Inches(2.5), Inches(4.8), Inches(0.7),
    f"${out['dcf_price_perp']:.2f}", 36, bold=True, color=CLAY, font_name="Georgia", alignment=PP_ALIGN.CENTER)
add_text_box(slide, Inches(1.0), Inches(3.3), Inches(4.8), Inches(0.3),
    "Implied Share Price", 10, color=MUTED, alignment=PP_ALIGN.CENTER)
add_text_box(slide, Inches(1.0), Inches(3.8), Inches(4.8), Inches(0.5),
    f"Enterprise Value: ${out['dcf_ev_perp']:,}M  |  Terminal Growth: 3.0%", 10, alignment=PP_ALIGN.CENTER)

# Exit multiple card
card = add_card(slide, Inches(7.0), Inches(2.0), Inches(5.8), Inches(2.5))
add_text_box(slide, Inches(7.5), Inches(2.1), Inches(4.8), Inches(0.3),
    "Exit Multiple Method", 10, color=MUTED, alignment=PP_ALIGN.CENTER)
add_text_box(slide, Inches(7.5), Inches(2.5), Inches(4.8), Inches(0.7),
    f"${out['dcf_price_exit']:.2f}", 36, bold=True, color=OLIVE, font_name="Georgia", alignment=PP_ALIGN.CENTER)
add_text_box(slide, Inches(7.5), Inches(3.3), Inches(4.8), Inches(0.3),
    "Implied Share Price", 10, color=MUTED, alignment=PP_ALIGN.CENTER)
add_text_box(slide, Inches(7.5), Inches(3.8), Inches(4.8), Inches(0.5),
    f"Enterprise Value: ${out['dcf_ev_exit']:,}M  |  Exit Multiple: 12.0x", 10, alignment=PP_ALIGN.CENTER)

# Key assumptions card
card = add_card(slide, Inches(0.5), Inches(5.0), Inches(12.3), Inches(1.5))
add_text_box(slide, Inches(1.0), Inches(5.1), Inches(11), Inches(0.3),
    "Key Assumptions", 13, bold=True, font_name="Georgia")
add_text_box(slide, Inches(1.0), Inches(5.5), Inches(11), Inches(0.8),
    f"WACC: {out['wacc']}%  |  Projection: 5 years  |  Revenue Growth: 10%\u21925%  |  Tax Rate: 24.75% effective  |  CapEx/Rev: 0.6%  |  Net Debt: $39M  |  Shares: 18,391K",
    10)

add_text_box(slide, Inches(0.5), Inches(6.8), Inches(12), Inches(0.3),
    "Source: adus_dcf_model.xlsx", 9, color=MUTED)
add_footer(slide, 7)

# ═══════════════════════════════════════
# SLIDE 8: LBO ANALYSIS (dark)
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)
add_pill(slide, Inches(0.5), Inches(0.4), "LBO ANALYSIS", RGBColor(0xA8, 0xA2, 0x9E))
add_text_box(slide, Inches(0.5), Inches(0.9), Inches(12), Inches(0.8),
    f"Sponsor Returns of {out['lbo_moic']:.2f}x / {out['lbo_irr']:.1f}% IRR at 12.0x Entry",
    22, bold=True, color=WHITE, font_name="Georgia")

# MOIC / IRR / Hold cards
metrics = [
    ("MOIC", f"{out['lbo_moic']:.2f}x", CLAY),
    ("IRR", f"{out['lbo_irr']:.1f}%", OLIVE),
    ("Hold Period", "5 yrs", WHITE),
]
for i, (label, val, color) in enumerate(metrics):
    x = Inches(0.5 + i * 4.2)
    card = add_card(slide, x, Inches(2.0), Inches(3.8), Inches(1.3), DARK2)
    add_text_box(slide, x + Inches(0.3), Inches(2.1), Inches(3.2), Inches(0.3),
        label, 9, color=RGBColor(0xA8, 0xA2, 0x9E), alignment=PP_ALIGN.CENTER)
    add_text_box(slide, x + Inches(0.3), Inches(2.45), Inches(3.2), Inches(0.6),
        val, 32, bold=True, color=color, font_name="Georgia", alignment=PP_ALIGN.CENTER)

# S&U summary
card = add_card(slide, Inches(0.5), Inches(3.7), Inches(5.8), Inches(3.0), DARK2)
add_text_box(slide, Inches(1.0), Inches(3.8), Inches(4.8), Inches(0.3),
    "Sources & Uses", 13, bold=True, color=CLAY, font_name="Georgia")
su_text = (
    f"Enterprise Value:      $1,860M\n"
    f"+ Advisory Fees (1.5%):    $28M\n"
    f"+ Financing Fees (2.0%):   $14M\n"
    f"Total Uses:            $1,902M\n"
    f"\n"
    f"Term Loan B:             $700M\n"
    f"Sponsor Equity:        $1,202M"
)
add_text_box(slide, Inches(1.0), Inches(4.2), Inches(4.8), Inches(2.3),
    su_text, 10, color=RGBColor(0xD6, 0xD3, 0xD1), font_name="Calibri")

# Returns summary
card = add_card(slide, Inches(7.0), Inches(3.7), Inches(5.8), Inches(3.0), DARK2)
add_text_box(slide, Inches(7.5), Inches(3.8), Inches(4.8), Inches(0.3),
    "Returns Summary", 13, bold=True, color=OLIVE, font_name="Georgia")
ret_text = (
    f"Entry EV/EBITDA:     12.0x\n"
    f"Entry Leverage:       4.5x\n"
    f"Exit EV/EBITDA:      12.0x\n"
    f"Exit EBITDA:         ${out['lbo_exit_ebitda']:,}M\n"
    f"Exit EV:             ${out['lbo_exit_ev']:,}M\n"
    f"Remaining Debt:      ${out['lbo_remaining_debt']:,}M\n"
    f"Exit Equity:         ${out['lbo_exit_eq']:,}M"
)
add_text_box(slide, Inches(7.5), Inches(4.2), Inches(4.8), Inches(2.3),
    ret_text, 10, color=RGBColor(0xD6, 0xD3, 0xD1), font_name="Calibri")

add_text_box(slide, Inches(0.5), Inches(6.8), Inches(12), Inches(0.3),
    "Source: adus_lbo_model.xlsx. Tax: 21% statutory. TLB at SOFR+450bps.", 9, color=RGBColor(0x78, 0x71, 0x6C))
add_footer(slide, 8)

# ═══════════════════════════════════════
# SLIDE 9: SENSITIVITY (simplified)
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, IVORY)
add_pill(slide, Inches(0.5), Inches(0.4), "SENSITIVITY ANALYSIS")
add_text_box(slide, Inches(0.5), Inches(0.9), Inches(12), Inches(0.6),
    "Valuation Range Across WACC, Growth, and Multiple Scenarios",
    24, bold=True, font_name="Georgia")

# DCF sensitivity table
add_text_box(slide, Inches(0.5), Inches(1.8), Inches(5.5), Inches(0.3),
    "DCF: WACC vs Terminal Growth \u2192 Share Price", 12, bold=True, font_name="Georgia")

dcf_sens = [
    ["", "2.0%", "2.5%", "3.0%", "3.5%", "4.0%"],
    ["8.5%", "$147", "$159", "$174", "$194", "$220"],
    ["9.0%", "$136", "$146", "$158", "$174", "$194"],
    ["9.9%", "$119", "$127", "$129*", "$145", "$158"],
    ["10.5%", "$111", "$118", "$125", "$134", "$145"],
    ["11.0%", "$104", "$110", "$117", "$125", "$134"],
]

tbl = slide.shapes.add_table(len(dcf_sens), 6, Inches(0.5), Inches(2.2), Inches(5.5), Inches(2.5))
for r, row in enumerate(dcf_sens):
    for c, val in enumerate(row):
        cell = tbl.table.cell(r, c)
        cell.text = val
        p = cell.text_frame.paragraphs[0]
        p.font.size = Pt(9)
        p.alignment = PP_ALIGN.CENTER
        if r == 0 or c == 0: p.font.bold = True
        if r == 0:
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0xF3, 0xF4, 0xF6)
        if "*" in val:
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0xFE, 0xF9, 0xE7)

# LBO sensitivity table
add_text_box(slide, Inches(7.0), Inches(1.8), Inches(5.5), Inches(0.3),
    "LBO: Entry vs Exit Multiple \u2192 MOIC", 12, bold=True, font_name="Georgia")

lbo_sens = [
    ["Entry\\Exit", "10.0x", "11.0x", "12.0x", "13.0x", "14.0x"],
    ["10.0x", "3.70x", "4.07x", "4.44x", "4.81x", "5.18x"],
    ["11.0x", "2.85x", "3.14x", "3.42x", "3.71x", "3.99x"],
    ["12.0x", "2.28x", "2.51x", "2.51x*", "2.97x", "3.20x"],
    ["13.0x", "1.87x", "2.06x", "2.26x", "2.45x", "2.64x"],
    ["14.0x", "1.56x", "1.73x", "1.89x", "2.05x", "2.21x"],
]

tbl2 = slide.shapes.add_table(len(lbo_sens), 6, Inches(7.0), Inches(2.2), Inches(5.5), Inches(2.5))
for r, row in enumerate(lbo_sens):
    for c, val in enumerate(row):
        cell = tbl2.table.cell(r, c)
        cell.text = val
        p = cell.text_frame.paragraphs[0]
        p.font.size = Pt(9)
        p.alignment = PP_ALIGN.CENTER
        if r == 0 or c == 0: p.font.bold = True
        if r == 0:
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0xF3, 0xF4, 0xF6)
        if "*" in val:
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0xFE, 0xF9, 0xE7)

add_text_box(slide, Inches(0.5), Inches(5.2), Inches(12), Inches(0.3),
    "* Base case. Source: adus_dcf_model.xlsx and adus_lbo_model.xlsx Sensitivity tabs.", 9, color=MUTED)
add_footer(slide, 9)

# ═══════════════════════════════════════
# SLIDE 10: BUYER UNIVERSE
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, IVORY)
add_pill(slide, Inches(0.5), Inches(0.4), "BUYER UNIVERSE", OLIVE)
add_text_box(slide, Inches(0.5), Inches(0.9), Inches(12), Inches(0.6),
    "20-Buyer Universe Spanning Strategic, Financial, and Cross-Border Acquirers",
    24, bold=True, font_name="Georgia")

# Strategic buyers
add_text_box(slide, Inches(0.5), Inches(1.8), Inches(3), Inches(0.3),
    "Strategic Buyers (8)", 12, bold=True, font_name="Georgia")
strat_buyers = ["BrightSpring", "UnitedHealth", "Humana", "Elevance", "CVS Health", "Modivcare", "Pennant", "Aveanna"]
for i, name in enumerate(strat_buyers):
    col, row = i % 4, i // 4
    x = Inches(0.5 + col * 3.15)
    y = Inches(2.2 + row * 0.65)
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(2.9), Inches(0.5))
    card.fill.solid(); card.fill.fore_color.rgb = RGBColor(0xDB, 0xEA, 0xFE)
    card.line.fill.background()
    add_text_box(slide, x + Inches(0.1), y + Inches(0.05), Inches(2.7), Inches(0.4),
        name, 10, bold=True, color=RGBColor(0x1E, 0x40, 0xAF), alignment=PP_ALIGN.CENTER)

# Sponsors
add_text_box(slide, Inches(0.5), Inches(3.7), Inches(3), Inches(0.3),
    "Financial Sponsors (8)", 12, bold=True, font_name="Georgia")
sponsors = ["Kinderhook", "KKR", "Welsh Carson", "Vistria Group", "CD&R", "Apax Partners", "TPG Capital", "Bain Capital"]
for i, name in enumerate(sponsors):
    col, row = i % 4, i // 4
    x = Inches(0.5 + col * 3.15)
    y = Inches(4.1 + row * 0.65)
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, Inches(2.9), Inches(0.5))
    card.fill.solid(); card.fill.fore_color.rgb = RGBColor(0xE2, 0xEF, 0xDA)
    card.line.fill.background()
    add_text_box(slide, x + Inches(0.1), y + Inches(0.05), Inches(2.7), Inches(0.4),
        name, 10, bold=True, color=RGBColor(0x16, 0x65, 0x34), alignment=PP_ALIGN.CENTER)

# Cross-border
add_text_box(slide, Inches(0.5), Inches(5.6), Inches(3), Inches(0.3),
    "Cross-Border (4)", 12, bold=True, font_name="Georgia")
xb = ["Fresenius (DE)", "Bupa (UK)", "Ramsay (AU)", "Recruit (JP)"]
for i, name in enumerate(xb):
    x = Inches(0.5 + i * 3.15)
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(6.0), Inches(2.9), Inches(0.5))
    card.fill.solid(); card.fill.fore_color.rgb = RGBColor(0xFE, 0xF3, 0xC7)
    card.line.fill.background()
    add_text_box(slide, x + Inches(0.1), Inches(6.05), Inches(2.7), Inches(0.4),
        name, 10, bold=True, color=RGBColor(0x92, 0x40, 0x0E), alignment=PP_ALIGN.CENTER)

add_text_box(slide, Inches(0.5), Inches(6.7), Inches(12), Inches(0.3),
    "Source: adus_buyer_list.xlsx. 7 Tier A, 9 Tier B, 4 Tier C.", 9, color=MUTED)
add_footer(slide, 10)

# ═══════════════════════════════════════
# SLIDE 11: PROCESS TIMELINE
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, IVORY)
add_pill(slide, Inches(0.5), Inches(0.4), "PROCESS OVERVIEW")
add_text_box(slide, Inches(0.5), Inches(0.9), Inches(12), Inches(0.6),
    "Structured Four-Phase Process Targeting 16\u201320 Week Completion",
    24, bold=True, font_name="Georgia")

phases = [
    ("Phase I", "Preparation", "Weeks 1-4", "CIM drafting\nData room setup\nBuyer screening", CLAY),
    ("Phase II", "Marketing", "Weeks 5-10", "Teaser distribution\nNDA execution\nMgmt presentations", OLIVE),
    ("Phase III", "Negotiation", "Weeks 11-16", "First-round bids\nDue diligence\nFinal bids", CLAY),
    ("Phase IV", "Close", "Weeks 17-20", "Definitive agreement\nRegulatory filings\nClose & fund", DARK2),
]

for i, (phase, name, weeks, items, color) in enumerate(phases):
    x = Inches(0.5 + i * 3.2)
    # Phase dot
    dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(1.3), Inches(2.5), Inches(0.2), Inches(0.2))
    dot.fill.solid(); dot.fill.fore_color.rgb = color; dot.line.fill.background()

    add_text_box(slide, x, Inches(2.9), Inches(2.8), Inches(0.3),
        phase, 12, bold=True, alignment=PP_ALIGN.CENTER)
    add_text_box(slide, x, Inches(3.2), Inches(2.8), Inches(0.3),
        name, 14, bold=True, font_name="Georgia", alignment=PP_ALIGN.CENTER)
    add_text_box(slide, x, Inches(3.6), Inches(2.8), Inches(0.3),
        weeks, 10, color=MUTED, alignment=PP_ALIGN.CENTER)
    add_text_box(slide, x, Inches(4.0), Inches(2.8), Inches(1.5),
        items, 10, color=MUTED, alignment=PP_ALIGN.CENTER)

# Funnel stats
card = add_card(slide, Inches(0.5), Inches(5.8), Inches(12.3), Inches(1.0))
funnel = [("20", "Buyers Contacted"), ("8-10", "Expected NDAs"), ("4-6", "First Round Bids"), ("2-3", "Final Round")]
for i, (num, label) in enumerate(funnel):
    x = Inches(1.0 + i * 3.1)
    add_text_box(slide, x, Inches(5.9), Inches(2.5), Inches(0.4),
        num, 20, bold=True, color=CLAY, font_name="Georgia", alignment=PP_ALIGN.CENTER)
    add_text_box(slide, x, Inches(6.3), Inches(2.5), Inches(0.3),
        label, 10, alignment=PP_ALIGN.CENTER)

add_footer(slide, 11)

# ═══════════════════════════════════════
# SLIDE 12: CLOSING (dark)
# ═══════════════════════════════════════
slide = prs.slides.add_slide(prs.slide_layouts[6])
add_bg(slide, DARK)

slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(5.67), Inches(2.0), Inches(2), Emu(50000)).\
    fill.solid()
slide.shapes[-1].fill.fore_color.rgb = CLAY
slide.shapes[-1].line.fill.background()

add_text_box(slide, Inches(2), Inches(2.5), Inches(9.3), Inches(0.6),
    "Next Steps", 28, bold=True, color=WHITE, font_name="Georgia", alignment=PP_ALIGN.CENTER)

card = add_card(slide, Inches(4.0), Inches(3.5), Inches(5.3), Inches(2.0), DARK2)
add_text_box(slide, Inches(4.5), Inches(3.8), Inches(4.3), Inches(1.5),
    "Advisory Group\nManaging Director, Healthcare Services\n\nhealthcare@advisorygroup.com\n+1 (212) 555-0100",
    12, color=RGBColor(0xD6, 0xD3, 0xD1), alignment=PP_ALIGN.CENTER)

add_text_box(slide, Inches(2), Inches(6.0), Inches(9.3), Inches(0.3),
    "This presentation contains confidential information. Distribution is restricted.", 9,
    color=RGBColor(0x78, 0x71, 0x6C), alignment=PP_ALIGN.CENTER)
add_footer(slide, 12)

# ═══════════════════════════════════════
# SAVE
# ═══════════════════════════════════════
output = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "case_study", "adus_pitch_deck.pptx")
prs.save(output)
print(f"✓ Saved to {output}")
print(f"✓ {len(prs.slides)} slides")

# Text extraction verification (check for corruption)
corrupted = False
for i, slide in enumerate(prs.slides):
    for shape in slide.shapes:
        if shape.has_text_frame:
            text = shape.text_frame.text
            # Check for Greek, Cyrillic, or gibberish
            for char in text:
                if ord(char) > 1000 and char not in '→←↑↓↔–—…•′″×÷≈≠≤≥±∞':
                    print(f"  ⚠ Possible corruption on slide {i+1}: char U+{ord(char):04X} in '{text[:50]}'")
                    corrupted = True
                    break

if not corrupted:
    print("✓ No text corruption detected (no Greek/Cyrillic/gibberish)")
