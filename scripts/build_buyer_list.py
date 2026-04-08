#!/usr/bin/env python3
"""Build ADUS 20-buyer M&A list using xlsxwriter."""
import os
import xlsxwriter

output = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "case_study", "adus_buyer_list.xlsx")
wb = xlsxwriter.Workbook(output)
ws = wb.add_worksheet("Buyer Universe")

# Formats
fmt_title = wb.add_format({"font_name": "Calibri", "font_size": 14, "bold": True})
fmt_hdr = wb.add_format({
    "font_name": "Calibri", "font_size": 11, "bold": True,
    "font_color": "#1F4E79", "bg_color": "#D6E4F0",
    "bottom": 2, "text_wrap": True, "valign": "top"
})
fmt_data = wb.add_format({
    "font_name": "Calibri", "font_size": 10, "text_wrap": True, "valign": "top"
})
fmt_tier_a = wb.add_format({
    "font_name": "Calibri", "font_size": 10, "text_wrap": True, "valign": "top",
    "bg_color": "#E2EFDA"
})
fmt_tier_b = wb.add_format({
    "font_name": "Calibri", "font_size": 10, "text_wrap": True, "valign": "top"
})
fmt_tier_c = wb.add_format({
    "font_name": "Calibri", "font_size": 10, "text_wrap": True, "valign": "top",
    "bg_color": "#FFF2CC"
})

tier_fmt = {"A": fmt_tier_a, "B": fmt_tier_b, "C": fmt_tier_c}

# Column widths
ws.set_column(0, 0, 4)   # #
ws.set_column(1, 1, 22)  # Company
ws.set_column(2, 2, 12)  # Type
ws.set_column(3, 3, 55)  # Strategic Rationale
ws.set_column(4, 4, 25)  # Financial Capacity
ws.set_column(5, 5, 22)  # Decision Maker
ws.set_column(6, 6, 8)   # Priority

# Title
ws.write(0, 0, "ADDUS HOMECARE CORP (ADUS) — Potential Buyer Universe", fmt_title)
ws.write(1, 0, "Sell-Side M&A Advisory | 20 Buyers | Personal Care / Hospice / Home Health",
         wb.add_format({"font_name": "Calibri", "font_size": 10, "italic": True, "font_color": "#666666"}))

# Headers
headers = ["#", "Company", "Type", "Strategic Rationale", "Financial Capacity", "Key Decision Maker", "Tier"]
for i, h in enumerate(headers):
    ws.write(3, i, h, fmt_hdr)

# Freeze header row + enable autofilter
ws.freeze_panes(4, 0)
ws.autofilter(3, 0, 24, 6)

buyers = [
    # ── STRATEGIC BUYERS (8) ──
    {
        "name": "BrightSpring Health Services (BTSG)",
        "type": "Strategic",
        "rationale": "Platform consolidation play. BrightSpring (KKR-backed) just acquired 107 Amedisys/LHC branches for $239M in Dec 2025, demonstrating aggressive buy-and-build in home health/hospice. ADUS's $1.09B Personal Care segment fills BrightSpring's PCS gap and creates the only scaled operator spanning pharmacy services, home health, hospice, AND personal care. Cross-selling ADUS's 107K consumers into BrightSpring's clinical services drives immediate revenue synergies.",
        "capacity": "Market cap ~$6B; KKR majority owner with $500B+ AUM. Estimated as of Apr 2026, verify before use.",
        "decision_maker": "CEO / Head of M&A",
        "tier": "A"
    },
    {
        "name": "UnitedHealth Group / Optum",
        "type": "Strategic",
        "rationale": "Payor-provider vertical integration. UnitedHealth completed the Amedisys/LHC Group merger in late 2025, creating the largest home health/hospice platform under Optum Health. ADUS adds the missing personal care layer — 76.6% of ADUS revenue is Medicaid-funded PCS, complementing Optum's Medicare-heavy home health book. Combined entity controls the full care continuum from dual-eligible assessment through hospice transition.",
        "capacity": "Market cap ~$500B+. Source: public market data. No capacity constraint.",
        "decision_maker": "CEO, Optum Health",
        "tier": "A"
    },
    {
        "name": "Humana / CenterWell",
        "type": "Strategic",
        "rationale": "CenterWell Home Health (fka Kindred at Home) is Humana's home-based care platform. ADUS would add scaled personal care services to CenterWell's clinical home health and hospice, enabling Humana to manage dual-eligible members across all three service levels. ADUS's presence in 23 states overlaps significantly with Humana's Medicare Advantage geographic footprint, enabling immediate referral channel integration.",
        "capacity": "Market cap ~$35B. Source: public market data. Estimated as of Apr 2026.",
        "decision_maker": "President, CenterWell",
        "tier": "A"
    },
    {
        "name": "Elevance Health (ELV)",
        "type": "Strategic",
        "rationale": "Elevance acquired CareBridge in 2024 to build home-based care analytics and coordination. ADUS provides the physical service delivery infrastructure that CareBridge's technology platform needs. ADUS's managed care payor relationships (significant MCO referral volume) align with Elevance's strategy to internalize services for its 47M+ health plan members.",
        "capacity": "Market cap ~$100B. Source: public market data.",
        "decision_maker": "President, Carelon Services",
        "tier": "B"
    },
    {
        "name": "CVS Health / Aetna",
        "type": "Strategic",
        "rationale": "CVS's acquisition of Signify Health (2023) and Oak Street Health (2023) shows commitment to home-based and value-based care. ADUS's personal care services complement CVS's clinical home assessment capabilities. The 107K consumer base provides immediate patient volume for CVS's in-home clinical programs, and ADUS's dual-eligible focus aligns with CVS's Medicaid managed care growth strategy.",
        "capacity": "Market cap ~$65B. Source: public market data. Estimated as of Apr 2026.",
        "decision_maker": "EVP, Health Services",
        "tier": "B"
    },
    {
        "name": "Modivcare (MODV)",
        "type": "Strategic",
        "rationale": "Modivcare operates non-emergency medical transportation (NEMT) and personal care services for Medicaid populations. ADUS would transform Modivcare into the dominant Medicaid home services platform by adding scaled PCS (ADUS is 5x Modivcare's PCS revenue). Combined entity offers NEMT + personal care + remote monitoring to the same dual-eligible population, creating a compelling managed care contract bundle.",
        "capacity": "Market cap ~$300M. Source: public market data. Estimated as of Apr 2026. Would likely require PE sponsor backing for this acquisition size.",
        "decision_maker": "CEO",
        "tier": "B"
    },
    {
        "name": "Pennant Group (PNTG)",
        "type": "Strategic",
        "rationale": "Pennant operates home health and hospice agencies across 14 states with a decentralized operating model. ADUS's personal care segment adds a third service line that Pennant currently lacks, enabling tuck-in of PCS referrals from existing home health patients. Pennant's acquisition of Signature Healthcare at Home's Oregon assets (2025) demonstrates continued buy-and-build appetite in home-based care.",
        "capacity": "Market cap ~$4B. Source: public market data. Estimated as of Apr 2026.",
        "decision_maker": "CEO / Head of Business Development",
        "tier": "B"
    },
    {
        "name": "Aveanna Healthcare (AVAH)",
        "type": "Strategic",
        "rationale": "Aveanna is the largest provider of pediatric home health services and also operates adult home health and hospice. ADUS's personal care and elderly-focused services complement Aveanna's pediatric concentration, broadening the age demographic served. Combined company would be a top-3 national home-based care platform spanning pediatric through geriatric populations. Aveanna's stock rose 79% in 2025, providing acquisition currency.",
        "capacity": "Market cap ~$2B. Source: public market data. Estimated as of Apr 2026.",
        "decision_maker": "CEO",
        "tier": "B"
    },

    # ── FINANCIAL SPONSORS (8) ──
    {
        "name": "Kinderhook Industries",
        "type": "Sponsor",
        "rationale": "Kinderhook announced the $1.1B acquisition of Enhabit (EHAB) in Feb 2026, making it the most active PE buyer in home-based care. ADUS could serve as a bolt-on to the Enhabit platform, adding scaled personal care (which Enhabit lacks) to Enhabit's home health and hospice operations. Kinderhook's thesis is explicitly about building a multi-service home care platform.",
        "capacity": "$10B+ committed capital across funds. Source: Kinderhook website/Enhabit press release.",
        "decision_maker": "Managing Director, Healthcare",
        "tier": "A"
    },
    {
        "name": "KKR",
        "type": "Sponsor",
        "rationale": "KKR owns BrightSpring (BTSG) and could pursue ADUS as a take-private to merge with BrightSpring's home health/hospice operations, creating a vertically integrated home services platform. KKR's healthcare services fund has a proven thesis around consolidating fragmented care delivery. ADUS's $155M EBITDA and 4.5x leverage capacity fits KKR's mid-cap healthcare buyout profile.",
        "capacity": "$500B+ AUM. Healthcare-dedicated funds exceed $30B. Source: KKR public filings.",
        "decision_maker": "Partner, Healthcare",
        "tier": "A"
    },
    {
        "name": "Welsh, Carson, Anderson & Stowe",
        "type": "Sponsor",
        "rationale": "Healthcare-focused PE firm that invested in HarmonyCares (home-based primary care) and US Physical Therapy. ADUS represents a platform investment in the personal care/hospice space with proven buy-and-build capability (25%+ revenue growth via acquisitions). Welsh Carson's healthcare services thesis targets businesses with Medicare/Medicaid reimbursement tailwinds and aging demographic drivers.",
        "capacity": "$30B+ cumulative capital raised. Fund XIV: $4.3B (2022). Source: PE industry databases. Estimated.",
        "decision_maker": "General Partner, Healthcare Services",
        "tier": "A"
    },
    {
        "name": "The Vistria Group",
        "type": "Sponsor",
        "rationale": "Vistria owns VitalCaring Group, which acquired Traditions Health's home health and hospice operations in 2025 (35 HH + 37 hospice + 3 palliative locations). ADUS would be a transformative add-on, bringing scaled personal care services that VitalCaring currently lacks. Vistria's impact-oriented investment approach aligns with ADUS's dual-eligible consumer mission.",
        "capacity": "$10B+ AUM. Source: Vistria Group website. Estimated as of Apr 2026.",
        "decision_maker": "Managing Director, Healthcare",
        "tier": "A"
    },
    {
        "name": "Clayton, Dubilier & Rice (CD&R)",
        "type": "Sponsor",
        "rationale": "CD&R has deep healthcare services experience (Millennium Physician Group, naviHealth). ADUS's personal care business offers predictable Medicaid cash flows with low capital intensity (0.5% CapEx/Revenue) — an ideal LBO profile. CD&R could pursue ADUS as a platform and execute a buy-and-build strategy in the fragmented personal care market, leveraging ADUS's existing presence in 23 states.",
        "capacity": "$40B+ AUM. Fund XII: $16B (2022). Source: CD&R website/PE databases.",
        "decision_maker": "Partner, Healthcare",
        "tier": "B"
    },
    {
        "name": "Apax Partners",
        "type": "Sponsor",
        "rationale": "Apax has invested in healthcare services businesses globally, including InnovAge (PACE program provider for dual-eligibles). ADUS's dual-eligible consumer base overlaps with Apax's PACE thesis — combining InnovAge's comprehensive care model with ADUS's personal care delivery could create a differentiated managed care-ready platform for the highest-cost Medicaid population.",
        "capacity": "$65B+ cumulative funds raised. Source: Apax Partners website. Estimated.",
        "decision_maker": "Partner, Healthcare",
        "tier": "B"
    },
    {
        "name": "TPG Capital",
        "type": "Sponsor",
        "rationale": "TPG's healthcare platform includes investments across provider services and health tech. ADUS's 23-state footprint, $1.4B revenue, and expanding EBITDA margins (10.9%) represent a scaled platform opportunity in a sector with 10x-15x EBITDA transaction multiples. TPG's Rise Fund (impact investing) could find alignment with ADUS's mission of keeping vulnerable populations in their homes.",
        "capacity": "$200B+ AUM. Source: TPG public filings (NYSE: TPG).",
        "decision_maker": "Partner, Healthcare",
        "tier": "B"
    },
    {
        "name": "Bain Capital",
        "type": "Sponsor",
        "rationale": "Bain Capital's healthcare vertical targets services businesses with demographic tailwinds and reimbursement visibility. ADUS's personal care revenue is backed by state Medicaid programs with multi-year rate visibility, and the aging population drives secular demand growth. Bain's operational improvement playbook (G&A reduction, shared services, procurement optimization) maps directly to ADUS's 21.6% G&A ratio.",
        "capacity": "$185B+ AUM. Healthcare-dedicated capital exceeds $15B. Source: Bain Capital website.",
        "decision_maker": "Managing Director, Healthcare",
        "tier": "B"
    },

    # ── CROSS-BORDER (4) ──
    {
        "name": "Fresenius SE (Germany)",
        "type": "Cross-Border",
        "rationale": "Fresenius operates healthcare services globally (Helios hospitals, Fresenius Kabi). Their FY2024 strategic review signaled interest in expanding post-acute and home-based care in the US. ADUS would provide a US home care platform complementing Fresenius's European home care operations. However, Fresenius is actively deleveraging post-Helios spin considerations, which may constrain near-term acquisition capacity.",
        "capacity": "Market cap ~€25B. Revenue €40B+. Source: public market data. Estimated as of Apr 2026.",
        "decision_maker": "CEO / Head of M&A",
        "tier": "C"
    },
    {
        "name": "Bupa (United Kingdom)",
        "type": "Cross-Border",
        "rationale": "Bupa is a global healthcare group operating in 190 countries with health insurance and care provision, including home care services in the UK and Australia. US market entry via ADUS would provide immediate scale in the largest home care market globally. Bupa's focus on aged care and chronic disease management aligns with ADUS's dual-eligible consumer population. However, Bupa has no existing US operational presence, creating integration risk.",
        "capacity": "Private company. Revenue £18B+. Source: Bupa annual report. Estimated.",
        "decision_maker": "Group CEO / Head of Health Services",
        "tier": "C"
    },
    {
        "name": "Ramsay Health Care (Australia)",
        "type": "Cross-Border",
        "rationale": "Ramsay operates 460+ facilities across 10 countries and has been expanding into home-based care to capture post-acute referral volume from its hospital network. ADUS would provide a US home care footprint that Ramsay could integrate with its existing global hospital-to-home pathway. Ramsay's recent UK and European home care expansions demonstrate the strategic intent, but the US entry represents a new market with different regulatory dynamics.",
        "capacity": "Market cap ~A$12B. Source: ASX market data. Estimated as of Apr 2026.",
        "decision_maker": "Group CEO / Chief Strategy Officer",
        "tier": "C"
    },
    {
        "name": "Recruit Holdings / Indeed (Japan)",
        "type": "Cross-Border",
        "rationale": "Recruit Holdings operates staffing and HR technology businesses including a significant healthcare staffing vertical in Japan. ADUS's 50,000+ caregiver workforce represents both an acquisition target and a strategic asset for Recruit's healthcare staffing technology platform. The rationale is workforce management and technology application rather than care delivery. Regulatory complexity of US healthcare services vs staffing creates execution risk.",
        "capacity": "Market cap ~¥8T (~$55B). Source: TSE market data. Estimated as of Apr 2026.",
        "decision_maker": "CEO, SBU Healthcare",
        "tier": "C"
    },
]

# Write data
for idx, buyer in enumerate(buyers):
    row = 4 + idx
    fmt = tier_fmt[buyer["tier"]]
    ws.write(row, 0, idx + 1, fmt)
    ws.write(row, 1, buyer["name"], fmt)
    ws.write(row, 2, buyer["type"], fmt)
    ws.write(row, 3, buyer["rationale"], fmt)
    ws.write(row, 4, buyer["capacity"], fmt)
    ws.write(row, 5, buyer["decision_maker"], fmt)
    ws.write(row, 6, buyer["tier"], fmt)
    ws.set_row(row, 75)  # taller rows for wrapped text

wb.close()
print(f"✓ Saved to {output}")

# Count by type and tier
from collections import Counter
types = Counter(b["type"] for b in buyers)
tiers = Counter(b["tier"] for b in buyers)
print(f"✓ {len(buyers)} buyers total")
print(f"  Types: {dict(types)}")
print(f"  Tiers: {dict(tiers)}")
print(f"  Unique rationales: {len(set(b['rationale'][:50] for b in buyers))}")
