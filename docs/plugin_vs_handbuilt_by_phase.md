# Phase-by-Phase: Plugin vs Hand-Built Pipeline

**Date:** 2026-04-06
**Plugin:** anthropics/financial-services-plugins (5 plugins, 38 commands, 41 skills)
**Hand-built:** ADUS Case Study #2 (9-phase pipeline from masterplan)

---

## Phase 0: MCP Setup & Data Connection

| | Plugin | Hand-Built |
|---|---|---|
| **Approach** | 11 MCP connectors (Daloopa, FactSet, Morningstar, S&P, etc.) pre-wired in `.mcp.json` | EdgarTools MCP server + direct Python CLI fallback |
| **Auth** | Each connector needs subscription/API key + env vars | EDGAR_IDENTITY env var |
| **What happened** | Not tested — but would hit the SAME env var passthrough bug we discovered | MCP env var passthrough completely broken in Claude Code. Required killing stale processes, patching uvx cache, and ultimately falling back to direct Python calls. |

**Feedback for Claude team:**
- MCP env var passthrough is broken. Claude Code ignores `env` config in `.claude.json`, spawns stale cached processes, and `/mcp` reconnect doesn't restart servers. This affects ALL 11 plugin connectors, not just edgartools.
- The plugin's 11 MCP connectors are useless if auth can't be configured.
- We documented a reproducible workaround (direct Python CLI calls), but this defeats the purpose of MCP integration.

---

## Phase 1: Data Extraction → Source of Truth

| | Plugin | Hand-Built |
|---|---|---|
| **Approach** | `sec-filings.md` reference file tells Claude how to manually navigate EDGAR. No structured extraction skill. Data pulled ad-hoc per model. | EdgarTools Python library → structured `adus_10k_master.json` with IS/BS/CF/segments/debt/risk factors |
| **Output** | No intermediate file. Data goes directly into model cells. | 300+ line JSON with cross-checks (BS balances, cash ties, NI flows, RE rollforward) |
| **Reusability** | Each downstream model re-extracts or guesses. No guarantee of consistency. | ALL downstream models reference this single file. Zero data re-extraction. |

**Feedback for Claude team:**
- The `sec-filings.md` skill is a REFERENCE file (how to manually read EDGAR), not an automated extraction pipeline. It maps filing line items to model line items but doesn't actually pull data.
- **Missing capability: No `/extract` command** that produces a reusable structured data file. This is the single biggest architectural gap.
- Our JSON approach prevents the cross-model desync that was the #1 finding from the Medpace case study. The plugin has no equivalent.

---

## Phase 2: DCF Model

| | Plugin | Hand-Built |
|---|---|---|
| **Engine** | openpyxl + `recalc.py` post-processing (DCF skill line 21-23) | xlsxwriter (clean Excel output, no recovery dialog) |
| **Scenarios** | Bear/Base/Bull built into projections | Single base case with full-recalc sensitivity tables |
| **Checkpoints** | Interactive: stops after each section for user verification (5 checkpoints) | End-to-end build + programmatic self-audit |
| **Cell comments** | Required on every blue input with source citation | Not per-cell; JSON has source notes |
| **Data source** | Ad-hoc from MCP/web | References `adus_10k_master.json` exclusively |
| **Sensitivity** | 5×5 or 7×7, odd dimensions, center=base case, full recalc | 7×5 tables, center=base case, full recalc per cell |
| **Color convention** | 4 colors (blue/black/purple/green) | 3 colors (blue/black/green) |
| **Formula count** | Not specified | 401 formulas verified |
| **Balance checks** | Mentioned but not programmatically verified | BS balance, cash tie, share count verified in audit script |

**Feedback for Claude team:**
- openpyxl default for standalone files is wrong. Our v1 triggered Excel recovery; v2 (xlsxwriter) opened clean. The `recalc.py` dependency is a band-aid.
- Interactive checkpoints are genuinely good — catches errors at source. We should adopt this.
- Cell comments with source citations are better audit trail than our approach. We should adopt this.
- 4-color convention (adding purple for same-tab refs) is more precise than our 3-color.
- Bear/Base/Bull vs sensitivity tables is a philosophical choice. For a sell-side CIM, sensitivity tables are more useful. For equity research, scenarios are better. Plugin could offer both.

---

## Phase 3: LBO Model

| | Plugin | Hand-Built |
|---|---|---|
| **Approach** | Template-based: "Always check for attached template first" (LBO skill line 10-17) | From-scratch using same JSON source as DCF |
| **TLB amortization** | Generic "paydown" — not specified flat vs declining | Explicitly flat: `=-Transaction!$B$20*Transaction!$B$26`. Same formula all 5 years. |
| **Value creation bridge** | Not included in skill | Revenue growth + margin expansion + multiple expansion + debt paydown - fees. Bridge check formula verifies it foots exactly. |
| **Tax rate** | Not addressed relative to DCF | 21% statutory (documented as different from DCF's 24.75% effective with rationale) |
| **S&U balance** | Mentioned: "one item is the plug" | Balance check cell: `=Total Sources - Total Uses`. Must be exactly 0. |
| **MOIC precision** | "0.00x" format specified | 0.00x at two decimal places, never rounded up |
| **Circular refs** | "Use Beginning Balance to break circularity" | Same approach (interest on opening balance) |
| **Cash sweep** | "Respect priority waterfall" | 50% of excess LFCF after mandatory amort, with `MAX(0,...)` guardrails |

**Feedback for Claude team:**
- Template dependency limits the LBO skill. If no template is attached, the fallback is underdeveloped. Our from-scratch approach is more flexible.
- **Missing: TLB flat amort specification.** This is an IB-specific gotcha. The Medpace case study caught this: a TLB is not a mortgage. 1% of original face is flat every year. The plugin doesn't encode this knowledge.
- **Missing: Value creation bridge.** This is standard in PE IC memos. The plugin's `/value-creation` command exists in the PE plugin but it's not integrated with the LBO model.
- **Missing: Tax rate cross-model documentation.** The plugin builds DCF and LBO independently with no awareness that the tax rate SHOULD differ and WHY.

---

## Phase 4: Cross-Model Synchronization Audit

| | Plugin | Hand-Built |
|---|---|---|
| **Approach** | **Does not exist.** No command, no skill, no workflow. | 20-check programmatic audit: historical data consistency, assumption consistency, structural checks, cross-model valuation sanity |
| **Output** | N/A | `adus_cross_model_audit.md` with check-level detail |

**Feedback for Claude team:**
- This is the most critical missing capability in the plugin suite.
- When a user runs `/dcf ADUS` and then `/lbo ADUS`, there is NOTHING guaranteeing both models use the same revenue, EBITDA, share count, or CapEx assumptions.
- This is exactly the failure mode we documented in the Medpace case study: DCF used 15% tax, LBO used 21%, with no documentation of why.
- **Recommendation: Add `/cross-audit` command** that reads two xlsx files and produces a consistency report with cell-level references.
- Alternatively, add a "session state" concept where `/dcf` outputs are automatically available to `/lbo` when run in the same session.

---

## Phase 5: Buyer List

| | Plugin | Hand-Built |
|---|---|---|
| **Approach** | `buyer-list` skill: 6-step workflow (Understand Target → Strategic → Financial → Prioritize → Contact Map → Output) | Web research + edgartools → 20 buyers in structured Excel |
| **Categorization** | Direct competitors, adjacent players, vertical integrators, platform builders, PE sponsors, growth equity | Strategic (8), Sponsor (8), Cross-Border (4) |
| **Rationale quality** | Template says "assess: Sector, Revenue, Strategic Fit, Financial Capacity, M&A Track Record" | 20 unique rationales, each referencing ADUS-specific details (PCS revenue mix, dual-eligible population, 23-state footprint) |
| **Financial capacity** | "Revenue" column in template | Sourced market caps / AUM with "Estimated as of [date], verify before use" flags |
| **Contact mapping** | Step 5: "Key decision maker, Relationship status, Known preferences, Best approach channel" | Decision maker title only (for demo) |

**Feedback for Claude team:**
- Plugin's buyer-list skill is well-structured (6 steps, clear categories, tiering).
- **Gap: No specificity enforcement.** The template says "Strategic Fit: High/Med/Low" but doesn't require rationales to be target-specific. Our approach enforces "no two rationales should be interchangeable."
- Plugin's contact mapping step (Step 5) is better than our approach — we only included titles, not relationship status or approach channel.
- Plugin doesn't specify financial capacity sourcing. Our approach flags which numbers are from public data vs estimates.

---

## Phase 6: Pitch Deck (HTML Prototype)

| | Plugin | Hand-Built |
|---|---|---|
| **Approach** | Direct PPTX editing via python-pptx or Office JS. `slide-templates.md` provides template analysis workflow. `xml-reference.md` has PPT XML manipulation guidance. | HTML prototype first → number verification → PPTX conversion (Phase 7) |
| **Design system** | Template-dependent: "Observe: color scheme, font choices, box styling" | Custom design system: ivory/dark/clay/olive, Georgia/Calibri, rounded cards, pill badges |
| **Number sourcing** | Not specified — numbers come from ad-hoc model building | Every number traced to source file (25/26 verified programmatically) |
| **QC** | `/check-deck` command exists for post-build QC | Number verification script against JSON/DCF/LBO before PPTX |
| **Titles** | Not specified | Action titles on every slide (declarative thesis, not generic headers) |

**Feedback for Claude team:**
- Plugin's template analysis workflow (slide-templates.md) is thorough for EDITING existing templates. But it doesn't help with FROM-SCRATCH deck creation.
- **Missing: Number verification step.** The plugin has `/check-deck` but it checks formatting/layout, not data provenance. Our approach verifies every number against source files before rendering.
- **Missing: Action title enforcement.** "Company Overview" is not a slide title. "National In-Home Care Leader Spanning Personal Care, Hospice, and Home Health" is. The plugin doesn't encode this IB presentation standard.
- HTML prototype before PPTX is valuable — it's faster to iterate on design in HTML than in python-pptx. The plugin goes straight to PPT.

---

## Summary: What the Plugin Should Adopt From Our Pipeline

### Architecture-Level
1. **Single source of truth (JSON extraction step)** — prevents cross-model desync
2. **Cross-model audit command** — verifies consistency after parallel model builds
3. **xlsxwriter default** — produces clean Excel files without recovery prompts

### IB Domain-Specific
4. **TLB flat amort specification** — 1% of original face, not declining balance
5. **Value creation bridge in LBO** — must foot to penny
6. **Tax rate cross-model documentation** — DCF effective vs LBO statutory, with rationale
7. **Action title enforcement** — declarative thesis titles, not generic headers
8. **Number verification before presentation** — every number traces to a source

### What We Should Adopt From the Plugin
9. **Interactive section checkpoints** — catches errors earlier than end-to-end build
10. **Cell comments with source citations** — better in-file audit trail
11. **4-color font convention** — purple for same-tab refs is more precise
12. **Bear/Base/Bull scenarios** — complement sensitivity tables for equity research use cases
13. **Contact mapping in buyer lists** — relationship status, approach channel
