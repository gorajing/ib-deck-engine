# Phase 7: PPTX Conversion — Our Process vs Plugin Approach

**Date:** 2026-04-06

---

## Our Process (HTML → PPTX)

### Pipeline
```
Phase 6: HTML Prototype (iterate on design)
    ↓ Number verification (25/26 verified against JSON/DCF/LBO)
Phase 7: python-pptx conversion (12 slides)
    ↓ Text extraction (corruption check — no Greek/Cyrillic)
    ↓ Visual inspection
```

### What We Did
1. Built HTML first for rapid design iteration
2. Verified every number against source files programmatically
3. Converted to PPTX using python-pptx
4. Ran text extraction to check for corruption (Medpace lesson: image editing in PPT caused Greek/Cyrillic characters)
5. Custom design system: ivory/dark/clay/olive, Georgia/Calibri, rounded cards

### Result
- 12 slides, all text clean
- Numbers sourced to JSON/DCF/LBO
- Action titles on every slide
- No template dependency

---

## Plugin Process (Template → PPTX)

### Pipeline (from plugin skills)
```
slide-templates.md: Analyze template structure
    ↓ Content mapping workflow (inventory data → match to sections → identify gaps)
formatting-standards.md: Apply visual standards
    ↓ python-pptx or Office JS execution
xml-reference.md: Fine-tune via direct XML editing if needed
    ↓ /check-deck QC command
```

### What the Plugin Does
1. **Template-first**: "Before populating any template, analyze its structure" — scans for placeholders, conventions, color scheme, font choices
2. **Content mapping**: Creates a `| Template Section | Required Data | Source Location |` matrix
3. **Gap identification**: Notes missing data, extra data, format mismatches before populating
4. **python-pptx for execution**: Same library we use
5. **XML reference for fine-tuning**: Provides raw OOXML patterns for tables, arrows, shapes, connectors when python-pptx API is insufficient
6. **Critical table verification**: "Tables must be actual table objects, NOT text with tab spacing" — programmatic check with `shape.has_table`
7. **Font consistency verification**: Same hierarchy level boxes must have matching font sizes

### Plugin Strengths
- **Template adaptation workflow** is structured and thorough (Step 1-4 analysis before any editing)
- **XML reference** covers edge cases python-pptx can't handle (arrow shapes, connector lines, dashed lines, image relationships)
- **Table verification** catches the common "pipe-separated text pretending to be a table" mistake
- **EMU unit conversion table** is a practical reference (1 inch = 914400 EMUs)
- **Typical element positions** (logo, title, subtitle, footer) standardized

### Plugin Weaknesses
- **No HTML prototyping step** — goes straight to PPT editing, which is slower to iterate on design
- **No number verification** — `/check-deck` checks formatting, not data provenance
- **No text corruption check** — the Medpace lesson (Greek/Cyrillic from image editing) isn't encoded
- **Template-dependent** — doesn't help with from-scratch deck creation
- **No action title enforcement** — formatting standards cover fonts, bullets, tables but not content quality (declarative thesis titles vs generic headers)

---

## Head-to-Head Comparison

| Dimension | Plugin | Our Process | Winner |
|---|---|---|---|
| **Speed to first draft** | Faster with existing template | Slower (HTML prototype first) | Plugin (with template) |
| **Design iteration** | Slow (edit PPT, re-render, check) | Fast (edit HTML, refresh browser) | Ours |
| **Number accuracy** | Not verified against sources | 25/26 verified programmatically | Ours |
| **Text corruption** | Not checked | Explicit Unicode scan | Ours |
| **Table quality** | `has_table` verification | Actual table objects used | Tie |
| **Template support** | Full template analysis workflow | No template support | Plugin |
| **XML fine-tuning** | Comprehensive reference | Not used | Plugin |
| **From-scratch creation** | Weak fallback | Primary approach | Ours |
| **Action titles** | Not enforced | Required on every slide | Ours |
| **Font consistency** | Cross-box verification | Consistent by construction | Tie |
| **Source citations** | Content mapping matrix | JSON provenance trail | Different but both valid |

---

## Key Feedback for Claude Team

### 1. Add HTML Prototyping Step
Before touching python-pptx, build the deck content in HTML. This allows:
- Rapid design iteration (seconds vs minutes)
- Number verification before committing to PPT
- Client review of content before pixel-level formatting

### 2. Add Number Provenance Check to /check-deck
`/check-deck` should verify that every number on every slide traces to a source file. Not just formatting.

### 3. Add Text Corruption Scan
After any PPT edit, extract all text and scan for non-ASCII characters that shouldn't be there. This catches the image-editing corruption we discovered in Medpace.

### 4. Add Action Title Guidance
The formatting standards cover visual consistency but not content quality. IB decks require declarative thesis titles ("Consistent Revenue Growth With Expanding EBITDA Margins"), not generic headers ("Financial Performance").

### 5. Merge Best of Both
The ideal pipeline would combine:
- Plugin's template analysis workflow (when templates exist)
- Our HTML prototyping (when building from scratch)
- Plugin's XML reference (for fine-tuning)
- Our number verification (for every deck)
- Our text corruption scan (for every deck)
