# IQVIA Pitch, Proposal, Approach & Framework Deck Forensics

**Scope:** Deep design, structural, and narrative reverse-engineering across 5 IQVIA pitch, proposal, approach, framework, and master strategy decks (`127` `.pptx` slides + `92` `.pdf` pages = `219` slides/pages total). All client names, product/molecule names, and personnel identifiers are anonymized (`[Client]`, `[Product]`, `[Molecule]`, `[Lead Name]`, etc.).

## Corpus Overview & Template Eras

| # | Deck Role | Template Version | Dimensions | Count | Theme Fonts (`major`/`minor`) | Theme `dk2` |
|---|---|---|---|---:|---|---|
| 1 | Full Approach Pitch (`[Client] [Therapy Area] approach`) | `IQVIA_V4.0.0` (2026) | `13.333 × 7.500 in` | 32 slides | `Noto Sans` / `Noto Sans` *(with `Arial` overrides)* | `#140B42` |
| 2 | Commercial Proposal (`[Client] [Disease] Proposal`) | `IQVIA_V3.0.0` (2024) | `13.333 × 7.500 in` | 17 slides | `Arial` / `Arial` | `#606B71` |
| 3 | Focused Approach Note (`[Client] [Therapy] GTM Approach`) | `IQVIA_V3.0.0` (2024) | `13.333 × 7.500 in` | 6 slides | `Arial` / `Arial` | `#606B71` |
| 4 | Workshop Framework (`Public Market Landscape Framework`) | `IQVIA_V3.0.0` (2024) | `13.333 × 7.500 in` | 72 slides | `Arial` / `Arial` | `#606B71` |
| 5 | Master Strategy Deck (`[Product] Strategy Master Deck.pdf`) | `IQVIA Template (V3.0.0)` | `960 × 540 pt` (`13.333 × 7.500 in`) | 92 pages | `Arial` (`ArialMT`/`Bold`) / `Calibri` | `#2B3A42` *(text)* |

### Core Theme Palettes (`ppt/theme/theme1.xml`)

- **`IQVIA_V4.0.0` (2026 Era — Deck 1):**
  - `dk1`: `#2B3A42` (Charcoal Slate), `lt1`: `#FFFFFF`, `dk2`: `#140B42` (Midnight Indigo), `lt2`: `#F3F3F3` (Off-White)
  - `accent1`: `#00A3E0` (IQVIA Cyan), `accent2`: `#005587` (IQVIA Deep Navy), `accent3`: `#00BFB3` (Teal), `accent4`: `#008F86` (Deep Teal), `accent5`: `#43B02A` (Leaf Green), `accent6`: `#027223` (Forest Green), `hlink`: `#00A3E0`, `folHlink`: `#005587`.
- **`IQVIA_V3.0.0` (2024 Era — Decks 2, 3, 4, 5):**
  - `dk1`: `#2B3A42`, `lt1`: `#FFFFFF`, `dk2`: `#606B71` (Cool Gray), `lt2`: `#F3F3F3`
  - `accent1`: `#00A3E0`, `accent2`: `#005587`, `accent3`: `#43B02A`, `accent4`: `#027123`, `accent5`: `#00BFB3`, `accent6`: `#F0B323` (Amber Gold), `hlink`: `#00A3E0`, `folHlink`: `#005587`.

> **Critical Implementation Note:** Even in the `IQVIA_V4.0.0` (2026) pitch deck, **master/layout text placeholders inherit `Noto Sans` / `Noto Sans Light`**, while bespoke consulting shapes (chevrons, tables, team bio cards) frequently retain explicit `Arial` overrides (`115` explicit `Arial` runs vs `297` inherited `Noto Sans` runs). In all `V3.0.0` decks, `Arial` is uniform throughout.

---

## 1. Cover Slide Designs

IQVIA uses **four distinct cover archetypes** across `V4.0.0` (2026) and `V3.0.0` (2024), all sharing a left-aligned typography column (`x = 0.613–0.671 in`) and bottom-left legal copyright line.

### A. `Cover 2026-01 - IQVIA` (Split Hero Photo + Curved Gradient Overlay — Deck 1, Slide 1)
- **Background & Right Hero:** White slide base (`bg1 = #FFFFFF`); right-hand `Picture Placeholder` (`idx=16`) at `[3.462, 0.000, 9.871, 7.500] in` filled with a full-bleed photographic visual.
- **Left Curved Gradient Shield (`Freeform: Shape 42`):** `[0.000, 0.000, 7.351, 7.500] in` — a giant right-rounded D-pill (`cubicBezTo` arc) with linear `gradFill` at `45.0°` (`ang="2700000"`): `15%` `#140B42` → `80%` `#005587`.
- **Decorative White Accent Pill:** `round2SameRect` (`adj1=50000, adj2=0`) at `[1.574, -1.064, 1.064, 4.213] in`, solid `#FFFFFF`, `noFill` border.
- **IQVIA Branding:** White/light IQVIA logo (`Graphic 6` in layout `[0.777, 0.669, 2.419, 0.437]`; custom `Picture 2` at `[0.718, 0.510, 2.778, 1.064]` on Slide 1).
- **Typography Stack (all `x = 0.613 in`, left-aligned):**
  1. **Eyebrow / Document Type (`subTitle`, `idx=1`):** `[0.613, 1.941, 2.014, 0.356] in` — `12 pt` Bold `#00CCFF`, `+mj-lt` (`Noto Sans`), e.g., `"Approach note"`.
  2. **Main Title (`ctrTitle`, `idx=0`):** `[0.613, 2.507, 6.101, 2.284] in` — Layout spec is `44 pt` Regular `Noto Sans Light` `#FFFFFF` Title Case (overridden to `32 pt` when title wraps to 2+ lines, as on Deck 1 Slide 1).
  3. **Client / Subhead (`body`, `idx=11`):** `[0.613, 4.936, 5.050, 1.132] in` — Layout spec `20 pt` Regular `#00CCFF` (`Noto Sans`), overridden to `18 pt` on Deck 1 Slide 1: `"Prepared for [Client]"`.
  4. **Date / Author Metadata (`body`, `idx=17`):** `[0.613, 6.213, 5.050, 0.554] in` — `14 pt` Regular `#FFFFFF`, e.g., `"May 2026"`.
  5. **Legal Footer (`TextBox 11`):** `[0.613, 7.063, 8.446, 0.370] in` — `"© 2026. All rights reserved. IQVIA ® is a registered trademark of IQVIA Inc. in the United States, the European Union, and various other countries."`

### B. `Cover 2024-05 - IQVIA` (White Canvas + Right Diagonal Pills + Optional Co-Brand — Decks 2, 3, 5)
Used in **Deck 2 Slide 1** (Proposal), **Deck 3 Slide 1** (Client Meeting Approach), and **Deck 5 Page 1** (Master Deck PDF).
- **Background:** White `#FFFFFF` canvas with **four overlapping rotated pill/freeform bars** bleeding off the top-right edge:
  - Light Ice Blue `#7FD1EF` (`[9.192, -0.740, 0.910, 2.857]`)
  - Deep Navy `accent2` `#005587` (`[9.417, -1.006, 3.631, 5.334]`)
  - Teal `accent5` `#00BFB3` (`[11.657, 1.143, 0.908, 4.390]`)
  - Cyan `accent1` `#00A3E0` (`[11.903, 2.142, 1.560, 2.701]`) + white outline accent curve (`[12.190, 2.115, 0.577, 3.018]`).
  - *(PDF Page 1 matches this exact geometry at `960 × 540 pt`, using RGB `#7FD1EF`, `#005587`, `#00A3E0`, `#00BFB3`.)*
- **IQVIA Branding:** Top-left full-color IQVIA logo at `[0.800, 0.889, 2.458, 0.444] in` (`[57.6, 444, 177, 32.04] pt` in PDF).
- **Optional Co-Brand / Sponsor Logo Zone (`body`, `idx=12`):** Bottom-right `[10.150, 5.309, 2.542, 1.467] in`. Template explicitly instructs: *"Co-brand and bid defense only: You may replace this box with a sponsor logo... All other presentations... Please delete this box."* Deck 2 Slide 1 places `[Client]` logo at `[10.150, 5.309, 2.542, 1.172] in`.
- **Typography Stack (`x = 0.671 in` in PPTX; `x = 55.5 pt = 0.771 in` in PDF):**
  1. **Title (`ctrTitle`, `idx=0`):** `[0.671, 2.098, 6.857, 2.284] in` — `36 pt` Bold `#005587` (`Arial`, Title Case, max 2 lines).
  2. **Subhead / Proposal Tagline (`body`, `idx=11`):** `[0.671, 4.566, 6.857, 1.308] in` — `24 pt` Italic `#00A3E0` (`Arial`), e.g., `"Project Proposal for [Client] by IQVIA South Asia Consulting Services"` or `"Client Meeting"` or `"Master Deck"`.
  3. **Date / Metadata (`subTitle`, `idx=1`):** `[0.671, 6.035, 6.857, 0.732] in` — `16 pt` Regular `#2B3A42` (`Arial`), e.g., `"October 2024"`, `"July 2024"`, `"January 2025"`.
  4. **Legal Footer (`TextBox 2`):** `[0.671, 7.130, 8.446, 0.236] in` (`8.04 pt` `#7F7F7F` in PDF Page 1): `"© 2024. All rights reserved. IQVIA ®..."`

### C. `Cover 2024-01 - IQVIA` (Dark Indigo-Navy Gradient Full-Bleed — Deck 4 Slide 1 & Deck 1 Slide 32)
- **Background:** Full-slide `Rectangle 1` (`[0.000, 0.000, 13.333, 7.500] in`) with `gradFill` at `45.0°`: `15%` `#140B42` → `80%` `#005587`.
- **Right Decorative Pills:** `round2SameRect` accents in `accent1` (`#00A3E0`), `accent5` (`#00BFB3`), `accent2` (`#005587`), and white-outline pill (`noFill`).
- **IQVIA Branding:** Top-right white logo at `[10.061, 0.804, 2.458, 0.444] in`.
- **Typography (`x = 0.671 in`, `w = 6.506 in`, all `#FFFFFF`):**
  - Title: `[0.671, 2.098]`, `36 pt` Bold `#FFFFFF`.
  - Subhead: `[0.671, 4.566]`, `24 pt` Italic `#FFFFFF` (supports pipe-separated workshop sub-topics, e.g., `"Day 1 - | [Topic 1] | [Topic 2]"`).
  - Date: `[0.671, 6.035]`, `16 pt` Regular `#FFFFFF`.

### D. `Cover 2024-02 - IQVIA` (White Canvas + Right Navy Freeform Swoosh — Deck 4 Section Dividers)
- White background (`#FFFFFF`), top-left IQVIA logo (`[0.800, 0.889, 2.458, 0.444]`), large right-side `accent2` (`#005587`) freeform vertical swoosh (`[8.576, -0.547, 4.281, 8.749]`). Used in Deck 4 as mid-deck sub-section covers (Slides 14, 16, 22, 28, 34, 39).

---

## 2. Agenda, Table of Contents, Section Dividers & Persistent Trackers

### A. Table of Contents / Agenda Slides

| Element | `Table of Contents-01 - IQVIA` (2026, Deck 1 Slide 2) | `Table of Contents - IQVIA` (2024, Deck 2 Slide 2 & Deck 5 Pages 3, 9, 15, ...) |
|---|---|---|
| **Background** | `#FFFFFF` + left-edge accent `Picture Placeholder 5` (`[0.000, 0.000, 1.426, 2.839]`) | `#FFFFFF` outer margin + `Rectangle 50` (`[0.387, 0.000, 12.560, 7.500]`, fill `#F4F4F4`) + decorative molecular dot/pill cluster (`Group 3`) |
| **Header Title** | `[2.146, 0.900, 10.022, 0.650]` — `"Table of Contents"`, `32 pt` Regular `Noto Sans Light`, `#140B42` (`tx2`) | `[2.146, 0.900, 10.022, 0.650]` — `"Contents"` / `"Table of contents"`, `32 pt` Bold `Arial`, `#00A3E0` (`accent1`) |
| **Agenda List Box** | `[2.146, 1.708, 10.022, 5.154]` | `[2.146, 1.708, 10.022, 5.154]` |
| **Bullet Glyph & Spacing** | `buChar="•"`, `marL=0.20 in`, `spcBef=20 pt`, `lnSpc=100%` | **`buChar="+"`** colored `#00A3E0` (`accent1`), `marL=0.20 in`, `spcBef=20 pt`, `lnSpc=100%` |
| **Item Typography** | `18 pt` default (`20 pt` in Deck 1 Slide 2); active item Bold `#00A3E0`, others Regular `#2B3A42` | `18 pt` `Arial`; active item Bold `#00A3E0`, inactive items Regular `#2B3A42` |

**Two-Mode Usage Pattern:**
1. **Single upfront TOC** (Decks 1 & 2, Slide 2) paired with dedicated **Section Divider** slides before each chapter.
2. **Dynamic Highlighted TOC as Section Divider** (Deck 5 PDF: Pages 3, 9, 15, 26, 30, 43, 54, 58, 61): The exact same `Table of Contents` slide is repeated at the start of every major section, switching **only the active section line** to Bold `#00A3E0` while all other sections remain Regular `#2B3A42` (the `+` bullet remains `#00A3E0` across all rows).
3. **Tabular Workshop Agenda** (Deck 4 Slides 3–4): Uses `Title and Content - IQVIA` with a `10×4` table (`[0.499, 1.392, 12.217, 5.594]`): Row 0 day banner `#44546A`, Row 1 column headers (`Time`, `Agenda`, `Topic`, `Moderator`) in `#5B9BD5` (`9 pt` Bold white), body rows `11 pt` black, paired with a top-right `"Agenda"` corner badge.

### B. Section Divider Slide Designs

1. **`Divider 2026-02 - IQVIA` (Deck 1 Slides 3, 6, 12, 17, 19, 25):**
   - White background (`#FFFFFF`), vertical left photo strip `[0.000, 0.532, 3.234, 6.437] in`, right-edge `#00A3E0` pill/freeform `[11.249, 1.658, 2.085, 4.184] in`, top-right IQVIA logo `[10.236, 0.669, 2.419, 0.437] in`.
   - Optional eyebrow (`subTitle`, `idx=1`) at `[3.792, 2.469, 2.014, 0.356]`: `12 pt` Bold `#005587`.
   - Section Title (`title`, `idx=0`) at `[3.792, 3.111, 6.917, 2.375]`: `44 pt` Regular `Noto Sans Light`, `#140B42` (`tx2`), sentence case.
2. **`Divider 2024-01 - IQVIA` (Deck 2 Slides 3, 10, 13):**
   - White background (`#FFFFFF`), left-side cluster of 4 vertical rounded-top rectangles (`Rectangle: Top Corners Rounded` in `#00A3E0`, `#00BFB3`, `#005587`, and white-outline `noFill`), top-right IQVIA logo `[10.061, 0.804, 2.458, 0.444]`.
   - Section Title at `[6.143, 2.696, 6.440, 3.593]`: `36 pt` Bold `Arial`, `#005587` (`accent2`), sentence case.
3. **`Divider 2024-03 - IQVIA` (Deck 4 Slides 46, 60; also Closing in Decks 2, 3, 4):**
   - Full-bleed gradient `Rectangle 2` (`45.0°`, `20%` `#005587` → `80%` `#00A3E0`), right-side pill accents (`#00A3E0`, `#00BFB3`, `#005587`, white stroke), bottom-left white IQVIA logo `[0.804, 6.300, 2.458, 0.444]`.
   - Title (`idx=0`): `[0.671, 0.778, 7.968, 5.005]` (or `[0.626, 1.486, 7.968, 5.005]`), `36 pt` Bold `#FFFFFF`, optional `24 pt` Italic `#FFFFFF` subtitle line underneath.

### C. Persistent Section Tracker / Breadcrumb Bars & Corner Tags

IQVIA decks **avoid** multi-item horizontal breadcrumb bars at the top of content slides. Instead, they use **two clean mechanisms**:
1. **Top-Edge Flush Corner Pill / Tag (`y = 0.000–0.065 in`):**
   - **Top-Right Section / Case Tag:**
     - `CASE STUDY 1..4` (Deck 1 Slides 20–24): `rect` at `[11.015, -0.002, 2.318, 0.324] in`, fill `#005587`, `14 pt` Bold `#FFFFFF`, centered.
     - `CGHS` / `ESI` / `Armed Forces` / `Railways` (Deck 4 Slides 19–20, 55–58): `rect` at `[11.467, 0.000, 1.867, 0.300] in`, fill `#005587`, `12 pt` `#FFFFFF`.
     - `Agenda` (Deck 4 Slide 3): `custGeom` angled pill at `[10.993, 0.002, 2.346, 0.296] in`, fill `#00A3E0`, `9 pt` Bold `#FFFFFF`.
     - `Sample design` (Deck 5 PDF Page 2): Top-right dark tab (`x = 849.4 pt`, `y = 524.2 pt` from bottom = `0.22 in` from top), `12 pt` Bold `#FFFFFF`.
   - **Top-Left Phase Pill (Deck 2 Slides 7–9):**
     - `roundRect` at `[0.060–0.115, 0.028–0.065, 4.100–4.266, 0.318–0.322] in`, color-coded to match the phase chevron (`Phase 1` `#00A3E0`, `Phase 2` `#005587`, `Phase 3` `#00BFB3`), `10 pt` Bold Italic `#FFFFFF`. *(When used, Title placeholder shifts slightly down from `y = 0.322` to `y = 0.383 in`.)*
2. **Persistent Bottom-Left Context Breadcrumb (`Footer Placeholder`, `idx=3`):**
   - Box `[0.421, 6.986, 10.155, 0.370] in`, `8 pt` `Arial Narrow` (or `+mj-lt` in 2026) `#2B3A42`, pipe-delimited hierarchy:
     - `IQVIA Proposal | [Engagement Title] - [Client] | [Month Year]` (Deck 1)
     - `IQVIA Proposal | [Client] | [Topic]` (Deck 2)
     - `[Workshop Day] | [Track] | [Sub-track]` (Deck 4)
     - `[Product] Strategy | Master Deck | [Month Year]` (Deck 5 PDF)

---

## 3. Action Title + Eyebrow / Kicker Syntax & Formatting Rules

### Geometry & Base Styling (All 5 Decks)
- **Action Title Box (`title`, `idx=0`):** `[0.421, 0.322, 12.400, 0.840] in` (leaves `0.421 in` left margin, `0.512 in` right margin, `0.322 in` top margin; `rIns = 0.1 in`).
  - **Master/Layout Default:** `28 pt` Bold `#2B3A42` (`tx1`).
  - **Empirical Consulting Override:** **95%+ of content slides** explicitly set **`24 pt` Bold `#2B3A42`** so a 1-to-2 line consulting action title fits cleanly inside `0.840 in` height without clipping. (Long titles occasionally drop to `22 pt`, e.g., Deck 1 Slide 7.)
- **Subhead Box (`Title and Subhead_Only` / `Title and Content_Subhead`):** `[0.421, 1.183, 12.400, 0.440] in` — `20 pt` Italic (`accent2` `#005587` in 2026; `accent1` `#00A3E0` in 2024).

### Four Canonical Eyebrow / Kicker Patterns
1. **Inline Pipe-Separated Kicker (Most Common Consulting Pattern):**
   - Syntax: **`<Topic / Eyebrow> | <Action-oriented takeaway sentence>`**
   - Formatting: Everything before and including `|` is **`#00A3E0` (`accent1`)**, `24 pt` Bold; the takeaway after `|` is **`#2B3A42` (`tx1`)**, `24 pt` Bold (occasionally Regular).
   - Observed examples:
     - `Project Approach | IQVIA will leverage a structured four-phase approach to...` (Deck 1 Slide 8)
     - `Project Deliverables | IQVIA will leverage a structured four-phase approach to...` (Deck 1 Slide 9)
     - `Addressable population | The addressable market for innovative therapy is ~220 Mn...` (Deck 4 Slide 10)
     - `Source of Funds (SoFs) | The SoFs have varying degree of coverage...` (Deck 4 Slide 11)
     - `Case Study | [Competitor] has multiple partnerships to build company equity...` (Deck 4 Slide 62)
     - `Business Model | [Competitor] identified 10 core clusters...` (Deck 5 PDF Page 33)
2. **Colon-Separated Label Kicker (Schedules / Guidelines / Case Studies):**
   - Syntax: **`Project Timelines: Overall effort of ~11-12 weeks`** (Deck 1 Slide 18) or **`Guideline: Order of priority...`** (Deck 4 Slide 71) — uniform `#2B3A42` `24 pt` Bold.
3. **Subhead Placeholder as Section Label:**
   - Short 2–5 word title in `title` (`24 pt` Bold) + explanatory subhead in `[0.421, 1.183]` (`20 pt` Italic), OR action title in `title` (`24 pt` Bold) + section subhead (`"Project Objective"`, `"Project Background & Key Business Questions"`) in `[0.421, 1.183]`.
4. **Pure Synthesis Action Title (No Kicker):**
   - Single-sentence "so-what" insight with quantified proof, e.g.: `"Top 35 cities contributing to ~85% of sales which will be potential from coverage..."` (Deck 3 Slide 3) or `"With a diagnosis rate of just ~20%; there is huge un-diagnosed population..."` (Deck 5 PDF Page 5).

---

## 4. Pitch & Proposal Slide Archetypes

### A. Executive Context, Background, Business Questions & Objectives
- **Stacked Section-Banner + Outlined Card (Deck 1 Slide 4 — Background & Key Business Questions):**
  - Full-width header bar (`Rectangle 8` / `roundRect` `[0.403–0.411, 1.832 / 4.253, 12.423–12.432, 0.403] in`): solid `#00A3E0`, `14 pt` Bold `#FFFFFF`, `lIns=0.05 in`.
  - Paired outlined `roundRect` body container (`adj=6757` / `5001`, `noFill`, `1.5–2.25 pt` border in `#40BAE8` or `#005587` 20%-tint `#CCDDE7`), `13 pt` body text, `lIns=0.20 in`, `tIns=0.10–0.20 in`.
- **Objective → Sub-Objectives Cascade (Deck 1 Slide 5):**
  - Top Objective card (`[0.389, 1.830, 12.400, 1.430]`, `roundRect` `adj=6757`): soft cyan fill (`#00A3E0` 20% lumMod + 80% lumOff = `#CCEDF9`), `2.25 pt` `#005587` border, bold `#005587` label + `16 pt` `#2B3A42` body.
  - Downward pointer `Isosceles Triangle` (`[0.421, 3.384, 2.463, 0.234]`, solid `#005587`).
  - Bottom Sub-Objectives card (`[0.397, 3.721, 12.400, 3.151]`, `roundRect` `adj=6757`, `noFill`, `2.25 pt` `#CCDDE7` border, `#00A3E0` bold header + `16 pt` bullets).
- **Market / Disease Context Split (Deck 2 Slide 4):**
  - Left column (`w = 5.400 in`, `x = 0.421 in`): Dark navy top-rounded header pills (`round2SameRect`, `0.300 in` tall, `#005587`, `14 pt` Bold `#FFFFFF`) above `0.984 in` circular badges (`flowChartConnector` in light cyan/navy, `44 pt` bold `"A"`/`"B"`) + `#F2F2F2` cards (`12 pt`) + `3×4` severity table (`#DDEBF7` header col, `#FEBEBE`/`#FCE4D6`/`#FFF2CC` RAG headers, `#F2F2F2` cells). Right column (`x = 6.538, w = 6.191`): visual diagram/map.
- **Sample Design Table (Deck 5 PDF Page 2):**
  - `4`-column table (`x = 47.9 pt`, `w = 864.1 pt`, `y_top = 108.6 pt` = `1.51 in`): `#485055` dark slate header (`43.0 pt` tall, `14 pt` Bold `#FFFFFF`), `#FFFFFF` body rows (`34.2 pt` tall, `14 pt` `#2B3A42`) separated by hairline gray borders.
- **Key Terminologies 3-Column Glossary (Deck 4 Slide 2):**
  - Three side-by-side 2-column tables (`x = 0.420`, `4.640`, `8.858`, `w = 3.960 in`, gap `0.26 in`), `12 pt` bold acronym (`w = 1.11 in`) + regular expansion (`w = 2.85 in`), `#D5D8DA` (`tx1` 20%-tint) alternating shading.

### B. Methodology, Phased Approach & Analytical Frameworks
1. **Horizontal Chevron Ribbon + Activity/Deliverable Matrix (Deck 1 Slides 8–9; Deck 2 Slide 5):**
   - **Ribbon geometry:** `y = 1.20–1.34 in`, `h = 0.489 in` (3 phases) or `0.800 in` (4 phases). Phase 1 uses `homePlate` (flat left edge, pointed right); Phases 2–N use `chevron` (`av={'adj': 'val 35476'}` in Deck 2; white `2.25 pt` border in Deck 1).
   - **Color sequence (fixed):** Phase 1 `#00A3E0` (`accent1`) → Phase 2 `#005587` (`accent2`) → Phase 3 `#43B02A` (`accent5`/`3`) → Phase 4 `#00BFB3` (`accent3`/`5`). Text is `12 pt` Bold `#FFFFFF`.
   - **Numbered Circle Badges (Deck 1 Slides 8–9):** `0.236 × 0.236 in` `ellipse` overlapping the left seam of each chevron, matching phase fill, `2.25 pt` `#FFFFFF` border, `11 pt` Bold `#FFFFFF` (`1..4`).
   - **Column Body Below Chevrons:** `1×4` (or `2×3`) table (`y = 1.889–2.043 in`, `h = 5.00–5.50 in`), cell fill `#F2F2F2` (`bg1` 95% lumMod) or `noFill`, `10 pt` bold sub-headers + bullets. Left margin carries rotated `11–12 pt` Bold label (`"Key Activities"`, `"Deliverables"`, `"Description"`).
2. **Vertical Phase Stack × Data-Source Matrix (Deck 1 Slide 10):**
   - Full-width `#005587` top banner (`[0.403, 1.222, 12.432, 0.403]`, `14 pt` Bold `#FFFFFF`).
   - Left column (`x = 0.402, w = 2.952 in`): 4 stacked `homePlate` pentagons (`h = 0.917–0.937 in`, colors `#00A3E0`, `#005587`, `#43B02A`, `#00BFB3`) with `0.300 × 0.300 in` numbered `Oval` badges.
   - Right matrix (`x = 3.354, w = 9.466 in`): `Table 43` header (`#00A3E0` fill, `11 pt` Bold `#FFFFFF` data asset columns) + `9×7` `Table 40` (`10.5 pt` activity labels + `0.391 × 0.391 in` checkmark/dot icons).
3. **Tri-Source / Stakeholder Venn & Pyramid (Deck 1 Slide 7; Deck 2 Slide 6):**
   - **Deck 1 Slide 7:** Left column (`x = 0.787, w = 4.360`) describes IQVIA Proprietary Data & Desk Research (`12 pt` Bold Italic `Arial`); Center (`x = 4.355, w = 4.443`) uses 3 overlapping `Isosceles Triangle` shapes in light cyan (`#00A3E0` 40% tint) + center gray triangle (`Sources of information`) + `upDownArrow` connectors; Right column (`x = 9.37–10.22`) lists `Stakeholders` (`24 pt` Bold) with `0.74–0.82 in` icons + `14 pt` Bold counts (`n = 75`) + `10.5 pt` Italic scope notes.
   - **Deck 2 Slide 6:** Central overlapping 3-pill/circle diagram (`#00A3E0`, `#005587`, `#00BFB3`) with white-ring icons and central translucent white circle (`alpha=85%`) `"Sources of Information"` + red bold italic `"Non-exhaustive"` (`#C00000`, `16 pt`).
4. **Primary Research Sample Plan (Deck 1 Slide 11):**
   - Top `#00A3E0` banner (`h = 0.294 in`) → `6×7` Zone × Specialty sample table (`x = 0.764, w = 7.934`, `#00A3E0` header `13 pt` Bold white, `#FFFFFF`/`#F2F2F2` alternating rows `12 pt`) + Right `Interview Methodology Overview` `roundRect` card (`x = 8.845, w = 4.143`) + Bottom `2×4` Expert Interviews table (`x = 0.764, y = 5.100, w = 12.194`).
5. **Steps → Approach → Key Insights Horizontal Split (Deck 3 Slide 2 & Slides 3–5):**
   - **Slide 2:** Left lane labels (`"Steps for prioritization"` `14 pt` Bold Italic `#606B71` with `#00BFB3` underline + triangle) aligned to 3 stacked rows of `#F4F5F5` cards across two columns topped by `round2SameRect` `#005587` headers (`"Approach"` `[3.650, 1.542, 3.280, 0.410]` and `"Key Insights"` `[7.010, 1.542, 5.811, 0.410]`).
   - **Slides 3–4:** Left data table (`w = 8.950 in` or `11.860 in`, `#005587` header + `#00A3E0` white-text row-label column + `#E7F0F9` data cells at `11 pt`) paired with Right `"Key Insights"` `roundRect` card (`[9.732, 1.221, 3.088, 5.499]`, `adj=8975`, `#FFFFFF` fill, `1.5 pt` `#CACED0` border, `16 pt` `#00A3E0` header + `16 pt` `#2B3A42` bullets).
   - **Slide 5 (Targeting Funnel + Dashed Tag):** Stacked narrowing funnel bars (`w = 1.73–1.83 in`) + green highlight `roundRect` (`2.25 pt` `#43B02A` border) + top-right dashed red callout `"SUGGESTED FRAMEWORK"` (`7 pt` Bold Italic `#C00000`, `1.5 pt` dashed `#C00000` border).
6. **Strategic Access Frameworks & Prioritization Matrices (Deck 4 Slides 47–48, 54, 66–67, 71):**
   - **Patient Funnel + Callout Bubbles (Slides 47–48):** Waterfall/bar chart (`[0.382, 2.286, 12.582, 2.826]`) annotated with `wedgeRoundRectCallout` speech bubbles (`#F2F2F2`, `10 pt`), `A1/A2/B1/B2/B3` circular badges, `Right Brace` grouping (`Accessibility Issue` vs `Uptake Issue` in `#FFD5D5` pills), and full-width bottom takeaway strip (`[0.000, 6.585, 13.333, 0.400]`, fill `#E1F6FF`, `14 pt` Bold Italic).
   - **RAG Heatmap Matrix (Slides 54, 66):** `#005587` top header + `9×7` / `9×8` table with pastel RAG cell fills: High/Green `#D7F4D0`, Medium/Amber `#FFECB2` / `#FCF0D3`, Low/Red `#FFB2B2` / `#FF0000` (`30%` alpha), plus bottom `1×3` legend.
   - **Concentric Target / Priority Rings (Slides 67, 71):** Nested custom concentric arcs (`#00A3E0`, `#43B02A`, `#005587`, `#027123`) around a central `"PATIENT"` core (`18 pt` Bold `#2B3A42`).

### C. Per-Phase Deliverables Deep-Dive (With Illustrative Output Previews)
Observed identically as a multi-slide pattern in **both** `V4.0.0` (Deck 1 Slides 13–16) and `V3.0.0` (Deck 2 Slides 7–9):
- **2026 Pattern (Deck 1 Slides 13–16):**
  - Left Phase Card (`[0.421, 2.116, 2.309, 4.749]`, `roundRect` `adj=4035`, `1 pt` `#00A3E0` border) topped by overlapping white icon square (`[0.998, 1.587, 1.168, 1.036]`), `14–16 pt` Bold `#00A3E0` phase title + `12 pt` Bold `#2B3A42` workstreams.
  - Right Deliverables Container (`[3.121, 1.625, 9.699, 5.240]`, `roundRect` `adj=3555`, `#00A3E0` border) bridged by a gray `Isosceles Triangle` (`#CACED0`), split into `*Key Deliverables` text column (`x = 3.121, w = 2.07–2.47`, `11–12 pt`) and `Sample Outcomes -` miniature slide screenshots with `#FF0000`-bordered white `"Illustrative"` pills (`[7.75–8.08, y, 1.604, 0.365]`, `12 pt` Bold `#FF0000`).
- **2024 Pattern (Deck 2 Slides 7–9):**
  - Top-left phase pill (`Phase 1..3`) + Left `Key Deliverables` column (`[0.591, 1.522, 4.34–5.12, 5.37]`) with phase-colored `round2SameRect` header (`#00A3E0` / `#005587` / `#00BFB3`) and `#F2F2F2` stacked sub-cards (`11 pt`) + Middle `sysDot` `#005587`-bordered `"Illustratives"` column (`w = 3.610 in`) with miniature deck screenshots + Right `"Source:"` column (`x = 8.98–9.51, w = 3.24–3.91`, `14 pt` Italic `#606B71`).

### D. Timeline / Gantt Charts
1. **12-Week Milestone & Phase-Gate Gantt (Deck 1 Slide 18):**
   - Header cells `W1..W12`: `12` rectangles at `x = 6.297..12.319` (`w = 0.547–0.549 in`, `h = 0.510 in`, `y = 1.786 in`), `#FFFFFF` fill, `0.75 pt` `#2B3A42` border, `12 pt` Bold `#2B3A42`.
   - Left labels (`x = 0.545 in`): `Phase 1..4` (`12 pt` `#00A3E0`) + `Key milestones / meetings` (`Kick-off`, `Interim report and discussion`, `Final Deliverable`, `14 pt` `#00A3E0`).
   - Phase duration bars: `homePlate` pentagons (`h = 0.323 in`, `adj1=18280`), fill **`#88D4FF`**, `0.75 pt` `#2B3A42` border.
   - Grid & Phase Gates: Vertical `0.25 pt` week gridlines + `1.5 pt lgDash` vertical phase-gate lines (`#2B3A42` interim, `#00BFB3` final) with `0.125 × 0.125 in` milestone triangles and `0.200 × 0.200 in` `5-Point Star` (`#005587`) workshop markers, explained in a bottom-left legend (`[0.696, 5.575, 2.188, 1.279]`, `14 pt`).
2. **10-Week Table-Backed Gantt (Deck 2 Slide 11):**
   - Left vertical phase tabs (`[0.428, y, 0.300, 1.500]` in `#00A2DF`, `#005587`, `#00BFB3`, `14 pt` Bold `#FFFFFF`) + Phase/Activity text blocks (`14 pt` colored header + `12 pt` bullets) separated by `1 pt` dashed `#606B71` horizontal lines.
   - Right `2×10` table (`[6.121, 1.307, 6.737, 4.900]`, `0.674 in`/week, `#BFBFBF` header `W1..W10` `11 pt`, `#F2F2F2` body) overlaid with `0.186 in` `homePlate` phase bars (`#00A2DF`, `#005587`, `#00BFB3`) + `0.132–0.165 in` light-tint sub-activity bars (`#BEEDFF`, `#BFD4E1`, `#CCE9E7`) + amber `#F0B323` interim diamonds + `#C00000` final diamond + bottom-left `#C00000` `11 pt` Bold timeline caveat.

### E. Commercials / Investment & Terms (Deck 2 Slide 12)
- Top `2×2` summary investment table (`[0.513, 1.099, 12.029, 1.750]`, col widths `7.590 / 4.439 in`): Header row `#00A3E0` (`11 pt` Bold `#FFFFFF`), total row `#E7F0F9` (`13 pt` Bold `#2B3A42`).
- Bottom `Terms & Conditions` text box (`[0.513, 2.981, 12.029, 3.934]`): `12 pt` Bold heading + `12 pt` regular `#2B3A42` bullets (taxes, out-of-pocket direct expenses, payment milestones, validity).

### F. Credentials, Case Studies & Firm Capabilities
- **Case Studies (Deck 1 Slides 20–24; Deck 4 Slides 62–64):**
  - Top-right `CASE STUDY N` navy badge (`[11.015, -0.002, 2.318, 0.324]`, `#005587`, `14 pt` Bold `#FFFFFF`) OR inline `Case Study | <Takeaway>` pipe kicker.
  - **Variant 1 — `Our Work` / `Our Impact` 2-Column Card (Deck 1 Slides 20, 23):** Top summary strip (`[0.421, 1.447, 3.371, 0.848]` bold theme label + vertical `1 pt` `#00A3E0` divider + `[3.402, 1.447, 9.396, 0.848]` `#848484` `16 pt` summary) above equal `5.300 in`-wide columns (`Our Work:` / `Our Impact:`, `16 pt` Bold `#25B4FF` headers, `14 pt` bold-lead-in bullets + optional output charts).
  - **Variant 2 — `Problem Statement` + `What we did` / `Outcome` + Illustratives (Deck 1 Slides 21–22, 24):** Thin `#005587`-bordered frame (`[0.421, 1.206, 12.400, 5.629]`), `Problem Statement:` (`16 pt` Bold Italic `#00B0F0`), narrative bullets (`14–15 pt`), and 3 bordered output screenshots.
- **Firm Footprint & Credentials (Deck 2 Slide 14):**
  - Left vector regional map (`[2.804, 1.257, 4.495, 5.646]`) with `#2B3A42` location pins + city callouts (`12 pt` Bold `#00A3E0` city name, `#606B71` services).
  - Top-right 3 circular stat badges (`0.800 in` circles in `#027123`, `#00A3E0`, `#00BFB3` with white icon cutouts) + `2×2` pastel KPI tiles (`2.3–2.5 × 1.2 in` in 20%-tint `#00A3E0`, `#43B02A`, `#00BFB3`, `#F0B323`, `32–36 pt` Bold KPI + `12 pt` Bold label) + full-width `#005587` bottom banner (`14 pt` Bold `#FFFFFF`).
- **Practice Offerings Wheel (Deck 2 Slide 15):**
  - Central 5-segment circular wheel (`[4.217, 2.031, 4.900, 4.900]`, segments in `#00A3E0`, `#005587`, `#43B02A`, `#027123`, `#00BFB3` + `0.900 in` icons) surrounded by 5 matching text callouts (`16 pt` Bold colored pillar title + `12 pt` offerings list).

### G. Governance, Team Org Chart & Consultant Profiles
1. **Joint Governance Org Chart (Deck 1 Slide 26):**
   - Full-width top `Steering Committee` rounded bar (`[1.410, 2.371, 11.411, 0.525]`, fill `#D9D9D9`, `12 pt` Bold).
   - Left `[Client]` dashed container (`[1.159, 2.297, 3.055, 4.239]`, `1 pt` dashed `#000000`) with pink-salmon `#FDC3C3` `roundRect` role cards (`12 pt` Bold).
   - Center `IQVIA team` (`[4.615, 1.749, 4.903, 0.390]` header + role nodes in `#CCEAF7` `[#00A3E0` 20% tint], `12 pt` Bold role + `10 pt` Bold name) + `Project Advisors` over a `#7F7F7F` `leftRightArrow`.
   - Right unbordered responsibilities column (`x = 9.397`, `11 pt`), connected via `1 pt` solid and `sysDash` `#9BA9BF` straight/elbow connectors.
2. **Individual Team Bio Cards (Deck 1 Slides 27–31):**
   - Title = `[Name]` (`24 pt`), Subhead = `[Title, Practice, Region]` (`20 pt`).
   - Top Band: Headshot (`~1.15–1.30 × 1.25–1.39 in`, optional `roundRect` crop) at `x = 0.42–0.67, y = 1.61–1.68` + `Current responsibility` (`x = 1.843, w = 10.978`, `16 pt` Bold `#005587` header, `13–14 pt` bullets).
   - Divider: Full-width horizontal line at **`y = 3.077 in`** (`x = 0.530, w = 12.203`, `2.25 pt`, `#00A3E0`).
   - Bottom 2-Column Grid (`x = 0.421–0.492` left, `x = 6.721–6.842` right): `Profile overview` + `Education` (left) and `Areas of expertise` + `Key Engagements` (right), `16 pt` Bold `#005587` section headers + `13–14 pt` body.
3. **Compact Single-Slide Team Bio Table (Deck 2 Slide 17):**
   - `6×2` table (`[0.500, 1.575, 12.321, 5.490]`, col widths `5.217 / 7.104 in`, `noFill` rows): Header `Team member` | `Areas of expertise` (`14 pt` `#00A3E0`), member rows (`14 pt` Bold `#00A3E0` name/title + `14 pt` `#2B3A42` bio), circular/square headshots (`~0.71–0.86 in`) on left, and rotated vertical role tabs (`Project Advisor`, `Project Lead`, `Project Execution`, `12 pt` Bold `#005587`) along the left edge.

### H. Closing / Thank-You Slides
- **2026 Standard Closings (Deck 1 master layouts):**
  - `Closing 2026-01 - IQVIA`: White canvas, right vertical photo (`[10.096, 0.525, 3.237, 6.443]`), `44 pt` `Noto Sans Light` title (`[0.798, 2.958, 8.869, 1.576]`), bottom-left IQVIA logo (`[0.777, 6.297, 2.419, 0.437]`).
  - `Closing 2026-02 - IQVIA`: Solid `#140B42` (`tx2`) full-bleed canvas, `44 pt` `Noto Sans Light` white title (`[0.798, 2.589, 7.077, 2.322]`), right-side `#FFFFFF` / `#00CCFF` / gradient (`225°` `#00CCFF`→`#140A42`) pill shapes, bottom-right white IQVIA logo (`[10.236, 6.463, 2.419, 0.437]`).
- **2026 Repurposed Contact Closing (Deck 1 Slide 32):**
  - Uses `Cover 2024-01 - IQVIA` dark indigo-navy gradient (`#140B42` → `#005587`) with `"Thank you"` (`[0.717, 2.199]`) + horizontal white divider line (`[0.716, 3.647, 6.472, 0.000]`) + 4 stacked contact blocks (`[0.716, y = 2.77 / 3.82 / 4.87 / 5.89]`, `14 pt` Bold name + `14 pt` email | title in `#FFFFFF`).
- **2024 Standard Closing (Deck 2 Slide 16, Deck 3 Slide 6, Deck 4 Slide 72, Deck 5 Page 88):**
  - Uses `Divider 2024-03 - IQVIA` (`45°` `#005587` → `#00A3E0` gradient, right pill accents, bottom-left white IQVIA logo), `"THANK YOU"` / `"Thank You"` at `[0.671, 0.778]` (`36 pt` Bold `#FFFFFF`).

---

## 5. Typical Pitch Deck Narrative Arcs

Empirical slide-by-slide sequences observed across the 5 corpus decks reveal **four distinct arc variants** depending on engagement stage:

### Pattern 1: Full Consulting Approach & Credentials Pitch (32 slides — Deck 1)
1. **Cover** (Slide 1 — `Cover 2026-01`, `"Approach note"`, `"Prepared for [Client]"`, Date)
2. **Table of Contents** (Slide 2 — 6 numbered/bulleted chapters, Chapter 1 highlighted `#00A3E0`)
3. **Section 1 — Background & Objectives** (Slides 3–5): Divider → Project Background & Key Business Questions → Project Objective & Sub-Objectives
4. **Section 2 — Project Approach** (Slides 6–11): Divider → Methodology & Stakeholders Triad → 4-Phase Chevron Approach Overview → 4-Phase Deliverables Summary → Data-Source-to-Activity Matrix → Primary Research Sample Plan
5. **Section 3 — Detailed Deliverables & Illustrative Outcomes** (Slides 12–16): Divider → 1 slide per Phase (Phase 1..4) showing Workstreams + Key Deliverables + Illustrative Output Previews
6. **Section 4 — Project Timelines** (Slides 17–18): Divider → 12-Week Phase-Gate Gantt & Governance Milestones
7. **Section 5 — Credentials / Case Studies** (Slides 19–24): Divider → 4 Relevant Case Studies (2-col Impact cards & Problem/Approach/Outcome + Illustratives)
8. **Section 6 — Governance & Team** (Slides 25–31): Divider → Joint Client–IQVIA Governance Org Chart → 5 Individual Consultant Bio Cards
9. **Closing & Contacts** (Slide 32 — `"Thank you"` + Lead Contact Emails/Titles)

### Pattern 2: Commercial Proposal (17 slides — Deck 2)
1. **Cover** (`Cover 2024-05` with co-brand Client logo) → **Contents** (`Table of Contents - IQVIA`, 3 sections)
2. **Background & Project Approach** (Slides 3–9): Divider → Disease/Market Context → 3-Step Chevron Approach → Tri-Source Methodology → 3 × Phase Deliverable + Illustrative + Source Deep-Dives
3. **Timelines & Commercials** (Slides 10–12): Divider → 10-Week Table-Backed Gantt → Project Commercials (Fee Table + Terms & Conditions)
4. **Appendix — IQVIA Capabilities** (Slides 13–15): Divider → Regional Footprint Map + KPI Tiles → 5-Pillar Practice Offerings Wheel
5. **Closing & Team** (Slides 16–17): `"THANK YOU"` (`Divider 2024-03`) → Single-Slide Compact `Project Team` Bio Table

### Pattern 3: Focused Methodology / Interim Approach Note (6 slides — Deck 3)
1. **Cover** (`Cover 2024-05`, `"Client Meeting"`)
2. **Methodology Split** (Slide 2 — `Approach` vs `Key Insights` 3-step matrix)
3. **Quantitative Proof / Shortlist Exhibits** (Slides 3–4 — Data Table + Right-hand `Key Insights` callout card)
4. **Next-Step Targeting Funnel** (Slide 5 — Step-down Universe Funnel + `"SUGGESTED FRAMEWORK"` badge)
5. **Closing** (Slide 6 — `"THANK YOU"`)

### Pattern 4: Workshop Framework / Master Strategy Deliverable (72–92 slides — Decks 4 & 5)
- **Workshop Framework (Deck 4):** Cover (`Cover 2024-01`) → Key Terminologies (3-col) → Day 1 & Day 2 Agendas → Macro Landscape & Addressable Funnel → Deep-Dive Chapters per Funding Channel (`Cover 2024-02` dividers + corner tags) → Access Strategy Framework (`Divider 2024-03`) → Case Studies (`Case Study | ...` kickers) → Prioritization Matrix & Concentric Capability Rings → `THANK YOU`.
- **Master Deck PDF (Deck 5):** Cover (`IQVIA Template V3.0.0`) → Sample Design Table → Repeated **Active-Highlighted TOC Dividers** (8 thematic chapters + Annexure) → `Thank You` → Appendix.

### Canonical Pitch Deck Generation Blueprint (Recommended Skill Default)
When generating a new IQVIA Pitch / Proposal / Approach deck (`12–18` slides standard, expandable with per-phase deep-dives and individual bios):
1. **Cover** (`Cover 2026-01` or `Cover 2024-05` if co-branded)
2. **Table of Contents** (`4–6` chapters; `•` in `V4.0.0`, `+` in `V3.0.0`)
3. **Divider: Background & Objectives** → **Background & Key Business Questions** → **Project Objective & Sub-Objectives**
4. **Divider: Approach & Deliverables** → **Multi-Phase Chevron Overview** (`3–4` phases: `#00A3E0`, `#005587`, `#43B02A`, `#00BFB3`) → **Data Sources & Primary Research Plan** → *(Optional)* **Per-Phase Deliverable + Illustrative Cards**
5. **Divider: Timelines & Governance** → **Weekly Gantt Chart** (Phase bars + milestone stars/diamonds + phase gates) → **Team & Governance** (Org chart + bio table or bio cards) → *(If commercial proposal)* **Commercials & Terms**
6. **Divider: Case Studies & Capabilities** → **1–2 Case Studies** (`Our Work / Our Impact` or `Problem / Approach / Outcome`) → *(Optional)* **IQVIA Footprint / Practice Pillars**
7. **Closing / Contact Card** (`Closing 2026-02` / `Divider 2024-03` / Contact Card)
