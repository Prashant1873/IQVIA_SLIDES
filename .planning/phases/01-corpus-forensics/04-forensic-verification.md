# Phase 1 Forensic Verification & Cross-Deck Reconciliation

**Verifier:** `@verifier`  
**Verified Artifacts:**
- [01-ooxml-metrics.md](file:///c:/Users/u1233270/Downloads/IQVIA%20apps/IQVIA_PPT/.planning/phases/01-corpus-forensics/01-ooxml-metrics.md) & [01-ooxml-metrics.json](file:///c:/Users/u1233270/Downloads/IQVIA%20apps/IQVIA_PPT/.planning/phases/01-corpus-forensics/01-ooxml-metrics.json) (via `extract_corpus.py`)
- [02-pitch-proposal-patterns.md](file:///c:/Users/u1233270/Downloads/IQVIA%20apps/IQVIA_PPT/.planning/phases/01-corpus-forensics/02-pitch-proposal-patterns.md) (via `inspect_pitch.py`)
- [03-consulting-elements-catalog.md](file:///c:/Users/u1233270/Downloads/IQVIA%20apps/IQVIA_PPT/.planning/phases/01-corpus-forensics/03-consulting-elements-catalog.md) (via `inspect_outputs.py`)

**Verification Status:** **PASSED** (100% corpus coverage; all independent OOXML/PDF spot-checks verified; two documentation discrepancies caught and fixed by `@ooxml-extractor` and `@output-analyst` prior to sign-off).

---

## 1. Corpus Coverage Audit (15 / 15 Files — 100%)

Independent recursive enumeration of `Past Projects/` confirmed **14 `.pptx` files (622 slides)** and **1 `.pdf` file (92 pages)** = **714 total slides/pages**.

| Track / Artifact | Files Covered | Slide / Page Count | Overlap / Gaps |
|---|---:|---:|---|
| `01-ooxml-metrics.*` (`@ooxml-extractor`) | 14 `.pptx` + 1 `.pdf` = **15** | 622 + 92 = **714** | 0 missing, 0 extra |
| `02-pitch-proposal-patterns.md` (`@pitch-analyst`) | 4 `.pptx` + 1 `.pdf` = **5** | 127 + 92 = **219** | Covers all 5 pitch/proposal/framework/master decks |
| `03-consulting-elements-catalog.md` (`@output-analyst`) | 10 `.pptx` = **10** | **495** | Covers all 10 consulting output/assessment/benchmarking decks |
| **Combined Specialty Coverage (`02` + `03`)** | **14 `.pptx` + 1 `.pdf` = 15** | **127 + 495 + 92 = 714** | **Exact 100% partition (0 overlap, 0 unanalyzed files)** |

---

## 2. Independent Empirical Spot-Checks Against `Past Projects/`

Direct Python (`zipfile` + `xml.etree.ElementTree` + raw PDF stream parsing) verification against `Past Projects/` confirmed the following metrics with **zero unverified guesses**:

1. **Slide Dimensions & Counts (15 / 15 files):**
   - Every `.pptx` deck (`14 / 14`) has `<p:sldSz cx="12192000" cy="6858000"/>` (**`13.333 × 7.500 in`**, `33.867 × 19.050 cm`, `16:9` widescreen).
   - `Fitusiran Strategy_Master Deck_vSTC.pdf` has **92** `/Type /Page` objects, all with `/MediaBox [0 0 960 540]` (`960 × 540 pt` = `13.333 × 7.500 in`).
   - Per-deck slide counts, hidden slide counts (`54` hidden across `14` `.pptx`), master counts, and layout counts match `01-ooxml-metrics.md` 100%.
   - *(Note on `Anti-allergy market assessment_20072026 (1).pptx`: contains `4` `ppt/theme/theme[1-4].xml` parts plus `1` `ppt/theme/themeOverride1.xml`, accurately reported as `4` themes.)*

2. **Theme Eras, Version Tags & Color Schemes (14 / 14 `.pptx`):**
   - Verified off-canvas version tags on `ppt/slideMasters/slideMaster1.xml` across all 14 `.pptx`:
     - `IQVIA Template (V2.0.1)` at `(5.612, 7.607)`: 1 deck (`Sanofi_GTM Strategy RSV Vaccines_0511_STC 1.pptx`)
     - `IQVIA Template (V3.0.0)` at `(6.667, 7.500)`: 7 decks
     - `IQVIA Template (V4.0.0)` at `(6.667, 7.500)`: 6 decks
   - Verified `ppt/theme/theme1.xml` slots (`dk1`, `lt1`, `dk2`, `lt2`, `accent1..6`, `hlink`, `folHlink`) and `majorFont`/`minorFont` (`Arial` vs `Noto Sans`) for every deck.
   - Note: Extra `theme2.xml`–`theme5.xml` parts (`IQVIA`, `FE8A12` etc.) belong to unused/secondary Notes/Handout/legacy masters; active `slideMaster1.xml` uses `theme1.xml`.

3. **Layout Coordinates & Chrome Geometry:**
   - Verified exact coordinates on `Title Only - IQVIA`, `Title and Content - IQVIA`, and `Title and Content_Callout Opt2 - IQVIA` across Era A (`Output_Met XL`) and Era B (`Bayer`, `IOC Module 1`):
     - `title`: `[0.4207, 0.322, 12.4, 0.8402] in`
     - `body:1`: `[0.4207, 1.4068, 12.4, 5.4616] in`
     - `ftr:3`: `[0.4207, 6.9858, 10.1547, 0.3697] in`
     - `Slide Number Placeholder 5`: `[12.8207, 7.1574, 0.3861, 0.1944] in`
     - `IQVIA Logo` (`pic` with `svgBlip`): `[11.3477, 7.1479, 1.25, 0.2361] in`

4. **Element Totals & Chart / Table / Visual Idiom Spot-Checks:**
   - **Tables:** `343` total (`303` in the 10 output decks + `40` in the 4 pitch/framework `.pptx`; `241 / 303 = 79.5%` use `Medium Style 2 - Accent 1` `{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}`).
   - **Charts:** `262` total (`236` in the 10 output decks + `26` in `Market Access_Public Market Landscape_Framework`; `0` native combo charts). Direct count across all `ppt/charts/chart*.xml` in the 14 `.pptx` matched `01-ooxml-metrics.md` to the exact integer: `barChart(col,stacked)` = **175**, `barChart(bar,stacked)` = **31**, `doughnutChart` = **28**, `lineChart(standard)` = **15**, `bubbleChart` = **10**, `pieChart` = **2**, `scatterChart` = **1**.
   - **Output-deck chart specifics (236 charts):** `236/236` omit `<c:legend>` (`NO_LEGEND`); `col` `gapWidth=80` (166/167) and `overlap=100` (167/167); `bar` `overlap=100` (22/22); `doughnutChart` `holeSize` = `65` (10×), `64` (8×), `50` (3×).
   - **Connectors & SVGs:** `1,239` `<p:cxnSp>` connectors and `228` `<asvg:svgBlip>` elements matched `01-ooxml-metrics.md` 100%.
   - **Picture count distinction:** `extract_corpus.py` accurately counted `823` standalone `<p:pic>` elements inside `spTree`/`grpSp` (excluding `621` fallback preview `<p:pic>` thumbnails wrapped inside `<p:oleObj>` graphicFrames, which bring raw XML `<p:pic>` tags to `1,444`).
   - **Pitch & Output Specifics Verified:** `Cover 2026-01` (`Bayer` Slide 1: `Freeform: Shape 42` `45°` gradient `ang="2700000"`, `32 pt` title override, `18 pt` client override), TOC bullets (`•` in `Table of Contents-01 - IQVIA` vs `+` in `Table of Contents - IQVIA`), `Bayer` S18 Gantt `#88D4FF` `homePlate` bars, `Bayer` S27 bio divider at `y=3.077 in`, `Sanofi Haemophilia` S12 `2×2` commercials table & S17 `6×2` team table, `Market Access Framework` S2 `3×` glossary tables / S3 `10×4` agenda / S54 `9×7` RAG heatmap, `Sanofi RSV Approach` S3 `Key Insights` & S5 `SUGGESTED FRAMEWORK`, Harvey balls (`Brand Diagnosis` S6 & `IOC Module 1` S23 at `0.205 in`, `Output_Statins` S15 at `0.361 in`, `adj1=16200000`), and Arc gauges (`IOC Module 1` S7 `24 pt` `0DEFC3`/`00CCFF`/`accent1`, `Benchmarking_Phase 2` S10 `6 pt` `0DEFC3`).

---

## 3. Corrections Applied During Verification

1. **Chart Value Axis (`c:valAx`) Hiding Mechanism (`03-consulting-elements-catalog.md`, line 118):**
   - *Initial report:* Claimed `valAx` had `delete=1` in `128/162` cases and was visible in `34` cases.
   - *Empirical XML finding across 222 `valAx` nodes in the 10 output decks:* `60` have `delete="1"` (`tickLblPos="nextTo"`), while `162` have `delete="0"` — of which `128` visually hide the axis via `tickLblPos="none"` + `<a:ln><a:noFill/></a:ln>`, `27` have `tickLblPos="none"` with a visible `0.75 pt` `#2B3A42` line, and `7` have `tickLblPos="nextTo"` with a visible line (`188/222` visually hidden total; `34/222` with visible axis lines).
   - *Resolution:* `@output-analyst` verified and corrected line 118.

2. **Slide Number Run Font Size vs. Layout `lstStyle` (`01-ooxml-metrics.md`, line 150):**
   - *Initial report:* Listed `(lvl1 = 11 pt)` for `Slide Number Placeholder 5`, whereas `03-consulting-elements-catalog.md` reported `8.0 pt` `#959CA0`.
   - *Empirical XML finding across all 14 `.pptx`:* Layout `lstStyle/lvl1pPr/defRPr` specifies `1100` (`11 pt`), **but** the actual `<a:fld><a:rPr>` run in `Slide Number Placeholder 5` overrides it to **`800` (`8.0 pt`) `#959CA0`** on standard light layouts (and `#FFFFFF` on dark layouts).
   - *Resolution:* `@ooxml-extractor` updated line 150 of `01-ooxml-metrics.md` (and `extract_corpus.py`) to state both `lvl1` and the `8 pt` `<a:fld>` run override explicitly.

---

## 4. Verified Consensus & Cross-Era Reconciliation Matrix (Contract for Phases 2–3)

Downstream template construction and skill authoring **must not average** the two IQVIA template eras. Instead, implement a unified `13.333 × 7.500 in` layout engine with an explicit **era/theme token switch (`IQVIA_2026` / `V4.0.0` default vs. `IQVIA_2024` / `V3.0.0` legacy compatibility)**.

### A. Cross-Corpus Invariants (Identical Across All 14 `.pptx` & 1 `.pdf`)

| Dimension / Element | Verified Ground Truth |
|---|---|
| **Canvas Size & Aspect** | `13.333 × 7.500 in` (`12,192,000 × 6,858,000 EMU`, `960 × 540 pt`, `16:9` widescreen) |
| **Margins & Content Box** | Left `0.421 in`, Right `0.512 in` (`w = 12.400 in`); Title `[0.421, 0.322, 12.400, 0.840]`; Subhead `[0.421, 1.183, 12.400, 0.440]`; Body `[0.421, 1.407, 12.400, 5.462]` (or `y=1.862, h=5.006` with subhead) |
| **Primary Brand Colors** | `dk1 = #2B3A42` (Charcoal), `lt1 = #FFFFFF`, `lt2 = #F3F3F3`, `accent1 = #00A3E0` (IQVIA Cyan), `accent2 = #005587` (IQVIA Deep Navy), `hlink = #00A3E0`, `folHlink = #005587` |
| **Action Title Override** | Layout `lvl1` is `28 pt` bold, **empirically overridden on 95%+ of slides to `24 pt` bold `#2B3A42`** (using `<Eyebrow> | <Takeaway>` with `#00A3E0` prefix before/including `|` when pipe-separated) |
| **Footer Chrome** | `ftr:3` `[0.421, 6.986, 10.155, 0.370]` at `8.0 pt` `#2B3A42`; IQVIA SVG logo `[11.348, 7.148, 1.250, 0.236]`; Slide number `[12.821, 7.157, 0.386, 0.194]` overridden on `<a:fld>` run to **`8.0 pt` `#959CA0`** |
| **Chart Grammar** | `100%` omit native `<c:legend>` (`NO_LEGEND`); column/bar charts (`206/206`) use `grouping="stacked"` + `overlap="100"` (`gapWidth=80` modal); `catAx` `0.75 pt` `#2B3A42` baseline; `valAx` hidden (`delete=1` or `tickLblPos=none` + `noFill`) with centered `8–12 pt` data labels; lines `1.5 pt` no markers |
| **Table Grammar** | `Medium Style 2 - Accent 1` base with explicit `tcPr` overrides: `#005587`/`#00A3E0` headers (`11–14 pt` bold `#FFFFFF`), `#FFFFFF`/`#F2F2F2` alternating rows (`10–12 pt` `#2B3A42`), `1.0 pt` `#CED9DF` internal + `#2B3A42` outer rules |

### B. Reconciled Era Deltas (`IQVIA_2026` / `V4.0.0` vs. `IQVIA_2024` / `V3.0.0` & `V2.0.1`)

| Token / Archetype | **Era B: `IQVIA_2026` (`V4.0.0` — 6 `.pptx`, 2026)** | **Era A: `IQVIA Master Brand` (`V3.0.0`/`V2.0.1` — 8 `.pptx` + 1 `.pdf`, 2024–2025)** |
|---|---|---|
| **Theme Fonts (`major`/`minor`)** | **`Noto Sans`** / **`Noto Sans`** (`Noto Sans Light` on cover/divider/TOC titles; bespoke consulting shapes occasionally retain `Arial` overrides) | **`Arial`** / **`Arial`** (footer master uses `Arial Narrow` `8 pt`) |
| **`dk2` (Secondary Dark)** | **`#140B42`** (Deep Midnight Indigo) | **`#606B71`** (Cool Slate Gray) |
| **`accent3`..`accent6` Order** | `accent3=#00BFB3`, `accent4=#008F86`, `accent5=#43B02A`, `accent6=#027223` *(amber `#F0B323` removed from theme slots)* | `accent3=#43B02A`, `accent4=#027123`, `accent5=#00BFB3`, `accent6=#F0B323` |
| **Cover Archetype** | `Cover 2026-01 - IQVIA`: White base + right hero image `[3.462, 0.0, 9.871, 7.5]` + left curved `#140B42→#005587` gradient D-shield + `12 pt` `#00CCFF` eyebrow + `32–44 pt` `Noto Sans Light` title | `Cover 2024-05 - IQVIA` (white + top-right diagonal pills `#7FD1EF`/`#005587`/`#00BFB3`/`#00A3E0` + optional co-brand slot `body:12`) or `Cover 2024-01 - IQVIA` (`45°` `#140B42→#005587` full-bleed) |
| **TOC Slide** | `Table of Contents-01 - IQVIA`: `#140B42` `32 pt` `Noto Sans Light` title, `•` (`buChar="•"`) bullets | `Table of Contents - IQVIA`: `#00A3E0` `32 pt` `Arial` bold title, `#00A3E0` `+` (`buChar="+"`) bullets, `#F4F4F4` inner panel |
| **Section Dividers** | `Divider 2026-02 - IQVIA` (left photo strip + `#140B42` `44 pt` `Noto Sans Light` title + right `#00A3E0` pill) / `Divider 2026-08` | `Divider 2024-01 - IQVIA` (left 4 rounded-top vertical bars + `#005587` `36 pt` bold) / `Divider 2024-03 - IQVIA` (`45°` `#005587→#00A3E0` gradient) |
| **Closing Slide** | `Closing 2026-01` / `Closing 2026-02` (`#140B42` full-bleed) or contact-card closing | `Divider 2024-03 - IQVIA` (`"THANK YOU"` `36 pt` bold `#FFFFFF`) |

### C. Confidentiality & Shareability Gate
- `02-pitch-proposal-patterns.md` and `03-consulting-elements-catalog.md` anonymize all client, brand, molecule, and personnel entities in prose (`[Client]`, `[Product]`, `[Disease]`, `[Competitor]`, `[Name]`).
- `01-ooxml-metrics.*` and `03-consulting-elements-catalog.md` reference `Past Projects/` filenames solely for Phase 1 internal traceability inside `.planning/phases/01-corpus-forensics/` (which is excluded from the shareable skill package built in Phases 2–4).
