# IQVIA 2026 (`V4.0.0`) Brand & Visual Design Guide

> **Scope Mandate:** Strictly **IQVIA 2026 (`V4.0.0`)**. Never use legacy 2024 (`V3.0.0`/`V2.0.1`) layouts, `Arial` defaults, `#606B71` `dk2`, amber `#F0B323` theme accent slots, or `+` TOC bullets. Machine-readable tokens live in [design-spec.json](../assets/design-spec.json).

---

## 1. Canvas, Margins & Master Grid

- **Slide Dimensions:** **`13.333 × 7.500 in`** (`12,192,000 × 6,858,000` EMU / `960 × 540` pt / `16:9` widescreen).
- **Safe Content Width:** **`12.400 in`** (`left = 0.421 in`, `right = 0.512 in`, right edge `12.821 in`).
- **Locked Zone Coordinates (inches):**
  - **Action Title:** `[0.421, 0.322, 12.400, 0.840]`
  - **Subhead (optional):** `[0.421, 1.183, 12.400, 0.440]`
  - **Content Body:** `[0.421, 1.407, 12.400, 5.462]` (shifts to `y = 1.862, h = 5.006` when Subhead is present)
  - **Footer / Source:** `[0.421, 6.986, 10.155, 0.370]`
  - **IQVIA Logo:** `[11.348, 7.148, 1.250, 0.236]` (all content slides)
  - **Slide Number (`‹#›`):** `[12.821, 7.157, 0.386, 0.194]`

### Standard Multi-Column Grids
- **2-Column (`Two Column - IQVIA`):** `w = 6.050 in` each at `x = 0.421` and `6.771` (`0.300 in` gutter).
- **3-Column (`Three Column - IQVIA`):** `w = 3.960 in` each at `x = 0.421`, `4.641`, `8.861` (`0.260 in` gutter).
- **4-Column (`Four Column_Heavy Content - IQVIA`):** `w = 3.000 in` each at `x = 0.421`, `3.554`, `6.687`, `9.821` (`0.133 in` gutter).
- **2/3 Main + 1/3 Callout (`Title and Content_Callout Opt1/Opt2`):** Main `[0.421, 1.862, 8.194, 5.006]`; Callout `[8.893, 1.862, 4.117, 5.006]`.
- **50/50 Analytical Split + Right-Bottom Takeaway:** Left chart panel `[0.421, 1.467, 6.150, 5.347]` (`#F2F2F2`, no border); Right table `[6.820, 1.467, 6.000, 3.950]`; Bottom-right takeaway box `[6.820, 5.580, 6.000, 1.230]`.
- **2×2 Matrix:** Four `[5.948 × 2.383 in]` quadrants (`x = 0.421, 6.873`; `y = 1.828, 4.451`).

---

## 2. IQVIA 2026 Color System

### Theme `clrScheme` (`V4.0.0`)
| Slot | Hex | Role |
|---|---|---|
| `dk1` (`tx1`) | **`#2B3A42`** | Primary Charcoal Ink (action titles, body text, outer table borders, axis baselines) |
| `lt1` (`bg1`) | **`#FFFFFF`** | Canvas background, dark-bar text, inverted cover/closing text |
| `dk2` (`tx2`) | **`#140B42`** | Deep Midnight Indigo (2026 covers, TOC/divider titles, hero KPI accents, deep headers) |
| `lt2` (`bg2`) | **`#F3F3F3`** | Subtle surface / light fill |
| `accent1` | **`#00A3E0`** | IQVIA Cyan (eyebrow kickers, active TOC highlight, primary chart/chevron series) |
| `accent2` | **`#005587`** | IQVIA Deep Navy (primary table headers, section banners, secondary chart/chevron series) |
| `accent3` | **`#00BFB3`** | IQVIA Teal (Phase 4 chevrons, 2026 accent bars, chart series) |
| `accent4` | **`#008F86`** | Deep Teal (chart series, KPI numerals, outlined column headers) |
| `accent5` | **`#43B02A`** | Leaf Green (Phase 3 chevrons, positive RAG, chart series) |
| `accent6` | **`#027223`** | Forest Green (secondary green chart series, credentials badges) |

### Surfaces, Borders & Official Tint Ladder (`100% / 75% / 50% / 25%`)
Per IQVIA `V4.0.0` official template guidance:
- **Top-Row Theme Colors & Off-Canvas Swatches Only:** Only the **top row** of PowerPoint's Theme Color palette contains official IQVIA brand colors—never use Microsoft Office's auto-generated lighter/darker rows underneath it. For tints, use the right-margin off-canvas IQVIA color swatches (`100% / 75% / 50% / 25%`, preferring `100%` values in vertical swatch order) rather than guessing shades.
- **No Shape Transparency (`B-13`):** **Never use shape alpha transparency** (transparent fills fail to print cleanly from PPT or render consistently in PDF exports). Use solid lighter tint hexes instead:
- **Charcoal:** `#2B3A42` (`100%`) → `#606B71` (`75%`) → `#959CA0` (`50%`, slide numbers) → `#CACED0` (`25%`, card borders) → `#F4F4F4` (`5%`)
- **Deep Navy:** `#005587` (`100%`) → `#4080A5` (`75%`) → `#7FAAC3` (`50%`) → `#BFD4E1` (`25%`)
- **Cyan:** `#00A3E0` (`100%`) → `#40BAE8` (`75%`) → `#7FD1EF` (`50%`) → `#BFE8F7` (`25%`)
- **Teal / Deep Teal:** `#00BFB3` → `#40CFC6` → `#7FDFD9` → `#BFEFEC` | `#008F86` → `#40A497` → `#80C7C3` → `#CCE9E7`
- **Leaf / Forest Green:** `#43B02A` → `#72C45F` → `#A1D794` → `#D0EBCA` | `#027223` → `#41955A` → `#80B891` → `#C0DCC8`
- **Secondary Plum / Magenta:** `#830065` → `#A2408C` → `#C17FB2` → `#E0BFD8` | `#C627A6` → `#DB6CB2` → `#E99ECB` → `#F5CEE4`
- **Vibrant Accents (Off-Canvas Swatches):** Bright Blue `#00CCFF`, Bright Teal `#0CEFC3`, Bright Green `#79D853`, Emerald `#115454`, Red `#DA291C`.
- **Neutral Cards & Table Grid:** `#F2F2F2` (modal card & zebra row fill), `#CED9DF` (`1.0 pt` internal table grid), `#E1EEF9` (highlight rows), `#C6EFFF` / `#CCEDF9` (light-tint headers/banners), `#88D4FF` (Gantt bars).
- **Semantic Callouts & RAG:** `#FCF0D3` (amber callout speech boxes / medium RAG), `#D7F4D0` (green RAG pass / `#DBFFD6` 2×2 sweet spot), `#FFCCCC` (red RAG alert), `#C00000` / `#DA291C` (focus frame / caveat text), `#C0C0C0` (`Others` chart category).

---

## 3. Typography, Spacing & Bullet Hierarchy (`Noto Sans` Family)

Every slide uses **one font family only—`Noto Sans`** (`Noto Sans Light` for 2026 display titles on Cover, TOC, Divider, and Closing slides; `Noto Sans` Regular, Italic, Bold, and Bold Italic for all content slides). Never mix font families on a slide, and keep standard body text at **minimum `11 pt`** (`10 pt` only in dense 4/6-column grids or compact tables; `8 pt` reserved strictly for footers, sources, and slide numbers).

- **Title Discipline:** Max **2 lines**; **no hanging/orphan words**; **never stretch/widen the title box** to fit—shorten wording instead.
- **Paragraph Spacing & Indentation:** Keep indentation uniform across the slide. Set **`space_before` to `6–12 pt`** (`10 pt` standard on 1st-level bullets) and **`3–10 pt`** before sub-bullets, with consistent spacing before/after paragraphs.
- **5-Level Bullet Glyph Ladder:** **`•`** (L1) → **`-`** (L2) → **`›`** (L3) → **`»`** (L4) → **`▪`** (L5).
- **Template Hierarchy Baseline (`V4.0.0`):** Master defaults are `28 / 20 / 16 pt` (Title / Subhead / 1st-level body); dense consulting deliverables tighten Action Titles to `24 pt` (`22 pt` wrap) and body copy to `11–14 pt` (`12 pt` standard).

| Role | Font | Size (pt) | Weight | Color |
|---|---|---|---|---|
| **Cover Eyebrow** | `Noto Sans` | `12 pt` | Bold | `#00CCFF` |
| **Cover Title** | `Noto Sans Light` | `44 pt` (`32 pt` if 2+ lines) | Regular | `#FFFFFF` |
| **Cover Client / Subhead** | `Noto Sans` | `18 pt` | Regular | `#00CCFF` |
| **Cover Date / Metadata** | `Noto Sans` | `14 pt` | Regular | `#FFFFFF` |
| **TOC / Section Divider Title** | `Noto Sans Light` | `32 pt` (TOC) / `44 pt` (Divider) | Regular | `#140B42` |
| **TOC Items (`•` bullets)** | `Noto Sans` | `18 pt` | Bold (active) / Regular (inactive) | `#00A3E0` (active) / `#2B3A42` |
| **Action Title** | `Noto Sans` | **`24 pt`** (`22 pt` max wrap) | **Bold** | `#2B3A42` (`#00A3E0` `<Eyebrow> \| `) |
| **Subhead** | `Noto Sans` | `16–20 pt` | Italic (or Bold in banners) | `#005587` |
| **Section Banner / Card Header** | `Noto Sans` | `14 pt` (`12–16 pt`) | Bold | `#FFFFFF` (dark bar) / `#005587` (card) |
| **Body & Bullets** | `Noto Sans` | **`12 pt`** (`11–14 pt`; `10 pt` 4-col) | Regular + Bold lead-ins | `#2B3A42` |
| **Table Header / Body Cells** | `Noto Sans` | `12 pt` (`11–14`) / `11 pt` (`10–12`) | Bold (hdr) / Regular (body) | `#FFFFFF` (hdr) / `#2B3A42` (body) |
| **Chart Axis / Data Labels** | `Noto Sans` | `10–11 pt` / `8–12 pt` | Bold (labels) | `#2B3A42` (`#FFFFFF` inside dark bars) |
| **Footer / Source Citation** | `Noto Sans` | **`8 pt`** | Regular | `#2B3A42` |
| **Slide Number** | `Noto Sans` | **`8 pt`** | Regular | `#959CA0` (`#FFFFFF` on dark slides) |

---

## 4. Core IQVIA 2026 Structural & Component Patterns

1. **Covers (`Cover 2026-01`, `Cover 2026-08`, `Cover Co-Brand 2026-10`):** Dark indigo `Cover 2026-08 - IQVIA` is the default cover when no hero photo is bundled (keep eyebrow concise at 1–3 words); `Cover 2026-01` adds a white canvas + right photographic hero (`[3.462, 0.0, 9.871, 7.5]`) + left curved `45°` gradient D-shield (`#140B42 → #005587`) + white accent pill + white top-left IQVIA logo + left-aligned `x=0.613 in` typography stack + bottom legal copyright.
2. **Table of Contents (`Table of Contents-01 - IQVIA`):** `#FFFFFF` canvas + left-edge accent graphic + `#140B42` `32 pt` `Noto Sans Light` header + `•` (`buChar="•"`) bullets at `18 pt` (`20 pt` paragraph space before). Use bold `#00A3E0` to highlight the current section when repeated as a tracker, or list all chapters upfront.
3. **Section Dividers (`Divider 2026-02` / `Divider 2026-08`):** `#FFFFFF` canvas + left photo strip `[0.0, 0.532, 3.234, 6.437]` + `12 pt` Bold `#005587` eyebrow + `44 pt` `Noto Sans Light` `#140B42` title + right `#00A3E0` pill + top-right IQVIA logo.
4. **Native Charts:**
   - **Never enable `<c:legend>` (`NO_LEGEND`).** Use a compact borderless color-key table beside/above the chart or direct data labels.
   - **Stacked Column / Bar:** `grouping="stacked"`, `overlap=100`, `gapWidth=80`, `0.75 pt` `#2B3A42` `catAx` baseline, hidden `valAx` (`delete=1` or `tickLblPos=none` + `noFill`), no gridlines, centered `8–12 pt` Bold data labels (`#FFFFFF` on dark segments, `#2B3A42` on light).
   - **Line Charts:** `1.5 pt` solid stroke, `symbol="none"` (no markers).
   - **Doughnuts:** `holeSize=65` (or `64`), direct percentage/metric callout in center or adjacent label.
5. **Consulting Tables:** `Medium Style 2 - Accent 1` base + explicit cell formatting: `#005587` or `#00A3E0` header fill (`#FFFFFF` Bold), `#FFFFFF`/`#F2F2F2` alternating rows, `1.0 pt` `#CED9DF` inner gridlines + `1.0 pt` `#2B3A42` outer/top/bottom rules, left/middle alignment on Col 0 and multi-sentence prose/bullet columns, and center/middle on numeric/short-code columns.
6. **Consulting Visual Idioms:**
   - **Chevron Ribbon:** `homePlate` (Step 1) + `chevron` (Steps 2–N) with fixed color cycle `#00A3E0 → #005587 → #43B02A → #00BFB3`, `2.25 pt` `#FFFFFF` separators, `12 pt` Bold `#FFFFFF` text.
   - **Harvey Balls:** `ellipse` (`0.205` / `0.299` / `0.361 in`, `0.75 pt` `#2B3A42`) + `arc` overlay (`adj1=16200000`; `adj2=0` for 25%, `5400000` for 50%, `10800000` for 75%).
   - **Callouts:** `#FCF0D3` amber callout boxes (`noLine`, `11–12 pt`, bold lead-in) or `#E1EEF9` / `#F2F2F2` bottom takeaway strips (borderless solid fill or uniform all-around `0.75–1.0 pt` border—**never** add a darker/colored accent stripe on only the left or top edge).
   - **Cards & Containers:** Never nest cards inside another card (max 1 level of card containment). For multi-part comparisons (e.g., *Before vs. Now*), use a clean 2-column table under a `#005587` header banner, side-by-side single-level columns on the `#FFFFFF` canvas, or a `0.75 pt #CED9DF` hairline divider rather than inner shaded sub-cards.
   - **Corner Tags:** Top-right flush navy/cyan pill (`[11.015, 0.0, 2.318, 0.28]`, `#005587` or `#00A3E0`, `10–12 pt` Bold `#FFFFFF`) for `Module N` / `Case Study N` / `Illustrative`.
7. **Closing (`Closing 2026-01` / `Closing 2026-02`):** `#140B42` full-bleed dark indigo canvas (`Closing 2026-02`) with `44 pt` `Noto Sans Light` `#FFFFFF` `"Thank you"`, right `#FFFFFF`/`#00CCFF` pill accents, optional contact block (`14 pt` Bold name + `14 pt` email | role), and white IQVIA logo.
