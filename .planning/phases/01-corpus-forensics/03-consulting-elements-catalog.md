# IQVIA Consulting Output Elements & Layout Blueprint Catalog

**Phase:** `01-corpus-forensics`
**Scope:** 10 IQVIA Consulting Output / Strategy / Assessment / Benchmarking `.pptx` decks (**495 slides**, **236 native charts**, **303 native tables**).
**Extraction Script:** [inspect_outputs.py](file:///c:/Users/u1233270/Downloads/IQVIA%20apps/IQVIA_PPT/.planning/phases/01-corpus-forensics/scripts/inspect_outputs.py)
**Confidentiality Note:** All client, brand, molecule, and competitor identifiers observed in text strings are anonymized as `[Client]`, `[Brand]`, `[Product]`, `[Competitor]`, and `[Market]`.

---

## 0. Corpus Inventory & Template Era Reconciliation

All 10 output decks share an identical widescreen canvas: **`13.333 × 7.5 in`** (`12,192,000 × 6,858,000 EMU`, `960 × 540 pt`, 16:9). However, empirical inspection of `ppt/theme/theme1.xml` and `slideMaster1.xml` reveals **two distinct IQVIA template eras** (spanning three template version tags embedded off-canvas at `x=6.667, y=7.500 in` on `slideMaster1.xml`):

| Metric | Era A: **IQVIA Brand 2024–2025** (`V2.0.1` / `V3.0.0`) | Era B: **IQVIA Brand 2026** (`V4.0.0`) |
| :--- | :--- | :--- |
| **Decks in Corpus** | 5 decks (255 slides): `Output_Met XL` (51), `Output_Statins` (51), `Rezurock_BMT` (48), `Sanofi_Market Access` (37), `Sanofi_GTM Strategy RSV` (`V2.0.1`, 68) | 5 decks (240 slides): `Anti-allergy market assessment` (42), `Benchmarking_Phase 2` (12), `Brand Diagnosis` (37), `COPY_IOC Meeting` (41), `IOC Meeting_Module 1` (108) |
| **Theme Fonts (`major` / `minor`)** | `Arial` / `Arial` (footer master uses `Arial Narrow` 8 pt) | `Noto Sans` / `Noto Sans` |
| **`dk1` / `lt1`** | `#2B3A42` (Charcoal) / `#FFFFFF` | `#2B3A42` (Charcoal) / `#FFFFFF` |
| **`dk2` / `lt2`** | `#606B71` (Slate Gray) / `#F3F3F3` | `#140B42` (Deep Indigo) / `#F3F3F3` |
| **`accent1` / `accent2`** | `#00A3E0` (IQVIA Cyan) / `#005587` (IQVIA Deep Blue) | `#00A3E0` (IQVIA Cyan) / `#005587` (IQVIA Deep Blue) |
| **`accent3` / `accent4`** | `#43B02A` (Green) / `#027123` (Dark Green) | `#00BFB3` (Teal) / `#008F86` (Dark Teal) |
| **`accent5` / `accent6`** | `#00BFB3` (Teal) / `#F0B323` (Amber) | `#43B02A` (Green) / `#027223` (Dark Green) |
| **Off-Canvas Master Swatches** | Includes Amber (`#F0B323`) & Orange (`#FE8A12`) + Dark Teal `#008675` (`x=6.517..7.448 in` on `V3.0.0`) | Drops Amber & Orange; shifts Dark Teal to `#008F86`; keeps Indigo (`#140B42`), Bright Blue (`#00CCFF`), Bright Teal (`#0CEFC3`), Bright Green (`#79D853`), Emerald (`#115454`), Magenta (`#C627A6`), Plum (`#830065`), Red (`#DA291C`), 5% Charcoal (`#F4F4F4` with `#2B3A42` stroke) at `x=13.460..14.392 in` |
| **Layout Naming** | `Cover 2024-01/05 - IQVIA`, `Divider 2024-01/03 - IQVIA`, `Table of Contents - IQVIA` | `Cover 2026-01 - IQVIA`, `Divider 2026-01/04/07/08 - IQVIA`, `Table of Contents-01 - IQVIA`, `Closing 2026-01/02 - IQVIA` |

> **Critical Reconciliation Rule:** Never average `V3.0.0` (`Arial` + `#606B71`/`#F0B323`) and `V4.0.0` (`Noto Sans` + `#140B42`/`#008F86`) tokens. Both eras share identical slide dimensions, master margins, placeholder coordinates, `#2B3A42` primary ink, `#00A3E0` Cyan, and `#005587` Deep Blue, while differing in typography and secondary accent order.

### Deck-by-Deck Asset Inventory

| Deck (Anonymized Scope) | Template | Slides | Charts | Tables | Dominant Layout Used |
| :--- | :--- | :---: | :---: | :---: | :--- |
| `Anti-allergy market assessment_20072026 (1).pptx` | `V4.0.0` | 42 | 66 | 27 | `Title Only - IQVIA` (34) |
| `Benchmarking_Phase 2_IQVIA_KO_06102026.pptx` | `V4.0.0` | 12 | 0 | 6 | `Title Only - IQVIA` (10) |
| `Brand Diagnosis_Anti-allergy market assessment_vP.pptx` | `V4.0.0` | 37 | 49 | 15 | `Title Only - IQVIA` (26) |
| `COPY_IOC Meeting_08122026_v0.1.pptx` | `V4.0.0` | 41 | 11 | 32 | `Title Only - IQVIA` (22), `Title and Subhead_Only` (14) |
| `IOC Meeting_Module 1_DRL Competitor Benchmarking_08092026.pptx` | `V4.0.0` | 108 | 28 | 69 | `Title and Content_Subhead` (39), `Title and Subhead_Only` (29) |
| `Output_Met XL Growth Strategy_22Oct24_vF 2.pptx` | `V3.0.0` | 51 | 17 | 48 | `Title and Content - IQVIA` (36) |
| `Output_Statins Portfolio Strategy_22Oct24_vF 1.pptx` | `V3.0.0` | 51 | 13 | 33 | `Title and Content - IQVIA` (32) |
| `Rezurock_BMT Landscape & PMR Insights_Day2_07May2025_STC 2.pptx` | `V3.0.0` | 48 | 8 | 25 | `Title Only - IQVIA` (21), `Title and Content` (17) |
| `Sanofi_Market Access Strategy_2103_v0.3.pptx` | `V3.0.0` | 37 | 0 | 0 | `Title Only - IQVIA` (12), `1_Title and Content` (6) |
| `Sanofi_GTM Strategy RSV Vaccines_0511_STC 1.pptx` | `V2.0.1` | 68 | 44 | 48 | `Title Only - IQVIA` (24), `Title and Content` (11) |
| **Total** | — | **495** | **236** | **303** | — |

---

## 1. Layout Grid & Multi-Column Archetypes

Across all 3 template versions (`V2.0.1`, `V3.0.0`, `V4.0.0`), the master safe content grid is locked to identical EMUs/inches:

- **Left Margin:** `0.421 in` (`384,962 EMU`)
- **Right Edge:** `12.821 in` (Right Margin: `0.512 in`) → **Full Content Width = `12.400 in`**
- **Action Title Zone:** `x=0.421 in, y=0.322 in, w=12.400 in, h=0.840 in` (`y2=1.162 in`)
- **Subhead Zone (optional):** `x=0.421 in, y=1.183 in, w=12.400 in, h=0.440 in` (`y2=1.623 in`)
- **Content Body Zone:**
  - *No Subhead:* `x=0.421 in, y=1.407 in, w=12.400 in, h=5.462 in` (`y2=6.869 in`)
  - *With Subhead:* `x=0.421 in, y=1.862 in, w=12.400 in, h=5.006 in` (`y2=6.868 in`)
- **Footer Zone:** `y=6.986 in` to `7.384 in` (Bottom Margin: `0.116–0.144 in`)

> **Practical Authoring Pattern:** Consultants overwhelmingly select `Title Only - IQVIA` (186 slides) or `Title and Content - IQVIA` (111 slides) and place custom shapes/charts/tables directly onto the `12.400 × 5.462 in` canvas, while adhering to the master column proportions below.

### Archetype Coordinate Blueprints

| Archetype | Master Layout / Observed Coordinates `(x, y, w × h)` in inches | Gutter / Spacing | Styling & Usage Notes |
| :--- | :--- | :--- | :--- |
| **1. Two-Column Equal Split** | *Master `Two Column - IQVIA`:*<br>Col 1: `(0.421, 1.862, 6.050 × 5.006)` (or `y=1.407, h=5.462` no subhead)<br>Col 2: `(6.771, 1.862, 6.050 × 5.010)`<br>*Card variant (`Benchmarking_Phase 2` S05; `IOC Module 1` S03):*<br>Col 1: `(0.578, 1.738, 6.007 × 5.307)`<br>Col 2: `(6.749, 1.738, 6.007 × 5.248)` | **`0.300 in`** (master)<br>`0.164–0.335 in` (custom cards) | Card containers use `rect` or `roundRect` (`adj=5000`–`6503`) with `#F2F2F2` / `#F3F3F3` fill, no border, plus optional top header bar (`round2SameRect` or `rect`, `h=0.460–0.494 in`, fill `#005587` / `#00A3E0`, white 14–16 pt bold text). |
| **2. Three-Column Equal Split** | *Master `Three Column - IQVIA`:*<br>Col 1: `(0.421, 1.862, 3.960 × 5.006)`<br>Col 2: `(4.641, 1.862, 3.960 × 5.006)`<br>Col 3: `(8.861, 1.862, 3.960 × 5.006)`<br>*Card variant (`COPY_IOC` S04; `Benchmarking_Phase 2` S07):*<br>Col 1: `(0.420, 1.403, 3.782 × 5.674)`<br>Col 2: `(4.371, 1.403, 3.782 × 5.674)`<br>Col 3: `(8.347, 1.403, 4.474 × 5.674)` | **`0.260 in`** (master)<br>`0.169–0.194 in` (custom cards) | Outlined white card variant uses `#FFFFFF` fill with `1.5 pt` border (`#00A3E0`, `#005587`, `#00BFB3`) and matching colored header pill (`h=0.451–0.739 in`, fill `#005587`, `#140B42`, `#008F86`). |
| **3. Four-Column Grid** | *Master `Four Column_Heavy Content - IQVIA` (`V4.0.0`):*<br>Col 1..4: `w=3.000 in, y=2.413 in, h=4.493 in` at `x = 0.421, 3.554, 6.687, 9.821`<br>*Card variant (`Output_Met XL` S03):*<br>`w=3.036 in` at `x = 0.423, 3.530, 6.676, 9.785` (`y=1.396, h=0.500` header + stacked `#B4E3FF` boxes below)<br>*4-Chart small multiples (`Output_Statins` S29):*<br>`w=2.387 in, h=4.528 in` at `x = 0.634, 3.778, 6.984, 10.128` | **`0.133 in`** (master)<br>`0.071–0.110 in` (cards)<br>`0.757–0.821 in` (4 charts) | Master uses `10 pt` body text in dense 4-col layouts. Pillar headers cycle `#005587`, `#43B02A`, `#00A3E0`, `#027123`. |
| **4. Split Chart/Table + Callout / Takeaway** | *Master `Title and Content_Callout Opt1/Opt2 - IQVIA`:*<br>Main (2/3): `(0.421, 1.862, 8.194 × 5.006)`<br>Callout (1/3): `(8.893, 2.052, 4.117 × 4.816)`<br>*Observed Chart/Table + Takeaway variants:*<br>A. **50/50 Vertical Split** (`Anti-allergy` S05–S09, `Brand Diagnosis` S12): Left chart panel `(0.403, 1.467, 6.149–6.413 × 5.347)` `#F2F2F2`; Right table `(6.672–6.993, 1.467, 5.816–6.149 × 4.135)` + right-bottom takeaway callout `(6.660–6.987, 5.448–5.918, 5.833–6.501 × 0.890–1.365)`.<br>B. **Wide Table + Right Sidebar** (`Anti-allergy` S13): Table `(0.421, 1.316, 9.777 × 5.432)` + Callout `(10.536, 1.640, 2.285 × 4.783)`.<br>C. **Top Visual + Bottom Full-Width Takeaway Banner** (`Brand Diagnosis` S12, `IOC Module 1` S10–S11, `COPY_IOC` S11): Bottom box `(0.420, 5.969–6.065, 12.147–12.400 × 0.820–1.000)` or `(0.421, 4.550, 12.400 × 2.150)`. | **`0.278 in`** (master)<br>`0.22–0.34 in` (observed) | Left/top panel carries chart/table inside `#F2F2F2` card (no stroke); takeaway zone uses `#FCF0D3` (amber tint), `#E1EEF9` (ice blue), or `#F2F2F2` with bold lead-in phrase (`11–14 pt`). |
| **5. Top-Banner + Columns Below** | *Observed (`Output_Statins` S08, `COPY_IOC` S06, `Output_Met XL` S04):*<br>Top Banner: `(0.382–0.421, 1.334–1.869, 12.400–12.627 × 0.460–0.600)`<br>Columns Below: 2-col `(0.382, 1.994, 6.285 × 3.847)` + `(6.815, 1.994, 6.195 × 3.847)` or 3-col chevrons `(0.607, 1.219..12.963)` over 3 framed columns `(y=2.010, h=3.803)` | Vertical gap `0.106–0.350 in` | Top banner uses `round2SameRect` or `rect` in `#606B71` (neutral context) or `#005587` (key takeaway) with `#FFFFFF` `14–16 pt` text; columns below use distinct `#005587` / `#027123` / `#00A3E0` sub-headers. |
| **6. 2×2 Matrix / 4-Quadrant Grid** | *A. 2×2 Card Grid (`Output_Met XL` S06, `Output_Statins` S07):*<br>TL `(0.421, 1.828–1.886, 5.800–6.004 × 2.222–2.383)`<br>TR `(6.909–7.113, 1.828–1.886, 5.800–6.004 × 2.222–2.383)`<br>BL `(0.421, 4.642–4.839, 5.800–6.004 × 2.044–2.222)`<br>BR `(6.909–7.113, 4.642–4.835, 5.800–6.004 × 2.044–2.222)`<br>*B. 2×2 Small-Multiple Chart Grid (`Anti-allergy` S20):*<br>TL `(0.545, 1.477, 5.709 × 2.520)`, TR `(6.783, 1.476, 5.709 × 2.472)`, BL `(0.556, 4.182, 5.698 × 2.464)`, BR `(6.795, 4.140, 5.698 × 2.457)`<br>*C. 2×2 Bubble Quadrant Matrix (`Brand Diagnosis` S03, S04, S11, S21, S22, S31):*<br>Full-width `bubbleChart` `(0.465–0.773, 1.552–1.747, 12.139–12.446 × 4.550–4.995)` with `#DBFFD6` light-green sweet-spot `custGeom` quadrant overlay `(6.576, 1.642–1.731, 6.245–6.326 × 2.484–2.752)` | Horiz: `0.504–0.913 in`<br>Vert: `0.15–0.57 in` | Card 2×2 uses `#F2F2F2` fills, no border, `12–14 pt` bold lead-in + regular body (`#2B3A42`/`#181818`). Bubble 2×2 highlights the target top-right quadrant with `#DBFFD6` (`noLine`) behind/over the plot area. |
| **7. Small-Multiple 5/6/8-Chart Grids** | *5-Col (`Brand Diagnosis` S14, S15, S25, S26, S33, S34):* `w=2.149–2.387 in, h=4.441 in, y=1.797–2.101 in`<br>*6-Col (`Anti-allergy` S17, S40; `V4.0.0` `Six Column_Heavy Content`):* `2 rows × 3 cols` (`w=2.620–3.884 in, h=1.913–2.052 in`) or `6 cols` (`w=2.016 in`, gap `0.061 in`)<br>*8-Col (`Anti-allergy` S19, S41):* `2 rows × 4 cols` (`w=2.132–2.936 in, h=2.045–2.174 in`, gap `0.21–0.30 in`) | Horiz: `0.061–0.35 in`<br>Vert: `0.50–0.62 in` | Used for market-share / segment breakdowns across countries, brands, or specialties; paired with a single shared legend column (`w=0.868 in` or `0.658 in` borderless table) rather than per-chart legends. |

---

## 2. Native Charts (`236` Charts Extracted)

Every native chart across all 10 decks was inspected via its `ppt/charts/chart*.xml` part. Notably, **all 236 charts are single-plot charts (`0` multi-chart native combo XMLs)**, and **236/236 charts omit `<c:legend>` (`NO_LEGEND`)**, relying instead on direct data labels, adjacent color-coded legend tables (`w=0.658–0.868 in`), or custom shape badges. All 10 decks contain hidden `0.002 × 0.002 in` OLE anchors (`http://schemas.openxmlformats.org/presentationml/2006/ole`), indicating **think-cell** is the primary chart authoring tool.

### Chart Type Distribution & Geometry Parameters

| Chart Type (`c:*Chart`) | Count | Share | `grouping` / `barDir` | `gapWidth` | `overlap` | `holeSize` |
| :--- | :---: | :---: | :--- | :--- | :--- | :--- |
| **Stacked Column** (`barChart`) | 167 | 70.8% | `stacked` / `col` | `80` (166×), `150` (1×) | `100` (167×) | — |
| **Stacked Bar (Horizontal)** (`barChart`) | 22 | 9.3% | `stacked` / `bar` | `80` (14×), `60` (6×), `20` (1×), `0` (1×) | `100` (22×) | — |
| **Doughnut** (`doughnutChart`) | 21 | 8.9% | — | — | — | `65` (10×), `64` (8×), `50` (3×) |
| **Line** (`lineChart`) | 15 | 6.4% | `standard` | — | — | — |
| **Bubble** (`bubbleChart`) | 9 | 3.8% | — | — | — | — |
| **Pie** (`pieChart`) | 2 | 0.8% | — | — | — | — |
| **Native Combo** | 0 | 0.0% | *(Built via stacked bar + floating CAGR/total badges or secondary shapes)* | — | — | — |

### Exact Series Color Palettes

1. **Primary 2-Series & 3-Series Standard:**
   - 1-series: `#00A3E0` (IQVIA Cyan) or `#005587` (Deep Blue)
   - 2-series: `['#005587', '#00A3E0']` or `['#00A3E0', '#005587']` (horizontal bars); `['#00A3E0', '#005587']` (lines)
   - 3-series: `['#005587', '#008F86', '#00A3E0']` (Era B 2026) or `['#43B02A', '#005587', '#00A3E0']` (Era A 2024)
2. **Multi-Series Stacked Column Palette (4–7 series, bottom-to-top or top-to-bottom):**
   - **Era B (`V4.0.0`, 2026):** `['#C0C0C0' (Others), '#027223', '#43B02A', '#008F86', '#00BFB3', '#005587', '#00A3E0']` (plus `#4C6C9C` / `#6F8DB9` steel-blue tints when extending to 8–9 series)
   - **Era A (`V3.0.0`, 2024):** `['#F0B323' (Amber), '#00BFB3', '#027123', '#43B02A', '#005587', '#00A3E0']` (and `#6F8DB9` for 7th series)
   - **Others / Neutral Base:** `#C0C0C0` (Light Silver) or `#C3CFE1` / `#D6D7D9` (inactive doughnut/bubble slice)
   - **Alert / Highlight Slice:** `#C30C3E` (Crimson, `COPY_IOC` S07/S41)
3. **Doughnut / Pie `dPt` Slice Palettes:**
   - Dual-metric KPI doughnut (`IOC Module 1` S11, `holeSize=64`): `['#00A3E0', '#C3CFE1']` and `['#43B02A', '#C3CFE1']`
   - 2-slice share doughnut (`Anti-allergy` S05/S29, `holeSize=50`): `['#00BFB3', '#008F86']`
   - 2–3 slice corporate doughnut/pie (`IOC Module 1` S39–S89, `Rezurock` S18): `['#00A3E0', '#005587']` or `['#00A3E0', '#005587', '#43B02A']`
4. **Line Chart Series Styling (`15` charts, `31` series):**
   - Stroke weight: **`1.5 pt`** (`19,050 EMU`) across all observed line series, `prstDash="solid"`
   - Markers: `symbol="none"` (clean consulting trendlines without marker clutter)
   - Series colors: `#00A3E0`, `#005587`, `#43B02A`
5. **Bubble Chart Styling (`9` charts, `20` series):**
   - Series fill: `#007AA8` (Brand Diagnosis, 6 charts), `#005587` & `#6F8DB9` (Statins S09), or 6-color brand palette `['#00A3E0', '#005587', '#F0B323', '#027123', '#00BFB3', '#43B02A']` + `#00BFB3`/`#D6D7D9` (Statins S47)
   - Bubble border: **`1.0 pt` `#2B3A42`**

### Axes, Gridlines, Data Labels & Legends

- **Axes & Baseline Rules:**
  - `catAx` (bottom or left): Visible (`delete=0`), **`0.75 pt` solid line in `#2B3A42`** (185/195 occurrences; `#D8E2EC` in 6 occurrences).
  - `valAx` (222 nodes total): **Visually hidden in 188/222 cases** on stacked column/bar charts (`60` with `delete="1"`, plus `128` with `delete="0"`, `tickLblPos="none"`, and `<a:ln><a:noFill/></a:ln>`) because values are shown via direct data labels; the remaining `34/222` render a visible `0.75 pt` `#2B3A42` axis line (`27` with `tickLblPos="none"` and `7` with `tickLblPos="nextTo"`, primarily bubble/line charts).
  - Axis tick font: `+mn-lt` (`Arial` / `Noto Sans`) **`10–11 pt`**, bold on category/bubble axes, color `#2B3A42`.
  - Number format (`valAx`): `General` (214×) or `#,##0;"-"#,##0` (6×) or `#,##0"%";"-"#,##0"%"` (2×).
- **Gridlines:**
  - Omitted or `noFill` (`grid_ln=none`) in virtually all bar/column charts (`187 catAx` / `162 valAx` have empty `<c:majorGridlines><c:spPr><a:ln><a:noFill/>` or no visible stroke), keeping chart plots crisp and uncluttered.
- **Data Label Rules:**
  - Chart-level `<c:dLbls>` has `showVal=0` in 230/236 charts, while **individual `<c:dLbl>` nodes** enable labels per data point:
    - Position: `dLblPos="ctr"` (1,037/1,044 individual `dLbl`s) — centered inside stacked bar segments.
    - Font & Size: `+mn-lt` (`Arial` / `Noto Sans`), **`8 pt`** (613×), **`10 pt`** (357×), **`12 pt`** (65×); bold (`b="1"`) on 10–12 pt labels.
    - Color: `#FFFFFF` (`scheme:bg1`) on dark/saturated bars (`#005587`, `#008F86`, `#00A3E0`, `#027223`) and `#2B3A42` (`scheme:tx1`) on light bars or external totals.
    - Custom stacked-bar label format in `COPY_IOC` (`S20–S25`): `Noto Sans 11 pt Bold #FFFFFF`, `numFmt="#,##0;;\"\""` (suppresses zero-value segment labels!).
- **Legend Placement:**
  - Native `<c:legend>` is omitted (`NO_LEGEND` in 236/236 charts). Instead, IQVIA charts place a **borderless color-keyed table** (`w=0.658–0.868 in`, `12 pt Arial/Noto Sans`, colored text matching series bottom-to-top) immediately beside the stacked bar, or a horizontal pill strip above/below the plot area.

---

## 3. Tables & Comparison Matrices (`303` Tables Extracted)

### Base Style vs. Explicit `tcPr` Overrides

- **Dominant Base Style:** `Medium Style 2 - Accent 1` (`{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}`) on **241 / 303 tables (79.5%)**, followed by explicit no-style (`None`, 30×) and `{2D5ABB26-0587-4C30-8999-92F81FD0307C}` (No Style, Table Grid, 10×). `firstRow="1"` and `bandRow="1"` are commonly enabled on `Medium Style 2 - Accent 1`.
- **Important OOXML Caveat:** In `Medium Style 2 - Accent 1`, `wholeTbl` defaults to `accent1` tint 20% (`#C6EFFF` / `#CCECF9`) and `band1H` to `accent1` tint 40%, with `1.0 pt` `#FFFFFF` borders. Consultants override cell fills and borders explicitly in `a:tcPr` to produce the clean consulting styles below.

### Standard Table Visual Specification

| Property | Primary Consulting Matrix (`V4.0.0` & `V3.0.0`) | Light-Tint Header / Analytical Grid | Borderless Legend / Layout Grid |
| :--- | :--- | :--- | :--- |
| **Header Row Fill** | **`#005587`** (205 cells) or **`#00A3E0`** (128 cells); `#140B42` for super-headers | **`#C6EFFF`** (85), **`#DEE2E3`** (67), **`#E7F0F9`** (44), **`#D7F4D0`** (32), **`#F2F2F2`** (18) | `noFill` / `#FFFFFF` |
| **Header Text** | **`#FFFFFF`**, `11–14 pt` (`12 pt` modal, 449×; `14 pt`, 205×; `11 pt`, 163×), Bold, `ctr`/`ctr` (or col 0 `l`/`ctr`) | **`#2B3A42` / `#161D21` / `#140B42`**, `11–12 pt` Bold, `ctr`/`ctr` | `#00A3E0` / `#005587` / `#43B02A` colored text (`12 pt`) |
| **Body Row Fills** | Alternating **`#FFFFFF`** / **`#F2F2F2`** (429×) or `#F3F3F3` / `#F5F5F5`; Ice-blue tints **`#E1EEF9`** (88×), **`#CBE0F3`** (60×), **`#E7F0F9`** (42×) for highlighted/total rows | `#FFFFFF` / `none` with semantic highlight fills: **`#D7F4D0`** (green pass, 157×), **`#FCF0D3`** (amber highlight), **`#FFCCCC`** (red alert), **`#B6FFFA`** (teal highlight) | `none` |
| **Body Text** | **`#2B3A42`** or `#000000` (and `#140B42` in `V4.0.0`), **`10–12 pt`** (`12 pt` modal 1,788×; `14 pt` 706×; `11 pt` 691×; `10 pt` 482×) | `#2B3A42` / `#000000`, `10–12 pt` | `#2B3A42` |
| **Grid Borders** | **`1.0 pt` `#CED9DF`** (4,610 edges — modal IQVIA internal grid!) + **`1.0 pt` `#2B3A42`** outer/top/bottom rules (1,654 edges); or **`0.75 pt` `#BFD4E1`** + `#FFFFFF` header dividers (`COPY_IOC`); or **`0.5 pt` `#E6E6E6`** (`Benchmarking_Phase 2`, `IOC Module 1`) | `1.0 pt` `#DBDBDB` / `#A6A6A6` / `#D9D9D9` or `#8DE0FF` (cyan gridlines in `Sanofi RSV` S12/S21) | `lnL`/`lnR`/`lnT`/`lnB` = `noFill` (or `1.0 pt` `#BFBFBF` vertical column dividers only in `1x3` layout tables) |
| **Alignment** | Col 0 (metric/row label): **`l` (left)** horizontal, **`ctr` (middle)** vertical.<br>Data cols 1..N: **`ctr` (center)** horizontal, **`ctr` (middle)** vertical. | Same (`l`/`ctr` for labels, `ctr`/`ctr` for values) | `l`/top (layout grids) or `ctr`/`ctr` (legend tables) |
| **Cell Padding (`marL`, `marR`, `marT`, `marB`)** | Tight consulting preset: `marL=0.007 in, marR=0.007 in, marT=0.007 in, marB=0.000 in` (`~0.5 pt`, 1,846 cells) or `0.010 in` (433 cells).<br>Standard breathing preset: `marL=0.050–0.060 in, marR=0.050–0.060 in, marT=0.010–0.015 in, marB=0.010–0.015 in` (606 cells).<br>Wide prose preset: `marL=0.097–0.130 in` (`Benchmarking` / `COPY_IOC`). | Same | `0.000 in` (legend) or `0.050 in` (1×3 layout grid) |

---

## 4. Consulting Visual Idioms

### A. Callout & Takeaway Boxes
1. **Amber Callout Speech/Note Box (`wedgeRoundRectCallout` / `wedgeRectCallout`):**
   - Dominant in `Anti-allergy` (21×), `Brand Diagnosis` (11×), `IOC Module 1` (33×), and `Rezurock` (30×):
   - Fills: **`#FCF0D3`** (warm amber tint, 46+ instances), **`#FEFEDA`** (pale yellow, 33×), **`#FFFFCC`** (7×), **`#C6EFFF`** (pale cyan, 2× with `#005587` `1.5 pt` border).
   - Borders: Usually `noLine` (`none`), or `1.0 pt` `#F0B323` (`Rezurock` S12–S14).
   - Typography: `11–12 pt` (`#181818` / `#2B3A42`), bold lead-in phrase followed by regular insight text.
2. **Neutral / Ice-Blue Bottom Takeaway Strip:**
   - Full-width banner across bottom of slide (`x=0.420, y=5.969–6.065, w=12.147–12.400, h=0.685–1.000 in`):
   - `rect` or `roundRect` (`adj=4795–6503`), fill **`#F2F2F2`**, **`#E1EEF9`**, or **`#C6EFFF`**, no border (or `1.5 pt` `#0079A7`).
3. **Outlined Insight Card (`roundRect`):**
   - Used in `COPY_IOC` and `Output_Met XL`: fill `#FFFFFF` or `#F2F2F2` with **`1.5 pt` `#00A3E0` border** (`42` instances) or `1.0 pt` `#00A3E0` (`9` instances), `adj=14000–16667` (`~0.08–0.12 in` corner radius).
4. **Attention Highlight Frame (Red/Green Callout Box):**
   - Transparent `rect` (`noFill`) with **`1.5–2.25 pt` `#FF0000` / `#C00000`** (gap/focus highlight) or **`1.5 pt` `#43B02A`** (win highlight) placed around a specific column or row (`Anti-allergy` S02/S10, `Benchmarking_Phase 2` S02, `Output_Met XL` S09/S11).

### B. KPI Stat Strips & Arc-Ring Gauges
1. **Hero KPI Number + Label Cards (`COPY_IOC` S11, S13, S33–S35):**
   - Hero metric size: **`28–34 pt` Bold** (`~2,220`, `112%`, `14`, `166`, `332`) in **`#005587`**, **`#008F86`**, **`#140B42`**, or **`#2B3A42`**, paired with `11–14 pt` unit/label inline or immediately below.
   - Multi-card horizontal KPI strip (`COPY_IOC` S11): 4 boxes across `w=12.400 in` (`w=2.78–2.98 in` each, gap `0.20–0.48 in`), positioned at `y=1.78–2.44 in` above detailed rows.
   - Numbered KPI circles (`COPY_IOC` S33–S35): `32 pt` Bold colored numeral (`#008F86`, `#140B42`, `#005587`, `#105453`) inside `#FFFFFF` container.
2. **KPI Arc-Ring / Progress Gauges (`IOC Module 1` S07–S09; `Benchmarking_Phase 2` S10):**
   - Background ring: `ellipse` (`3.027–3.500 in` diameter), `noFill` (or `#FFFFFF` fill), **`6.0 pt` `#CED9DF`** stroke (or `#00A3E0` / `#005587` / `#43B02A`).
   - Foreground progress arc: `arc` (`3.027–3.239 in` diameter), `noFill`, **`6.0 pt` `#0DEFC3`** (`Benchmarking_Phase 2` S10) or **`24.0 pt` `#00A3E0` / `#00CCFF` / `#0DEFC3`** (`IOC Module 1` S07–S08), paired with a `#F2F2F2` summary card (`3.436 × 0.885 in`, `12–14 pt`) beneath each gauge.

### C. Harvey Balls, Status Dots & RAG Badges
1. **Harvey Balls (`ellipse` + `arc` overlay, `Brand Diagnosis` S06, `IOC Module 1` S23, `Output_Statins` S15):**
   - Constructed by pairing an empty/outlined base `ellipse` (`noFill`, `0.75–1.0 pt` `#2B3A42` or `#364D6E` stroke) with an identically positioned `arc` (`#2B3A42`, `#6F8DB9`, `#43B02A`, `#00A3E0`, or `#4C6C9C` fill + `#2B3A42` stroke).
   - Standard diameters: **`0.205 in`** (compact table cells), **`0.299 in`** (medium), **`0.361–0.451 in`** (large matrix cells).
   - Exact OOXML `arc` angle adjustments (`adj1`, `adj2` in 60,000ths of a degree, starting at 12 o'clock = `16200000` / `270°`):
     - **0% (Empty):** base `ellipse` only (`noFill`)
     - **25% (Quarter):** `adj1=16200000`, `adj2=0`
     - **50% (Half):** `adj1=16200000`, `adj2=5400000`
     - **75% (Three-Quarter):** `adj1=16200000`, `adj2=10800000`
     - **100% (Full):** filled `ellipse` (`#2B3A42` or `#43B02A`)
     - *(Fine increments also observed: `adj2=2700000` [37.5%], `8100000` [62.5%], `13500000` [87.5%], `18900000` [12.5%])*
2. **RAG Badges, Status Dots & Trend Indicators:**
   - **RAG Status Pills / Mini-Rects:** `0.19–0.32 × 0.12–0.30 in` `rect` or `0.20–0.47 in` `ellipse` in Green (`#43B02A`, `#027123`, `#027223`), Amber (`#F0B323`), and Red (`#DA291C`, `#C00000`).
   - **Trend Arrows / Triangles:** `0.28 × 0.22 in` `triangle` in `#43B02A` (up/favorable), or unicode `↑` / `↑↑` in footer legends (`Output_Statins` S04).
   - **Cell-level RAG Text/Fills:** `#027123` (green text), `#FF0000` (red text), `#C17020` (amber text), or cell fills `#D7F4D0` (green), `#FCF0D3` (amber), `#FFCCCC` (red).

### D. Chevrons & Process Arrows
1. **Workstream / Module Chevrons (`homePlate` + `chevron` chain):**
   - **Top Module Tracker Bar** (`Anti-allergy` S02, `Benchmarking_Phase 2` S02–S03, `IOC Module 1` S02, `Sanofi RSV` S03):
     - `y=1.20–1.47 in, h=0.489–0.803 in`, spanning `x=0.39–0.86 in` to `12.95–13.10 in`.
     - Geometry: First step `homePlate`, middle steps `chevron`, optional final rounded cap `roundRect`.
     - Fills: `#00A3E0` → `#005587` → `#43B02A` → `#00BFB3`, with `2.25 pt` `#FFFFFF` separator stroke (or seamless `noLine`); text **`12 pt` Bold `#FFFFFF`**.
   - **Body Process / Phase Chevrons** (`Output_Met XL` S04, `Output_Statins` S05, `Sanofi RSV` S06):
     - `h=0.694–0.827 in`, either solid IQVIA fills (`#00A3E0`, `#005587`, `#00BFB3`, `#43B02A`) with `12–14 pt` Bold `#FFFFFF`, or white `#FFFFFF` with `1.0 pt` `#2B3A42` border and `14–16 pt` Bold `#00A3E0` text (`Output_Statins` S05).
2. **Directional & Flow Connectors:**
   - `downArrow` (`0.233–0.537 × 0.303–0.860 in`, `#005587`), `rightArrow` (`0.244–1.103 × 0.206–0.349 in`, `#005587` or `#FFFFFF`), `leftRightArrow` (`0.915 × 0.170 in`, `#005587` / `#43B02A`), `stripedRightArrow` (`1.460 × 0.519 in`, `#005587`).
   - Tiny inline chevron separators (`0.092–0.175 × 0.125–0.294 in`, `#005587`).

### E. Icons, Vector Badges & Numbered Circles
- **SVG Icons (`a16:svgBlip`):** Embedded at **`0.50 × 0.50 in`**, **`0.63–0.70 × 0.63–0.70 in`**, and **`0.86–0.94 × 0.86–0.94 in`** (often placed inside or beside `#FFFFFF` / `#F2F2F2` circles or pill headers).
- **Numbered Step Circles (`ellipse`):**
  - Compact step badges: **`0.236 in`**, **`0.330–0.400 in`** (`#00A3E0`, `#005587`, `#43B02A`, `#008F86`, `#00BFB3` fill with `12 pt` Bold `#FFFFFF` digit; or `#FFFFFF` fill with `#005587` border).
  - Large numbered badges: **`0.597–0.675 in`** (`#FFFFFF` fill with `#CACED0` border and `01`/`02`/`03` text, or `#00A3E0`/`#005587` fill with `A`/`B`).
- **Overlapping Venn / Concentric Ring Diagrams (`Brand Diagnosis` S02, `IOC Module 1` S06/S09, `Rezurock` S04, `Anti-allergy` S12):**
  - Outer circle `3.500 × 3.500 in` (`#005587`, `#140B42`, `#00A3E0`), inner circle `3.000 × 3.000 in` (`#F2F2F2`, `2.25 pt` `#FFFFFF` border), overlaid with curved `custGeom` ribbon (`3.951 × 1.950 in`, `#FFFFFF` fill, `3.0 pt` border matching outer circle).

---

## 5. Footer, Header & Chrome Conventions

### Header & Title Zone
- **Action Title (`ph type="title"`):**
  - Coordinates: **`x=0.421 in, y=0.322 in, w=12.400 in, h=0.840 in`** (occasionally widened slightly to `w=12.491–12.661 in` on custom slides, or shifted to `y=0.262 in, h=0.878 in` in `COPY_IOC`).
  - Typography: Template placeholder prompt specifies `28 pt Bold`, but **across all 10 decks consultants overwhelmingly standardize action titles to `24 pt`** (`22–24 pt` range; `Noto Sans` in `V4.0.0`, `Arial` in `V2.0.1`/`V3.0.0`), color `#2B3A42` / `#181818` / `#000000` (with occasional bold/cyan `#00A3E0` keyword emphasis in `COPY_IOC` and `Output_Statins`).
- **Subhead (`ph idx="16"`):**
  - Coordinates: **`x=0.421 in, y=1.183 in, w=12.400 in, h=0.440 in`**.
  - Typography: Placeholder default `20 pt Italic`; in practice `12–16 pt Bold` (`#2B3A42`, `#181818`, `#005587`, `#00A3E0`) or styled as a full-width dark-blue/gray banner (`h=0.460 in`, `#005587` fill, `#FFFFFF` text).
- **Top-Right Section / Module Pill (`x=10.575–11.858 in` to `13.333 in`, `y=0.000 in`):**
  - Flush top-right edge tag present across both eras (`Anti-allergy` 11×, `COPY_IOC` 4×, `Rezurock` 13×, `Sanofi_Market Access` 15×, `Sanofi_GTM Strategy RSV` 55×):
  - `V4.0.0`: `w=1.764–2.758 in, h=0.249–0.257 in`, fill `#00A3E0`, `#005587`, or `#6D8EA0`, text `10–12 pt` Bold `#FFFFFF`.
  - `V3.0.0` / `V2.0.1`: `w=1.476–2.346 in, h=0.296–0.345 in`, fill `#00A3E0`, text `9–14 pt` Bold `#FFFFFF` (`Module 1`, `Agenda`, `[Section Name]`).
- **Header Dividers:**
  - **Omitted by default** in `V2.0.1`, `V3.0.0`, and `V4.0.0` master layouts (unlike legacy consulting templates). When added manually (`Sanofi_Market Access`, `Sanofi_GTM Strategy RSV`, `Benchmarking_Phase 2`), rendered as a horizontal line at `y=1.467–1.553 in, x=0.421–0.767 in, w=11.578–12.400 in`, `1.0 pt` `#2B3A42` or `3.0 pt` `#CACED0`.
- **Top-Left Corner Square Accent (`Sanofi RSV`, `Output_Met XL`):**
  - Occasional `0.174 × 0.174 in` `#005587` square anchored at `(0.000, 0.000)` on `V2.0.1`/`V3.0.0` slides.

### Footer Zone (`y=6.986` to `7.384 in`)
Every standard content layout (`Title Only - IQVIA`, `Title and Content - IQVIA`, `Two Column - IQVIA`, `Three Column - IQVIA`, etc.) locks three chrome elements into the bottom band:

1. **Footer / Presentation Title / Source Citation (`ph type="ftr" idx="3"`):**
   - Coordinates: **`x=0.421 in, y=6.986 in, w=10.155 in, h=0.370 in`** (master `10.160 in`).
   - Font: **`8.0 pt`** (`7.5–8.0 pt` observed; `Arial Narrow` in `V3.0.0`/`V2.0.1`, `Noto Sans` in `V4.0.0`), color `tx1` (`#2B3A42`).
   - Text Convention: `<Project / Client Title> | <Phase / Deliverable> | <Month Year>` (e.g., `[Client] [Market] Assessment | Phase 1 | July 2026`).
   - **Source & Footnote Convention:** Consultants either prepend `Source: ... | Notes: ...` directly inside the `ftr` zone (`x=0.404–0.421 in, y=6.986–7.144 in, 8 pt`), or place a compact `8 pt` footnote box to the right/above (`x=5.697–5.854 in, y=6.985–7.153 in`). No standalone `"IQVIA Confidential"` boilerplate line was found in the footer of these 10 decks (`1` capability reference on `Sanofi_Market Access` S36 only).
2. **IQVIA SVG Logo (`p:pic` with `svgBlip`):**
   - Coordinates: **`x=11.348 in, y=7.148 in, w=1.250 in, h=0.236 in`** (`x2=12.598 in, y2=7.384 in`) — identical across all 10 decks and all 3 template versions (`V2.0.1`, `V3.0.0`, `V4.0.0`).
3. **Slide Number (`‹#›` field inside layout `p:sp`, bottom-right):**
   - Coordinates: **`x=12.821 in, y=7.157 in, w=0.386 in, h=0.194 in`** (`x2=13.207 in, y2=7.351 in`).
   - Typography: **`8.0 pt`**, color **`#959CA0`** (Muted Gray), `+mj-lt` (`Noto Sans` in `V4.0.0`; inherited `Arial` in `V3.0.0`/`V2.0.1`).
