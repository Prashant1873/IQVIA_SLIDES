# Phase 1 OOXML & PDF Corpus Forensics Metrics

> Generated empirically from `Past Projects/` via `extract_corpus.py` (Python stdlib `zipfile` + `xml.etree.ElementTree` + `zlib`).

- **Total Files Analyzed:** 15 (14 `.pptx` + 1 `.pdf`)
- **Total Slides / Pages:** 714 (622 `.pptx` slides + 92 `.pdf` pages)
- **Template Eras Identified:** 2 distinct IQVIA theme families (`IQVIA Master Brand` vs `IQVIA_2026`)

## 1. Slide Dimensions & Deck Inventory (All 15 Files)

Every single deck in the corpus (all 14 `.pptx` files and the 1 `.pdf` file) uses **16:9 widescreen `13.333 x 7.500 in`** (`12192000 x 6858000` EMUs / `33.867 x 19.050 cm` / `960 x 540 pt` in PDF). No `10x5.625`, `10x7.5`, or custom dimensions exist in the corpus.

| # | File | Type | Slides / Pages | Hidden | Dimensions (EMU / pt) | Inches (W x H) | cm (W x H) | Aspect | Masters | Layouts | Themes | Theme Family |
|---:|---|---|---:|---:|---|---|---|---|---:|---:|---:|---|
| 1 | `Ajanta Brand Strategy/Output_Met XL Growth Strategy_22Oct24_vF 2.pptx` | PPTX | 51 | 3 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 1 | 32 | 3 | IQVIA Master Brand (Arial) |
| 2 | `Ajanta Brand Strategy/Output_Statins Portfolio Strategy_22Oct24_vF 1.pptx` | PPTX | 51 | 2 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 1 | 31 | 3 | IQVIA Master Brand (Arial) |
| 3 | `Anti-allergy market assessment_20072026 (1).pptx` | PPTX | 42 | 19 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 2 | 103 | 4 | IQVIA_2026 (Noto Sans) |
| 4 | `Bayer_Allergy market assessment approach_1105_vF 1 (1).pptx` | PPTX | 32 | 0 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 1 | 39 | 3 | IQVIA_2026 (Noto Sans) |
| 5 | `Benchmarking_Phase 2_IQVIA_KO_06102026.pptx` | PPTX | 12 | 3 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 1 | 35 | 3 | IQVIA_2026 (Noto Sans) |
| 6 | `Brand Diagnosis_Anti-allergy market assessment_vP.pptx` | PPTX | 37 | 0 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 1 | 35 | 3 | IQVIA_2026 (Noto Sans) |
| 7 | `COPY_IOC Meeting_08122026_v0.1.pptx` | PPTX | 41 | 14 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 1 | 36 | 3 | IQVIA_2026 (Noto Sans) |
| 8 | `IOC Meeting_Module 1_DRL Competitor Benchmarking_08092026.pptx` | PPTX | 108 | 13 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 1 | 35 | 3 | IQVIA_2026 (Noto Sans) |
| 9 | `Sanofi Haemophilia/2809_IQVIA Proposal_Sanofi Hemophilia Landscape_vF.pptx` | PPTX | 17 | 0 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 1 | 31 | 3 | IQVIA Master Brand (Arial) |
| 10 | `Sanofi Market Access/Market Access_Public Market Landscape_Framework_06May2025_STC.pptx` | PPTX | 72 | 0 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 2 | 70 | 4 | IQVIA Master Brand (Arial) |
| 11 | `Sanofi Market Access/Rezurock_BMT Landscape & PMR Insights_Day2_07May2025_STC 2.pptx` | PPTX | 48 | 0 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 3 | 104 | 5 | IQVIA Master Brand (Arial) |
| 12 | `Sanofi Market Access/Sanofi_Market Access Strategy_2103_v0.3.pptx` | PPTX | 37 | 0 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 3 | 108 | 5 | IQVIA Master Brand (Arial) |
| 13 | `Sanofi RSV/Sanofi_GTM Strategy RSV Vaccines_0511_STC 1.pptx` | PPTX | 68 | 0 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 1 | 32 | 3 | IQVIA Master Brand (Arial) |
| 14 | `Sanofi RSV/Sanofi_GTM Strategy RSV Vaccines_Approach_07 08 2024 1.pptx` | PPTX | 6 | 0 | `12192000 x 6858000` | 13.333 x 7.5 | 33.867 x 19.05 | 16:9 | 1 | 31 | 3 | IQVIA Master Brand (Arial) |
| 15 | `Sanofi Haemophilia/Fitusiran Strategy_Master Deck_vSTC.pdf` | PDF | 92 | - | `960 x 540 pt` | 13.333 x 7.5 | 33.866 x 19.05 | 16:9 | - | - | - | PDF Export (Arial/Calibri, 2025-01) |

## 2. Theme Color Schemes & Cross-Era Differences

The 14 `.pptx` decks cleanly partition into **two empirical IQVIA template eras**:

1. **`IQVIA Master Brand` (8 decks, 2024–2025):** Uses `Arial` for both `majorFont` and `minorFont`, `dk2 = #606B71` (cool slate), `accent3 = #43B02A` (green), `accent4 = #027123` (dark green), `accent5 = #00BFB3` (teal), `accent6 = #F0B323` (amber/gold).
2. **`IQVIA_2026` (6 decks, 2026 refresh):** Switches `majorFont` and `minorFont` to `Noto Sans`, changes `dk2` to `#140B42` (deep IQVIA navy/indigo), promotes teal (`#00BFB3`) to `accent3`, adds dark teal `#008F86` as `accent4`, shifts green `#43B02A` to `accent5` and dark green `#027223` to `accent6` (dropping `#F0B323` from the theme accent slots).

| Era / Theme (`clrScheme`) | Scope | Decks | Major / Minor Font | `dk1` | `lt1` | `dk2` | `lt2` | `accent1` | `accent2` | `accent3` | `accent4` | `accent5` | `accent6` | `hlink` | `folHlink` |
|---|---|---:|---|---|---|---|---|---|---|---|---|---|---|---|---|
| **IQVIA Master Brand** | Slide Master | 8 | `Arial` / `Arial` | `#2B3A42` | `#FFFFFF` | `#606B71` | `#F3F3F3` | `#00A3E0` | `#005587` | `#43B02A` | `#027123` | `#00BFB3` | `#F0B323` | `#00A3E0` | `#005587` |
| **IQVIA_2026** | Slide Master | 6 | `Noto Sans` / `Noto Sans` | `#2B3A42` | `#FFFFFF` | `#140B42` | `#F3F3F3` | `#00A3E0` | `#005587` | `#00BFB3` | `#008F86` | `#43B02A` | `#027223` | `#00A3E0` | `#005587` |
| **IQVIA** | Notes/Handout Master | 14 | `Arial` / `Arial` | `#2B3A42` | `#FFFFFF` | `#005587` | `#00A3E0` | `#FE8A12` | `#43B02A` | `#027223` | `#00C7B1` | `#FFD100` | `#3F5765` | `#2B3A42` | `#005587` |

### 2a. Frequency Ranking of Explicit Hex RGB (`<a:srgbClr>`) Across Shapes & Charts (14 PPTX)

| Rank | Explicit Fill Hex (`srgbClr`) | Count | Explicit Stroke Hex | Count | Explicit Text Hex | Count |
|---:|---|---:|---|---:|---|---:|
| 1 | `#F2F2F2` | 433 | `#E6E6E6` | 772 | `#000000` | 4176 |
| 2 | `#E7F0F9` | 280 | `#000000` | 741 | `#2B3A42` | 819 |
| 3 | `#C0C0C0` | 215 | `#BFD4E1` | 650 | `#FFFFFF` | 424 |
| 4 | `#FFFFFF` | 169 | `#FF0000` | 259 | `#140B42` | 203 |
| 5 | `#E1EEF9` | 157 | `#FFFFFF` | 226 | `#2B3942` | 162 |
| 6 | `#00A3E0` | 146 | `#2B3A42` | 206 | `#005587` | 157 |
| 7 | `#005587` | 138 | `#C00000` | 89 | `#FF0000` | 109 |
| 8 | `#FFE8D0` | 127 | `#00A3E0` | 83 | `#3F4A5A` | 91 |
| 9 | `#CBE0F3` | 125 | `#CACED0` | 75 | `#C00000` | 66 |
| 10 | `#F5F5F5` | 118 | `#F2F2F2` | 68 | `#14213D` | 59 |
| 11 | `#F3F6FA` | 83 | `#364D6E` | 44 | `#606B71` | 56 |
| 12 | `#56A3C5` | 80 | `#262626` | 34 | `#00A3E0` | 49 |
| 13 | `#4C6C9C` | 75 | `#808080` | 30 | `#00B050` | 43 |
| 14 | `#D7F4D0` | 63 | `#00B050` | 29 | `#333333` | 31 |
| 15 | `#CFE3F4` | 58 | `#005587` | 28 | `#F7F6F2` | 31 |
| 16 | `#6F8DB9` | 50 | `#DDDAD1` | 16 | `#008F86` | 24 |
| 17 | `#E0EDF8` | 50 | `#C30C3E` | 13 | `#005486` | 19 |
| 18 | `#F4F4F4` | 41 | `#0DEFC3` | 12 | `#00A2DF` | 19 |
| 19 | `#FEFEDA` | 40 | `#002060` | 9 | `#F3F3F3` | 17 |
| 20 | `#FCF0D3` | 37 | `#9BA9BF` | 8 | `#3F5765` | 15 |

### 2b. Theme Scheme Color (`<a:schemeClr>`) Usage & Resolved Hex (14 PPTX)

| Rank | Scheme Fill (`slot->resolved`) | Count | Scheme Stroke (`slot->resolved`) | Count | Scheme Text (`slot->resolved`) | Count |
|---:|---|---:|---|---:|---|---:|
| 1 | `accent2->005587` | 1205 | `tx1->CED9DF` | 6135 | `tx1->2B3A42` | 3993 |
| 2 | `accent1->00A3E0` | 1189 | `tx1->2B3A42` | 4944 | `bg1->FFFFFF` | 2409 |
| 3 | `bg1->F2F2F2` | 980 | `bg2->DBDBDB` | 2194 | `bg2->181818` | 902 |
| 4 | `bg1->FFFFFF` | 572 | `bg1->FFFFFF` | 1465 | `dk1->2B3A42` | 421 |
| 5 | `accent1->C6EFFF` | 407 | `bg1->A6A6A6` | 1381 | `accent1->00A3E0` | 410 |
| 6 | `accent3->00BFB3` | 302 | `bg1->808080` | 1246 | `accent2->005587` | 382 |
| 7 | `tx1->CED9DF` | 292 | `bg1->D9D9D9` | 649 | `tx1->161D21` | 243 |
| 8 | `accent4->008F86` | 279 | `bg1->F2F2F2` | 549 | `tx2->606B71` | 114 |
| 9 | `accent3->43B02A` | 271 | `accent1->00A3E0` | 524 | `accent5->00BFB3` | 73 |
| 10 | `accent5->43B02A` | 264 | `bg2->181818` | 478 | `bg1->BFBFBF` | 73 |
| 11 | `accent3->D7F4D0` | 256 | `tx1->161D21` | 344 | `accent3->43B02A` | 59 |
| 12 | `bg2->F3F3F3` | 181 | `bg1->BFBFBF` | 322 | `accent4->027123` | 51 |
| 13 | `accent5->00BFB3` | 176 | `bg2->3D3D3D` | 314 | `tx2->140B42` | 42 |
| 14 | `accent4->027123` | 154 | `accent2->005587` | 280 | `accent4->008F86` | 32 |
| 15 | `accent6->FCF0D3` | 118 | `accent4->027123` | 241 | `bg2->F3F3F3` | 18 |

### 2c. Chart Series & Explicit Chart Colors (14 PPTX)

| Rank | Chart Explicit `srgbClr` | Count | Chart `schemeClr->resolved` | Count |
|---:|---|---:|---|---:|
| 1 | `#C0C0C0` | 174 | `accent1->00A3E0` | 456 |
| 2 | `#4C6C9C` | 48 | `accent2->005587` | 344 |
| 3 | `#007AA8` | 33 | `accent3->00BFB3` | 196 |
| 4 | `#6F8DB9` | 18 | `accent4->008F86` | 181 |
| 5 | `#FFFFFF` | 18 | `accent5->43B02A` | 139 |
| 6 | `#C3CFE1` | 14 | `accent3->43B02A` | 112 |
| 7 | `#005587` | 12 | `accent4->027123` | 54 |
| 8 | `#008F86` | 12 | `accent6->027223` | 48 |
| 9 | `#00A3E0` | 12 | `accent5->00BFB3` | 40 |
| 10 | `#9DB1CF` | 10 | `accent6->F0B323` | 26 |
| 11 | `#DFE5EF` | 8 | `accent1->C6EFFF` | 3 |
| 12 | `#C30C3E` | 4 | `hlink->00A3E0` | 2 |
| 13 | `#D6D7D9` | 2 | - | - |
| 14 | `#CED9DF` | 2 | - | - |
| 15 | `#008876` | 2 | - | - |

## 3. Typography: Font Families, Weights & Exact Font Sizes by Vertical Zone

### 3a. Overall Resolved Font Families & Weights (All 14 PPTX Text Runs)

| Resolved Font Family | Run Count | Weight | Run Count |
|---|---:|---|---:|
| `Arial` | 11249 | `regular` | 11803 |
| `Noto Sans` | 9524 | `bold` | 7887 |
| `Arial Narrow` | 389 | `italic` | 1066 |
| `Aptos Narrow` | 334 | `bold_italic` | 1007 |
| `Calibri` | 105 | - | - |
| `Arial MT` | 102 | - | - |
| `Noto Sans Light` | 38 | - | - |
| `Verdana` | 9 | - | - |
| `Noto Sans (Body)` | 5 | - | - |
| `Segoe UI` | 3 | - | - |
| `Arial ` | 2 | - | - |
| `Arial Black` | 2 | - | - |

### 3b. Font Sizes (pt), Families & Weights by Vertical Zone / Role

| Zone / Role | Total Runs | Top Resolved Font Sizes (pt) | Top Explicit Font Sizes (pt) | Top Fonts | Weights |
|---|---:|---|---|---|---|
| `action_title` | 883 | **24.0pt** (827), **20.0pt** (21), **28.0pt** (14), **18.0pt** (5), **22.0pt** (5), **23.5pt** (4) | 24.0pt (803), 20.0pt (20), 22.0pt (5), 23.5pt (4), 23.0pt (3) | Arial (498), Noto Sans (383), Noto Sans Light (2) | bold:718, regular:143, italic:20, bold_italic:2 |
| `body_bullets` | 9783 | **12.0pt** (3445), **14.0pt** (1985), **11.0pt** (1107), **10.0pt** (752), **16.0pt** (734), **13.0pt** (388) | 12.0pt (3404), 14.0pt (1978), 11.0pt (1107), 10.0pt (752), 16.0pt (723) | Arial (5744), Noto Sans (3850), Arial MT (101) | regular:4281, bold:3979, italic:772, bold_italic:751 |
| `cover_title` | 40 | **36.0pt** (19), **14.0pt** (7), **16.0pt** (7), **44.0pt** (3), **32.0pt** (1), **38.0pt** (1) | 14.0pt (7), 16.0pt (7), 32.0pt (1), 38.0pt (1), 34.0pt (1) | Arial (33), Noto Sans Light (6), Noto Sans (1) | bold:25, regular:13, italic:2 |
| `eyebrow_kicker` | 317 | **14.0pt** (98), **16.0pt** (80), **12.0pt** (53), **8.5pt** (45), **9.0pt** (25), **10.0pt** (10) | 14.0pt (98), 12.0pt (52), 8.5pt (45), 9.0pt (25), 16.0pt (13) | Arial (245), Noto Sans (72) | bold:129, regular:125, bold_italic:60, italic:3 |
| `footer_source_slidenum` | 785 | **8.0pt** (680), **12.0pt** (37), **7.5pt** (24), **10.5pt** (14), **10.0pt** (12), **11.0pt** (8) | 8.0pt (98), 12.0pt (37), 7.5pt (24), 10.5pt (14), 10.0pt (12) | Arial Narrow (387), Noto Sans (320), Arial (77) | regular:734, bold:41, italic:6, bold_italic:4 |
| `section_header` | 80 | **32.0pt** (27), **44.0pt** (23), **36.0pt** (15), **20.0pt** (14), **24.0pt** (1) | 20.0pt (14), 24.0pt (1) | Arial (44), Noto Sans Light (30), Noto Sans (6) | bold:48, regular:31, italic:1 |
| `subtitle` | 270 | **16.0pt** (82), **20.0pt** (65), **14.0pt** (63), **12.0pt** (38), **24.0pt** (14), **18.0pt** (5) | 16.0pt (71), 14.0pt (58), 12.0pt (38), 20.0pt (3), 10.5pt (2) | Arial (159), Noto Sans (111) | bold:128, italic:80, regular:32, bold_italic:30 |
| `table_cell` | 7832 | **12.0pt** (3248), **11.0pt** (1328), **14.0pt** (1266), **10.0pt** (981), **10.5pt** (517), **13.0pt** (243) | 12.0pt (3248), 11.0pt (1328), 14.0pt (1266), 10.0pt (981), 10.5pt (517) | Noto Sans (3825), Arial (3643), Aptos Narrow (333) | regular:5518, bold:2011, italic:175, bold_italic:128 |
| `table_header` | 1773 | **12.0pt** (690), **14.0pt** (309), **10.0pt** (300), **11.0pt** (280), **8.0pt** (111), **10.5pt** (38) | 12.0pt (690), 14.0pt (309), 10.0pt (300), 11.0pt (280), 8.0pt (111) | Noto Sans (956), Arial (806), Calibri (9) | regular:926, bold:808, bold_italic:32, italic:7 |

## 4. Slide Masters, Layouts & Recurring Chrome Coordinates

Across both eras (`IQVIA Master Brand` and `IQVIA_2026`), content slide geometry is remarkably standardized:
- **Action Title (`title`)**: `x=0.42 in, y=0.32 in, cx=12.40 in, cy=0.84 in` (`lvl1 = 28 pt` on `Title Only - IQVIA` / `Title and Content - IQVIA`).
- **Subhead (`body` idx=16)**: `x=0.42 in, y=1.18 in, cx=12.40 in, cy=0.44 in`.
- **Main Body (`body` idx=1 / idx=17)**: `x=0.42 in, y=1.41 in, cx=12.40 in, cy=5.46 in` (or `y=1.86 in, cy=5.01 in` when Subhead is present).
- **Footer / Source (`ftr` idx=3)**: `x=0.42 in, y=6.99 in, cx=10.15 in, cy=0.37 in` (`lvl1 = 8 pt`).
- **IQVIA Logo (`Graphic 6` pic on layouts)**: `x=11.348 in, y=7.148 in, cx=1.250 in, cy=0.236 in`.
- **Slide Number (`Slide Number Placeholder 5` on layouts)**: `x=12.821 in, y=7.157 in, cx=0.386 in, cy=0.194 in` (`lvl1 = 11 pt` in `lstStyle`, overridden on `<a:fld>` run to `8 pt` `#959CA0` on standard light layouts / `#FFFFFF` on dark layouts).

### 4a. Per-Deck Top Used Layouts & Placeholder Coordinates

#### `Ajanta Brand Strategy/Output_Met XL Growth Strategy_22Oct24_vF 2.pptx` (51 slides, 1 master(s), 32 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 36 | Title and Content - IQVIA | `slideLayout8.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 7 | Title and Content_Subhead - IQVIA | `slideLayout9.xml` | `body:17` [0.4207, 1.862, 12.4, 5.0064]; `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 2 | Cover 2024-01 - IQVIA | `slideLayout1.xml` | `body:11` [0.671, 4.5659, 6.5056, 1.3077]; `ctrTitle:` [0.671, 2.0979, 6.5056, 2.2844]; `subTitle:1` [0.671, 6.0351, 6.5056, 0.7319] |
| 2 | Cover 2024-02 - IQVIA | `slideLayout2.xml` | `body:10` [0.671, 4.5659, 6.8304, 1.3077]; `ctrTitle:` [0.671, 2.0979, 6.8304, 2.28]; `subTitle:1` [0.671, 6.0351, 6.8304, 0.7319] |
| 2 | Title and Subhead_Only - IQVIA | `slideLayout16.xml` | `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Title Only - IQVIA | `slideLayout15.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Title Only | `slideLayout31.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:10` [0.4207, 6.9858, 9.9695, 0.3697] |

#### `Ajanta Brand Strategy/Output_Statins Portfolio Strategy_22Oct24_vF 1.pptx` (51 slides, 1 master(s), 31 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 32 | Title and Content - IQVIA | `slideLayout8.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 9 | Title Only - IQVIA | `slideLayout15.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 5 | Title and Content_Subhead - IQVIA | `slideLayout9.xml` | `body:17` [0.4207, 1.862, 12.4, 5.0064]; `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 2 | Cover 2024-01 - IQVIA | `slideLayout1.xml` | `body:11` [0.671, 4.5659, 6.5056, 1.3077]; `ctrTitle:` [0.671, 2.0979, 6.5056, 2.2844]; `subTitle:1` [0.671, 6.0351, 6.5056, 0.7319] |
| 2 | Divider 2024-02 - IQVIA | `slideLayout26.xml` | `title:` [0.671, 2.1894, 6.112, 3.59] |
| 1 | Logo Only - IQVIA | `slideLayout17.xml` | `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |

#### `Anti-allergy market assessment_20072026 (1).pptx` (42 slides, 2 master(s), 103 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 34 | Title Only - IQVIA | `slideLayout18.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 2 | Title and Content - IQVIA | `slideLayout11.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 2 | Table of Contents-01 - IQVIA | `slideLayout22.xml` | `pic:14` [0.0, 0.0, 1.4264, 2.8389]; `body:1` [2.1461, 1.7081, 10.0219, 5.1538]; `title:` [2.1461, 0.9005, 10.0219, 0.65] |
| 1 | Cover 2026-01 - IQVIA | `slideLayout1.xml` | `body:11` [0.6127, 4.9358, 5.0498, 1.132]; `ctrTitle:` [0.6127, 2.5066, 6.1012, 2.2844]; `subTitle:1` [0.6127, 1.9409, 2.014, 0.3563]; `pic:16` [3.4622, 0.0, 9.8712, 7.5]; `body:17` [0.6127, 6.2125, 5.0498, 0.5545] |
| 1 | Logo Only - IQVIA | `slideLayout20.xml` | `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Divider 2026-08 - IQVIA | `slideLayout33.xml` | `title:` [0.6127, 3.6983, 5.9264, 2.2739]; `subTitle:1` [0.6127, 3.0937, 2.014, 0.3563] |
| 1 | Table of Contents-01 - IQVIA | `slideLayout59.xml` | `pic:14` [0.0, 0.0, 1.4264, 2.8389]; `body:1` [2.1461, 1.7081, 10.0219, 5.1538]; `title:` [2.1461, 0.9005, 10.0219, 0.65] |

#### `Bayer_Allergy market assessment approach_1105_vF 1 (1).pptx` (32 slides, 1 master(s), 39 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 10 | Title Only - IQVIA | `slideLayout18.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 7 | Title and Subhead_Only - IQVIA | `slideLayout19.xml` | `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 6 | Divider 2026-02 - IQVIA | `slideLayout27.xml` | `pic:14` [0.0, 0.5316, 3.234, 6.4367]; `subTitle:1` [3.7917, 2.4687, 2.014, 0.3563]; `title:` [3.7917, 3.1111, 6.9167, 2.375] |
| 3 | Title and Content - IQVIA | `slideLayout11.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 2 | Title and Content_Subhead - IQVIA | `slideLayout12.xml` | `body:17` [0.4207, 1.862, 12.4, 5.0064]; `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Cover 2026-01 - IQVIA | `slideLayout1.xml` | `body:11` [0.6127, 4.9358, 5.0498, 1.132]; `ctrTitle:` [0.6127, 2.5066, 6.1012, 2.2844]; `subTitle:1` [0.6127, 1.9409, 2.014, 0.3563]; `pic:16` [3.4622, 0.0, 9.8712, 7.5]; `body:17` [0.6127, 6.2125, 5.0498, 0.5545] |
| 1 | Table of Contents-01 - IQVIA | `slideLayout22.xml` | `pic:14` [0.0, 0.0, 1.4264, 2.8389]; `body:1` [2.1461, 1.7081, 10.0219, 5.1538]; `title:` [2.1461, 0.9005, 10.0219, 0.65] |
| 1 | Cover 2024-01 - IQVIA | `slideLayout36.xml` | `body:11` [0.671, 4.5659, 6.5056, 1.3077]; `ctrTitle:` [0.671, 2.0979, 6.5056, 2.2844]; `subTitle:1` [0.671, 6.0351, 6.5056, 0.7319] |
| 1 | 1_Title and Subhead_Only - IQVIA | `slideLayout38.xml` | `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697]; `pic:17` [0.4201, 1.6233, 1.4, 1.5] |

#### `Benchmarking_Phase 2_IQVIA_KO_06102026.pptx` (12 slides, 1 master(s), 35 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 10 | Title Only - IQVIA | `slideLayout18.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Cover 2026-01 - IQVIA | `slideLayout1.xml` | `body:11` [0.6127, 4.9358, 5.0498, 1.132]; `ctrTitle:` [0.6127, 2.5066, 6.1012, 2.2844]; `subTitle:1` [0.6127, 1.9409, 2.014, 0.3563]; `pic:16` [3.4622, 0.0, 9.8712, 7.5]; `body:17` [0.6127, 6.2125, 5.0498, 0.5545] |
| 1 | Closing 2026-02 - IQVIA | `slideLayout35.xml` | `title:` [0.7978, 2.5888, 7.0772, 2.3225] |

#### `Brand Diagnosis_Anti-allergy market assessment_vP.pptx` (37 slides, 1 master(s), 35 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 26 | Title Only - IQVIA | `slideLayout18.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 6 | Title and Content - IQVIA | `slideLayout11.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 3 | Divider 2026-08 - IQVIA | `slideLayout33.xml` | `title:` [0.6127, 3.6983, 5.9264, 2.2739]; `subTitle:1` [0.6127, 3.0937, 2.014, 0.3563] |
| 1 | Cover 2026-01 - IQVIA | `slideLayout1.xml` | `body:11` [0.6127, 4.9358, 5.0498, 1.132]; `ctrTitle:` [0.6127, 2.5066, 6.1012, 2.2844]; `subTitle:1` [0.6127, 1.9409, 2.014, 0.3563]; `pic:16` [3.4622, 0.0, 9.8712, 7.5]; `body:17` [0.6127, 6.2125, 5.0498, 0.5545] |
| 1 | Closing 2026-01 - IQVIA | `slideLayout34.xml` | `pic:14` [10.096, 0.525, 3.2374, 6.4434]; `title:` [0.7978, 2.9585, 8.8689, 1.5764] |

#### `COPY_IOC Meeting_08122026_v0.1.pptx` (41 slides, 1 master(s), 36 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 22 | Title Only - IQVIA | `slideLayout18.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 14 | Title and Subhead_Only - IQVIA | `slideLayout19.xml` | `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 2 | Title and Content - IQVIA | `slideLayout11.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Cover 2026-01 - IQVIA | `slideLayout1.xml` | `body:11` [0.6127, 4.9358, 5.0498, 1.132]; `ctrTitle:` [0.6127, 2.5066, 6.1012, 2.2844]; `subTitle:1` [0.6127, 1.9409, 2.014, 0.3563]; `pic:16` [3.4622, 0.0, 9.8712, 7.5]; `body:17` [0.6127, 6.2125, 5.0498, 0.5545] |
| 1 | Divider 2026-01 - IQVIA | `slideLayout26.xml` | `pic:16` [0.0, 0.0, 13.3333, 7.5]; `title:` [1.75, 1.9444, 9.8333, 3.5833] |
| 1 | Divider 2026-08 - IQVIA | `slideLayout33.xml` | `title:` [0.6127, 3.6983, 5.9264, 2.2739]; `subTitle:1` [0.6127, 3.0937, 2.014, 0.3563] |

#### `IOC Meeting_Module 1_DRL Competitor Benchmarking_08092026.pptx` (108 slides, 1 master(s), 35 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 39 | Title and Content_Subhead - IQVIA | `slideLayout12.xml` | `body:17` [0.4207, 1.862, 12.4, 5.0064]; `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 29 | Title and Subhead_Only - IQVIA | `slideLayout19.xml` | `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 28 | Title Only - IQVIA | `slideLayout18.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 5 | Divider 2026-07 - IQVIA | `slideLayout32.xml` | `title:` [3.6683, 2.625, 5.9567, 2.25] |
| 3 | Table of Contents-01 - IQVIA | `slideLayout22.xml` | `pic:14` [0.0, 0.0, 1.4264, 2.8389]; `body:1` [2.1461, 1.7081, 10.0219, 5.1538]; `title:` [2.1461, 0.9005, 10.0219, 0.65] |
| 2 | Divider 2026-01 - IQVIA | `slideLayout26.xml` | `pic:16` [0.0, 0.0, 13.3333, 7.5]; `title:` [1.75, 1.9444, 9.8333, 3.5833] |
| 1 | Cover 2026-01 - IQVIA | `slideLayout1.xml` | `body:11` [0.6127, 4.9358, 5.0498, 1.132]; `ctrTitle:` [0.6127, 2.5066, 6.1012, 2.2844]; `subTitle:1` [0.6127, 1.9409, 2.014, 0.3563]; `pic:16` [3.4622, 0.0, 9.8712, 7.5]; `body:17` [0.6127, 6.2125, 5.0498, 0.5545] |
| 1 | Divider 2026-04 - IQVIA | `slideLayout29.xml` | `pic:14` [0.6806, 0.7361, 11.9306, 2.6944]; `title:` [1.8626, 4.0, 9.6081, 1.582] |

#### `Sanofi Haemophilia/2809_IQVIA Proposal_Sanofi Hemophilia Landscape_vF.pptx` (17 slides, 1 master(s), 31 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 6 | Title Only - IQVIA | `slideLayout15.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 5 | Title and Content - IQVIA | `slideLayout8.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 3 | Divider 2024-01 - IQVIA | `slideLayout25.xml` | `title:` [6.1429, 2.696, 6.4405, 3.5934] |
| 1 | Cover 2024-05 - IQVIA | `slideLayout5.xml` | `body:11` [0.671, 4.5659, 6.8574, 1.3077]; `ctrTitle:` [0.671, 2.0979, 6.8574, 2.2844]; `subTitle:1` [0.671, 6.0351, 6.8574, 0.7319]; `body:12` [10.1502, 5.3091, 2.5417, 1.4674] |
| 1 | Table of Contents - IQVIA | `slideLayout19.xml` | `body:1` [2.1461, 1.7081, 10.0219, 5.1538]; `title:` [2.1461, 0.9005, 10.0219, 0.65] |
| 1 | Divider 2024-03 - IQVIA | `slideLayout27.xml` | `title:` [0.671, 0.7778, 7.9675, 5.005] |

#### `Sanofi Market Access/Market Access_Public Market Landscape_Framework_06May2025_STC.pptx` (72 slides, 2 master(s), 70 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 47 | Title and Content - IQVIA | `slideLayout11.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 11 | Title Only - IQVIA | `slideLayout18.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 6 | Cover 2024-02 - IQVIA | `slideLayout2.xml` | `body:10` [0.671, 4.5659, 6.8304, 1.3077]; `ctrTitle:` [0.671, 2.0979, 6.8304, 2.28]; `subTitle:1` [0.671, 6.0351, 6.8304, 0.7319] |
| 2 | Divider 2024-03 - IQVIA | `slideLayout30.xml` | `title:` [0.671, 0.7778, 7.9675, 5.005] |
| 2 | Title and Content - IQVIA | `slideLayout46.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Cover 2024-01 - IQVIA | `slideLayout1.xml` | `body:11` [0.671, 4.5659, 6.5056, 1.3077]; `ctrTitle:` [0.671, 2.0979, 6.5056, 2.2844]; `subTitle:1` [0.671, 6.0351, 6.5056, 0.7319] |
| 1 | Title and Subhead_Only - IQVIA | `slideLayout19.xml` | `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Title and Content | `slideLayout35.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.322]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Divider 2024-03 - IQVIA | `slideLayout65.xml` | `title:` [0.671, 0.7778, 7.9675, 5.005] |

#### `Sanofi Market Access/Rezurock_BMT Landscape & PMR Insights_Day2_07May2025_STC 2.pptx` (48 slides, 3 master(s), 104 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 17 | Title and Content - IQVIA | `slideLayout11.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 13 | Title Only - IQVIA | `slideLayout18.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 7 | Table of Contents - IQVIA | `slideLayout22.xml` | `body:1` [2.1461, 1.7081, 10.0219, 5.1538]; `title:` [2.1461, 0.9005, 10.0219, 0.65] |
| 5 | Title Only - IQVIA | `slideLayout87.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 3 | Title Only - IQVIA | `slideLayout52.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Cover 2024-01 - IQVIA | `slideLayout1.xml` | `body:11` [0.671, 4.5659, 6.5056, 1.3077]; `ctrTitle:` [0.671, 2.0979, 6.5056, 2.2844]; `subTitle:1` [0.671, 6.0351, 6.5056, 0.7319] |
| 1 | Title and Content_Subhead - IQVIA | `slideLayout12.xml` | `body:17` [0.4207, 1.862, 12.4, 5.0064]; `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Divider 2024-03 - IQVIA | `slideLayout30.xml` | `title:` [0.671, 0.7778, 7.9675, 5.005] |

#### `Sanofi Market Access/Sanofi_Market Access Strategy_2103_v0.3.pptx` (37 slides, 3 master(s), 108 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 7 | Title Only - IQVIA | `slideLayout15.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 5 | Title Only - IQVIA | `slideLayout47.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 5 | 1_Title and Content - IQVIA | `slideLayout65.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 4 | Title and Subhead_Only - IQVIA | `slideLayout48.xml` | `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 4 | Table of Contents - IQVIA | `slideLayout51.xml` | `body:1` [2.1461, 1.7081, 10.0219, 5.1538]; `title:` [2.1461, 0.9005, 10.0219, 0.65] |
| 2 | Table of Contents - IQVIA | `slideLayout19.xml` | `body:1` [2.1461, 1.7081, 10.0219, 5.1538]; `title:` [2.1461, 0.9005, 10.0219, 0.65] |
| 2 | Title Only | `slideLayout66.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:10` [0.4207, 6.9858, 9.9695, 0.3697] |
| 2 | 1_Title and Subhead_Only - IQVIA | `slideLayout71.xml` | `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697]; `pic:17` [0.5179, 1.651, 1.1891, 1.3882] |
| 1 | Cover 2024-05 - IQVIA | `slideLayout5.xml` | `body:11` [0.671, 4.5659, 6.8574, 1.3077]; `ctrTitle:` [0.671, 2.0979, 6.8574, 2.2844]; `subTitle:1` [0.671, 6.0351, 6.8574, 0.7319]; `body:12` [10.1502, 5.3091, 2.5417, 1.4674] |
| 1 | 1_Title and Content - IQVIA | `slideLayout32.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |

#### `Sanofi RSV/Sanofi_GTM Strategy RSV Vaccines_0511_STC 1.pptx` (68 slides, 1 master(s), 32 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 24 | Title Only - IQVIA | `slideLayout14.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 11 | Title and Content - IQVIA | `slideLayout7.xml` | `body:1` [0.4207, 1.4068, 12.4, 5.4616]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 9 | Logo Only - IQVIA | `slideLayout16.xml` | `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 8 | Title and Content_Subhead - IQVIA | `slideLayout8.xml` | `body:17` [0.4207, 1.862, 12.4, 5.0064]; `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 6 | Table of Contents - IQVIA | `slideLayout18.xml` | `body:1` [2.1461, 1.7081, 10.0219, 5.1538]; `title:` [2.1461, 0.9005, 10.0219, 0.65] |
| 4 | Title and Subhead_Only - IQVIA | `slideLayout15.xml` | `body:16` [0.4207, 1.1831, 12.4, 0.44]; `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 2 | Divider 2024-01 - IQVIA | `slideLayout32.xml` | `title:` [6.1429, 2.696, 6.4405, 3.5934] |
| 1 | Divider - IQVIA | `slideLayout24.xml` | `title:` [1.1339, 1.9636, 6.112, 4.7484] |
| 1 | Divider Light Grey - IQVIA | `slideLayout25.xml` | `title:` [1.1339, 1.9636, 6.112, 4.7484] |
| 1 | Title and Content | `slideLayout30.xml` | `title:` None; `body:1` None; `ftr:5` None; `dt:6` None; `sldNum:7` None |

#### `Sanofi RSV/Sanofi_GTM Strategy RSV Vaccines_Approach_07 08 2024 1.pptx` (6 slides, 1 master(s), 31 layouts)

| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |
|---:|---|---|---|
| 4 | Title Only - IQVIA | `slideLayout15.xml` | `title:` [0.4207, 0.322, 12.4, 0.8402]; `ftr:3` [0.4207, 6.9858, 10.1547, 0.3697] |
| 1 | Cover 2024-05 - IQVIA | `slideLayout5.xml` | `body:11` [0.671, 4.5659, 6.8574, 1.3077]; `ctrTitle:` [0.671, 2.0979, 6.8574, 2.2844]; `subTitle:1` [0.671, 6.0351, 6.8574, 0.7319]; `body:12` [10.1502, 5.3091, 2.5417, 1.4674] |
| 1 | Divider 2024-03 - IQVIA | `slideLayout27.xml` | `title:` [0.671, 0.7778, 7.9675, 5.005] |

## 5. Element Inventory Across Corpus (14 PPTX)

- **Tables:** 343 total
- **Charts:** 262 total (0 combo charts)
- **Grouped Shapes:** 532 top-level (`655` total nested `<p:grpSp>`)
- **Chevrons & Arrows:** 224 total
- **Connectors (`<p:cxnSp>`):** 1239 total
- **Pictures (`<p:pic>`):** 823 total (`228` SVG blips)
- **Rounded-Corner Shapes:** 1510 total

| Deck | Slides | Tables | Charts (Combo) | Groups (Top/All) | Chevrons/Arrows | Connectors | Pics (SVGs) | Rounded Shapes |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| `Output_Met XL Growth Strategy_22Oct24_vF 2.pptx` | 51 | 48 | 17 (0) | 30 / 36 | 34 | 133 | 43 (1) | 99 |
| `Output_Statins Portfolio Strategy_22Oct24_vF 1.pptx` | 51 | 33 | 13 (0) | 40 / 67 | 19 | 94 | 94 (11) | 178 |
| `Anti-allergy market assessment_20072026 (1).pptx` | 42 | 27 | 66 (0) | 1 / 1 | 4 | 106 | 39 (3) | 6 |
| `Bayer_Allergy market assessment approach_1105_vF 1 (1).pptx` | 32 | 6 | 0 (0) | 11 / 11 | 20 | 34 | 64 (36) | 33 |
| `Benchmarking_Phase 2_IQVIA_KO_06102026.pptx` | 12 | 6 | 0 (0) | 6 / 6 | 12 | 2 | 4 (4) | 14 |
| `Brand Diagnosis_Anti-allergy market assessment_vP.pptx` | 37 | 15 | 49 (0) | 12 / 12 | 0 | 54 | 12 (12) | 51 |
| `COPY_IOC Meeting_08122026_v0.1.pptx` | 41 | 32 | 11 (0) | 20 / 24 | 3 | 37 | 4 (4) | 105 |
| `IOC Meeting_Module 1_DRL Competitor Benchmarking_08092026.pptx` | 108 | 69 | 28 (0) | 36 / 64 | 26 | 124 | 142 (8) | 338 |
| `2809_IQVIA Proposal_Sanofi Hemophilia Landscape_vF.pptx` | 17 | 5 | 0 (0) | 27 / 29 | 7 | 3 | 25 (8) | 17 |
| `Market Access_Public Market Landscape_Framework_06May2025_STC.pptx` | 72 | 25 | 26 (0) | 198 / 220 | 33 | 295 | 135 (54) | 326 |
| `Rezurock_BMT Landscape & PMR Insights_Day2_07May2025_STC 2.pptx` | 48 | 25 | 8 (0) | 73 / 85 | 18 | 121 | 41 (15) | 122 |
| `Sanofi_Market Access Strategy_2103_v0.3.pptx` | 37 | 0 | 0 (0) | 23 / 32 | 15 | 42 | 91 (14) | 63 |
| `Sanofi_GTM Strategy RSV Vaccines_0511_STC 1.pptx` | 68 | 48 | 44 (0) | 54 / 67 | 32 | 191 | 128 (58) | 150 |
| `Sanofi_GTM Strategy RSV Vaccines_Approach_07 08 2024 1.pptx` | 6 | 4 | 0 (0) | 1 / 1 | 1 | 3 | 1 (0) | 8 |

### 5a. Chart Types & Media Extensions & Corner Radii (Aggregate)

| Chart Type | Count | Chevron/Arrow Preset | Count | Corner `adj` (`prst`, `adj`) | Count | Media Ext (Slide Refs) | Count |
|---|---:|---|---:|---|---:|---|---:|
| `barChart(col,stacked)` | 175 | `chevron` | 70 | `roundRect` (`adj=16667`) | 798 | `.emf` | 630 |
| `barChart(bar,stacked)` | 31 | `homePlate` | 40 | `round2SameRect` (`adj=16667`) | 250 | `.png` | 583 |
| `doughnutChart` | 28 | `downArrow` | 29 | `roundRect` (`adj=50000`) | 174 | `.svg` | 160 |
| `lineChart(standard)` | 15 | `rightArrow` | 26 | `roundRect` (`adj=8136`) | 49 | `.jpeg` | 56 |
| `bubbleChart` | 10 | `leftArrow` | 15 | `roundRect` (`adj=6503`) | 16 | `.jpg` | 1 |
| `pieChart` | 2 | `upArrowCallout` | 11 | `round2SameRect` (`adj=50000`) | 16 | - | - |
| `scatterChart` | 1 | `stripedRightArrow` | 8 | `roundRect` (`adj=13910`) | 11 | - | - |
| - | - | `upDownArrow` | 8 | `round2SameRect` (`adj=34998`) | 10 | - | - |
| - | - | `leftRightArrow` | 5 | `roundRect` (`adj=9847`) | 9 | - | - |
| - | - | `rightArrowCallout` | 5 | `roundRect` (`adj=4795`) | 9 | - | - |
| - | - | `uturnArrow` | 4 | `roundRect` (`adj=14000`) | 8 | - | - |
| - | - | `bentArrow` | 2 | `roundRect` (`adj=1825`) | 8 | - | - |
| - | - | `leftArrowCallout` | 1 | `roundRect` (`adj=10799`) | 8 | - | - |
| - | - | - | - | `roundRect` (`adj=12551`) | 8 | - | - |
| - | - | - | - | `roundRect` (`adj=7332`) | 7 | - | - |

## 6. PDF Deck Forensics (`Fitusiran Strategy_Master Deck_vSTC.pdf`)

- **File:** `Sanofi Haemophilia/Fitusiran Strategy_Master Deck_vSTC.pdf`
- **Pages:** 92 | **MediaBox:** `960.0 x 540.0 pt` (`13.333 x 7.5 in`, `33.866 x 19.05 cm`, `16:9`)
- **Decompressed Streams:** 170 | **Image XObjects:** 144
- **Embedded BaseFonts:** `Arial-BoldMT` (3), `ArialMT` (3), `Arial-ItalicMT` (3), `Calibri` (3), `Arial-BoldItalicMT` (3), `Calibri-Bold` (3), `Wingdings-Regular` (2), `ArialNarrow` (1), `Verdana` (1), `CourierNewPSMT` (1)

| Rank | PDF Fill RGB (`rg`) | Ops | PDF Stroke RGB (`RG`) | Ops | PDF Font Size (`Tf` pt) | Ops |
|---:|---|---:|---|---:|---|---:|
| 1 | `#2B3A42` | 2116 | `#2B3A42` | 2172 | 14.04 pt | 1399 |
| 2 | `#3F5765` | 648 | `#3F5765` | 647 | 12.0 pt | 1323 |
| 3 | `#161D21` | 407 | `#161D21` | 407 | 11.04 pt | 623 |
| 4 | `#005587` | 325 | `#005587` | 241 | 9.96 pt | 563 |
| 5 | `#00A3E0` | 293 | `#00A3E0` | 184 | 8.04 pt | 248 |
| 6 | `#001F5F` | 108 | `#001F5F` | 108 | 15.96 pt | 242 |
| 7 | `#959CA0` | 90 | `#959CA0` | 90 | 12.02 pt | 204 |
| 8 | `#027123` | 80 | `#027123` | 58 | 14.06 pt | 191 |
| 9 | `#606B71` | 58 | `#606B71` | 55 | 18.0 pt | 187 |
| 10 | `#C6EFFF` | 53 | `#43B02A` | 32 | 10.56 pt | 173 |
| 11 | `#1EACFF` | 46 | `#1EACFF` | 23 | 24.0 pt | 123 |
| 12 | `#43B02A` | 40 | `#CED9DF` | 19 | 24.02 pt | 118 |
| 13 | `#00BFB3` | 30 | `#00BFB3` | 15 | 15.98 pt | 100 |
| 14 | `#D7F4D0` | 24 | `#C00000` | 13 | 11.06 pt | 92 |
| 15 | `#00C7B1` | 24 | `#F0B323` | 10 | 12.96 pt | 75 |
