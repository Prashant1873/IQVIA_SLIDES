# IQVIA 2026 Pitch & Proposal Narrative Grammar

> **Scope:** Synthesizes verified IQVIA pitch, proposal, approach, and executive readout deck structures (`219` pitch/framework slides + `240` `V4.0.0` output slides) into actionable narrative rules for generating authentic IQVIA 2026 decks.

---

## 1. Pyramid Principle & Action-Title Syntax

### Horizontal & Vertical Logic
- **Top-Down Answer First:** Never build suspense to the final bullet. The **Action Title** states the primary insight, recommendation, or structural commitment of the slide; the **Subhead** (when used) frames scope or methodology; the **Body** supplies 2–4 mutually exclusive, collectively exhaustive (MECE) proof pillars, tables, or exhibits.
- **Deck-Level Storyline Check:** Reading *only* the Action Titles from Slide 3 to the final content slide must read as a coherent executive argument.

### Action-Title Formatting Rules (`24 pt` Bold, `Noto Sans`, `[0.421, 0.322, 12.400, 0.840]`)
Use one of the **three verified IQVIA title patterns** (preferring **Pattern 1** on 75%+ of content slides):

1. **Inline Pipe-Separated Eyebrow + Takeaway (Primary Standard):**
   - Syntax: **`<Topic / Eyebrow> | <Action-oriented takeaway sentence>`**
   - Styling: Everything before and including `|` is **`#00A3E0` (`accent1`)**, `24 pt` Bold; the takeaway after `|` is **`#2B3A42` (`dk1`)**, `24 pt` Bold.
   - Length target: **1–2 lines max** (~8–18 words total) so it stays cleanly inside `0.840 in` height without shrinking below `22 pt`.
   - Examples:
     - `Project Approach | IQVIA proposes a structured four-phase methodology to size the [Therapy Area] opportunity`
     - `Market Landscape | Specialty biologics grew at ~14% CAGR while mature oral segments plateaued`
     - `Case Study | Delivered an evidence-backed launch sequence across 3 priority indications`
2. **Colon-Separated Label Title (Timelines, Guidelines, Agendas):**
   - Syntax: **`Project Timelines: Overall effort of ~11–12 weeks across 4 phases`** — uniform `#2B3A42` `24 pt` Bold.
3. **Pure Synthesis Title + Optional Subhead (`[0.421, 1.183, 12.400, 0.440]`, `16–20 pt` Italic `#005587`):**
   - Used when the takeaway itself spans 2 crisp lines and the subhead carries the section/scope label (e.g., `"Project Background & Key Business Questions"`).

---

## 2. Canonical IQVIA Pitch Deck Sequences

Select the deck arc matching the user's engagement request:

### Arc A: Full Consulting Proposal / Approach Pitch (`14–22` slides standard; expandable to `30+`)
1. **Cover (`Cover 2026-01 - IQVIA` or `Cover Co-Brand 2026-10`):** Eyebrow (`"Approach note"` or `"Project Proposal"`), Title (`32–44 pt` `Noto Sans Light`), `"Prepared for [Client]"`, Date (`"Month 2026"`).
2. **Table of Contents (`Table of Contents-01 - IQVIA`):** `4–6` chapters with `•` bullets (`18 pt`), Chapter 1 highlighted Bold `#00A3E0`.
3. **Section 1 — Background & Objectives:**
   - `Divider 2026-02 - IQVIA` (`"01"` / `"Background & Objectives"`)
   - *Background & Key Business Questions* (Stacked `#00A3E0` header banners + outlined `roundRect` cards)
   - *Project Objective & Sub-Objectives* (`#CCEDF9` top Objective card + downward `#005587` triangle + Sub-Objectives container)
4. **Section 2 — Project Approach & Methodology:**
   - `Divider 2026-02 - IQVIA` (`"02"` / `"Project Approach"`)
   - *Data Sources & Stakeholder Triad* (IQVIA Proprietary Assets + Desk Research + Primary Research counts `n = ...`)
   - *Phased Approach Overview* (`3–4` phase `homePlate` + `chevron` ribbon `#00A3E0 → #005587 → #43B02A → #00BFB3` over `1×N` activity/deliverable columns)
   - *Phase-to-Data-Source Matrix* or *Primary Research Sample Plan* (`Zone × Specialty` table + Methodology overview card)
5. **Section 3 — Detailed Deliverables & Illustrative Outputs:**
   - `Divider 2026-02 - IQVIA` (`"03"` / `"Detailed Deliverables"`)
   - `1` slide per phase (or `2` high-priority phases): Left Phase Scope card + Right Deliverables list & `"Illustrative"` sample preview frame
6. **Section 4 — Timelines & Governance / Team:**
   - `Divider 2026-02 - IQVIA` (`"04"` / `"Timelines & Governance"`)
   - *Weekly Gantt Chart* (`W1..W12` grid, `#88D4FF` `homePlate` phase bars, `#005587` milestone stars, dashed phase-gate lines, bottom-left legend)
   - *Governance Org Chart* (Steering Committee + Client vs. IQVIA teams + Responsibilities) and/or *Team Bio Slide* (Compact table or individual bio cards split by `y = 3.077 in` cyan line)
   - *(If Commercial Proposal)* *Commercials & Terms* (`2×2` fee table + Terms & Conditions bullets)
7. **Section 5 — Credentials & Case Studies:**
   - `Divider 2026-02 - IQVIA` (`"05"` / `"Credentials & Case Studies"`)
   - `1–2` Case Studies (`CASE STUDY N` top-right `#005587` badge; `Our Work / Our Impact` 2-col layout or `Problem Statement / Approach / Outcome` framed layout)
8. **Closing (`Closing 2026-02 - IQVIA`):** `#140B42` dark indigo canvas + `"Thank you"` (`44 pt` `Noto Sans Light`) + Lead Contact block (`Name`, `Email | Role`).

### Arc B: Executive Pitch / Short Approach Note (`6–10` slides)
1. Cover (`Cover 2026-01`)
2. Executive Context & Objectives (or TOC if `>= 8` slides)
3. 3–4 Phase Chevron Approach Overview
4. Analytical Methodology / Scope Table + `"Key Insights"` Right Sidebar (`[9.73, 1.22, 3.09, 5.50]`)
5. Illustrative Output Preview or Prioritization Funnel
6. Timeline (`W1..W10/12` Gantt) + Team/Investment Summary
7. Closing (`Closing 2026-02`)

### Arc C: Market Assessment / Strategy Readout Pitch (`12–20` slides)
1. Cover (`Cover 2026-01`) → TOC (`Table of Contents-01`)
2. Executive Summary (KPI Strip `28–34 pt` Bold + 3–4 Strategic Pillars)
3. Market Size & Growth Exhibits (`50/50` Stacked Column Chart + Summary Table + `#FCF0D3` / `#E1EEF9` Takeaway Box)
4. Segment / Portfolio Deep-Dive (`2×2` Bubble Matrix with `#DBFFD6` sweet-spot quadrant, or `4–6` Small-Multiple Charts with single shared legend table)
5. Competitive / Brand Benchmarking (Harvey Ball Rating Matrix or RAG Heatmap Table)
6. Strategic Recommendations & Phased Roadmap (Top-Banner + 3 Columns or `homePlate`+`chevron` Roadmap)
7. Closing (`Closing 2026-01` or `2026-02`)

---

## 3. Layout-Selection Decision Matrix

| Slide Purpose | Primary IQVIA 2026 Archetype | Key Visual Components |
|---|---|---|
| **Opening / Title** | `Cover 2026-01 - IQVIA` | Right hero photo + left `#140B42→#005587` D-shield + `12 pt` `#00CCFF` eyebrow + `32–44 pt` `Noto Sans Light` |
| **Agenda / Navigation** | `Table of Contents-01 - IQVIA` | `#140B42` `32 pt` title + `18 pt` `•` bullets (`#00A3E0` Bold on active section) |
| **Chapter Break** | `Divider 2026-02 - IQVIA` | Left photo strip + `#005587` eyebrow + `44 pt` `Noto Sans Light` `#140B42` title + `#00A3E0` right pill |
| **Objectives / Context** | Stacked Banner + Outlined Cards | `#00A3E0` / `#CCEDF9` header strip + downward `#005587` triangle + `roundRect` (`adj=6503`) body box |
| **Phased Methodology** | Chevron Ribbon + Column Matrix | `homePlate` + `chevron` (`#00A3E0 → #005587 → #43B02A → #00BFB3`) + `1×N` `#F2F2F2` column table |
| **Data / Market Exhibit** | 50/50 Chart + Table + Takeaway | Left `#F2F2F2` card with `NO_LEGEND` stacked chart + right table + `#FCF0D3` or `#E1EEF9` takeaway box |
| **KPI Headline Summary** | 4-Card KPI Strip + Supporting Table | `28–34 pt` Bold `#005587`/`#008F86`/`#140B42` numbers or `6–24 pt` arc-ring gauges |
| **Capability / Competitor Grid** | Structured Matrix + Harvey Balls | `#005587` header table (`1.0 pt` `#CED9DF` rules) + `0.205–0.361 in` Harvey balls or RAG cell tints |
| **Portfolio / Priority Mapping** | `2×2` Matrix or Bubble Quadrant | 4 equal `#F2F2F2` cards (`5.95 × 2.38 in`) OR `bubbleChart` with `#DBFFD6` top-right sweet-spot quadrant |
| **Project Schedule** | Weekly Milestone Gantt | `W1..W12` header grid + `#88D4FF` `homePlate` bars + `#005587` 5-pt star milestones + dashed gates |
| **Case Study** | `Our Work / Our Impact` 2-Col | Top-right `CASE STUDY N` `#005587` badge + top summary strip + 2 equal `5.3 in` columns (`#00A3E0` headers) |
| **Closing / Contact** | `Closing 2026-02 - IQVIA` | Full-bleed `#140B42` canvas + `44 pt` `Noto Sans Light` white title + stacked `14 pt` contact lines |

---

## 4. Slide Density & Scannability Norms

- **Bullet Budget:** Max **3–5 bullets** per column/card, **1–2 lines** per bullet (~10–22 words), always led by a bold anchor phrase.
- **White Space vs. Substance:** Target **15–25% clean margin/breathing space** (`0.421 in` outer margins, `0.26–0.30 in` column gutters)—never sparse 20-word fluff slides, and never walls of unformatted `9 pt` prose.
- **No Two Identical Content Layouts Back-to-Back (Unless Sequential Deep-Dives):** Alternate visual rhythm across consecutive slides (e.g., *KPI Strip* → *Chart + Table Split* → *Chevron Matrix* → *Harvey Ball Comparison*). Exceptions are intentional parallel series (e.g., *Phase 1..4 Deliverable Deep-Dives* or *Individual Team Bio Cards*).
