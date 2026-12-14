---
name: iqvia-pitch-deck
description: >-
  Use whenever a user asks for IQVIA style slides, IQVIA-style slides, IQVIA pitch decks,
  consulting presentations, client proposals, approach notes, or market assessment slides in
  PowerPoint (.pptx). Automatically handle planning, IQVIA 2026 (V4.0.0) deck generation, and
  compliance linting behind the scenes from conversational chat—never ask the user to write
  JSON or run Python commands manually.
metadata:
  category: presentation
  template_era: IQVIA_2026_V4.0.0
  triggers: iqvia style slides, iqvia-style slides, slides in iqvia style, iqvia pitch deck, consulting presentation, client proposal pptx, market assessment slides, approach note
---

# IQVIA 2026 Pitch Deck Skill

Generate executive-ready **IQVIA style slides** and consulting presentations that strictly match the **IQVIA 2026 (`V4.0.0`)** visual system—never generic AI slide designs and never legacy 2024 (`V3.0.0`) templates.

## Autonomous Chatbot Execution Model

- **Chat-First UX:** Users interact strictly through natural conversation (plain-English prompts, briefs, pasted data, or attached `.pptx`/documents). **Never** tell the user to manually author JSON specs or run Python scripts themselves.
- **Behind-the-Scenes Build & QA:** You (the assistant) plan the storyline, invoke `scripts/generate_from_json.py` (or `IQVIADeckBuilder` from `scripts/iqvia_deck_builder.py`) autonomously, run `scripts/iqvia_deck_linter.py` until `0` errors remain, and deliver the finished `.pptx` file.

## Required References & Assets

Load these bundled files as needed:
- **Brand & Layout Spec:** `references/brand-style-guide.md` and `assets/design-spec.json`
- **Anti-AI-Slop Guardrails:** `references/anti-ai-slop-ruleset.md`
- **Narrative & Deck Arcs:** `references/pitch-narrative-grammar.md`
- **Master Template:** `assets/iqvia_2026_master.pptx` (sanitized 35-layout `V4.0.0` master)
- **Builder, Schema & Linter:** `scripts/iqvia_deck_builder.py`, `scripts/generate_from_json.py`, `scripts/iqvia_deck_linter.py`, `references/chart-cookbook.md`, and `references/json-schema.md` (never use checkmarks like `✓`/`✅`; use `add_harvey_ball`, RAG tints, or `"Yes"`/`"In Scope"` text)

## Non-Negotiable IQVIA 2026 Rules

1. **Strict 2026 (`V4.0.0`) Only:**
   - Canvas: **`13.333 × 7.500 in`** (`16:9` widescreen).
   - Font: **`Noto Sans`** (`Noto Sans Light` for Cover, TOC, Divider, and Closing display titles). Never use `Arial`, `Calibri`, `Aptos`, `Inter`, or `Roboto`.
   - Core Colors: Charcoal `dk1 = #2B3A42`, White `lt1 = #FFFFFF`, Deep Indigo `dk2 = #140B42`, Off-White `lt2 = #F3F3F3`, IQVIA Cyan `accent1 = #00A3E0`, Deep Navy `accent2 = #005587`, Teal `accent3 = #00BFB3`, Deep Teal `accent4 = #008F86`, Leaf Green `accent5 = #43B02A`, Forest Green `accent6 = #027223`.
   - **No Alpha Transparency (`B-13`):** Never apply shape transparency; use solid `75% / 50% / 25%` tint hexes from `assets/design-spec.json` (`official_tint_ladder`).
2. **Pyramid Principle, Action Titles & One Message Per Slide:**
   - Enforce **one message per slide**, **Hierarchical Pyramid** (answer-first via **Logical Group** or **Logical Chain: Situation → Comment → Resolution**), and sequential flow (**Findings → Conclusions → Recommendations** using *"So What?"* / *"Why?"*).
   - Every content slide uses `[0.421, 0.322, 12.400, 0.840] in` at **`24 pt` Bold** (`22 pt` if wrapped) formatted as **`<Eyebrow> | <Quantified or decision-oriented takeaway>`**, with `<Eyebrow> | ` in `#00A3E0` and the takeaway in `#2B3A42`.
   - **Title & Density Rules:** Max **2 lines**, **no orphan/hanging words**, and **never widen the title box** or shrink body copy below `11 pt` to cram text—cut words instead. Never use generic topic-only titles (`"Market Overview"`, `"Methodology"`, `"Conclusion"`). Subheads state the takeaway (*why* / *so what*), not dry labels.
3. **Anti-AI-Slop & Word Diet Bans (`B-01`–`B-17`):**
   - White `#FFFFFF` background on all content slides (gradients belong only on `Cover 2026-*` and `Closing 2026-*`). Use top-row Theme Colors / off-canvas swatches only—never Office auto-tint rows or shape alpha transparency (`B-13`).
   - Zero Unicode emojis (`🚀`, `💡`, `✅`), zero drop shadows, zero oversized pill cards (`adj=50000` is only for small badges/tags; cards use sharp `rect` or `adj=6503`).
   - **No Nested Cards & No Single-Side Card Accent Borders (`B-14`, `B-15`):** Never nest shaded/bordered cards inside another card (max 1 card level; use a clean table or hairline divider inside a flat container instead), and never put a darker/colored accent border or stripe on only one side (left or top) of a card or callout box.
   - **Keep text inside its box (`B-16`):** On every slide, write each card, banner, badge, and callout directly into the visible shape's `text_frame`. Put headings, rich-text runs, and bullets in that same frame. Use the native placeholder, table cell, or chart label for its own text. A standalone label can use its own text box on the canvas. Set internal margins, wrap the text, and enlarge the box or split the content if it crowds the edges. In PowerPoint, moving the box must move its text with it.
   - **Word Diet, Grammar & Legal Tone (`B-17`):** Use active voice, verb-first phrasing, shortest words, quantified facts (not vague adverbs), and parallel bullets; zero contractions (`don't`/`can't`), zero slang, no ordinal dates (`29 June 2006`, not `29th`), no apostrophe decades (`1950s`), spell out 1–9 in prose (except stats/units/mixed with >9), capitalize brands (`Eliquis`) not molecules (`apixaban`) or generic diseases (`multiple sclerosis`), and **never** use anti-competitive/sensitive terms (`lobbying`, `influencing`, `defending`, `gouging`, `reaping`, `blocking`, `dominating`).
   - **Native Charts:** Set `has_legend = False` (`NO_LEGEND`), hide `valAx` + gridlines on stacked bars/columns (`overlap=100`, `gapWidth=80`), center `8–12 pt` data labels inside bars, use `1.5 pt` markerless lines, and place a compact borderless color-key legend table adjacent to the chart. Use `pie`/`doughnut` for **relativity**, `100%` stacked columns/bars for **comparability**, and rank-order categories when comparing top drivers.
   - **Tables:** `#005587` or `#00A3E0` headers (`#FFFFFF` Bold), `#FFFFFF`/`#F2F2F2` alternating rows, `1.0 pt` `#CED9DF` inner grid + `1.0 pt` `#2B3A42` outer rules, left-aligned Col 0, center-aligned numeric columns.
   - **Slide Chrome:** Preserve `8 pt` footer/source citation (`[0.421, 6.986]`), IQVIA logo (`[11.348, 7.148]`), and `8 pt` `#959CA0` slide number (`[12.821, 7.157]`). Never leave empty `"Click to add image"` picture placeholders on any slide.

## Agent Workflow to Build a Deck

### Step 1: Plan the Storyline First
Read `references/pitch-narrative-grammar.md` and select the matching arc:
- **Full Proposal / Approach Pitch (12–22 slides):** `Cover` → `TOC` → `Divider: Background & Objectives` → `Objectives` → `Divider: Project Approach` → `Chevron Approach` → `Sample / Matrix` → `Divider: Timelines & Governance` → `Gantt Timeline` → `Team Bio Table` → `Divider: Credentials` → `Case Study` → `Closing`.
- **Executive Pitch / Short Note (6–10 slides):** `Cover` → `Objectives` → `Chevron Approach` → `Chart/Table Split` → `Gantt Timeline` → `Closing`.
- **Market Assessment / Strategy Readout (10–18 slides):** `Cover` → `TOC` → `KPI Strip + Pillars` → `Chart + Table Split` → `Harvey Ball / RAG Matrix` → `2×2 Matrix` → `Closing`.

Confirm that reading *only* the slide action titles sequentially tells a complete, executive story (Horizontal Logic) and that each slide proves its own headline (Vertical Logic). Apply the 4-point sense-check before delivery: **Cosmetic → Headline → Slide Content → Implication**.

### Step 2: Generate the `.pptx` Autonomously
Requires only Python (`python-pptx` and `lxml`). Execute one of these options on the user's behalf:
- **Option A — Declarative JSON + Generator:** Write a temporary deck JSON file following `references/json-schema.md` and execute:
  `python scripts/generate_from_json.py <deck_spec.json> <output.pptx>`
  *(Automatically builds on `assets/iqvia_2026_master.pptx` and runs the linter before exiting.)*
- **Option B — Python Builder API:** Import `IQVIADeckBuilder` from `scripts/iqvia_deck_builder.py` to combine built-in slide archetypes:
  - *Structure & Scope:* `add_cover_slide`, `add_toc_slide`, `add_divider_slide`, `add_background_questions_slide`, `add_objectives_slide`, `add_chevron_approach_slide` (supports `badge` overrides e.g. `"0"`, single `"Description"` rows, embedded `mini_table` / `callout`), `add_process_steps_slide` (`vertical` or `horizontal` steps), `add_closing_slide`.
  - *Frameworks & Deliverables:* `add_columns_slide` (2–4 columns with auto header height, `intro` line, nested sub-bullets, `item_style="bullets"|"numbered"`, and per-column `bottom_callout`), `add_action_rows_slide` (`"rows"` for 01–0N strategic actionables or `"tiles"` for 4/6 deliverables), `add_kpi_strip_slide`, `add_2x2_matrix_slide`, `add_bubble_quadrant_slide` (quantitative 2×2 positioning with `#DBFFD6` sweet spot).
  - *Charts, Tables & Timelines:*
    - **Line Graphs:** `add_line_chart_slide` (`line_chart`) — multi-series seasonality/trend lines, peak `highlight_windows`, bottom line-key legend, `#FCF0D3` callout.
    - **Bar, Column & Waterfall Charts:** `add_bar_chart_slide` (`bar_chart`) & `add_chart_table_split_slide` (`chart_table_split`) — `column_clustered`, `column_stacked[_100]`, `bar_clustered`, `bar_stacked[_100]`, `waterfall` (`waterfall_steps`), `totals`, `cagr_pill`, `cagr_column`, `chart_position="left"|"right"`.
    - **Bubble & Doughnut / Small Multiples:** `add_bubble_quadrant_slide` (`bubble_quadrant`), `add_small_multiples_slide` (`small_multiples`) — 1-row (`2–6`) or 2-row (`cols=3|4` for 6–8 panels), mixed `column_stacked` + `doughnut` (`center_kpi`), `shared_legend`, amber `sidebar`, `bottom_table`.
    - **Matrices, Gantt & Credentials:** `add_matrix_table_slide` (`harvey_cols`, `rag_cells`, `merge_spans`, `header_color`, `total_row=True`, `sidebar`), `add_gantt_timeline_slide` (`governance_note`, `kind: "workshop" | "interim" | "final"`), `add_case_study_slide`, `add_team_bio_table_slide`.
  - *Custom Layouts & Chrome:* Call `add_custom_content_slide` (`breadcrumb_tabs`, `corner_tag`), `add_table`, `add_harvey_ball`, `add_legend_strip`, and `style_chart` on `Title Only - IQVIA`. Keep `Cover 2026-08` eyebrows concise (`1–3` words).

For custom slides built directly with `python-pptx`, always call `builder.add_custom_content_slide(...)` (or `set_action_title` + `set_footer`), keep all shapes within `x=[0.421, 12.821] in` and `y=[1.407, 6.868] in`, and adhere to `references/brand-style-guide.md`.

### Step 3: Mandatory Compliance Linting
Before returning any deck to the user, verify compliance by running:
`python scripts/iqvia_deck_linter.py <output.pptx>`

Fix every reported error and warning (off-grid bounds, missing footer, legacy fonts, native chart legends, unfilled picture placeholders, alpha transparency, single-side card accent stripes, nested cards, detached text, or Word Diet/anti-competitive violations) until `"passed": true` with `0` errors. If a presentation renderer (PowerPoint or LibreOffice) is available, convert slides to PNG and inspect visually for text clipping or crowding.

## Installation Note (When User Asks to Install Globally)

If the user asks you to install this skill repository globally (e.g. from GitHub), execute `python install.py` (or `python3 install.py`) from the repository root. This installs `SKILL.md` + `assets/` + `references/` + `scripts/` globally for Antigravity (`~/.gemini/config/skills/` & `~/.agents/skills/`), Claude Code (`~/.claude/skills/`), and Codex (`~/.codex/skills/`), installs `requirements.txt`, and registers `scripts/iqvia_prompt_hook.py` so future requests containing `"IQVIA style slides"` invoke this skill automatically.
