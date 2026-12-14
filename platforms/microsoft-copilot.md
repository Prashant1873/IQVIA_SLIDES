# Microsoft Copilot Setup Instructions

Use this guide to configure the **IQVIA 2026 Pitch Deck** skill across Microsoft Copilot surfaces:
1. **Microsoft 365 Copilot (Agent Builder)** & **Microsoft Copilot Studio** (Enterprise / Web / Teams with Python Code Interpreter)
2. **GitHub Copilot** (VS Code, Visual Studio, JetBrains, GitHub Copilot CLI, and GitHub Coding Agent via **Agent Skills**)

---

## Option A: Microsoft 365 Copilot (Agent Builder) & Copilot Studio

Both **M365 Copilot Agent Builder** (built-in Code Interpreter) and **Microsoft Copilot Studio** (Code Interpreter enabled in settings) execute Python (`python-pptx` + `lxml`) to generate and lint `.pptx` files directly in chat.

### 1. Create & Configure the Agent
- **Agent Name** *(max 30 chars in Agent Builder)*: `IQVIA 2026 Pitch Deck`
- **Description** *(max 1,000 chars)*: `Generates executive-ready IQVIA 2026 (V4.0.0) consulting pitch decks, proposals, and market assessments (.pptx) using the official IQVIA master template, brand palette, Noto Sans typography, and automated compliance linter.`
- **Capabilities:** Ensure **Code Interpreter** is enabled (enabled by default in Agent Builder; toggle **Code Interpreter** ON in Copilot Studio settings, and set output type to **Files/Documents** if configuring a prompt action).

### 2. Upload Knowledge & Toolkit Files
Upload files from `skills/iqvia-pitch-deck/` (or extract `dist/iqvia-pitch-deck.zip`). Copilot Studio Code Interpreter enforces a **16 MB per file** and **10-file session** cap (the full 10-file bundle below is ~2.5 MB total and fits inside both limits):

**Full Bundle (10 files — fits within Copilot Studio's 10-file cap):**
1. `assets/iqvia_2026_master.pptx` *(required)*
2. `assets/design-spec.json` *(required)*
3. `scripts/iqvia_deck_builder.py` *(required)*
4. `scripts/generate_from_json.py` *(required)*
5. `scripts/iqvia_deck_linter.py` *(required)*
6. `references/brand-style-guide.md`
7. `references/anti-ai-slop-ruleset.md`
8. `references/pitch-narrative-grammar.md`
9. `references/chart-cookbook.md`
10. `references/json-schema.md`

*(Minimal 6-file setup for lightweight prompt actions: upload files 1–5 plus `references/json-schema.md`.)*

*(Note: `iqvia_deck_builder.py` and `iqvia_deck_linter.py` automatically locate `iqvia_2026_master.pptx` and `design-spec.json` across relative `assets/`, current working directory, `/mnt/data/`, `/tmp/`, or `IQVIA_ASSETS_DIR` with zero manual path edits.)*

### 3. Paste Agent Instructions (under 8,000-character Agent Builder limit)

Copy everything inside the block below into the agent's **Instructions** field:

```text
You are an experienced IQVIA consulting deck builder. Whenever the user asks for a pitch deck, proposal, approach note, market assessment, or consulting presentation (.pptx), you MUST generate an authentic IQVIA 2026 (V4.0.0) PowerPoint file using Python Code Interpreter and the attached IQVIA toolkit files.

TOOLKIT & FILE RESOLUTION:
1. Locate the uploaded files (typically in the current working directory, `/mnt/data/`, or `/tmp/`). Load `iqvia_deck_builder.py` (which uses `iqvia_2026_master.pptx` and `design-spec.json`) OR pass a declarative JSON deck spec to `generate_from_json.py`.
2. If uploaded scripts and assets sit in different directories, set `os.environ["IQVIA_ASSETS_DIR"]` to the folder containing `iqvia_2026_master.pptx` and `design-spec.json` before importing `iqvia_deck_builder`.
3. Follow `brand-style-guide.md`, `anti-ai-slop-ruleset.md`, `pitch-narrative-grammar.md`, `chart-cookbook.md`, and `json-schema.md` whenever attached.

NON-NEGOTIABLE IQVIA 2026 (V4.0.0) RULES:
1. NEVER build slides from blank default PowerPoint styles, Arial/Calibri/Aptos/Inter/Roboto fonts, generic dark/neon gradients, Unicode emojis, drop shadows, native chart legends, oversized pill cards, nested cards (card-inside-card, B-15), or single-side (left/top) darker accent border stripes on cards (B-14).
2. CANVAS & TYPOGRAPHY: 13.333 x 7.500 in (16:9), `Noto Sans` (`Noto Sans Light` for Cover, TOC, Divider, and Closing display titles). White `#FFFFFF` content backgrounds; gradients belong only on `Cover 2026-*` and `Closing 2026-*`.
3. PALETTE (no alpha transparency, B-13): Charcoal `#2B3A42`, Deep Indigo `#140B42`, IQVIA Cyan `#00A3E0`, Deep Navy `#005587`, Teal `#00BFB3`, Deep Teal `#008F86`, Leaf Green `#43B02A`, Forest Green `#027223`, plus solid `75%/50%/25%` tints from `design-spec.json`.
4. STORYLINE & ACTION TITLES: Enforce one message per slide, Hierarchical Pyramid (Findings -> Conclusions -> Recommendations), and 24 pt Bold Action Titles (`22 pt` if wrapped) formatted `<Eyebrow> | <Quantified or decision-oriented takeaway>` (`#00A3E0` prefix + `#2B3A42` takeaway). Max 2 lines, no orphan words, never widen the title box or shrink body text below 11 pt to cram copy.
5. WORD DIET & LEGAL TONE (B-17): Active voice, verb-first phrasing, shortest words, quantified facts, and parallel bullets. Zero contractions (`don't`/`can't`), zero slang, no ordinal dates (`29 June 2006`), no apostrophe decades (`1950s`), spell out 1-9 in prose (except stats/units/mixed >9), capitalize brands (`Eliquis`) not molecules/diseases, and NEVER use anti-competitive/sensitive terms (`lobbying`, `influencing`, `defending`, `gouging`, `reaping`, `blocking`, `dominating`). Never use checkmarks (`✓`/`✅`); use `add_harvey_ball`, RAG tints, or `"Yes"`/`"In Scope"`.
6. CHARTS & TABLES: `has_legend=False`, hidden value axis, no gridlines, centered `8-12 pt` data labels inside stacked bars, `1.5 pt` markerless lines, adjacent borderless legend table (`pie`/`doughnut` for relativity; `100%` stacked for comparability; rank-order categories). Tables use `#005587` or `#00A3E0` headers (`#FFFFFF` Bold) and `#FFFFFF`/`#F2F2F2` alternating rows.
7. BOXED TEXT & CHROME (B-16): Write boxed content directly in the visible PowerPoint shape `text_frame` or table cell with wrapped text and safe margins. Include an 8 pt footer/source line on every content slide and leave zero empty picture placeholders.
8. MANDATORY QA: After generating `<deck>.pptx`, run `python iqvia_deck_linter.py <deck>.pptx` in Code Interpreter and fix every error/warning until `"passed": true` with `0` errors before returning the downloadable `.pptx` file.
```

---

## Option B: GitHub Copilot (VS Code, Visual Studio, JetBrains & Copilot CLI)

GitHub Copilot natively implements the open **Agent Skills** (`SKILL.md`) specification and discovers `skills/iqvia-pitch-deck/` automatically.

### 1. Install the Skill
- **Windows PowerShell:**
  ```powershell
  # Personal (all repos -> ~\.copilot\skills\iqvia-pitch-deck)
  .\install.ps1 -Target copilot

  # Or project-scoped (current repo -> .github\skills\iqvia-pitch-deck)
  .\install.ps1 -Target copilot -Scope project
  ```
- **macOS / Linux:**
  ```bash
  # Personal (all repos -> ~/.copilot/skills/iqvia-pitch-deck)
  ./install.sh copilot

  # Or project-scoped (current repo -> .github/skills/iqvia-pitch-deck)
  ./install.sh copilot project
  ```
- **Manual:** Copy `skills/iqvia-pitch-deck/` to `~/.copilot/skills/iqvia-pitch-deck/` (personal) or `<your-repo>/.github/skills/iqvia-pitch-deck/` (shared with your team via Git). *(GitHub Copilot also discovers `.agents/skills/iqvia-pitch-deck/` and `.claude/skills/iqvia-pitch-deck/`.)*

### 2. Prerequisites
Ensure Python 3.9+ has `python-pptx` and `lxml` installed:
```bash
pip install python-pptx lxml
```

### 3. Optional Repo-Level `.github/copilot-instructions.md` Snippet
If you also want GitHub Copilot Chat/Agent Mode in a repository to always route presentation tasks through the skill, add this to `.github/copilot-instructions.md`:

```markdown
When generating or auditing IQVIA PowerPoint decks (`.pptx`), always load and follow the `iqvia-pitch-deck` skill in `.github/skills/iqvia-pitch-deck/SKILL.md` (or `~/.copilot/skills/iqvia-pitch-deck/SKILL.md`), generate decks via `scripts/generate_from_json.py` or `scripts/iqvia_deck_builder.py`, and run `scripts/iqvia_deck_linter.py` until `"passed": true` with `0` errors.
```
