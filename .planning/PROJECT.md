# IQVIA Pitch Deck Skill

## What This Is

A shareable AI agent skill and accompanying template/generation toolkit that any IQVIA employee can install into their AI agent (**Antigravity**, **Claude** [Claude Code & Claude.ai/Desktop], and **ChatGPT** [OpenAI Codex & ChatGPT Skills/Custom GPT/Code Interpreter]) to generate executive-ready IQVIA pitch decks. Instead of generic "AI-slop" slides, every generated deck adheres strictly to IQVIA's authentic visual language, consulting layout grammar, typography, color system, slide geometry, and narrative structure reverse-engineered from real IQVIA decks.

## Core Value

Generated pitch decks look unmistakably like they were crafted by an experienced IQVIA consultant—matching exact theme colors, fonts, font sizes, slide templates, recurring elements, and slide dimensions—with zero generic AI styling artifacts.

## Requirements

### Validated

(None yet — ship to validate)

### Active

- [ ] **FORENSIC-01**: Extract exact slide dimensions, aspect ratio, grid/margins, and safe zones across the `Past Projects/` corpus
- [ ] **FORENSIC-02**: Extract exact theme color palettes (primary, secondary, accents, neutrals, chart series colors, hex/RGB codes)
- [ ] **FORENSIC-03**: Extract exact font families, weights, and size hierarchy (cover, action titles, kickers, headers, body, tables, footnotes/sources)
- [ ] **FORENSIC-04**: Inventory slide masters, layouts, templates, and recurring chrome (headers, trackers, source/copyright footers, logos)
- [ ] **FORENSIC-05**: Catalog recurring visual elements and consulting patterns (callouts, chevrons, Harvey balls, 2x2s, tables, native charts, iconography)
- [ ] **SPEC-01**: Formalize an unambiguous IQVIA Brand & Design Specification (human- and machine-readable) with an explicit Anti-AI-Slop ruleset
- [ ] **SPEC-02**: Document IQVIA pitch deck narrative & structural anatomy (action titles, pyramid structure, proposal vs. strategy deck patterns)
- [ ] **BUILD-01**: Produce a sanitized, client-data-free IQVIA master `.pptx` template / layout kit
- [ ] **BUILD-02**: Implement a deterministic programmatic deck builder and visual/structural compliance validator
- [ ] **SKILL-01**: Package a portable, cross-agent shareable skill (`SKILL.md` + `references/` + `assets/` + `scripts/`) with employee installation & usage docs
- [ ] **VERIFY-01**: Validate end-to-end deck generation and visual fidelity against real IQVIA reference slides

### Out of Scope

- **Client-confidential content in the shareable skill** — All client names, product data, proprietary figures, and project specifics from `Past Projects/` must be scrubbed; only IQVIA brand/design patterns and synthetic examples ship in the skill.
- **Proprietary paid software dependencies** — Generated decks must open cleanly in standard Microsoft PowerPoint without requiring paid third-party PowerPoint add-ins (e.g., think-cell) at runtime, even if we replicate their visual clarity natively.
- **Web SaaS / hosted portal** — Deliverable is a local, shareable file-based AI skill package, not a hosted web application.
- **Legacy 2024 (`V3.0.0` / `V2.0.1`) template support** — User explicitly mandated working **only** with the IQVIA 2026 (`V4.0.0`) template, never 2024.

## Context

- **Source Corpus**: `Past Projects/` contains 14 real IQVIA `.pptx` files and 1 `.pdf` deck covering Proposals/Approaches (`2809_IQVIA Proposal_Sanofi Hemophilia Landscape_vF.pptx`, `Bayer_Allergy market assessment approach_1105_vF 1 (1).pptx`, `Sanofi_GTM Strategy RSV Vaccines_Approach_07 08 2024 1.pptx`), Market Assessments, Brand Diagnostics, Market Access Frameworks, and Competitor Benchmarking decks.
- **Execution Strategy**: Use `/swarm` for parallel forensic extraction across the 15 reference decks and parallel verification/QA when appropriate.
- **Target Audience**: IQVIA employees across consulting, commercial, and strategy teams using AI agents.

## Constraints

- **Template Era**: Strictly **IQVIA 2026 (`V4.0.0`)** (`Noto Sans` / `Noto Sans Light`, `dk2=#140B42`, `accent3..6=#00BFB3/#008F86/#43B02A/#027223`, `Cover/Divider/Closing 2026-*`, `Table of Contents-01` with `•` bullets). Never generate or ship 2024 (`V3.0.0`/`V2.0.1`) template designs.
- **Confidentiality**: `Past Projects/` is gitignored and excluded from all shareable skill artifacts.
- **Portability**: Skill must follow the standard `SKILL.md` specification and pure-Python (`python-pptx`) / self-contained packaging so it works seamlessly across **Antigravity**, **Claude** (Claude Code & Claude.ai/Desktop), and **ChatGPT** (Codex & ChatGPT Skills/Code Interpreter/GPTs) on Windows and macOS.
- **Fidelity**: Colors, fonts, sizes, margins, and templates must be empirically measured from the corpus—never guessed.

## Key Decisions

| Decision | Rationale | Outcome |
|----------|-----------|---------|
| Exclude `Past Projects/` via `.gitignore` | Prevents committing ~100MB of proprietary client decks into shareable repo | ✓ Good |
| Standard `SKILL.md` + pure-Python `python-pptx` package | Ensures compatibility across Antigravity, Claude (Code & web/Desktop), and ChatGPT (Codex & Code Interpreter/GPTs) | — Pending |
| Empirical OOXML + visual extraction before building | Ensures exact hex codes, pt sizes, EMU coordinates, and layout masters | ✓ Good |
| Strict IQVIA 2026 (`V4.0.0`) only — exclude 2024 (`V3.0.0`) | User directive: standardize strictly on IQVIA 2026 branding (`Noto Sans`, `#140B42`, `2026-*` covers/dividers/closings) | ✓ Good |
| Blind page-to-page benchmark in Phase 5 QA | Supply verbal page-by-page prompt of an existing 2026 deck (without source file access), then score side-by-side consultant fidelity | — Pending |

---
*Last updated: 2026-12-06 after initialization*
