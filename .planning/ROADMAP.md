# Roadmap: IQVIA Pitch Deck Skill

## Overview

This project reverse-engineers authentic IQVIA consulting and pitch decks from the `Past Projects/` corpus and distills those empirical findings into a portable, shareable AI agent skill (`SKILL.md` + sanitized master template + deterministic generator & linter). Across five phases, we extract exact slide geometry, theme colors, typography, masters, and visual patterns; formalize an IQVIA Brand Specification and Anti-AI-Slop ruleset; build a clean master `.pptx` template and programmatic toolkit; package the cross-agent skill with confidentiality scrubbing; and validate end-to-end pitch deck generation with rendered visual QA.

## Phases

**Phase Numbering:**
- Integer phases (1, 2, 3): Planned milestone work
- Decimal phases (2.1, 2.2): Urgent insertions (marked with INSERTED)

- [x] **Phase 1: Corpus Forensics & Design Extraction** - Parse all 14 `.pptx` files and PDF reference in `Past Projects/` (using `/swarm` parallel workers where helpful) to measure exact slide sizes, theme colors, fonts, font sizes, masters/templates, and recurring consulting elements. (Completed 2026-12-06)
- [x] **Phase 2: Brand Specification & Anti-AI-Slop Ruleset** - Synthesize empirical findings into machine- and human-readable design tokens, pitch narrative anatomy, and explicit bans on generic AI slide patterns. (Completed 2026-12-06)
- [x] **Phase 3: Sanitized Master Template & Deck Toolkit** - Construct a clean, client-data-free IQVIA `.pptx` master template, deterministic slide-archetype builders, and an automated style/layout compliance linter. (Completed 2026-12-06)
- [x] **Phase 4: Shareable Skill Packaging & Distribution** - Author the portable `SKILL.md` package (`references/`, `assets/`, `scripts/`), scrub all proprietary references, and write employee installation guides for Antigravity, Claude Code, Codex, and compatible agents. (Completed 2026-12-06)
- [ ] **Phase 5: End-to-End Validation & Visual QA** - Generate realistic synthetic IQVIA pitch decks using the skill, render slides to images, run automated linting, and visually benchmark against real IQVIA decks.

## Phase Details

### Phase 1: Corpus Forensics & Design Extraction
**Goal**: Empirically extract and document every visual, typographic, geometric, structural, and element-level pattern from the `Past Projects/` IQVIA deck corpus.
**Depends on**: Nothing (first phase)
**Requirements**: [FORENSIC-01, FORENSIC-02, FORENSIC-03, FORENSIC-04, FORENSIC-05]
**Success Criteria** (what must be TRUE):
  1. Complete forensic inventory covers all 14 `.pptx` files (and PDF reference) with exact slide width/height, aspect ratio, margins, and header/footer coordinates.
  2. Exact IQVIA color palette (hex/RGB values, theme slots, chart series colors, dark/light slide variants) is documented with frequency and role evidence.
  3. Complete font family, weight, and point-size hierarchy is measured across cover, divider, action title, kicker, body, table, and footnote roles.
  4. Slide masters, layouts, and recurring consulting components (chevrons, Harvey balls, callouts, matrices, charts, tables, footers) are cataloged with structural blueprints.
**Plans**: TBD

### Phase 2: Brand Specification & Anti-AI-Slop Ruleset
**Goal**: Formalize the **IQVIA 2026 (`V4.0.0`)** forensic findings into an unambiguous design specification, pitch narrative framework, and strict anti-AI-slop guardrails (excluding legacy 2024 templates).
**Depends on**: Phase 1
**Requirements**: [SPEC-01, SPEC-02, SPEC-03]
**Success Criteria** (what must be TRUE):
  1. Machine-readable design token file (`design-spec.json`) and concise style manual lock strictly to IQVIA 2026 (`V4.0.0`) colors (`#140B42`, `#00A3E0`, `#005587`, `#00BFB3`, `#008F86`, `#43B02A`, `#027223`, `#2B3A42`), `Noto Sans` / `Noto Sans Light` typography, margins, and element spacing.
  2. Explicit Anti-AI-Slop ruleset enumerates banned patterns (unrequested gradients, floating pill cards, decorative icons/emojis, vague titles, missing source footers, and legacy 2024 styles) with IQVIA 2026-compliant replacements.
  3. Pitch/proposal structural playbook defines standard IQVIA deck flow, action-title phrasing rules, and layout-selection decision matrix.
**Plans**: TBD

### Phase 3: Sanitized Master Template & Deck Toolkit
**Goal**: Build a clean, client-data-free **IQVIA 2026 (`V4.0.0`)** `.pptx` master template, reusable pure-Python (`python-pptx`) slide builders, and an automated compliance validator.
**Depends on**: Phase 2
**Requirements**: [BUILD-01, BUILD-02, BUILD-03]
**Success Criteria** (what must be TRUE):
  1. Sanitized IQVIA 2026 master `.pptx` template contains verified `V4.0.0` theme XML, color palette, `Noto Sans` typography, and core 2026 slide layouts (`Cover 2026-01`, `Table of Contents-01`, `Divider 2026-02`/`2026-08`, `Closing 2026-01`/`2026-02`, content layouts) with zero client-specific text or images.
  2. Programmatic pure-Python (`python-pptx`) builder scripts can construct core IQVIA pitch slide archetypes (Cover, TOC, Divider, Executive Summary, Approach/Chevron, Comparison/2x2 Matrix, Data Chart, Timeline, Closing) adhering to 2026 design tokens.
  3. Automated QA/linter script inspects any generated `.pptx` and flags off-palette colors, non-2026 fonts/sizes, boundary overflows, or missing chrome/footers.
**Plans**: TBD

### Phase 4: Shareable Skill Packaging & Distribution
**Goal**: Package the knowledge, template, builders, and validator into a portable, confidential-safe `SKILL.md` bundle compatible across Antigravity, Claude, and ChatGPT.
**Depends on**: Phase 3
**Requirements**: [SKILL-01, SKILL-02, SKILL-03, SKILL-04]
**Success Criteria** (what must be TRUE):
  1. Skill directory contains a valid, concise `SKILL.md` with progressive-disclosure `references/`, `assets/`, and `scripts/` free of platform-specific tool names or non-standard dependencies.
  2. Packaging supports Antigravity (`.agents/skills/`), Claude (Claude Code `.claude/skills/` and Claude.ai/Desktop `.zip` skill upload), and ChatGPT (Codex `.codex/skills/` + ChatGPT Custom GPT / Code Interpreter bundle).
  3. Automated/manual audit confirms zero client names, therapeutic figures, or proprietary deck artifacts from `Past Projects/` exist anywhere inside the skill package.
  4. Distribution `README.md` gives IQVIA employees clear installation instructions and prompt examples for Antigravity, Claude, and ChatGPT.
**Plans**: TBD

### Phase 5: End-to-End Validation & Visual QA
**Goal**: Prove that an AI agent using only the shareable skill produces authentic, consulting-grade IQVIA 2026 pitch decks via a blind page-to-page verbal benchmark against an existing IQVIA 2026 deck plus consultant-fidelity scoring.
**Depends on**: Phase 4
**Requirements**: [VERIFY-01, VERIFY-02, VERIFY-03, VERIFY-04, VERIFY-05]
**Success Criteria** (what must be TRUE):
  1. Using **only the packaged skill** and a **page-by-page verbal description** of an existing IQVIA 2026 pitch deck (with zero access to the original `.pptx`), the agent generates a complete pitch deck.
  2. Both the generated deck and the original IQVIA 2026 reference deck are rendered to slide-by-slide PNGs and evaluated via an **apples-to-apples page-by-page visual & structural comparison** with a scored consultant-fidelity rubric (geometry, palette, typography, layout/elements, action-title craft, zero AI-slop).
  3. All generated slides pass the automated compliance linter with zero errors, and a net-new synthetic IQVIA pitch deck also passes full visual QA.
**Plans**: TBD

## Progress

**Execution Order:**
Phases execute in numeric order: 1 → 2 → 3 → 4 → 5

| Phase | Plans Complete | Status | Completed |
|-------|----------------|--------|-----------|
| 1. Corpus Forensics & Design Extraction | 1/1 | Complete | 2026-12-06 |
| 2. Brand Specification & Anti-AI-Slop Ruleset | 1/1 | Complete | 2026-12-06 |
| 3. Sanitized Master Template & Deck Toolkit | 1/1 | Complete | 2026-12-06 |
| 4. Shareable Skill Packaging & Distribution | 1/1 | Complete | 2026-12-06 |
| 5. End-to-End Validation & Visual QA | 2/2 | Complete | 2026-12-06 |
