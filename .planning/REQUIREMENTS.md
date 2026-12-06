# Requirements: IQVIA Pitch Deck Skill

**Defined:** 2026-12-06
**Core Value:** Generated pitch decks look unmistakably like they were crafted by an experienced IQVIA consultant—matching exact theme colors, fonts, font sizes, slide templates, recurring elements, and slide dimensions—with zero generic AI styling artifacts.

## v1 Requirements

Requirements for initial release. Each maps to roadmap phases.

### Corpus Forensics

- [x] **FORENSIC-01**: Extract exact slide dimensions (width/height in inches & EMUs), aspect ratio, margins, and grid/safe-zone coordinates across all 14 `.pptx` decks (and PDF reference) in `Past Projects/`
- [x] **FORENSIC-02**: Extract exact theme color palettes (theme color slots, primary/secondary/accent hex & RGB values, neutral grays, chart series color sequences, dark vs. light slide variants)
- [x] **FORENSIC-03**: Extract exact font families, font weights, and point-size hierarchy across slide roles (cover title/subtitle, section divider, action title, kicker/eyebrow, column/box headers, body bullets, tables, footnotes/sources, slide numbers)
- [x] **FORENSIC-04**: Inventory slide masters, slide layouts, cover/divider/closing templates, and recurring slide chrome (IQVIA logo placement, top bars, section trackers, source/copyright footers)
- [x] **FORENSIC-05**: Catalog recurring consulting visual elements and layout archetypes (callout boxes, chevron/process flows, Harvey balls, 2x2 and comparison matrices, structured tables, native charts, icon styles, card/border conventions)

### Brand Specification & Anti-AI-Slop Rules

- [x] **SPEC-01**: Produce a canonical **IQVIA 2026 (`V4.0.0`)** Brand & Design Specification (`design-spec.json` + human-readable style guide) encoding exact tokens for colors (`#140B42`, `#00A3E0`, `#005587`, `#00BFB3`, `#008F86`, `#43B02A`, `#027223`, `#2B3A42`), typography (`Noto Sans` / `Noto Sans Light`), spacing, and slide geometry — excluding legacy 2024 (`V3.0.0`) templates
- [x] **SPEC-02**: Define an explicit Anti-AI-Slop ruleset banning common LLM slide anti-patterns (unrequested neon gradients, oversized rounded-pill cards, decorative emojis/icons, generic 3-column fluff, missing action titles, missing source lines)
- [x] **SPEC-03**: Document IQVIA pitch & proposal narrative grammar (pyramid principle, action-title syntax, proposal flow vs. market assessment/strategy deck flow, slide density norms)

### Template & Generation Toolkit

- [x] **BUILD-01**: Create a sanitized, client-data-free **IQVIA 2026 (`V4.0.0`)** master `.pptx` template preserving verified 2026 slide masters, theme XML, color palette, `Noto Sans` typography, and core 2026 slide layouts (never 2024 layouts)
- [x] **BUILD-02**: Build deterministic, pure-Python (`python-pptx`) programmatic slide/deck generation helpers (e.g., Cover, Divider, Executive Summary, Chevron/Approach, Matrix/Table, Data Chart, Timeline/Gantt, Closing) using the master template and design tokens — runnable across Antigravity, Claude, and ChatGPT Code Interpreter without external native binaries
- [x] **BUILD-03**: Implement an automated deck QA/linter script that verifies slide dimensions, font families/sizes, palette compliance, text overflow/bounds, and required footer/source elements

### Shareable Skill Packaging

- [x] **SKILL-01**: Author a clean, portable `SKILL.md` following the Agent Skills standard with progressive-disclosure `references/`, `assets/`, and `scripts/` compatible with Antigravity, Claude (Claude Code & Claude.ai/Desktop), and ChatGPT (Codex & ChatGPT Skills/Custom GPT)
- [x] **SKILL-02**: Verify zero confidential client data, brand names, logos, or proprietary numbers from `Past Projects/` exist anywhere inside the shareable skill package
- [x] **SKILL-03**: Provide clear employee onboarding & distribution artifacts (`README.md`, packaged `.zip`/bundle, and copy-paste/GPT instructions) covering installation across Antigravity, Claude, and ChatGPT
- [x] **SKILL-04**: Ensure runtime compatibility across Antigravity, Claude, and ChatGPT (no platform-specific tool names hardcoded in `SKILL.md`, self-contained relative paths, fallback instructions when only Python `python-pptx` sandbox is available)

### Validation & Visual QA

- [x] **VERIFY-01**: Generate a blind pitch deck using **only the packaged skill** from a page-by-page verbal description of an existing IQVIA 2026 reference pitch deck in `Past Projects/` (no access to the reference `.pptx` file)
- [x] **VERIFY-02**: Render both the generated deck and the real IQVIA 2026 reference deck to slide-by-slide images and perform an apples-to-apples, page-to-page comparison with a quantitative consultant-fidelity scorecard (geometry, palette, typography, layout/elements, action titles, zero AI-slop)
- [x] **VERIFY-03**: Iteratively improve `skills/iqvia-pitch-deck/` (and `toolkit/` + `dist/iqvia-pitch-deck.zip`) to fix every visual, typographic, structural, or layout gap surfaced by the comparison, then re-generate, re-render, and re-score until parity with an experienced IQVIA consultant is achieved
- [x] **VERIFY-04**: Generate an additional net-new synthetic IQVIA pitch deck and verify linter + visual QA pass with zero errors
- [x] **VERIFY-05**: Iterate blind page-to-page benchmarks across multiple diverse IQVIA 2026 (`V4.0.0`) deck archetypes (e.g., Kick-off/Workplan, Brand Diagnosis/Market Assessment, Competitor Benchmarking/IOC) to build generalizable composable primitives without hyperfitting to any single deck

## v2 Requirements

Deferred to future release. Tracked but not in current roadmap.

### Extended Capabilities

- **EXT-01**: Support automated Excel/CSV data ingestion into native IQVIA-styled PowerPoint charts (stacked bars, waterfalls, Mekko-style layouts)
- **EXT-02**: Add specialized therapeutic-area or practice-specific sub-templates (e.g., Market Access, Brand Strategy, MedTech) if design diverges across practices

## Out of Scope

| Feature | Reason |
|---------|--------|
| Shipping `Past Projects/` files or client assets in the skill | Proprietary client confidentiality and repo size (~100MB) |
| Dependence on paid PowerPoint add-ins (e.g., think-cell) | Employees must be able to open and edit generated decks in standard PowerPoint |
| Hosted web UI or SaaS deck builder | Goal is a portable file-based AI agent skill employees install locally |
| Legacy 2024 (`V3.0.0` / `V2.0.1`) template support | Explicitly excluded per user directive: work strictly with IQVIA 2026 (`V4.0.0`) template only |

## Traceability

| Requirement | Phase | Status |
|-------------|-------|--------|
| FORENSIC-01 | Phase 1 | Complete |
| FORENSIC-02 | Phase 1 | Complete |
| FORENSIC-03 | Phase 1 | Complete |
| FORENSIC-04 | Phase 1 | Complete |
| FORENSIC-05 | Phase 1 | Complete |
| SPEC-01 | Phase 2 | Complete |
| SPEC-02 | Phase 2 | Complete |
| SPEC-03 | Phase 2 | Complete |
| BUILD-01 | Phase 3 | Complete |
| BUILD-02 | Phase 3 | Complete |
| BUILD-03 | Phase 3 | Complete |
| SKILL-01 | Phase 4 | Complete |
| SKILL-02 | Phase 4 | Complete |
| SKILL-03 | Phase 4 | Complete |
| SKILL-04 | Phase 4 | Complete |
| VERIFY-01 | Phase 5 | Complete |
| VERIFY-02 | Phase 5 | Complete |
| VERIFY-03 | Phase 5 | Complete |
| VERIFY-04 | Phase 5 | Complete |
| VERIFY-05 | Phase 5 | Complete |

**Coverage:**
- v1 requirements: 20 total
- Mapped to phases: 20
- Unmapped: 0 ✓

---
*Requirements defined: 2026-12-06*
*Last updated: 2026-12-06 after initial definition*
