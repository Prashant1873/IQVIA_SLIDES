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

- [ ] **SPEC-01**: Produce a canonical IQVIA Brand & Design Specification (`design-spec.json` + human-readable style guide) encoding exact tokens for colors, typography, spacing, and slide geometry
- [ ] **SPEC-02**: Define an explicit Anti-AI-Slop ruleset banning common LLM slide anti-patterns (unrequested neon gradients, oversized rounded-pill cards, decorative emojis/icons, generic 3-column fluff, missing action titles, missing source lines)
- [ ] **SPEC-03**: Document IQVIA pitch & proposal narrative grammar (pyramid principle, action-title syntax, proposal flow vs. market assessment/strategy deck flow, slide density norms)

### Template & Generation Toolkit

- [ ] **BUILD-01**: Create a sanitized, client-data-free IQVIA master `.pptx` template preserving verified slide masters, theme XML, color palette, typography, and core slide layouts
- [ ] **BUILD-02**: Build deterministic, pure-Python (`python-pptx`) programmatic slide/deck generation helpers (e.g., Cover, Divider, Executive Summary, Chevron/Approach, Matrix/Table, Data Chart, Timeline/Gantt, Closing) using the master template and design tokens — runnable across Antigravity, Claude, and ChatGPT Code Interpreter without external native binaries
- [ ] **BUILD-03**: Implement an automated deck QA/linter script that verifies slide dimensions, font families/sizes, palette compliance, text overflow/bounds, and required footer/source elements

### Shareable Skill Packaging

- [ ] **SKILL-01**: Author a clean, portable `SKILL.md` following the Agent Skills standard with progressive-disclosure `references/`, `assets/`, and `scripts/` compatible with Antigravity, Claude (Claude Code & Claude.ai/Desktop), and ChatGPT (Codex & ChatGPT Skills/Custom GPT)
- [ ] **SKILL-02**: Verify zero confidential client data, brand names, logos, or proprietary numbers from `Past Projects/` exist anywhere inside the shareable skill package
- [ ] **SKILL-03**: Provide clear employee onboarding & distribution artifacts (`README.md`, packaged `.zip`/bundle, and copy-paste/GPT instructions) covering installation across Antigravity, Claude, and ChatGPT
- [ ] **SKILL-04**: Ensure runtime compatibility across Antigravity, Claude, and ChatGPT (no platform-specific tool names hardcoded in `SKILL.md`, self-contained relative paths, fallback instructions when only Python `python-pptx` sandbox is available)

### Validation & Visual QA

- [ ] **VERIFY-01**: Generate synthetic end-to-end IQVIA pitch decks from realistic prompts using only the packaged skill
- [ ] **VERIFY-02**: Render generated slides to images and perform visual side-by-side comparison against real IQVIA reference layouts (confirming proportions, colors, typography, and absence of AI-slop)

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

## Traceability

| Requirement | Phase | Status |
|-------------|-------|--------|
| FORENSIC-01 | Phase 1 | Complete |
| FORENSIC-02 | Phase 1 | Complete |
| FORENSIC-03 | Phase 1 | Complete |
| FORENSIC-04 | Phase 1 | Complete |
| FORENSIC-05 | Phase 1 | Complete |
| SPEC-01 | Phase 2 | Pending |
| SPEC-02 | Phase 2 | Pending |
| SPEC-03 | Phase 2 | Pending |
| BUILD-01 | Phase 3 | Pending |
| BUILD-02 | Phase 3 | Pending |
| BUILD-03 | Phase 3 | Pending |
| SKILL-01 | Phase 4 | Pending |
| SKILL-02 | Phase 4 | Pending |
| SKILL-03 | Phase 4 | Pending |
| SKILL-04 | Phase 4 | Pending |
| VERIFY-01 | Phase 5 | Pending |
| VERIFY-02 | Phase 5 | Pending |

**Coverage:**
- v1 requirements: 17 total
- Mapped to phases: 17
- Unmapped: 0 ✓

---
*Requirements defined: 2026-12-06*
*Last updated: 2026-12-06 after initial definition*
