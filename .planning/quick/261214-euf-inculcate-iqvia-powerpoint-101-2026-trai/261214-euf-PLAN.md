---
phase: quick
plan: 261214-euf
type: execute
wave: 1
depends_on: []
files_modified:
  - skills/iqvia-pitch-deck/SKILL.md
  - skills/iqvia-pitch-deck/assets/design-spec.json
  - toolkit/assets/design-spec.json
  - skills/iqvia-pitch-deck/references/pitch-narrative-grammar.md
  - skills/iqvia-pitch-deck/references/brand-style-guide.md
  - skills/iqvia-pitch-deck/references/anti-ai-slop-ruleset.md
  - skills/iqvia-pitch-deck/references/chart-cookbook.md
  - skills/iqvia-pitch-deck/references/json-schema.md
  - skills/iqvia-pitch-deck/scripts/iqvia_deck_builder.py
  - toolkit/scripts/iqvia_deck_builder.py
  - skills/iqvia-pitch-deck/scripts/iqvia_deck_linter.py
  - toolkit/scripts/iqvia_deck_linter.py
  - platforms/chatgpt-custom-gpt.md
  - README.md
  - toolkit/tests/test_toolkit.py
  - dist/iqvia-pitch-deck.zip
  - Past Projects/IQVIA_Consulting training 2026_Powerpoint 101_vPresent 11thSept2026.pptx
autonomous: true
requirements:
  - PPT101-STORYTELLING
  - PPT101-WORD-DIET
  - PPT101-FORMATTING
  - PPT101-LINTER-B17
must_haves:
  truths:
    - "All learnings from IQVIA Consulting Training 2026 Presentation 101 are captured across references, SKILL.md, design-spec.json, and ChatGPT instructions without leaking client/internal names or BrandWorld URLs"
    - "Builder supports pie charts (relativity vs 100%-stacked comparability) and all 5 official IQVIA bullet glyphs"
    - "Linter enforces B-17 (anti-competitive/sensitive terms, formal contractions/slang, ordinal dates/apostrophe decades) and title line/orphan checks without false positives"
    - "Training PPTX is moved out of repo root into gitignored Past Projects/"
    - "toolkit/ and skills/iqvia-pitch-deck/ stay identical, dist/iqvia-pitch-deck.zip is rebuilt and passes confidentiality & portability audit, tests pass, and installed skills are synced"
---

# Quick Task 261214-euf: Inculcate IQVIA Consulting Training 2026 (PowerPoint 101) Learnings

## Goal
Distill every methodological, storytelling, visual-design, chart-selection, color, formatting, and Word Diet & Language rule from `IQVIA_Consulting training 2026_Powerpoint 101_vPresent 11thSept2026.pptx` into the IQVIA 2026 Pitch Deck Skill, toolkit, automated linter, and tests, then archive the proprietary training PPTX in `Past Projects/`.

## Steps
1. Update `references/pitch-narrative-grammar.md` with the 3-step deck workflow, Fact/Finding/Conclusion/Recommendation + "So What?"/"Why?" loop, Audience Calibration, Hierarchical Pyramid vs Traditional Scientific Approach, Logical Group vs Logical Chain (SCR), and the 4-consideration Sense-Check (Cosmetic, Headline, Slide Content, Implication).
2. Update `references/anti-ai-slop-ruleset.md` (adding **B-17** Word Diet, Formal Tone & Anti-Competitive Language), `references/brand-style-guide.md` (title rules, top-row Theme Colors / off-canvas swatches, 5-level bullet glyphs, paragraph spacing), `references/chart-cookbook.md` (Pie vs 100% stacked column, rank-ordering variables), `references/json-schema.md` (`pie` chart kind), `assets/design-spec.json`, `SKILL.md`, `platforms/chatgpt-custom-gpt.md`, and `README.md`.
3. Enhance `iqvia_deck_builder.py` (`pie` chart support, 5-level bullet glyphs `• - › » ▪`, optional `space_before_pt`) and `iqvia_deck_linter.py` (`B-17` language/formatting checks and title length/orphan checks), syncing `toolkit/` and `skills/iqvia-pitch-deck/`.
4. Expand `toolkit/tests/test_toolkit.py` to test `B-17` and `pie` chart generation.
5. Move `IQVIA_Consulting training 2026_Powerpoint 101_vPresent 11thSept2026.pptx` into `Past Projects/`, rebuild `dist/iqvia-pitch-deck.zip` via `package_and_audit.py`, run tests, and sync global installed skill directories.
