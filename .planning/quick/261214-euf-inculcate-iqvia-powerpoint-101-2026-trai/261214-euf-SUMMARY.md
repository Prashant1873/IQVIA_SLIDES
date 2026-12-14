---
phase: quick
plan: 261214-euf
subsystem: skill-rules-builder-linter
tags: [presentation-101, storytelling, word-diet, formatting, pie-chart, B-17]
status: complete
---

# Quick Task 261214-euf Summary

Inculcated all learnings from IQVIA's official 2026 training deck (`IQVIA_Consulting training 2026_Powerpoint 101_vPresent 11thSept2026.pptx`) across the skill documentation, design spec, builder, automated linter, unit tests, distributable zip, and installed global skills, and moved the proprietary training PPTX into `Past Projects/`.

## Key Learnings Integrated
1. **Storytelling, Pyramid Logic & Sense-Check (`references/pitch-narrative-grammar.md`, `SKILL.md`):**
   - 3-step slide workflow (*Identify insights & draft storyline* → *Define deck logic & slide structure* → *Optimize formatting & language*), **one message per slide**, and medium selection (*Text | Table | Chart | Conceptual graphics*).
   - **Four Statement Types & "So What?" / "Why?" Loop:** *Fact (info)*, *Finding (insight)*, *Conclusion (IQVIA judgment/cause-effect)*, and *Recommendation ("should/must/needs to")*, sequenced *Findings → Conclusions → Recommendations* and calibrated to interim vs. final deliverables and stakeholder seniority.
   - **Vertical & Horizontal Logic** + **Hierarchical Pyramid** (Logical Group vs. Logical Chain: *Situation → Comment → Resolution*).
   - **4-Point Sense-Check:** *Cosmetic → Headline → Slide Content → Implication*.
2. **Word Diet, Grammar & Legal Compliance (`references/anti-ai-slop-ruleset.md`, `iqvia_deck_linter.py`, `SKILL.md`, `platforms/chatgpt-custom-gpt.md`):**
   - Added **B-17** covering the 5 Word Diet rules (active voice, action in verb, shortest word, quantify instead of adverbs/hedges, eliminate `There is / It is`), standard numbers/abbreviations (`000`/`K`, `M`/`Mn`, `Bn`, spell out 1–9 except stats/units/mixed >9), dates without ordinals (`29 June 2006`), decades without apostrophes (`1950s`), disease/acronym/brand-vs-molecule capitalization, parallel writing, no contractions/slang, and prohibited anti-competitive/sensitive vocabulary (`lobbying`, `influencing`, `defending`, `gouging`, `reaping`, `blocking`, `dominating`, etc.).
3. **Formatting, Colors & Chart Selection (`references/brand-style-guide.md`, `references/chart-cookbook.md`, `references/json-schema.md`, `assets/design-spec.json`, `iqvia_deck_builder.py`):**
   - Title rules (max 2 lines, no orphan/hanging words, shorten wording instead of widening title box) and subhead "why / so what" takeaway rule.
   - Top-row Theme Colors / off-canvas swatches only (`100%` preference, zero Microsoft tint rows, zero alpha transparency).
   - Updated `_apply_bullet` in `iqvia_deck_builder.py` to the exact 5-level IQVIA glyph ladder (`• - › » ▪`), added optional `space_before_pt` (`6–12 pt` main / `3–10 pt` sub-bullet), and added `pie` chart support (*relativity* vs. `100%` stacked *comparability*) plus category rank-ordering guidance.
4. **Repository Hygiene:**
   - Moved `IQVIA_Consulting training 2026_Powerpoint 101_vPresent 11thSept2026.pptx` to gitignored `Past Projects/`.

## Verification
- `python toolkit/tests/test_toolkit.py`: Passed (`16` slides including `pie` chart and sub-bullets, `0` errors, `0` warnings; AI-slop test caught `B-04`, `B-05`, `B-06`, `B-10`, `B-11`, `B-14`, `B-15`, `B-17`).
- `python toolkit/tests/test_boxed_text.py`: Passed (`3` tests OK).
- `python .planning/phases/04-packaging/package_and_audit.py`: Built `dist/iqvia-pitch-deck.zip` (`2,367,928` bytes), `15` shareable files scanned, `0` leaks, JSON CLI verified.
- Installed and synced updated `iqvia-pitch-deck` skill to `.agents`, `.claude`, `.codex`, and `.gemini/config/skills`.
