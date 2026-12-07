---
phase: quick
plan: 261208-1yv
subsystem: skill-rules-and-toolkit
tags: [anti-ai-slop, linter, deck-builder, cards, B-14, B-15]
status: complete
---

# Quick Task 261208-1yv Summary

Added two hard design rules (`B-14` and `B-15`) per user review and enforced them across documentation, builder templates, automated linter, tests, distributable zip, and global install:

1. **B-14 — No Single-Side Darker/Colored Accent Borders on Cards:**
   - Removed the left-side accent bar (`bar_l`) from `add_columns_slide` (`bottom_callout`), and the top-side accent bars (`top_bar` / `top_b`) from `add_kpi_strip_slide` and `add_action_rows_slide(style="tiles")` in `iqvia_deck_builder.py`, replacing them with uniform `0.75 pt` all-around borders (`#CACED0` / accent).
   - Added automated `B-14` detection to `iqvia_deck_linter.py` flagging thin textless accent stripes along a single edge (left/right/top/bottom) of any card shape.
2. **B-15 — No Nested Cards (Card-Inside-Card Containers):**
   - Documented explicit bans and consulting alternatives (clean 2-col table under banner, side-by-side single-level columns on `#FFFFFF`, or `0.75 pt #CED9DF` hairline dividers inside a flat container) across `anti-ai-slop-ruleset.md`, `brand-style-guide.md`, `SKILL.md`, `design-spec.json`, `platforms/chatgpt-custom-gpt.md`, and `README.md`.
   - Added automated `B-15` detection to `iqvia_deck_linter.py` flagging non-chart card shapes nested inside another non-chart card shape.

## Verification
- `python toolkit/tests/test_toolkit.py`: Passed (`15` slides, `0` errors, `0` warnings; AI-slop test caught `B-04`, `B-05`, `B-06`, `B-10`, `B-11`, `B-14`, `B-15`).
- All archetype smoke run (`background_questions`, `columns`, `process_steps`, `action_rows`, `bubble_quadrant`, `line_chart`, `bar_chart` waterfall, `small_multiples`, `matrix_table`): `0` errors, `0` warnings.
- Rebuilt `dist/iqvia-pitch-deck.zip`.
