# IQVIA 2026 Chart & Visual Data Cookbook

All charts strictly follow IQVIA `V4.0.0` standards (`has_legend=False` native `<c:legend>`, hidden gridlines, `Noto Sans` bold data labels, crisp `#2B3A42` category baseline, and official theme hex sequences).

## Chart Selection Matrix

| Analytical Need | Archetype / `type` | Key Parameters & IQVIA Conventions |
|---|---|---|
| **Timeline / Workplan** | `gantt_timeline` (`add_gantt_timeline_slide`) | `num_weeks` (`8–12`), `phases` (`homePlate` `#88D4FF` bars), `phase_gates` (`lgDash`), `milestones` (`workshop` ★ / `interim` ▲ / `final` teal ▲), `governance_note`. |
| **2×2 Quantitative Positioning** | `bubble_quadrant` (`add_bubble_quadrant_slide`) | Normalized `x, y ∈ [0, 100]`, `size ∈ [1, 100]`, `#DBFFD6` `sweet_spot="top_right"`, `highlight_border: true` for client presence, `footnote` scoring formula. |
| **Seasonality / Multi-Period Line** | `line_chart` (`add_line_chart_slide`) | Multi-series `1.75 pt` crisp lines, `show_markers=False` (or `True`), bottom `—` color-line legend, optional `highlight_windows` dashed peak boxes, `#FCF0D3` `callout`. |
| **Stacked / Grouped Bar & Column** | `bar_chart` (`add_bar_chart_slide`) | `kind`: `column_clustered`, `column_stacked`, `column_stacked_100` (best for **comparability** across entities), `bar_clustered`, `bar_stacked`, `bar_stacked_100`, `pie` (best for **relativity** within a single entity); supports `totals`, sloping `cagr_pill`, `cagr_column` rail (align order bottom-to-top to match `series[0]` at column base), optional `table_spec` + `callout`. **Rank-order** categories highest-to-lowest when highlighting top-contributor differences across products/markets. |
| **Bridge / Waterfall Driver Analysis** | `bar_chart` with `kind: "waterfall"` | Pass `waterfall_steps`: `[{"label": "2024", "value": 100, "kind": "total"}, {"label": "Vol Growth", "value": 24}, {"label": "Price", "value": -9}, {"label": "2026", "value": 115, "kind": "total"}]`. Uses hidden base spacer + `#005587` total / `#43B02A` (`+`) / `#DA291C` (`-`). |
| **Chart + Table 50/50 Split** | `chart_table_split` (`add_chart_table_split_slide`) | `chart_position: "left" \| "right"`, supports all bar/column/line/doughnut/pie/waterfall kinds, `point_colors`, companion `table_spec` (`merge_spans`, `total_row`), and `callout`. |
| **Pie, Doughnut & Mixed Split Dashboards** | `small_multiples` (`add_small_multiples_slide`) | Combine `column_stacked`, `pie` (single-entity **relativity**), or `doughnut` (`center_kpi`, auto-scaled white slice `%` labels `[90, 10]` → `90%`, `65%` hole) + per-panel `legend: true` & `callout` or `bottom_table`. Use `column_stacked_100` / `bar_stacked_100` instead when **comparability** across entities is the main message. |
| **Small-Multiples Grid (2–8 Panels)** | `small_multiples` with `cols` | `cols: 3` (2×3 6-panel) or `cols: 4` (2×4 8-panel) or 1-row (`2–6` panels); unified `top_banner`, single `shared_legend`, `totals`, and optional right `#FCF0D3` `sidebar`. Auto-scales `[16, 34]` or `[0.16, 0.34]` on `*_100` charts. |
| **Harvey Ball / RAG Matrix** | `matrix_table` (`add_matrix_table_slide`) | Numeric `[25, 50, 75, 100]` scores rendered as native OOXML Harvey balls in `harvey_cols`, RAG tints, `merge_spans`, and optional right `sidebar` alignment scale. |
