# IQVIA 2026 JSON Deck Schema (`generate_from_json.py`)

Use with: `python scripts/generate_from_json.py <deck_spec.json> <output.pptx>`

Top-level JSON keys:
- `"footer_text"`: `string` (default applied to all content slides)
- `"slides"`: `array` of slide objects, each requiring `"type"` plus fields below. All content slides also accept optional `"corner_tag": ["TAG", "#005587"]` or `"breadcrumb_tabs": [["Tab 1", "Tab 2"], 0]`.

Bold-lead bullets: use `["Bold lead: ", "Normal body text"]` anywhere a paragraph/bullet accepts rich text; prefix `"  - "` for indented level-1 sub-bullets.

| `"type"` | Key Fields |
|---|---|
| `cover` | `eyebrow`, `title`, `client_line`, `date_text`, `layout_name?` |
| `toc` | `items` (`string[]`), `active_index?` (`0`-based or `null`), `title?` |
| `divider` | `eyebrow`, `title`, `layout_name?` |
| `closing` | `title?`, `contacts?` (`[[name, meta], ...]`), `layout_name?` |
| `background_questions` | `eyebrow`, `takeaway`, `top_banner?`, `top_bullets`, `bottom_banner?`, `questions`, `subhead?` |
| `objectives` | `eyebrow`, `takeaway`, `top_header`, `top_bullets`, `bottom_header`, `bottom_bullets`, `subhead?` |
| `chevron_approach` | `eyebrow`, `takeaway`, `row_labels?` (`["Description"]` or 2-row), `phases` (`[{title, badge?, description|activities, deliverables?, callout?, mini_table?}]`) |
| `process_steps` | `eyebrow`, `takeaway`, `banner?`, `direction?` (`"vertical"|"horizontal"`), `steps` (`[{badge?, title, text, color?}]`) |
| `columns` | `eyebrow`, `takeaway`, `top_banner?`, `style?` (`"header_card"|"outlined"`), `item_style?` (`"bullets"|"numbered"`), `columns` (`[{header, intro?, bullets, color?, bottom_callout?}]`) |
| `action_rows` | `eyebrow`, `takeaway`, `style?` (`"rows"|"tiles"`), `items` (`[{badge?, headline, text?, bullets?, color?}]`) |
| `kpi_strip` | `eyebrow`, `takeaway`, `kpis` (`[{value, label, sublabel?, color?}]`), `pillars?` (`[{header, bullets}]`) |
| `matrix_table` | `eyebrow`, `takeaway`, `headers`, `rows` (strings, bullet lists, or `{text, subnote?, subnote_color?, bold?}`), `col_widths?`, `col_aligns?`, `harvey_cols?`, `rag_cells?` (`{"r,c": "green|amber|red"}`), `merge_spans?` (`[[r1,c1,r2,c2]]`), `header_color?`, `total_row?`, `takeaway_strip?`, `sidebar?` (`{title, headline?, bullets, harvey_legend?}`) |
| `matrix_2x2` | `eyebrow`, `takeaway`, `quadrants` (`[{header, bullets, color?}]` up to 4) |
| `bubble_quadrant` | `eyebrow`, `takeaway`, `x_axis` (`{label, low_label?, high_label?, mid?}`), `y_axis` (`{label, mid?}`), `quadrants` (`{top_left, top_right, bottom_left, bottom_right}`), `sweet_spot?`, `bubbles` (`[{label, x, y, size, color?, highlight_border?, in_label?}]`), `legend_groups?`, `size_note?`, `footnote?` |
| `line_chart` | `eyebrow`, `takeaway`, `categories`, `series` (`[[name, vals]]`), `chart_title?`, `colors?`, `data_label_fmt?`, `show_markers?`, `hide_val_axis?`, `highlight_windows?` (`[{start_cat, end_cat, color?}]`), `callout?`, `callout_position?` (`"inside"\|"right"\|"bottom"`) |
| `bar_chart` | `eyebrow`, `takeaway`, `kind` (`"column_clustered"\|"column_stacked"\|"column_stacked_100"\|"bar_clustered"\|"bar_stacked"\|"bar_stacked_100"\|"pie"\|"doughnut"\|"waterfall"`), `categories` + `series` OR `waterfall_steps`, `chart_title?`, `colors?`, `point_colors?`, `totals?`, `totals_fmt?`, `data_label_fmt?`, `cagr_pill?`, `cagr_column?` (`{header, items}` — note `series[0]` sits at bottom of stacked column, so align order accordingly), `table_spec?`, `callout?` |
| `chart_table_split` | `eyebrow`, `takeaway`, `chart_position?` (`"left"\|"right"`), `chart_spec` (`{kind, title?, categories, series, waterfall_steps?, colors?, data_label_fmt?, point_colors?, hide_legend?}`), `table_spec?`, `callout?` |
| `small_multiples` | `eyebrow`, `takeaway`, `cols?` (set `3` or `4` for 2-row 6/8-panel grids), `top_banner?`, `shared_legend?` (`[[label, hex]]`), `legend_position?` (`"top"\|"bottom"`), `sidebar?` (`{headline?, bullets}`), `charts` (`[{title?, badge?, subtitle?, kind, categories, series, colors?, legend?: bool, header_color?, show_markers?, hide_val_axis?, waterfall_steps?, totals?, totals_fmt?, cagr_pill?, center_kpi?, callout?, data_label_fmt?}]`), `bottom_table?` |
| `gantt_timeline` | `eyebrow`, `takeaway`, `num_weeks`, `phases` (`[{name, subtitle?, start_week, end_week}]`), `milestones?` (`[{label, week, kind: "workshop"|"interim"|"final"}]`), `phase_gates?`, `governance_note?` |
| `case_study` | `eyebrow`, `takeaway`, `case_number`, `summary_label`, `summary_text`, `left_title`, `left_bullets`, `right_title`, `right_bullets` |
| `team_bio_table` | `eyebrow`, `takeaway`, `members` (`[{role, name_title, expertise}]`) |
