# IQVIA 2026 Anti-AI-Slop Ruleset

> **Purpose:** Generic LLM-generated decks fail immediately with experienced IQVIA partners and clients because they look like consumer SaaS marketing templates instead of structured life-sciences consulting deliverables. Every rule below is derived empirically from Phase 1 corpus forensics and enforced by the Phase 3 compliance linter.

---

## 1. Hard Bans (Zero Tolerance)

| # | AI-Slop / Non-IQVIA Pattern | Why It Fails | Required IQVIA 2026 Replacement |
|---|---|---|---|
| **B-01** | **Legacy 2024 (`V3.0.0`/`V2.0.1`) Styling** (`Arial` defaults, `#606B71` `dk2`, amber `#F0B323` theme accent, `+` TOC bullets, `Cover/Divider 2024-*`) | User mandated **IQVIA 2026 (`V4.0.0`)** exclusively; mixing eras signals stale templates | Use **`Noto Sans` / `Noto Sans Light`**, `#140B42` `dk2`, `#00BFB3/#008F86/#43B02A/#027223`, `•` TOC bullets, and `2026-*` layouts |
| **B-02** | **Generic AI Gradients & Dark Neon Backgrounds on Content Slides** (purple-to-pink gradients, dark-mode SaaS cards, glowing drop shadows) | IQVIA content slides are high-clarity print/boardroom documents on pure `#FFFFFF` canvas | Content slides MUST have **`#FFFFFF` background**; gradients are restricted strictly to `Cover 2026-01` D-shield (`#140B42→#005587`) and `Closing 2026-02` accent pills |
| **B-03** | **Oversized Pill Cards & Heavy Drop Shadows** (`adj=50000` rounded boxes for body containers, `outerShdw` / glow effects) | Looks like a mobile UI mockup rather than consulting slides | Use sharp `rect` or subtle `roundRect` (`adj=5000–6503`, `~0.04–0.08 in` radius) with **zero drop shadows**; reserve pill radius (`adj=50000`) strictly for small tags/badges |
| **B-04** | **Decorative Emojis & Random Stock Clipart** (`🚀`, `💡`, `✅`, `📊`, or floating multi-color cartoon illustrations) | Instantly exposes unedited AI output in executive pharma settings | Zero Unicode emojis anywhere in deck text; use clean monochrome/brand SVG icons (`0.50–0.70 in`), Harvey balls, or geometric badges only when adding semantic value |
| **B-05** | **Topic-Only / Generic Slide Titles** (`"Market Overview"`, `"Our Methodology"`, `"Agenda"`, `"Conclusion"`) | Violates consulting Pyramid Principle; forces the reader to hunt for the "so-what" | Every content slide MUST have an **action title** (`24 pt` Bold `#2B3A42`) using **`<Eyebrow> \| <Quantified or decision-oriented takeaway>`** (`#00A3E0` prefix before/including `\|`) |
| **B-06** | **Default PowerPoint Chart Clutter** (native `<c:legend>` boxes, horizontal gridlines, visible Y-axis ticks + bars simultaneously, round markers on line charts, PowerPoint default Office blue/orange palette) | **236/236** empirical IQVIA output charts omit `<c:legend>` and gridlines | Always set `has_legend = False`, hide `valAx` + gridlines on stacked bars/cols (`overlap=100`, `gapWidth=80`), place centered `8–12 pt` data labels inside bars, use `1.5 pt` markerless lines, and apply exact `V4.0.0` series colors |
| **B-07** | **Default PowerPoint Blue-Striped Tables** (unmodified Office table styles with heavy blue borders or missing col-0 left alignment) | Fails consulting table density & crispness norms | Use `#005587` or `#00A3E0` headers (`11–14 pt` Bold `#FFFFFF`), `#FFFFFF`/`#F2F2F2` alternating rows (`10–12 pt` `#2B3A42`), `1.0 pt` `#CED9DF` inner grid + `#2B3A42` outer rules |
| **B-08** | **Cookie-Cutter 3-Column AI Filler** (3 identical boxes with 1 icon + 1 generic bold phrase + 2 fluffy sentences on every slide) | Screams "AI prompt output" instead of bespoke analytical structure | Match slide structure to content: mix **Chevron + Matrix**, **50/50 Chart + Table + Takeaway**, **2×2 Matrix**, **4-Col Heavy Content**, **Gantt**, and **Harvey Ball Grids** |
| **B-09** | **Center-Aligned Body Paragraphs & Oversized Padding** (centered multi-line prose, huge `18–22 pt` body text with 40% empty whitespace) | Reduces information density and breaks left-aligned consulting scan lines | Left-align all body/bullet text (`11–14 pt`, `12 pt` standard; `10 pt` in 4-col), bold lead-in phrases (`**Key Driver:** ...`), and keep `0.421 in` left margin |
| **B-10** | **Missing Slide Chrome (Footer, Logo, Slide Number) or Off-Grid Coordinates** | Looks unfinished or stitched together from random templates | Every content slide MUST preserve the footer `[0.421, 6.986]` (`8 pt` `#2B3A42` with `Source:` / breadcrumb), IQVIA logo `[11.348, 7.148, 1.250, 0.236]`, and slide number `[12.821, 7.157]` (`8 pt` `#959CA0`) |
| **B-11** | **Non-Standard Fonts or Sizes** (`Inter`, `Roboto`, `Calibri`, `Aptos`, `Arial`, `28 pt` un-overridden action titles, `>16 pt` body bullets) | Breaks typography scale and wraps awkwardly across Windows/macOS | Enforce **`Noto Sans`** / **`Noto Sans Light`** strictly; keep action titles at `24 pt` (`22 pt` max wrap), body at `11–14 pt`, and footers at `8 pt` |
| **B-12** | **Text Overflow & Overlapping Elements** (bullet lists spilling below `y = 6.868 in` onto footer chrome, or shapes extending past `x = 12.821 in`) | Instant visual defect in client meetings | Strictly constrain all content inside `[0.421, 1.407, 12.400, 5.462]` (or `y=1.862, h=5.006` with subhead) |
| **B-13** | **Alpha Transparency on Content Shapes** (PowerPoint shape fill transparency slider `<a:alpha>`) | Per IQVIA `V4.0.0` guidance, transparent fills fail to print/export cleanly to PDF | Use solid official `75% / 50% / 25%` tint hexes from `design-spec.json` (`official_tint_ladder`) instead |

---

## 2. Consulting Tone & Copywriting Guardrails

- **No AI Hype Adjectives:** Ban `"revolutionary"`, `"game-changing"`, `"unlocking synergies"`, `"cutting-edge"`, `"holistic ecosystem"`, `"seamless end-to-end journey"`, `"delve"`.
- **Quantified, Sober Consulting Register:** Use precise pharma/commercial phrasing (`"~11–12 weeks"`, `"addressed across 4 sequential modules"`, `"~60–65% share"`, `"Phase 1–4 deliverables"`, `"Illustrative"` tags on sample exhibits).
- **Bold Lead-Ins in Lists:** Format analytical bullets as **`<Bold 2–4 word anchor>:`** `<Concise factual detail>` rather than full prose paragraphs.
- **Explicit Source & Scope Footers:** Every data/chart/table slide cites `Source: <Dataset / Secondary / Primary Research>; Notes: ...` or the deck context breadcrumb (`IQVIA Proposal | <Topic> | <Month Year>`) in the `8 pt` footer zone.
