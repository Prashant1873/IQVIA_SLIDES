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
| **B-14** | **Single-Side Darker/Colored Accent Borders on Cards** (a thick accent stripe/bar along only the left or top edge of a card or callout box) | Pure SaaS/AI-slop artifact (`border-left` / `border-top` web-card look) never built by human consulting teams | Use a borderless solid tint (`#F2F2F2`, `#E1EEF9`, `#FCF0D3`), a uniform all-around border (`0.75–1.5 pt`), or a full-width text header band (`0.38–0.50 in`) |
| **B-15** | **Nested Cards (Card-Inside-Card Containers)** (placing shaded or bordered sub-cards inside an outer card box, e.g., before/after boxes inside an outer rounded card) | Looks robotic and over-boxed; wastes horizontal padding and signals AI-generated slides | Keep containment to **max 1 card level**: use a clean 2-column table under a top banner, side-by-side single-level cards on `#FFFFFF`, or a thin `0.75 pt #CED9DF` hairline divider inside a single flat container |
| **B-16** | A separate text box layered over a card, badge, banner, callout, or table cell | Moving or resizing the box leaves its text behind | Write the text in the shape or cell's native text frame. Use paragraphs, runs, padding, and wrapping to keep all lines inside. |
| **B-17** | **Wordy Prose, Informal Language, or Anti-Competitive Terms** (contractions like `don't`/`can't`, slang like `info`/`cool`/`gotta`, ordinal dates like `29th June`, apostrophe decades `1990's`, passive/expletive fluff, or antitrust-sensitive terms) | Violates IQVIA Consulting Presentation 101 word-diet and client legal/compliance standards | Apply the **5 Word Diet Rules** (active voice, verb-first, shortest word, quantify vs. hedges, cut `There is/It is`), formal non-contracted prose, standard numbers/dates, and zero anti-competitive terms. |

---

## 2. IQVIA Word Diet, Grammar & Consulting Tone Guardrails

### The 5 Mandatory Word Diet Rules (Cut Words Before Shrinking Fonts)
Never squeeze dense walls of text onto a slide by dropping font size below `11 pt`—apply **Word Diet** instead:
1. **Write in active voice:** `"IQVIA highlights..."` instead of `"It is highlighted by IQVIA..."`.
2. **Put the action in the verb:** `"Analyze the market"` instead of `"Conduct an analysis of the market"`.
3. **Use the shortest form of a word:** `"Detailed view"` instead of `"Comprehensive view"`.
4. **Reduce adverbs, adjectives & hedges—quantify:** `"The market grew 25%"` instead of `"The market grew significantly"`.
5. **Eliminate expletive constructions (`There is`, `There are`, `It is`):** `"Demand for Product X is significant"` instead of `"There is significant demand for Product X"`.

### Standard Numbers, Abbreviations & Dates
- **Scale Abbreviations:** Thousand = **`000`** or **`K`** (`5K`); Million = **`M`** or **`Mn`** (`7M`); Billion = **`Bn`** — stay consistent within each deck.
- **Dates & Decades:** Write dates **without** ordinal suffixes (`st`, `nd`, `rd`, `th`)—e.g., **`29 June 2006`** (stay consistent with US vs. UK order). Write decades **without** an apostrophe—e.g., **`1950s`**, **`2000s`** (never `1950's`).
- **Whole Numbers 1–9:** Spell out whole numbers **one through nine** as words (e.g., `"in the last three years"`), **except**:
  1. In a statistical context or with a unit of measurement (`2kg`, `5%`, `N = 12`).
  2. When appearing in the same paragraph/context alongside larger numbers (`"of the sample of 21 patients, 5 showed..."`).

### Proper Nouns & Capitalization
- **Diseases:** Do **not** overcapitalize diseases—use lowercase (`"multiple sclerosis"`), capitalizing only proper names (`"Alzheimer's disease"`).
- **Acronym Expansions:** Never capitalize words solely to show how an acronym is derived—write **`"Alzheimer's disease (AD)"`**, not `"Alzheimer's Disease (AD)"`.
- **Brands vs. Molecules:** Capitalize **brand names** (`Eliquis`, `Humira`), and keep **molecule/generic names** lowercase (`apixaban`, `adalimumab`).

### Parallel Writing & Professional Register
- **Parallelism:** Keep consistent grammatical style across sibling bullets and table rows/columns; never switch between active and passive voice or switch stakeholder perspective (e.g., payer vs. client) mid-list; use bold headings/lead-ins to eliminate repetitive lead phrases underneath.
- **No Informal Language or Contractions:** Zero contractions (`"do not"`, `"cannot"`, never `"don't"`, `"can't"`), zero emoticons, zero slang/colloquialisms (`"stuff"`, `"gotta"`, `"wanna"`, `"info"`, `"cool"`, `"doc"`, `"a bit"`, `"a lot"`, `"kind of"`, `"till"` → use `"somewhat"`, `"many"`, `"significantly"`, `"until"`), and replace unsophisticated verbs (`"bad result"`, `"get attention"`, `"give an overview"` → `"negative result"`, `"receive attention"`, `"provide an overview"`).
- **Anti-Competitive & Client-Sensitive Vocabulary (Strictly Avoid):**
  - **Hard-avoid anti-competitive terms:** `lobbying`, `influencing`, `defending`, `gouging`, `reaping`, `blocking`, `dominating`.
  - **Context-sensitive terms to avoid/rephrase:** `niching`, `switching`, `ensuring` (that an external party takes an action), `promoting`, `PR risk`, `incentivizing`, `bundling`.
- **No AI Hype Adjectives:** Ban `"revolutionary"`, `"game-changing"`, `"unlocking synergies"`, `"cutting-edge"`, `"holistic ecosystem"`, `"seamless end-to-end journey"`, `"delve"`.
- **Quantified, Sober Consulting Register:** Use precise pharma/commercial phrasing (`"~11–12 weeks"`, `"addressed across four sequential modules"`, `"~60–65% share"`, `"Phase 1–4 deliverables"`, `"Illustrative"` tags on sample exhibits).
- **Bold Lead-Ins in Lists:** Format analytical bullets as **`<Bold 2–4 word anchor>:`** `<Concise factual detail>` rather than full prose paragraphs.
- **Explicit Source & Scope Footers:** Every data/chart/table slide cites `Source: <Dataset / Secondary / Primary Research>; Notes: ...` or the deck context breadcrumb (`IQVIA Proposal | <Topic> | <Month Year>`) in the `8 pt` footer zone.
