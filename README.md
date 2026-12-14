# IQVIA Style Slides (`iqvia-pitch-deck`)

An AI agent skill that lets **Antigravity**, **Claude** (Claude Code, Claude Desktop, Claude.ai), and **ChatGPT** (OpenAI Codex, ChatGPT) build executive-ready **IQVIA 2026 (`V4.0.0`)** pitch decks and consulting presentations directly from chat—with zero coding or manual slide formatting required from you.

---

## 1. Install Through Your Chatbot

### Antigravity, Claude Code, or OpenAI Codex
Open your AI coding/agent chat, paste the repository link, and ask:

> *"Install this skill globally: https://github.com/Prashant1873/IQVIA_SLIDES"*

Your assistant will clone the skill, configure global discovery across Antigravity, Claude Code, and Codex, install any needed Python libraries (`python-pptx`, `lxml`), and register the **`"IQVIA style slides"`** auto-invoke hook automatically.

### Claude.ai / Claude Desktop
1. Download this repository as a ZIP (`Code` → `Download ZIP`).
2. Upload the ZIP under **Settings → Capabilities → Skills** (or attach it to a **Claude Project**).
3. Start chatting normally and ask for **IQVIA style slides**.

### ChatGPT (Projects / Custom GPTs with Code Interpreter)
1. Download this repository as a ZIP (`Code` → `Download ZIP`) and extract it.
2. Upload `SKILL.md` together with `assets/`, `references/`, and `scripts/` to your GPT Knowledge or Project files (with **Code Interpreter** enabled).
3. Ask ChatGPT in plain English for **IQVIA style slides**.

---

## 2. How to Create Slides in Chat (No Python or Code Required)

Once installed, simply talk to your chatbot in plain English. Always mention **"IQVIA style slides"** (or describe your deck request naturally) so the skill engages automatically:

### Example Chat Prompts

- **Create a pitch deck from scratch:**
  > *"Create IQVIA style slides for an 8-slide commercial launch pitch covering market opportunity, 3-phase approach, 12-week Gantt timeline, and team credentials."*

- **Turn raw notes, a brief, or data into slides:**
  > *"Turn these scope notes into IQVIA style slides with an executive summary, comparison matrix, and key recommendations."*

- **Build data-heavy chart slides:**
  > *"Make IQVIA style slides featuring a quarterly seasonality line chart, stacked regional revenue bar chart, waterfall bridge, and a 2×2 bubble prioritization matrix."*

- **Upgrade or audit an existing presentation:**
  > *"Review this attached draft deck and rebuild it as IQVIA style slides following 2026 brand standards."*

---

## 3. How the Auto-Invoke Hook Works

When installed globally in **Antigravity** or **Claude Code**, a lightweight prompt hook monitors incoming chat requests for phrases such as:

- `"IQVIA style slides"` / `"IQVIA-style slides"`
- `"slides in IQVIA style"`
- `"IQVIA pitch deck"` / `"IQVIA 2026 slides"`

As soon as you use one of those phrases in chat, your assistant automatically:
1. Activates the `iqvia-pitch-deck` skill (`SKILL.md`).
2. Structures a **Pyramid Principle** storyline (one message per slide; Fact → Finding → Conclusion → Recommendation) with quantified `<Eyebrow> | <Takeaway>` action titles and IQVIA **Word Diet & Language** compliance (`B-17`).
3. Builds slides strictly on the **IQVIA 2026 (`V4.0.0`)** master (`Noto Sans` typography, official IQVIA teal/cyan/navy/green palette, anti-AI-slop geometry, native charts, Harvey-ball/RAG matrices, and Gantt timelines).
4. Runs automated brand, layout & language QA checks behind the scenes (including the 4-point *Cosmetic → Headline → Slide Content → Implication* sense-check) and hands you the finished `.pptx` file.

---

## 4. What Slide & Chart Types You Can Ask For in Chat

Just ask for any of these in plain English:
- **Structure & Narrative:** Cover (`2026` variants), Table of Contents, Section Dividers, Background & Key Questions, Objectives, Closing
- **Consulting Frameworks:** Chevron Project Approach, Vertical/Horizontal Process Steps, Multi-Column Frameworks, Strategic Action Rows & Deliverable Tiles, KPI Strips, 2×2 Matrices
- **Native Charts:** Line Charts (with peak highlight windows), Clustered / Stacked / 100%-Stacked Bar & Column Charts, Waterfall Bridges, Pie & Doughnut Charts, Small-Multiples Grids, and Quantitative Bubble Quadrants
- **Tables & Project Management:** Styled Consulting Tables, Harvey Ball & RAG Assessment Matrices, Client Case Studies, Team Bio Tables, and Weekly/Monthly Gantt Timelines
