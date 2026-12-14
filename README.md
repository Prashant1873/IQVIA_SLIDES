# IQVIA 2026 Pitch Deck AI Skill

A shareable, self-contained AI agent skill (`iqvia-pitch-deck`) that enables IQVIA employees to generate authentic **IQVIA 2026 (`V4.0.0`)** pitch decks, proposals, approach notes, and consulting readouts using **Antigravity**, **Claude**, **ChatGPT**, or **Microsoft Copilot**—without generic "AI-slop" slides.

## What's Inside

- `skills/iqvia-pitch-deck/SKILL.md` — Portable skill instructions & workflow
- `skills/iqvia-pitch-deck/assets/iqvia_2026_master.pptx` — Sanitized, client-data-free IQVIA 2026 (`V4.0.0`) 35-layout master template (`13.333 × 7.500 in`, `Noto Sans`)
- `skills/iqvia-pitch-deck/assets/design-spec.json` — Exact colors, `100%/75%/50%/25%` tint ladder, typography, and coordinate tokens
- `skills/iqvia-pitch-deck/references/` — Brand Style Guide, Anti-AI-Slop & Word Diet Ruleset (`B-01`–`B-17`), Chart Cookbook, JSON Schema, and Pitch Narrative Grammar
- `skills/iqvia-pitch-deck/scripts/` — Pure-Python (`python-pptx` + `lxml`) deck builder, JSON-to-PPTX CLI, and automated compliance linter
- `dist/iqvia-pitch-deck.zip` — Ready-to-upload zip bundle for Claude.ai / Claude Desktop Skills, ChatGPT, and Microsoft Copilot
- `platforms/` — Setup guides & instruction templates for ChatGPT Custom GPT / Projects (`chatgpt-custom-gpt.md`) and Microsoft Copilot (`microsoft-copilot.md`)

---

## Installation by AI Platform

### Prerequisites (Local CLI Agents)
Ensure Python 3.9+ has `python-pptx` and `lxml` installed:
```bash
pip install python-pptx lxml
```
*(Optional for local rendering: install the **Noto Sans** font family so PowerPoint/LibreOffice displays exact glyph widths.)*

---

### 1. Antigravity
- **One-command install (Windows PowerShell):**
  ```powershell
  .\install.ps1 -Target antigravity
  ```
- **One-command install (macOS/Linux):**
  ```bash
  ./install.sh antigravity
  ```
- **Manual:** Copy `skills/iqvia-pitch-deck/` into `~/.agents/skills/iqvia-pitch-deck/` (global) or `<your-repo>/.agents/skills/iqvia-pitch-deck/` (project).

---

### 2. Claude (Claude Code, Claude Desktop & Claude.ai)
- **Claude Code (CLI):**
  - Windows: `.\install.ps1 -Target claude`
  - macOS/Linux: `./install.sh claude`
  - Or manually copy `skills/iqvia-pitch-deck/` to `~/.claude/skills/iqvia-pitch-deck/`.
- **Claude.ai / Claude Desktop (Skills UI):**
  1. Open **Settings → Capabilities → Skills**.
  2. Upload `dist/iqvia-pitch-deck.zip`.
  3. Ask Claude to build an IQVIA pitch deck; Claude invokes the bundled `python-pptx` scripts and returns a downloadable `.pptx`.

---

### 3. ChatGPT (OpenAI Codex CLI & ChatGPT Web / Custom GPT)
- **OpenAI Codex CLI:**
  - Windows: `.\install.ps1 -Target codex` *(also works via `.agents/skills/`)*
  - macOS/Linux: `./install.sh codex`
- **ChatGPT Web (Custom GPT / Projects / Code Interpreter):**
  1. Create a Custom GPT or ChatGPT Project with **Code Interpreter** enabled.
  2. Upload the files inside `skills/iqvia-pitch-deck/` (`assets/*`, `scripts/*`, `references/*` — or `dist/iqvia-pitch-deck.zip`).
  3. Paste the instructions from [platforms/chatgpt-custom-gpt.md](platforms/chatgpt-custom-gpt.md).

---

### 4. Microsoft Copilot (Microsoft 365 Copilot, Copilot Studio & GitHub Copilot)
- **GitHub Copilot (VS Code, Visual Studio, JetBrains & Copilot CLI):**
  - Windows (personal): `.\install.ps1 -Target copilot` *(installs to `~/.copilot/skills/iqvia-pitch-deck`)*
  - Windows (repo-shared): `.\install.ps1 -Target copilot -Scope project` *(installs to `.github/skills/iqvia-pitch-deck`)*
  - macOS/Linux: `./install.sh copilot` *(or `./install.sh copilot project` for `.github/skills/`)*
- **Microsoft 365 Copilot (Agent Builder) & Copilot Studio:**
  1. Create an agent with **Code Interpreter** enabled.
  2. Upload the toolkit files inside `skills/iqvia-pitch-deck/` (`assets/*`, `scripts/*`, `references/*` — all 10 files fit inside Copilot Studio's 10-file / 16 MB session cap).
  3. Paste the `<8,000`-character instructions block from [platforms/microsoft-copilot.md](platforms/microsoft-copilot.md).

---

## Quick Verification & Example Prompts

Test the generator directly from the command line:
```bash
python skills/iqvia-pitch-deck/scripts/iqvia_deck_linter.py your_deck.pptx
```

**Example Employee Prompts:**
- *"Use the `iqvia-pitch-deck` skill to create a 12-slide IQVIA approach proposal for an immunology launch readiness engagement over 12 weeks."*
- *"Build an IQVIA 2026 executive market assessment readout with a KPI strip, stacked revenue chart + table split, Harvey ball competitor matrix, and 2×2 priority grid."*
- *"Audit `draft_pitch.pptx` against the IQVIA 2026 compliance linter and fix any off-brand colors, fonts, or chart legends."*
