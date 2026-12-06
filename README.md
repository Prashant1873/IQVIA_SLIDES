# IQVIA 2026 Slides Skill (`iqvia-pitch-deck`)

Standalone, shareable AI agent skill + Python toolkit for generating executive-ready **IQVIA 2026 (`V4.0.0`)** pitch decks, consulting proposals, and client presentations in PowerPoint (`.pptx`) with zero generic AI styling artifacts.

## Tell Your AI Agent to Install It

Paste this repository URL into **Antigravity**, **Claude Code**, or **OpenAI Codex** and ask:

> *"Install this skill globally: https://github.com/Prashant1873/IQVIA_SLIDES"*

Or run manually from your terminal:

```bash
git clone https://github.com/Prashant1873/IQVIA_SLIDES.git
cd IQVIA_SLIDES
python install.py        # macOS/Linux: python3 install.py
```

Platform wrappers are also included (`./install.ps1` on Windows PowerShell, `bash install.sh` on macOS/Linux).

### What `install.py` Configures

1. Installs Python dependencies (`python-pptx`, `lxml`) from `requirements.txt`.
2. Installs the skill globally (`SKILL.md` + `assets/` + `references/` + `scripts/`) for:
   - **Antigravity:** `~/.agents/skills/iqvia-pitch-deck`
   - **Claude Code:** `~/.claude/skills/iqvia-pitch-deck`
   - **OpenAI Codex:** `~/.codex/skills/iqvia-pitch-deck`
3. Registers the auto-invoke prompt hook (`scripts/iqvia_prompt_hook.py`) safely into `~/.gemini/config/hooks.json` (`PreInvocation`) and `~/.claude/settings.json` (`UserPromptSubmit`) without modifying any existing hooks.

Whenever a user says **"IQVIA style slides"** (or `"IQVIA-style slides"`, `"IQVIA pitch deck"`, `"slides in IQVIA style"`), the hook automatically instructs the agent to load `SKILL.md`, generate using the IQVIA 2026 builder, and pass the compliance linter.

Use `python install.py --project` for workspace-only installation, or `python install.py --uninstall` to remove cleanly.

## Single-Command Deck Generation

Create a JSON deck specification (see `references/json-schema.md`) and build + auto-lint your deck in one command:

```bash
python scripts/generate_from_json.py deck_spec.json output.pptx
```

Standalone linter command:

```bash
python scripts/iqvia_deck_linter.py output.pptx
```

## Included Skill Files

- `SKILL.md` — Core IQVIA 2026 (`V4.0.0`) instructions, anti-AI-slop rules, and builder workflow
- `assets/iqvia_2026_master.pptx` & `assets/design-spec.json` — Clean 35-layout 2026 template & exact color/typography/tint tokens
- `references/` — Brand style guide, anti-AI-slop ruleset, pitch narrative grammar, chart cookbook, JSON schema
- `scripts/` — `iqvia_deck_builder.py`, `generate_from_json.py`, `iqvia_deck_linter.py`, `iqvia_prompt_hook.py`
- `hooks.json`, `hooks/hooks.json`, `.claude-plugin/plugin.json` — Native Antigravity & Claude Code hook/plugin manifests
- `install.py`, `install.ps1`, `install.sh`, `requirements.txt` — Cross-platform global installer
