<!-- GSD:project-start source:PROJECT.md -->

## Project

**IQVIA Pitch Deck Skill**

A shareable AI agent skill and accompanying template/generation toolkit that any IQVIA employee can install into their AI agent (**Antigravity**, **Claude** [Claude Code & Claude.ai/Desktop], and **ChatGPT** [OpenAI Codex & ChatGPT Skills/Custom GPT/Code Interpreter]) to generate executive-ready IQVIA pitch decks. Instead of generic "AI-slop" slides, every generated deck adheres strictly to IQVIA's authentic visual language, consulting layout grammar, typography, color system, slide geometry, and narrative structure reverse-engineered from real IQVIA decks.

**Core Value:** Generated pitch decks look unmistakably like they were crafted by an experienced IQVIA consultant—matching exact theme colors, fonts, font sizes, slide templates, recurring elements, and slide dimensions—with zero generic AI styling artifacts.

### Constraints

- **Template Era**: Strictly **IQVIA 2026 (`V4.0.0`)** (`Noto Sans` / `Noto Sans Light`, `dk2=#140B42`, `accent3..6=#00BFB3/#008F86/#43B02A/#027223`, `Cover/Divider/Closing 2026-*`, `Table of Contents-01` with `•` bullets). Never generate or ship 2024 (`V3.0.0`/`V2.0.1`) template designs.
- **Confidentiality**: `Past Projects/` is gitignored and excluded from all shareable skill artifacts.
- **Portability**: Skill must follow the standard `SKILL.md` specification and pure-Python (`python-pptx`) / self-contained packaging so it works seamlessly across **Antigravity**, **Claude** (Claude Code & Claude.ai/Desktop), and **ChatGPT** (Codex & ChatGPT Skills/Code Interpreter/GPTs) on Windows and macOS.
- **Fidelity**: Colors, fonts, sizes, margins, and templates must be empirically measured from the corpus—never guessed.

<!-- GSD:project-end -->

<!-- GSD:stack-start source:STACK.md -->

## Technology Stack

Technology stack not yet documented. Will populate after codebase mapping or first phase.
<!-- GSD:stack-end -->

<!-- GSD:conventions-start source:CONVENTIONS.md -->

## Conventions

Conventions not yet established. Will populate as patterns emerge during development.
<!-- GSD:conventions-end -->

<!-- GSD:architecture-start source:ARCHITECTURE.md -->

## Architecture

Architecture not yet mapped. Follow existing patterns found in the codebase.
<!-- GSD:architecture-end -->

<!-- GSD:skills-start source:skills/ -->

## Project Skills

No project skills found. Add skills to any of: `.agents/skills/`, `.agents/skills/`, `.cursor/skills/`, `.github/skills/`, or `.codex/skills/` with a `SKILL.md` index file.
<!-- GSD:skills-end -->

<!-- GSD:workflow-start source:GSD defaults -->

## GSD Workflow Enforcement

Before using Edit, Write, or other file-changing tools, start work through a GSD command so planning artifacts and execution context stay in sync.

Use these entry points:
- `/gsd-fast` for a trivial task inline, with no subagents and no PLAN.md
- `/gsd-quick` for small fixes, doc updates, and ad-hoc tasks
- `/gsd-debug` for investigation and bug fixing
- `/gsd-execute-phase` for planned phase work

Do not make direct repo edits outside a GSD workflow unless the user explicitly asks to bypass it.
<!-- GSD:workflow-end -->

<!-- GSD:profile-start -->

## Developer Profile

> Profile not yet configured. Run `/gsd-profile-user` to generate your developer profile.
> This section is managed by `generate-claude-profile` -- do not edit manually.
<!-- GSD:profile-end -->
