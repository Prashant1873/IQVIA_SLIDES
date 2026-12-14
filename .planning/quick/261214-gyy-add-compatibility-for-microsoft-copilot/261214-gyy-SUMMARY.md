---
phase: quick
plan: 261214-gyy
subsystem: platforms-installers-sandbox
tags: [microsoft-copilot, m365-copilot, copilot-studio, github-copilot, agent-skills]
status: complete
---

# Quick Task 261214-gyy Summary

Added full compatibility for **Microsoft Copilot** across **Microsoft 365 Copilot (Agent Builder)**, **Microsoft Copilot Studio (Code Interpreter)**, and **GitHub Copilot** (VS Code, Visual Studio, JetBrains, GitHub Copilot CLI, and Coding Agent).

## Changes Made
1. **Microsoft Copilot Setup Guide (`platforms/microsoft-copilot.md`):**
   - Documented **Microsoft 365 Copilot (Agent Builder)** and **Microsoft Copilot Studio** setup with Code Interpreter enabled, a 10-file Knowledge/toolkit upload list (within Copilot Studio's 10-file / 16 MB Code Interpreter limits) plus a 6-file minimal option, and a **3,646-character** Agent Instructions block (well within the 8,000-character Agent Builder limit) preserving all IQVIA 2026 `V4.0.0` rules (`B-01`–`B-17`).
   - Documented **GitHub Copilot** installation via the open **Agent Skills** (`SKILL.md`) specification (`~/.copilot/skills/iqvia-pitch-deck` for personal scope and `.github/skills/iqvia-pitch-deck` for repo-shared scope), plus an optional `.github/copilot-instructions.md` routing snippet.
2. **Cross-Platform Installers (`install.ps1`, `install.sh`):**
   - Added `copilot` target (and included it in `all`), mapping `user` scope to `.copilot/skills/iqvia-pitch-deck` and `project` scope to `.github/skills/iqvia-pitch-deck`.
3. **Code Interpreter Sandbox Path Hardening (`iqvia_deck_builder.py`, `iqvia_deck_linter.py`, `generate_from_json.py`):**
   - Enhanced `_resolve_asset` and `_resolve_spec` to check `IQVIA_ASSETS_DIR`, `/mnt/data/`, `/tmp/data/`, `/tmp/`, and recursive `cwd` / `/mnt/data` fallback, plus sibling `sys.path` setup in `generate_from_json.py`. Synced identically between `skills/iqvia-pitch-deck/scripts/` and `toolkit/scripts/`.
4. **Documentation, Audit & Tests (`README.md`, `package_and_audit.py`, `toolkit/tests/test_toolkit.py`):**
   - Added Microsoft Copilot instructions to `README.md`.
   - Added `platforms/microsoft-copilot.md` confidentiality scanning and `<= 8,000`-character instruction cap verification to `package_and_audit.py`.
   - Added `test_copilot_sandbox_resolution_and_instructions` to `toolkit/tests/test_toolkit.py`.

## Verification
- `python toolkit/tests/test_toolkit.py`: Passed (`16` slides, `0` errors, `0` warnings; AI-slop test passed; Microsoft Copilot sandbox & instructions test passed).
- `python toolkit/tests/test_boxed_text.py`: Passed (`3` tests OK).
- `python .planning/phases/04-packaging/package_and_audit.py`: Built `dist/iqvia-pitch-deck.zip` (`2,368,329` bytes); Microsoft Copilot instructions length `3646 / 8,000` chars; `16` shareable files scanned, `0` leaks, JSON CLI verified.
- `.\install.ps1 -Target all` and `.\install.ps1 -Target copilot -Scope project` (temp dir verified & cleaned): Installed `iqvia-pitch-deck` to `.agents`, `.claude`, `.codex`, and `.copilot` globally, and verified `.github\skills\iqvia-pitch-deck\SKILL.md` for project scope.
