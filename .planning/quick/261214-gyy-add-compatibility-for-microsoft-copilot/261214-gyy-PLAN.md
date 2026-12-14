---
phase: quick
plan: 261214-gyy
type: execute
wave: 1
depends_on: []
files_modified:
  - platforms/microsoft-copilot.md
  - install.ps1
  - install.sh
  - README.md
  - skills/iqvia-pitch-deck/scripts/iqvia_deck_builder.py
  - toolkit/scripts/iqvia_deck_builder.py
  - skills/iqvia-pitch-deck/scripts/iqvia_deck_linter.py
  - toolkit/scripts/iqvia_deck_linter.py
  - skills/iqvia-pitch-deck/scripts/generate_from_json.py
  - toolkit/scripts/generate_from_json.py
  - .planning/phases/04-packaging/package_and_audit.py
  - toolkit/tests/test_toolkit.py
  - dist/iqvia-pitch-deck.zip
autonomous: true
requirements:
  - COPILOT-M365-STUDIO
  - COPILOT-GITHUB-SKILLS
  - COPILOT-SANDBOX-PATHS
  - COPILOT-AUDIT-TESTS
must_haves:
  truths:
    - "platforms/microsoft-copilot.md covers Microsoft 365 Copilot Agent Builder, Copilot Studio (Code Interpreter), and GitHub Copilot (VS Code, Visual Studio, JetBrains, Copilot CLI)"
    - "M365 Copilot Agent Builder instruction block in platforms/microsoft-copilot.md is strictly <= 8,000 characters and preserves all IQVIA 2026 V4.0.0 rules (B-01..B-17)"
    - "install.ps1 and install.sh support target 'copilot' (and 'all'), installing to ~/.copilot/skills/iqvia-pitch-deck (user) and .github/skills/iqvia-pitch-deck (project)"
    - "iqvia_deck_builder.py, iqvia_deck_linter.py, and generate_from_json.py resolve uploaded assets cleanly across Microsoft Copilot Code Interpreter sandboxes and stay synced between skills/ and toolkit/"
    - "package_and_audit.py scans platforms/microsoft-copilot.md for confidentiality leaks, validates the <= 8,000 char instruction cap, rebuilds dist/iqvia-pitch-deck.zip, and all unit tests pass"
---

# Quick Task 261214-gyy: Add Compatibility for Microsoft Copilot

## Goal
Extend `iqvia-pitch-deck` so IQVIA employees can use it seamlessly across **Microsoft Copilot** surfaces—**Microsoft 365 Copilot (Agent Builder / Copilot Studio with Code Interpreter)** and **GitHub Copilot (VS Code, Visual Studio, JetBrains, Copilot CLI via Agent Skills)**—with zero loss of IQVIA 2026 (`V4.0.0`) fidelity.

## Steps
1. Create `platforms/microsoft-copilot.md` with M365 Copilot Agent Builder / Copilot Studio setup, Knowledge/Code Interpreter file checklist (respecting 10-file / 16 MB sandbox limits), a `<= 8,000`-character Agent Instructions block, GitHub Copilot Agent Skills setup (`~/.copilot/skills/` and `.github/skills/`), and an optional `.github/copilot-instructions.md` snippet.
2. Update `install.ps1` and `install.sh` to support `copilot` (and include it in `all`), mapping `user` scope to `.copilot/skills/iqvia-pitch-deck` and `project` scope to `.github/skills/iqvia-pitch-deck`.
3. Harden sandbox asset/spec resolution and `sys.path` imports in `iqvia_deck_builder.py`, `iqvia_deck_linter.py`, and `generate_from_json.py` (supporting `IQVIA_ASSETS_DIR`, `/mnt/data`, `/tmp`, and `cwd` recursive fallback), keeping `skills/iqvia-pitch-deck/scripts/` and `toolkit/scripts/` identical.
4. Update `README.md`, `.planning/phases/04-packaging/package_and_audit.py`, and `toolkit/tests/test_toolkit.py` to document Microsoft Copilot, enforce the 8,000-char instruction cap and zero-leak audit, rebuild `dist/iqvia-pitch-deck.zip`, run tests, and install/sync skills.
