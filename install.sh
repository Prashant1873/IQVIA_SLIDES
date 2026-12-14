#!/usr/bin/env bash
set -euo pipefail

TARGET="${1:-all}"      # antigravity | claude | codex | copilot | all
SCOPE="${2:-user}"      # user | project

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SOURCE_SKILL="$SCRIPT_DIR/skills/iqvia-pitch-deck"

if [ ! -d "$SOURCE_SKILL" ]; then
  echo "Error: Skill folder not found at $SOURCE_SKILL" >&2
  exit 1
fi

BASE_DIR="$HOME"
COPILOT_SUBDIR=".copilot/skills/iqvia-pitch-deck"
if [ "$SCOPE" = "project" ]; then
  BASE_DIR="$(pwd)"
  COPILOT_SUBDIR=".github/skills/iqvia-pitch-deck"
fi

install_to() {
  local label="$1"
  local dest="$2"
  mkdir -p "$(dirname "$dest")"
  rm -rf "$dest"
  cp -R "$SOURCE_SKILL" "$dest"
  echo "[OK] Installed iqvia-pitch-deck for $label -> $dest"
}

case "$TARGET" in
  antigravity) install_to "antigravity" "$BASE_DIR/.agents/skills/iqvia-pitch-deck" ;;
  claude)      install_to "claude"      "$BASE_DIR/.claude/skills/iqvia-pitch-deck" ;;
  codex)       install_to "codex"       "$BASE_DIR/.codex/skills/iqvia-pitch-deck" ;;
  copilot)     install_to "copilot"     "$BASE_DIR/$COPILOT_SUBDIR" ;;
  all)
    install_to "antigravity" "$BASE_DIR/.agents/skills/iqvia-pitch-deck"
    install_to "claude"      "$BASE_DIR/.claude/skills/iqvia-pitch-deck"
    install_to "codex"       "$BASE_DIR/.codex/skills/iqvia-pitch-deck"
    install_to "copilot"     "$BASE_DIR/$COPILOT_SUBDIR"
    ;;
  *)
    echo "Usage: $0 [antigravity|claude|codex|copilot|all] [user|project]" >&2
    exit 2
    ;;
esac

echo ""
echo "Done! Ensure Python dependencies are available: pip install python-pptx lxml"
