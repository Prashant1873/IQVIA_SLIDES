"""Auto-invocation prompt hook for IQVIA-style slides across Antigravity & Claude Code.

Reads JSON hook payload from stdin (`PreInvocation` in Antigravity or `UserPromptSubmit`
in Claude Code). When the user's message asks for IQVIA-style slides, injects explicit
activation instructions pointing to the bundled `SKILL.md` and autonomous build workflow.
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

SLIDE_NOUN = r"(?:slides?|decks?|ppts?|pptx|presentations?|pitch(?:es)?|proposals?)"

TRIGGER_RE = re.compile(
    r"\b(?:"
    rf"iqvia[\s_-]*styled?(?:[\s_-]*{SLIDE_NOUN})?"
    rf"|iqvia[\s_-]*(?:2026[\s_-]*)?(?:pitch[\s_-]*)?{SLIDE_NOUN}"
    rf"|{SLIDE_NOUN}(?:\s+\w+){{0,4}}\s+iqvia[\s_-]*styled?"
    r")\b",
    re.IGNORECASE,
)


def main() -> int:
    raw = sys.stdin.read().strip()
    if not raw:
        print("{}")
        return 0
    try:
        payload = json.loads(raw)
    except json.JSONDecodeError:
        print("{}")
        return 0

    user_text = (
        payload.get("lastUserInput")
        or payload.get("prompt")
        or payload.get("userPrompt")
        or payload.get("input")
        or ""
    )
    if not isinstance(user_text, str) or not TRIGGER_RE.search(user_text):
        print("{}")
        return 0

    skill_root = Path(__file__).resolve().parent.parent
    skill_md = skill_root / "SKILL.md"
    gen_script = skill_root / "scripts" / "generate_from_json.py"
    lint_script = skill_root / "scripts" / "iqvia_deck_linter.py"

    instruction = (
        f"[iqvia-pitch-deck hook] The user requested IQVIA-style slides. "
        f"Activate the `iqvia-pitch-deck` skill immediately: read `{skill_md}` "
        f"(and `references/chart-cookbook.md` / `references/json-schema.md` as needed). "
        f"Handle everything autonomously in the background—never ask the user to write JSON "
        f"or run Python commands—generate strictly an IQVIA 2026 (V4.0.0) deck via "
        f"`{gen_script}` or `IQVIADeckBuilder`, verify `0` errors using `{lint_script}`, "
        f"and deliver the finished .pptx."
    )

    is_antigravity = (
        "lastUserInput" in payload
        or payload.get("hookEventName") == "PreInvocation"
        or "conversationId" in payload
    )
    if is_antigravity:
        out = {
            "injectSteps": [
                {
                    "systemMessage": {
                        "systemMessage": instruction,
                    }
                }
            ],
            "terminationBehavior": "",
        }
    else:
        out = {
            "hookSpecificOutput": {
                "hookEventName": "UserPromptSubmit",
                "additionalContext": instruction,
            }
        }

    print(json.dumps(out))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
