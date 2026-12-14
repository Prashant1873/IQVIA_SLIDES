"""Build dist/iqvia-pitch-deck.zip and run full portability + confidentiality audit."""

from __future__ import annotations

import json
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

SKILL_DIR = Path("skills/iqvia-pitch-deck")
DIST_ZIP = Path("dist/iqvia-pitch-deck.zip")

FORBIDDEN_CONFIDENTIAL = [
    "bayer",
    "sanofi",
    "ajanta",
    "drl",
    "fitusiran",
    "rezurock",
    "met xl",
    "statin",
    "hemophilia",
    "haemophilia",
    "rsv",
    "allergy",
    "aditi",
    "mahek",
    "prashant",
    "mani shukla",
    "brand diagnosis",
    "u1233270",
    "c:/users",
    "c:\\users",
]

FORBIDDEN_TOOL_NAMES = ["run_command", "write_file", "read_file", "edit_file", "ask_question"]


def build_zip() -> None:
    DIST_ZIP.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(DIST_ZIP, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for file_path in sorted(SKILL_DIR.rglob("*")):
            if file_path.is_file() and "__pycache__" not in file_path.parts:
                arcname = ("iqvia-pitch-deck" / file_path.relative_to(SKILL_DIR)).as_posix()
                zf.write(file_path, arcname)
    print(f"[OK] Built {DIST_ZIP} ({DIST_ZIP.stat().st_size:,} bytes)")


def audit_package() -> None:
    # 1. SKILL.md structure checks
    skill_md = SKILL_DIR / "SKILL.md"
    lines = skill_md.read_text(encoding="utf-8").splitlines()
    assert len(lines) < 500, f"SKILL.md too long: {len(lines)} lines"
    assert lines[0] == "---", "Missing YAML frontmatter"
    text_lower = "\n".join(lines).lower()
    assert "name: iqvia-pitch-deck" in text_lower, "name field must match iqvia-pitch-deck"
    for tool_name in FORBIDDEN_TOOL_NAMES:
        assert tool_name not in text_lower, f"Platform-specific tool name {tool_name!r} found in SKILL.md"

    # 2. Scan all shareable files (and XML inside master pptx) for confidential strings
    files_to_scan = list(SKILL_DIR.rglob("*")) + [
        Path("README.md"),
        Path("install.ps1"),
        Path("install.sh"),
        Path("platforms/chatgpt-custom-gpt.md"),
        Path("platforms/microsoft-copilot.md"),
    ]
    scanned = 0
    for fp in files_to_scan:
        if not fp.is_file() or "__pycache__" in fp.parts:
            continue
        scanned += 1
        if fp.suffix.lower() == ".pptx":
            with zipfile.ZipFile(fp) as z:
                for member in z.namelist():
                    if member.endswith((".xml", ".rels")):
                        body = z.read(member).decode("utf-8", "ignore").lower()
                        for kw in FORBIDDEN_CONFIDENTIAL:
                            assert kw not in body, f"Confidential leak {kw!r} in {fp}:{member}"
        else:
            body = fp.read_text(encoding="utf-8", errors="ignore").lower()
            for kw in FORBIDDEN_CONFIDENTIAL:
                assert kw not in body, f"Confidential leak {kw!r} in {fp}"

    # 2b. Verify Microsoft Copilot Agent Builder 8,000-char instruction cap
    copilot_md = Path("platforms/microsoft-copilot.md").read_text(encoding="utf-8")
    m = re.search(r"```text\r?\n(.*?)\r?\n```", copilot_md, flags=re.DOTALL)
    assert m is not None, "Missing ```text``` instruction block in platforms/microsoft-copilot.md"
    copilot_instr = m.group(1)
    assert len(copilot_instr) <= 8000, f"Microsoft Copilot instructions exceed 8,000 chars: {len(copilot_instr)}"
    print(f"[OK] Microsoft Copilot instructions length: {len(copilot_instr)} / 8,000 chars")

    # 3. Verify zip structure starts with iqvia-pitch-deck/SKILL.md
    with zipfile.ZipFile(DIST_ZIP) as z:
        names = set(z.namelist())
        assert "iqvia-pitch-deck/SKILL.md" in names
        assert "iqvia-pitch-deck/assets/iqvia_2026_master.pptx" in names
        assert "iqvia-pitch-deck/assets/design-spec.json" in names
        assert "iqvia-pitch-deck/scripts/iqvia_deck_builder.py" in names
        assert "iqvia-pitch-deck/scripts/generate_from_json.py" in names
        assert "iqvia-pitch-deck/scripts/iqvia_deck_linter.py" in names

    # 4. Smoke-test generate_from_json.py end-to-end
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        spec_json = tmp_dir / "sample.json"
        out_pptx = tmp_dir / "sample_out.pptx"
        sample_spec = {
            "footer_text": "IQVIA Consulting | Sample Approach Note | December 2026",
            "slides": [
                {
                    "type": "cover",
                    "eyebrow": "Approach note",
                    "title": "Immunology Launch Readiness Assessment",
                    "client_line": "Prepared for [Client Team]",
                    "date_text": "December 2026",
                },
                {
                    "type": "toc",
                    "items": ["Context & Objectives", "Phased Methodology", "Timeline & Next Steps"],
                    "active_index": 0,
                },
                {
                    "type": "chevron_approach",
                    "eyebrow": "Methodology",
                    "takeaway": "Three-phase approach links claims diagnostics with qualitative stakeholder validation",
                    "phases": [
                        {"title": "Phase 1: Audit", "activities": ["Claims review"], "deliverables": ["Baseline deck"]},
                        {"title": "Phase 2: Research", "activities": ["30 IDIs"], "deliverables": ["Insights readout"]},
                        {"title": "Phase 3: Strategy", "activities": ["GTM blueprint"], "deliverables": ["Final pitch"]},
                    ],
                },
                {
                    "type": "closing",
                    "title": "Thank you",
                    "contacts": [["Engagement Lead", "lead@iqvia.com | Consulting Services"]],
                },
            ],
        }
        spec_json.write_text(json.dumps(sample_spec), encoding="utf-8")
        proc = subprocess.run(
            [sys.executable, str(SKILL_DIR / "scripts/generate_from_json.py"), str(spec_json), str(out_pptx)],
            capture_output=True,
            text=True,
        )
        assert proc.returncode == 0, f"generate_from_json failed: {proc.stdout}\n{proc.stderr}"
        rep = json.loads(proc.stdout)
        assert rep["passed"] and rep["slides"] == 4 and rep["error_count"] == 0, rep

    print(f"[OK] Confidentiality & portability audit passed ({scanned} shareable files scanned, 0 leaks, JSON CLI verified)")


if __name__ == "__main__":
    build_zip()
    audit_package()
