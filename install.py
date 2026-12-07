"""Cross-platform installer for the `iqvia-pitch-deck` skill & auto-invoke prompt hook.

Installs the skill package globally (Antigravity, Claude Code, Codex) or into a local
project (`.agents/`), installs Python dependencies (`python-pptx`, `lxml`), and cleanly
merges the `"IQVIA style slides"` prompt hook without touching unrelated user config.
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path

SKILL_NAME = "iqvia-pitch-deck"
HOOK_NAME = "iqvia-style-slides"
HOOK_MARKER = "iqvia_prompt_hook.py"

SKILL_ITEMS = (
    "SKILL.md",
    "requirements.txt",
    "hooks.json",
    "hooks",
    ".claude-plugin",
    "assets",
    "references",
    "scripts",
)


def _ignore_junk(_src: str, names: list[str]) -> list[str]:
    return [n for n in names if n == "__pycache__" or n.endswith((".pyc", ".pyo"))]


def _format_cmd(exe: str, script: Path) -> str:
    """Quote paths only when needed so Windows `cmd /c` avoids dual-quote stripping."""
    exe_q = f'"{exe}"' if " " in exe else exe
    script_s = str(script)
    script_q = f'"{script_s}"' if " " in script_s else script_s
    return f"{exe_q} {script_q}"


def _copy_skill(repo_root: Path, dest_dir: Path, dry_run: bool) -> None:
    if dry_run:
        print(f"[dry-run] Would install skill files -> {dest_dir}")
        return
    if dest_dir.exists():
        shutil.rmtree(dest_dir)
    dest_dir.mkdir(parents=True, exist_ok=True)
    for rel in SKILL_ITEMS:
        src = repo_root / rel
        if not src.exists():
            continue
        dst = dest_dir / rel
        if src.is_dir():
            shutil.copytree(src, dst, ignore=_ignore_junk)
        else:
            shutil.copy2(src, dst)
    print(f"[OK] Installed skill -> {dest_dir}")


def _remove_path(path: Path, dry_run: bool) -> None:
    if not path.exists():
        return
    if dry_run:
        print(f"[dry-run] Would remove {path}")
        return
    if path.is_dir():
        shutil.rmtree(path)
    else:
        path.unlink()
    print(f"[OK] Removed {path}")


def _load_json(path: Path) -> dict:
    if not path.exists():
        return {}
    text = path.read_text(encoding="utf-8").strip()
    if not text:
        return {}
    data = json.loads(text)
    if not isinstance(data, dict):
        raise ValueError(f"Expected JSON object in {path}")
    return data


def _write_json(path: Path, data: dict, dry_run: bool) -> None:
    if dry_run:
        print(f"[dry-run] Would update {path}")
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2) + "\n", encoding="utf-8")


def _register_antigravity_hook(hooks_file: Path, hook_cmd: str, dry_run: bool) -> None:
    data = _load_json(hooks_file)
    data[HOOK_NAME] = {
        "PreInvocation": [
            {
                "type": "command",
                "command": hook_cmd,
                "timeout": 5,
            }
        ]
    }
    _write_json(hooks_file, data, dry_run)
    if not dry_run:
        print(f"[OK] Registered Antigravity hook -> {hooks_file}")


def _unregister_antigravity_hook(hooks_file: Path, dry_run: bool) -> None:
    if not hooks_file.exists():
        return
    data = _load_json(hooks_file)
    if HOOK_NAME in data:
        del data[HOOK_NAME]
        _write_json(hooks_file, data, dry_run)
        if not dry_run:
            print(f"[OK] Removed Antigravity hook from {hooks_file}")


def _is_our_claude_group(group: object) -> bool:
    if not isinstance(group, dict):
        return False
    handlers = group.get("hooks", [])
    if not isinstance(handlers, list):
        return False
    return any(isinstance(h, dict) and HOOK_MARKER in str(h.get("command", "")) for h in handlers)


def _register_claude_hook(settings_file: Path, hook_cmd: str, dry_run: bool) -> None:
    data = _load_json(settings_file)
    hooks_cfg = data.setdefault("hooks", {})
    if not isinstance(hooks_cfg, dict):
        raise ValueError(f"Expected 'hooks' object in {settings_file}")
    entries = hooks_cfg.get("UserPromptSubmit", [])
    if not isinstance(entries, list):
        raise ValueError(f"Expected 'hooks.UserPromptSubmit' list in {settings_file}")
    filtered = [g for g in entries if not _is_our_claude_group(g)]
    filtered.append(
        {
            "hooks": [
                {
                    "type": "command",
                    "command": hook_cmd,
                    "timeout": 5,
                }
            ]
        }
    )
    hooks_cfg["UserPromptSubmit"] = filtered
    _write_json(settings_file, data, dry_run)
    if not dry_run:
        print(f"[OK] Registered Claude Code hook -> {settings_file}")


def _unregister_claude_hook(settings_file: Path, dry_run: bool) -> None:
    if not settings_file.exists():
        return
    data = _load_json(settings_file)
    hooks_cfg = data.get("hooks")
    if not isinstance(hooks_cfg, dict) or "UserPromptSubmit" not in hooks_cfg:
        return
    entries = hooks_cfg.get("UserPromptSubmit", [])
    if not isinstance(entries, list):
        return
    filtered = [g for g in entries if not _is_our_claude_group(g)]
    if len(filtered) != len(entries):
        if filtered:
            hooks_cfg["UserPromptSubmit"] = filtered
        else:
            del hooks_cfg["UserPromptSubmit"]
        if not hooks_cfg:
            del data["hooks"]
        _write_json(settings_file, data, dry_run)
        if not dry_run:
            print(f"[OK] Removed Claude Code hook from {settings_file}")


def _install_python_deps(repo_root: Path, dry_run: bool) -> None:
    req_file = repo_root / "requirements.txt"
    if not req_file.exists():
        return
    cmd = [sys.executable, "-m", "pip", "install", "-q", "-r", str(req_file)]
    if dry_run:
        print(f"[dry-run] Would run: {' '.join(cmd)}")
        return
    res = subprocess.run(cmd, check=False)
    if res.returncode != 0:
        user_cmd = [sys.executable, "-m", "pip", "install", "--user", "-q", "-r", str(req_file)]
        res = subprocess.run(user_cmd, check=False)
    if res.returncode == 0:
        print("[OK] Python dependencies verified (python-pptx, lxml)")
    else:
        print(
            "[WARN] Could not auto-install pip dependencies. Install manually with: "
            f"`{sys.executable} -m pip install -r \"{req_file}\"`"
        )


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Install the IQVIA 2026 pitch deck skill globally or into a workspace."
    )
    parser.add_argument(
        "--project",
        action="store_true",
        help="Install into the current working directory (.agents/skills & .agents/hooks.json).",
    )
    parser.add_argument(
        "--base-dir",
        type=Path,
        default=None,
        help="Override home/base directory (primarily for isolated testing).",
    )
    parser.add_argument(
        "--no-hooks",
        action="store_true",
        help="Install skill files without registering prompt hooks.",
    )
    parser.add_argument(
        "--skip-pip",
        action="store_true",
        help="Skip `pip install -r requirements.txt`.",
    )
    parser.add_argument(
        "--uninstall",
        action="store_true",
        help="Remove installed skill directories and prompt hooks.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview changes without writing files.",
    )
    args = parser.parse_args()

    repo_root = Path(__file__).resolve().parent
    if not (repo_root / "SKILL.md").exists():
        print("[ERROR] SKILL.md not found next to install.py", file=sys.stderr)
        return 1

    if args.project:
        project_root = (args.base_dir or Path.cwd()).resolve()
        skill_dest = project_root / ".agents" / "skills" / SKILL_NAME
        hooks_file = project_root / ".agents" / "hooks.json"
        if args.uninstall:
            _remove_path(skill_dest, args.dry_run)
            _unregister_antigravity_hook(hooks_file, args.dry_run)
            return 0
        if not args.skip_pip:
            _install_python_deps(repo_root, args.dry_run)
        _copy_skill(repo_root, skill_dest, args.dry_run)
        if not args.no_hooks:
            hook_cmd = _format_cmd(sys.executable, skill_dest / "scripts" / HOOK_MARKER)
            _register_antigravity_hook(hooks_file, hook_cmd, args.dry_run)
        return 0

    base_home = (args.base_dir or Path.home()).resolve()
    skill_targets = [
        base_home / ".gemini" / "config" / "skills" / SKILL_NAME,
        base_home / ".agents" / "skills" / SKILL_NAME,
        base_home / ".claude" / "skills" / SKILL_NAME,
        base_home / ".codex" / "skills" / SKILL_NAME,
    ]
    agy_hooks = base_home / ".gemini" / "config" / "hooks.json"
    claude_settings = base_home / ".claude" / "settings.json"

    if args.uninstall:
        for target in skill_targets:
            _remove_path(target, args.dry_run)
        _unregister_antigravity_hook(agy_hooks, args.dry_run)
        _unregister_claude_hook(claude_settings, args.dry_run)
        return 0

    if not args.skip_pip:
        _install_python_deps(repo_root, args.dry_run)

    for target in skill_targets:
        _copy_skill(repo_root, target, args.dry_run)

    if not args.no_hooks:
        agy_hook_cmd = _format_cmd(sys.executable, skill_targets[0] / "scripts" / HOOK_MARKER)
        claude_hook_cmd = _format_cmd(sys.executable, skill_targets[2] / "scripts" / HOOK_MARKER)
        _register_antigravity_hook(agy_hooks, agy_hook_cmd, args.dry_run)
        _register_claude_hook(claude_settings, claude_hook_cmd, args.dry_run)

    print("\nReady! Ask your AI chatbot for 'IQVIA style slides' in a new conversation.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
