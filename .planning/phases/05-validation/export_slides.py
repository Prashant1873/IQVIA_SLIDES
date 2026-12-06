"""Export slides from a PPTX to high-res PNGs via Microsoft PowerPoint COM."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path


def export_pptx_to_png(pptx_path: str | Path, out_dir: str | Path, width: int = 1600, height: int = 900) -> list[Path]:
    src = Path(pptx_path).resolve()
    dst = Path(out_dir).resolve()
    dst.mkdir(parents=True, exist_ok=True)
    for old in dst.glob("*.png"):
        old.unlink()

    ps = f"""
$ppt = New-Object -ComObject PowerPoint.Application
try {{
    $pres = $ppt.Presentations.Open('{str(src)}', $true, $false, $false)
    $i = 1
    foreach ($s in $pres.Slides) {{
        $out = Join-Path '{str(dst)}' ("slide_" + $i.ToString("00") + ".png")
        $s.Export($out, "PNG", {width}, {height})
        $i++
    }}
    $pres.Close()
}} finally {{
    $ppt.Quit()
}}
"""
    res = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True, timeout=120)
    if res.returncode != 0 or res.stderr.strip():
        raise RuntimeError(f"PowerPoint export failed rc={res.returncode}: {res.stderr}")
    return sorted(dst.glob("slide_*.png"))


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python export_slides.py <input.pptx> <output_dir>")
        raise SystemExit(2)
    pngs = export_pptx_to_png(sys.argv[1], sys.argv[2])
    print(f"Exported {len(pngs)} PNGs to {sys.argv[2]}")
