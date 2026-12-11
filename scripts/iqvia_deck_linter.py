"""IQVIA 2026 (V4.0.0) Compliance & Anti-AI-Slop Linter.

Pure-Python validator verifying generated `.pptx` files against `design-spec.json`
and the slide design rules in the bundled skill.
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

def _resolve_spec() -> Path:
    for cand in (
        Path(__file__).resolve().parent.parent / "assets" / "design-spec.json",
        Path(__file__).resolve().parent / "design-spec.json",
        Path.cwd() / "assets" / "design-spec.json",
        Path.cwd() / "design-spec.json",
        Path("/mnt/data/design-spec.json"),
    ):
        if cand.exists():
            return cand
    return Path(__file__).resolve().parent.parent / "assets" / "design-spec.json"


_DEFAULT_SPEC_PATH = _resolve_spec()

EMOJI_RE = re.compile(
    "["
    "\U0001F300-\U0001F9FF"
    "\U0001FA00-\U0001FAFF"
    "\u2600-\u27BF"
    "]+",
    flags=re.UNICODE,
)

LEGACY_2024_FONTS = {"Arial", "Arial Narrow", "Calibri", "Aptos", "Aptos Narrow", "Inter", "Roboto"}
ALLOWED_2026_FONTS = {"Noto Sans", "Noto Sans Light", "+mj-lt", "+mn-lt"}


def _rgb_hex(color_obj: Any) -> str | None:
    try:
        if color_obj is not None and color_obj.rgb is not None:
            return f"#{str(color_obj.rgb).upper()}"
    except Exception:
        return None
    return None


def _detached_labels(shapes: Any, slide_width: int, slide_height: int):
    """Find labels drawn over boxed regions in the same coordinate system and z-order."""
    boxes = []
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _detached_labels(shape.shapes, slide_width, slide_height)
            continue

        x, y, w, h = shape.left, shape.top, shape.width, shape.height
        if w <= 0 or h <= 0:
            continue
        if shape.shape_type == MSO_SHAPE_TYPE.TEXT_BOX and shape.text.strip():
            for bx, by, right, bottom, name in reversed(boxes):
                overlap_w = max(0, min(x + w, right) - max(x, bx))
                overlap_h = max(0, min(y + h, bottom) - max(y, by))
                if overlap_w * overlap_h >= 0.85 * w * h:
                    yield shape.name, name
                    break

        if shape.has_table:
            boxes.append((x, y, x + w, y + h, shape.name))
        elif shape.shape_type in (MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.TEXT_BOX):
            # A full-slide background has no associated label.
            if x <= 0 and y <= 0 and x + w >= slide_width and y + h >= slide_height:
                continue
            props = shape._element.spPr
            style = shape._element
            fill = props.xpath("./a:solidFill | ./a:gradFill | ./a:pattFill")
            line = props.xpath("./a:ln[not(a:noFill)]")
            themed_fill = not props.xpath("./a:noFill") and style.xpath("./p:style/a:fillRef[@idx!='0']")
            themed_line = not props.xpath("./a:ln") and style.xpath("./p:style/a:lnRef[@idx!='0']")
            if fill or line or themed_fill or themed_line:
                boxes.append((x, y, x + w, y + h, shape.name))


def lint_deck(pptx_path: str | Path, spec_path: str | Path = _DEFAULT_SPEC_PATH) -> dict[str, Any]:
    path = Path(pptx_path)
    spec = json.loads(Path(spec_path).read_text(encoding="utf-8"))
    prs = Presentation(str(path))

    errors: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []

    def add_issue(bucket: list[dict[str, Any]], rule: str, slide_num: int | None, msg: str) -> None:
        bucket.append({"rule": rule, "slide": slide_num, "message": msg})

    # 1. Canvas check
    exp_w = spec["canvas"]["width_emu"]
    exp_h = spec["canvas"]["height_emu"]
    if prs.slide_width != exp_w or prs.slide_height != exp_h:
        add_issue(errors, "CANVAS", None, f"Expected {exp_w}x{exp_h} EMU (13.333x7.5 in), got {prs.slide_width}x{prs.slide_height}")

    # 2. Allowed palette collection
    allowed_hex = set()
    for section in spec["colors"].values():
        if isinstance(section, dict):
            for v in section.values():
                if isinstance(v, str) and v.startswith("#"):
                    allowed_hex.add(v.upper())
                elif isinstance(v, list):
                    for item in v:
                        if isinstance(item, str) and item.startswith("#"):
                            allowed_hex.add(item.upper())
        elif isinstance(section, list):
            for item in section:
                if isinstance(item, str) and item.startswith("#"):
                    allowed_hex.add(item.upper())
    allowed_hex.update({"#000000", "#FFFFFF", "#FF0000", "#0DEFC3", "#DBFFD6", "#FEFEDA"})

    for s_idx, slide in enumerate(prs.slides, start=1):
        lay_name = slide.slide_layout.name or ""
        is_special = any(k in lay_name for k in ("Cover", "Divider", "Closing", "Table of Contents"))

        # B-01: Reject 2024 layouts
        if "2024" in lay_name or lay_name == "Table of Contents - IQVIA":
            add_issue(errors, "B-01", s_idx, f"Forbidden legacy 2024 layout used: {lay_name!r}")

        # Check unfilled picture placeholders
        for ph in slide.placeholders:
            if "PICTURE" in str(ph.placeholder_format.type) and ph.shape_type == 14:
                add_issue(errors, "PLACEHOLDER", s_idx, f"Unfilled Picture Placeholder idx={ph.placeholder_format.idx} ('Click to add image')")

        # B-05 / B-10: Action title & footer presence on content slides
        if not is_special:
            title_ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 0), None)
            if title_ph is None or not title_ph.text.strip():
                add_issue(errors, "B-05", s_idx, "Content slide missing Action Title text")
            else:
                t_txt = title_ph.text.strip()
                if "|" not in t_txt and ":" not in t_txt and len(t_txt.split()) < 6:
                    add_issue(warnings, "B-05", s_idx, f"Action title looks topic-only ({t_txt!r}); prefer '<Eyebrow> | <Takeaway>'")
                for run in title_ph.text_frame.paragraphs[0].runs:
                    if run.font.size and run.font.size.pt >= 27.5:
                        add_issue(warnings, "B-11", s_idx, f"Action title still at layout default {run.font.size.pt}pt; override to 22-24pt")

            ftr_ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 3), None)
            if ftr_ph is None or not ftr_ph.text.strip():
                add_issue(warnings, "B-10", s_idx, "Content slide missing footer/source citation text")

        for label, owner in _detached_labels(slide.shapes, prs.slide_width, prs.slide_height):
            add_issue(errors, "B-16", s_idx, f"Move text from {label!r} into the native text frame of {owner!r}")

        # Inspect all shapes on slide
        for shp in slide.shapes:
            x_in = shp.left / 914400.0
            y_in = shp.top / 914400.0
            r_in = (shp.left + shp.width) / 914400.0
            b_in = (shp.top + shp.height) / 914400.0

            # B-12: Bounds check on content slides (skip footer, corner tags, full-bleed special slides)
            is_footer_ph = shp.is_placeholder and shp.placeholder_format.idx == 3
            is_top_tag = y_in <= 0.05 and b_in <= 0.40
            if not is_special and not is_footer_ph and not is_top_tag:
                if r_in > 13.05 or x_in < 0.25:
                    add_issue(warnings, "B-12", s_idx, f"Shape {shp.name!r} horizontal bounds [{x_in:.2f}, {r_in:.2f}] exceed safe margins")
                if b_in > 6.95:
                    add_issue(errors, "B-12", s_idx, f"Shape {shp.name!r} bottom={b_in:.2f}in overlaps footer zone (>6.95in)")

            # Check for degenerate zero-size placeholders
            if shp.is_placeholder and (shp.width <= 0 or shp.height <= 0):
                add_issue(errors, "B-12", s_idx, f"Placeholder {shp.name!r} has zero width/height ({shp.width}x{shp.height})")

            # Text checks: B-04 (emojis), B-11 (fonts), B-13 (no alpha transparency on fills), palette
            sp_pr = shp._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}spPr")
            if not is_special and sp_pr is not None:
                if sp_pr.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}alpha"):
                    add_issue(warnings, "B-13", s_idx, f"Shape {shp.name!r} uses alpha transparency; use solid IQVIA tint hex instead")
            if shp.has_text_frame:
                for p in shp.text_frame.paragraphs:
                    if EMOJI_RE.search(p.text):
                        add_issue(errors, "B-04", s_idx, f"Forbidden emoji character in text: {p.text!r}")
                    for run in p.runs:
                        if run.font.name and run.font.name in LEGACY_2024_FONTS:
                            add_issue(errors, "B-11", s_idx, f"Forbidden non-2026 font {run.font.name!r} in {shp.name!r}")
                        c_hex = _rgb_hex(run.font.color)
                        if c_hex and c_hex not in allowed_hex:
                            add_issue(warnings, "PALETTE", s_idx, f"Off-palette text color {c_hex} in {shp.name!r}")

            # Table checks
            if shp.has_table:
                for row in shp.table.rows:
                    for cell in row.cells:
                        for p in cell.text_frame.paragraphs:
                            if EMOJI_RE.search(p.text):
                                add_issue(errors, "B-04", s_idx, f"Forbidden emoji in table cell: {p.text!r}")
                            for run in p.runs:
                                if run.font.name and run.font.name in LEGACY_2024_FONTS:
                                    add_issue(errors, "B-11", s_idx, f"Forbidden font {run.font.name!r} in table {shp.name!r}")

            # Chart checks (B-06)
            if shp.has_chart:
                ch = shp.chart
                if ch.has_legend:
                    add_issue(errors, "B-06", s_idx, f"Chart {shp.name!r} has native legend enabled (IQVIA requires NO_LEGEND)")
                try:
                    if ch.value_axis.has_major_gridlines:
                        add_issue(warnings, "B-06", s_idx, f"Chart {shp.name!r} has visible value-axis gridlines")
                except ValueError:
                    pass

    return {
        "file": str(path),
        "slides": len(prs.slides),
        "passed": len(errors) == 0,
        "error_count": len(errors),
        "warning_count": len(warnings),
        "errors": errors,
        "warnings": warnings,
    }


def main(argv: list[str] | None = None) -> int:
    args = argv if argv is not None else sys.argv[1:]
    if not args:
        print("Usage: python iqvia_deck_linter.py <deck.pptx> [<spec.json>]")
        return 2
    pptx_path = Path(args[0])
    spec_path = Path(args[1]) if len(args) > 1 else _DEFAULT_SPEC_PATH
    res = lint_deck(pptx_path, spec_path)
    print(json.dumps(res, indent=2))
    return 0 if res["passed"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
