"""IQVIA 2026 (V4.0.0) Compliance & Anti-AI-Slop Linter.

Pure-Python validator verifying generated `.pptx` files against `design-spec.json`
and the slide design rules in the bundled skill.
"""

from __future__ import annotations

import json
import os
import re
import sys
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE

def _resolve_spec() -> Path:
    candidates: list[Path] = []
    env_dir = os.environ.get("IQVIA_ASSETS_DIR", "").strip()
    if env_dir:
        base = Path(env_dir)
        candidates.extend([base / "design-spec.json", base / "assets" / "design-spec.json"])
    candidates.extend([
        Path(__file__).resolve().parent.parent / "assets" / "design-spec.json",
        Path(__file__).resolve().parent / "design-spec.json",
        Path.cwd() / "assets" / "design-spec.json",
        Path.cwd() / "design-spec.json",
        Path("/mnt/data/design-spec.json"),
        Path("/mnt/data/assets/design-spec.json"),
        Path("/tmp/data/design-spec.json"),
        Path("/tmp/design-spec.json"),
    ])
    for cand in candidates:
        if cand.exists():
            return cand
    for search_root in (Path.cwd(), Path("/mnt/data")):
        if search_root.exists():
            for match in search_root.rglob("design-spec.json"):
                if match.is_file():
                    return match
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

BANNED_ANTITRUST_RE = re.compile(r"\b(lobbying|gouging|reaping|dominating)\b", re.IGNORECASE)
SENSITIVE_LANG_RE = re.compile(r"\b(bundling|niching|pr\s+risk)\b", re.IGNORECASE)
CONTRACTION_RE = re.compile(
    r"\b(don['’]t|can['’]t|won['’]t|isn['’]t|aren['’]t|wasn['’]t|weren['’]t|didn['’]t|doesn['’]t|haven['’]t|hasn['’]t|couldn['’]t|wouldn['’]t|shouldn['’]t|it['’]s|that['’]s|there['’]s|they['’]re|we['’]re|you['’]re)\b",
    re.IGNORECASE,
)
SLANG_RE = re.compile(r"\b(gotta|wanna|kinda|sorta|stuff)\b", re.IGNORECASE)
ORDINAL_DATE_RE = re.compile(
    r"\b\d{1,2}(?:st|nd|rd|th)\s+(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\b",
    re.IGNORECASE,
)
APOSTROPHE_DECADE_RE = re.compile(r"\b(?:19|20)\d0['’]s\b")


def _check_word_diet(text: str, slide_num: int, context: str, add_issue: Any, errors: list[dict[str, Any]], warnings: list[dict[str, Any]]) -> None:
    """Enforce IQVIA Presentation 101 Word Diet, formal register, dates/decades, and anti-competitive terms (B-17)."""
    if not text:
        return
    m = BANNED_ANTITRUST_RE.search(text)
    if m:
        add_issue(errors, "B-17", slide_num, f"Prohibited anti-competitive term {m.group(0)!r} in {context}")
    m = SENSITIVE_LANG_RE.search(text)
    if m:
        add_issue(warnings, "B-17", slide_num, f"Client-sensitive term {m.group(0)!r} in {context}; rephrase cleanly")
    m = CONTRACTION_RE.search(text)
    if m:
        add_issue(warnings, "B-17", slide_num, f"Informal contraction {m.group(0)!r} in {context}; expand in formal writing")
    m = SLANG_RE.search(text)
    if m:
        add_issue(warnings, "B-17", slide_num, f"Informal slang {m.group(0)!r} in {context}; use formal consulting phrasing")
    m = ORDINAL_DATE_RE.search(text)
    if m:
        add_issue(warnings, "B-17", slide_num, f"Ordinal suffix in date {m.group(0)!r} in {context}; write e.g. '29 June 2006'")
    m = APOSTROPHE_DECADE_RE.search(text)
    if m:
        add_issue(warnings, "B-17", slide_num, f"Apostrophe in decade {m.group(0)!r} in {context}; write e.g. '1950s'")


def _rgb_hex(color_obj: Any) -> str | None:
    try:
        if color_obj is not None and color_obj.rgb is not None:
            return f"#{str(color_obj.rgb).upper()}"
    except Exception:
        return None
    return None


_A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_P_NS = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def _shape_has_solid_fill(sp_pr: Any) -> bool:
    if sp_pr is None:
        return False
    return sp_pr.find(f"{_A_NS}solidFill") is not None and sp_pr.find(f"{_A_NS}noFill") is None


def _shape_has_visible_border(sp_pr: Any) -> bool:
    if sp_pr is None:
        return False
    ln = sp_pr.find(f"{_A_NS}ln")
    if ln is None or ln.find(f"{_A_NS}noFill") is not None:
        return False
    return ln.find(f"{_A_NS}solidFill") is not None or "w" in ln.attrib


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
                t_lines = [ln.strip() for ln in t_txt.splitlines() if ln.strip()]
                if len(t_lines) > 2 or len(t_txt) > 135:
                    add_issue(warnings, "B-05", s_idx, f"Action title risks exceeding 2 lines ({len(t_txt)} chars); shorten words instead of resizing title box")
                if len(t_lines) == 2 and len(t_lines[1].split()) == 1 and len(t_lines[1]) <= 10:
                    add_issue(warnings, "B-05", s_idx, f"Action title ends with orphan/hanging word {t_lines[1]!r}")
                for run in title_ph.text_frame.paragraphs[0].runs:
                    if run.font.size and run.font.size.pt >= 27.5:
                        add_issue(warnings, "B-11", s_idx, f"Action title still at layout default {run.font.size.pt}pt; override to 22-24pt")

            ftr_ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 3), None)
            if ftr_ph is None or not ftr_ph.text.strip():
                add_issue(warnings, "B-10", s_idx, "Content slide missing footer/source citation text")

        for label, owner in _detached_labels(slide.shapes, prs.slide_width, prs.slide_height):
            add_issue(errors, "B-16", s_idx, f"Move text from {label!r} into the native text frame of {owner!r}")

        # Inspect all shapes on slide
        card_rects: list[dict[str, Any]] = []
        thin_stripes: list[dict[str, Any]] = []
        chart_boxes: list[tuple[float, float, float, float]] = []

        for shp in slide.shapes:
            x_in = shp.left / 914400.0
            y_in = shp.top / 914400.0
            w_in = shp.width / 914400.0
            h_in = shp.height / 914400.0
            r_in = x_in + w_in
            b_in = y_in + h_in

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
            sp_pr = shp._element.find(f"{_P_NS}spPr")
            if not is_special and sp_pr is not None:
                if sp_pr.findall(f".//{_A_NS}alpha"):
                    add_issue(warnings, "B-13", s_idx, f"Shape {shp.name!r} uses alpha transparency; use solid IQVIA tint hex instead")

            if not is_special and shp.has_chart:
                chart_boxes.append((x_in, y_in, r_in, b_in))

            if (
                not is_special
                and not shp.is_placeholder
                and not is_top_tag
                and shp.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
                and shp.auto_shape_type in (MSO_SHAPE.RECTANGLE, MSO_SHAPE.ROUNDED_RECTANGLE)
            ):
                has_fill = _shape_has_solid_fill(sp_pr)
                has_border = _shape_has_visible_border(sp_pr)
                txt_empty = not (shp.has_text_frame and shp.text_frame.text.strip())
                if has_fill and txt_empty and ((w_in <= 0.14 and h_in >= 0.35) or (h_in <= 0.14 and w_in >= 0.60)):
                    thin_stripes.append(
                        {"name": shp.name, "x": x_in, "y": y_in, "w": w_in, "h": h_in, "r": r_in, "b": b_in}
                    )
                elif (has_fill or has_border) and w_in >= 0.80 and h_in >= 0.45 and not (w_in >= 13.0 and h_in >= 7.0):
                    card_rects.append(
                        {"name": shp.name, "x": x_in, "y": y_in, "w": w_in, "h": h_in, "r": r_in, "b": b_in}
                    )

            if shp.has_text_frame:
                for p in shp.text_frame.paragraphs:
                    if EMOJI_RE.search(p.text):
                        add_issue(errors, "B-04", s_idx, f"Forbidden emoji character in text: {p.text!r}")
                    _check_word_diet(p.text, s_idx, shp.name, add_issue, errors, warnings)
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
                            _check_word_diet(p.text, s_idx, f"table {shp.name}", add_issue, errors, warnings)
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

        # B-14: Single-side darker/colored accent border stripes on cards
        if not is_special:
            for st in thin_stripes:
                for crd in card_rects:
                    on_left = (
                        abs(st["x"] - crd["x"]) <= 0.06
                        and st["r"] <= crd["x"] + 0.20
                        and st["y"] >= crd["y"] - 0.05
                        and st["b"] <= crd["b"] + 0.05
                        and st["h"] >= crd["h"] * 0.65
                    )
                    on_right = (
                        abs(st["r"] - crd["r"]) <= 0.06
                        and st["x"] >= crd["r"] - 0.20
                        and st["y"] >= crd["y"] - 0.05
                        and st["b"] <= crd["b"] + 0.05
                        and st["h"] >= crd["h"] * 0.65
                    )
                    on_top = (
                        abs(st["y"] - crd["y"]) <= 0.06
                        and st["b"] <= crd["y"] + 0.20
                        and st["x"] >= crd["x"] - 0.05
                        and st["r"] <= crd["r"] + 0.05
                        and st["w"] >= crd["w"] * 0.65
                    )
                    on_bottom = (
                        abs(st["b"] - crd["b"]) <= 0.06
                        and st["y"] >= crd["b"] - 0.20
                        and st["x"] >= crd["x"] - 0.05
                        and st["r"] <= crd["r"] + 0.05
                        and st["w"] >= crd["w"] * 0.65
                    )
                    if on_left or on_right or on_top or on_bottom:
                        add_issue(
                            errors,
                            "B-14",
                            s_idx,
                            f"Single-side card accent border/stripe {st['name']!r} on {crd['name']!r}; never add a darker/colored border on only one side of a card",
                        )
                        break

            # B-15: Nested cards (card inside a card)
            def _contains_chart(box: dict[str, Any]) -> bool:
                for cx1, cy1, cr1, cb1 in chart_boxes:
                    mx, my = (cx1 + cr1) / 2.0, (cy1 + cb1) / 2.0
                    if box["x"] - 0.05 <= mx <= box["r"] + 0.05 and box["y"] - 0.05 <= my <= box["b"] + 0.05:
                        return True
                return False

            for i_idx, inner in enumerate(card_rects):
                if inner["w"] < 1.20 or inner["h"] < 0.60:
                    continue
                for o_idx, outer in enumerate(card_rects):
                    if i_idx == o_idx or _contains_chart(outer):
                        continue
                    is_hdr_band = abs(inner["w"] - outer["w"]) <= 0.15 and (
                        abs(inner["y"] - outer["y"]) <= 0.08 or abs(inner["b"] - outer["b"]) <= 0.08
                    )
                    if is_hdr_band:
                        continue
                    contained = (
                        inner["x"] >= outer["x"] - 0.02
                        and inner["r"] <= outer["r"] + 0.02
                        and inner["y"] >= outer["y"] - 0.02
                        and inner["b"] <= outer["b"] + 0.02
                    )
                    meaningfully_smaller = (outer["w"] - inner["w"] >= 0.20 or outer["h"] - inner["h"] >= 0.20) and (
                        inner["w"] * inner["h"] < outer["w"] * outer["h"] * 0.92
                    )
                    if contained and meaningfully_smaller:
                        add_issue(
                            errors,
                            "B-15",
                            s_idx,
                            f"Nested card {inner['name']!r} inside {outer['name']!r}; never place cards inside cards",
                        )
                        break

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
