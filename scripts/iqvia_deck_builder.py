"""IQVIA 2026 (V4.0.0) Programmatic Pitch Deck Builder.

Pure-Python (python-pptx + lxml + stdlib) deck generator grounded in the
empirical IQVIA 2026 (V4.0.0) design specification (`design-spec.json`).
Compatible with Antigravity, Claude, and ChatGPT Code Interpreter.
"""

from __future__ import annotations

import json
import math
from pathlib import Path
from typing import Any, Iterable, Sequence

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

def _resolve_asset(filename: str) -> Path:
    candidates = [
        Path(__file__).resolve().parent.parent / "assets" / filename,
        Path(__file__).resolve().parent / filename,
        Path.cwd() / "assets" / filename,
        Path.cwd() / filename,
        Path("/mnt/data") / filename,
        Path("/mnt/data/assets") / filename,
    ]
    for cand in candidates:
        if cand.exists():
            return cand
    return candidates[0]


DEFAULT_TEMPLATE_PATH = _resolve_asset("iqvia_2026_master.pptx")
DEFAULT_SPEC_PATH = _resolve_asset("design-spec.json")

# Canonical IQVIA 2026 (V4.0.0) Palette
CHARCOAL = "#2B3A42"
WHITE = "#FFFFFF"
INDIGO = "#140B42"
OFF_WHITE = "#F3F3F3"
CYAN = "#00A3E0"
DEEP_NAVY = "#005587"
TEAL = "#00BFB3"
DEEP_TEAL = "#008F86"
GREEN = "#43B02A"
DARK_GREEN = "#027223"
BRIGHT_BLUE = "#00CCFF"
LIGHT_GRAY = "#F2F2F2"
GRID_GRAY = "#CED9DF"
BORDER_GRAY = "#CACED0"
SLIDE_NUM_GRAY = "#959CA0"
ICE_BLUE = "#E1EEF9"
PALE_CYAN = "#C6EFFF"
CYAN_TINT_20 = "#CCEDF9"
GANTT_SKY = "#88D4FF"
AMBER_CALLOUT = "#FCF0D3"
SWEET_SPOT_GREEN = "#DBFFD6"
PALE_YELLOW = "#FEFEDA"
DEEP_TEAL_TINT = "#CCE9E7"
RAG_GREEN_FILL = "#D7F4D0"
RAG_AMBER_FILL = "#FCF0D3"
RAG_RED_FILL = "#FFCCCC"
ALERT_RED = "#C00000"
NEUTRAL_OTHERS = "#C0C0C0"
INACTIVE_SLICE = "#C3CFE1"

CHEVRON_CYCLE = [CYAN, DEEP_NAVY, GREEN, TEAL]
COLUMN_HEADER_CYCLE = [DEEP_NAVY, CYAN, DEEP_TEAL, GREEN]

_XL_CHART_MAP = {
    "column_clustered": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
    "column_stacked_100": XL_CHART_TYPE.COLUMN_STACKED_100,
    "bar_clustered": XL_CHART_TYPE.BAR_CLUSTERED,
    "bar_stacked": XL_CHART_TYPE.BAR_STACKED,
    "bar_stacked_100": XL_CHART_TYPE.BAR_STACKED_100,
    "waterfall": XL_CHART_TYPE.COLUMN_STACKED,
    "line": XL_CHART_TYPE.LINE,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
}


def rgb(hex_color: str) -> RGBColor:
    """Convert `#RRGGBB` or `RRGGBB` to RGBColor."""
    h = hex_color.strip().lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _set_run_font(
    run: Any,
    *,
    name: str = "Noto Sans",
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    color_hex: str = CHARCOAL,
) -> None:
    run.font.name = name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = rgb(color_hex)


def _set_shape_border(shape: Any, color_hex: str | None = None, width_pt: float = 1.0, dash: str | None = None) -> None:
    if color_hex is None:
        shape.line.fill.background()
        return
    shape.line.color.rgb = rgb(color_hex)
    shape.line.width = Pt(width_pt)
    if dash:
        ln = shape._element.spPr.find(qn("a:ln"))
        if ln is not None:
            prst = ln.find(qn("a:prstDash"))
            if prst is None:
                prst = etree.SubElement(ln, qn("a:prstDash"))
            prst.set("val", dash)


def _set_shape_fill(shape: Any, color_hex: str | None) -> None:
    if color_hex is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(color_hex)


def _set_round_adj(shape: Any, adj_val: int = 6503) -> None:
    spPr = shape._element.spPr
    prstGeom = spPr.find(qn("a:prstGeom"))
    if prstGeom is not None:
        avLst = prstGeom.find(qn("a:avLst"))
        if avLst is None:
            avLst = etree.SubElement(prstGeom, qn("a:avLst"))
        for gd in list(avLst):
            avLst.remove(gd)
        gd = etree.SubElement(avLst, qn("a:gd"))
        gd.set("name", "adj")
        gd.set("fmla", f"val {adj_val}")


def _set_cell_margins(cell: Any, left: float = 0.055, right: float = 0.055, top: float = 0.015, bottom: float = 0.015) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.set("marL", str(int(Inches(left))))
    tcPr.set("marR", str(int(Inches(right))))
    tcPr.set("marT", str(int(Inches(top))))
    tcPr.set("marB", str(int(Inches(bottom))))


def _set_cell_borders(
    cell: Any,
    *,
    top: tuple[str, float] | None = (GRID_GRAY, 1.0),
    bottom: tuple[str, float] | None = (GRID_GRAY, 1.0),
    left: tuple[str, float] | None = (GRID_GRAY, 1.0),
    right: tuple[str, float] | None = (GRID_GRAY, 1.0),
) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for side, spec in (("lnL", left), ("lnR", right), ("lnT", top), ("lnB", bottom)):
        existing = tcPr.find(qn(f"a:{side}"))
        if existing is not None:
            tcPr.remove(existing)
        ln = etree.SubElement(tcPr, qn(f"a:{side}"))
        if spec is None:
            etree.SubElement(ln, qn("a:noFill"))
        else:
            hex_c, w_pt = spec
            ln.set("w", str(int(w_pt * 12700)))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            ln.set("algn", "ctr")
            sf = etree.SubElement(ln, qn("a:solidFill"))
            srgb = etree.SubElement(sf, qn("a:srgbClr"))
            srgb.set("val", hex_c.lstrip("#").upper())


def _apply_bullet(p: Any, font_name: str, *, level: int = 0) -> None:
    pPr = p._p.get_or_add_pPr()
    mar_in = 0.18 if level == 0 else 0.36
    pPr.set("marL", str(int(Inches(mar_in))))
    pPr.set("indent", str(-int(Inches(0.14))))
    if level > 0:
        pPr.set("lvl", str(level))
    for old in list(pPr):
        if old.tag.endswith(("buNone", "buChar", "buAutoNum")):
            pPr.remove(old)
    buFont = etree.SubElement(pPr, qn("a:buFont"))
    buFont.set("typeface", font_name)
    buChar = etree.SubElement(pPr, qn("a:buChar"))
    buChar.set("char", "–" if level > 0 else "•")


def _write_rich_paragraphs(
    tf: Any,
    items: Sequence[Any],
    *,
    font_name: str = "Noto Sans",
    size_pt: float = 12.0,
    color_hex: str = CHARCOAL,
    bullet: bool = False,
    space_after_pt: float = 4.0,
    align: PP_ALIGN = PP_ALIGN.LEFT,
) -> None:
    """Write paragraphs supporting plain strings, `(bold_lead, body)`, indented sub-bullets, or dicts."""
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after_pt)
        lvl = 0
        use_bullet = bullet
        text_item = item
        item_color = color_hex
        item_bold = False
        item_italic = False
        item_size = size_pt

        if isinstance(item, dict):
            lvl = int(item.get("level", 0))
            use_bullet = bool(item.get("bullet", bullet))
            item_color = item.get("color", color_hex)
            item_bold = bool(item.get("bold", False))
            item_italic = bool(item.get("italic", False))
            item_size = float(item.get("size_pt", size_pt))
            if "lead" in item:
                text_item = (item["lead"], item.get("rest", ""))
            else:
                text_item = item.get("text", "")
        elif isinstance(item, str) and (item.startswith("  - ") or item.startswith("\t- ")):
            lvl = 1
            text_item = item.lstrip()[2:].strip()

        if use_bullet:
            _apply_bullet(p, font_name, level=lvl)

        if isinstance(text_item, (tuple, list)) and len(text_item) == 2:
            lead, rest = text_item
            r1 = p.add_run()
            r1.text = str(lead)
            _set_run_font(r1, name=font_name, size_pt=item_size, bold=True, italic=item_italic, color_hex=item_color)
            if rest:
                r2 = p.add_run()
                r2.text = str(rest)
                _set_run_font(r2, name=font_name, size_pt=item_size, bold=False, italic=item_italic, color_hex=color_hex)
        else:
            r = p.add_run()
            r.text = str(text_item)
            _set_run_font(r, name=font_name, size_pt=item_size, bold=item_bold, italic=item_italic, color_hex=item_color)


def _strip_empty_picture_placeholders(slide: Any) -> None:
    """Remove unused picture placeholders so PowerPoint never renders 'Click to add image'."""
    for ph in list(slide.placeholders):
        if "PICTURE" in str(ph.placeholder_format.type):
            sp = ph._element
            sp.getparent().remove(sp)


class IQVIADeckBuilder:
    """Builds authentic IQVIA 2026 (V4.0.0) pitch and consulting decks."""

    def __init__(
        self,
        template_path: str | Path = DEFAULT_TEMPLATE_PATH,
        spec_path: str | Path = DEFAULT_SPEC_PATH,
        footer_text: str = "IQVIA Consulting | Pitch Presentation | December 2026",
    ) -> None:
        self.template_path = Path(template_path)
        self.spec_path = Path(spec_path)
        self.prs = Presentation(str(self.template_path))
        self.spec = json.loads(self.spec_path.read_text(encoding="utf-8")) if self.spec_path.exists() else {}
        self.footer_text = footer_text
        self._layouts = {lay.name: lay for lay in self.prs.slide_layouts}

    def layout(self, name: str) -> Any:
        if name not in self._layouts:
            raise KeyError(f"IQVIA 2026 layout not found: {name!r}")
        return self._layouts[name]

    def save(self, out_path: str | Path) -> Path:
        out = Path(out_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(str(out))
        return out

    # ------------------------------------------------------------------
    # Shared Chrome & Action Title Helpers
    # ------------------------------------------------------------------

    def set_action_title(
        self,
        slide: Any,
        eyebrow: str | None,
        takeaway: str,
        separator: str = " | ",
        size_pt: float | None = None,
    ) -> None:
        title_ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 0), None)
        if title_ph is None:
            return
        full_len = len(f"{eyebrow}{separator}{takeaway}" if eyebrow else takeaway)
        pt = size_pt if size_pt is not None else (22.0 if full_len > 92 else 24.0)
        tf = title_ph.text_frame
        tf.clear()
        tf.word_wrap = True
        p = tf.paragraphs[0]
        if eyebrow:
            r1 = p.add_run()
            r1.text = f"{eyebrow}{separator}"
            _set_run_font(r1, name="Noto Sans", size_pt=pt, bold=True, color_hex=CYAN)
        r2 = p.add_run()
        r2.text = takeaway
        _set_run_font(r2, name="Noto Sans", size_pt=pt, bold=True, color_hex=CHARCOAL)

    def set_subhead(self, slide: Any, subhead: str | None) -> None:
        if not subhead:
            return
        sub_ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 16), None)
        if sub_ph is None:
            return
        tf = sub_ph.text_frame
        tf.clear()
        tf.word_wrap = True
        r = tf.paragraphs[0].add_run()
        r.text = subhead
        _set_run_font(r, name="Noto Sans", size_pt=16.0, italic=True, color_hex=DEEP_NAVY)

    def set_footer(self, slide: Any, footer_text: str | None = None) -> None:
        text = footer_text if footer_text is not None else self.footer_text
        ftr_ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 3), None)
        if ftr_ph is None:
            # python-pptx skips cloning footer placeholders on add_slide; clone from layout
            layout_ftr = next((p for p in slide.slide_layout.placeholders if p.placeholder_format.idx == 3), None)
            if layout_ftr is not None:
                import copy
                cloned = copy.deepcopy(layout_ftr._element)
                slide.shapes._spTree.append(cloned)
                ftr_ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 3), None)
        if ftr_ph is not None:
            tf = ftr_ph.text_frame
            tf.clear()
            tf.word_wrap = True
            r = tf.paragraphs[0].add_run()
            r.text = text
            _set_run_font(r, name="Noto Sans", size_pt=8.0, color_hex=CHARCOAL)

    def add_corner_tag(self, slide: Any, text: str, fill_hex: str = DEEP_NAVY) -> Any:
        shp = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(11.015), Inches(0.0), Inches(2.318), Inches(0.280)
        )
        _set_shape_fill(shp, fill_hex)
        _set_shape_border(shp, None)
        tf = shp.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = text
        _set_run_font(r, name="Noto Sans", size_pt=11.0, bold=True, color_hex=WHITE)
        return shp

    def add_breadcrumb_tabs(
        self, slide: Any, tabs: Sequence[str], active_index: int = 0
    ) -> None:
        """Draw IQVIA top-left segmented section breadcrumb pills at `y=0.04 in`."""
        x = 0.08
        for idx, label in enumerate(tabs):
            w = min(2.60, max(1.45, 0.28 + 0.095 * len(label)))
            shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(0.04), Inches(w), Inches(0.28))
            _set_shape_fill(shp, CYAN if idx == active_index else "#D9D9D9")
            _set_shape_border(shp, WHITE, 1.0)
            tf = shp.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.08)
            tf.margin_right = Inches(0.06)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = label
            _set_run_font(r, name="Noto Sans", size_pt=10.5, bold=True, color_hex=WHITE)
            x += w + 0.02

    def _new_content_slide(
        self,
        eyebrow: str | None,
        takeaway: str,
        *,
        subhead: str | None = None,
        footer: str | None = None,
        corner_tag: tuple[str, str] | None = None,
        breadcrumb_tabs: tuple[Sequence[str], int] | None = None,
    ) -> tuple[Any, float]:
        lay_name = "Title and Subhead_Only - IQVIA" if subhead else "Title Only - IQVIA"
        slide = self.prs.slides.add_slide(self.layout(lay_name))
        self.set_action_title(slide, eyebrow, takeaway)
        if subhead:
            self.set_subhead(slide, subhead)
        self.set_footer(slide, footer)
        if corner_tag:
            self.add_corner_tag(slide, corner_tag[0], corner_tag[1])
        if breadcrumb_tabs:
            self.add_breadcrumb_tabs(slide, breadcrumb_tabs[0], breadcrumb_tabs[1])
        body_top = 1.862 if subhead else 1.407
        return slide, body_top

    def add_custom_content_slide(
        self,
        eyebrow: str | None,
        takeaway: str,
        *,
        subhead: str | None = None,
        footer: str | None = None,
        corner_tag: tuple[str, str] | None = None,
        breadcrumb_tabs: tuple[Sequence[str], int] | None = None,
    ) -> tuple[Any, float]:
        """Public helper returning `(slide, body_top_in)` on `Title Only - IQVIA` with chrome set."""
        return self._new_content_slide(
            eyebrow,
            takeaway,
            subhead=subhead,
            footer=footer,
            corner_tag=corner_tag,
            breadcrumb_tabs=breadcrumb_tabs,
        )

    def add_legend_strip(
        self,
        slide: Any,
        *,
        x: float,
        y: float,
        w: float,
        items: Sequence[tuple[str, str]],
        size_pt: float = 9.5,
        h: float = 0.26,
        marker: str = "square",
    ) -> Any:
        """Draw a crisp borderless horizontal color-key legend strip (`marker='square' | 'line'`)."""
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        sym = "— " if marker == "line" else "■ "
        for idx, (label, c_hex) in enumerate(items):
            if idx > 0:
                sp = p.add_run()
                sp.text = "     "
                _set_run_font(sp, name="Noto Sans", size_pt=size_pt, color_hex=CHARCOAL)
            dot = p.add_run()
            dot.text = sym
            _set_run_font(dot, name="Noto Sans", size_pt=size_pt, bold=True, color_hex=c_hex)
            txt = p.add_run()
            txt.text = label
            _set_run_font(txt, name="Noto Sans", size_pt=size_pt, bold=(marker != "line"), color_hex=CHARCOAL)
        return tb

    def add_table(self, slide: Any, **kwargs: Any) -> Any:
        """Public wrapper for `_add_iqvia_table` so custom slides avoid private calls."""
        return self._add_iqvia_table(slide, **kwargs)

    def add_harvey_ball(
        self, slide: Any, *, cx: float, cy: float, diameter_in: float = 0.26, pct: int = 50
    ) -> None:
        """Public wrapper drawing a native OOXML Harvey ball centered at `(cx, cy)` inches."""
        _draw_harvey_ball(slide, cx=cx, cy=cy, diameter_in=diameter_in, pct=pct)

    def style_chart(
        self,
        chart: Any,
        kind: str,
        colors: Sequence[str],
        num_fmt: str = "#,##0",
        *,
        reverse_categories: bool = False,
        point_colors: Sequence[str] | None = None,
    ) -> None:
        """Public wrapper styling native charts with IQVIA 2026 rules (`NO_LEGEND`, hidden `valAx`)."""
        _style_iqvia_chart(
            chart,
            kind,
            colors,
            num_fmt,
            reverse_categories=reverse_categories,
            point_colors=point_colors,
        )

    # ------------------------------------------------------------------
    # Cover, TOC, Divider, Closing
    # ------------------------------------------------------------------

    def add_cover_slide(
        self,
        *,
        eyebrow: str,
        title: str,
        client_line: str,
        date_text: str,
        hero_image_path: str | Path | None = None,
        layout_name: str | None = None,
    ) -> Any:
        chosen = layout_name or ("Cover 2026-01 - IQVIA" if hero_image_path else "Cover 2026-08 - IQVIA")
        slide = self.prs.slides.add_slide(self.layout(chosen))
        is_dark = chosen in {"Cover 2026-01 - IQVIA", "Cover 2026-06 - IQVIA", "Cover 2026-08 - IQVIA"}
        title_color = WHITE if is_dark else INDIGO
        eyebrow_color = BRIGHT_BLUE if is_dark else DEEP_NAVY
        client_color = BRIGHT_BLUE if is_dark else CYAN
        date_color = WHITE if is_dark else CHARCOAL

        if hero_image_path:
            pic_ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 16), None)
            if pic_ph is not None:
                pic_ph.insert_picture(str(hero_image_path))
        _strip_empty_picture_placeholders(slide)

        ph_map = {p.placeholder_format.idx: p for p in slide.placeholders}
        if 1 in ph_map:
            if chosen == "Cover 2026-08 - IQVIA":
                ph1 = ph_map[1]
                orig_l, orig_t, orig_h = ph1.left, ph1.top, ph1.height
                ph1.left = orig_l
                ph1.top = orig_t
                ph1.width = Inches(5.30)
                ph1.height = orig_h
            tf = ph_map[1].text_frame
            tf.clear()
            tf.word_wrap = True
            r = tf.paragraphs[0].add_run()
            r.text = eyebrow.upper() if chosen == "Cover 2026-08 - IQVIA" else eyebrow
            _set_run_font(r, name="Noto Sans", size_pt=12.0, bold=True, color_hex=eyebrow_color)
        if 0 in ph_map:
            tf = ph_map[0].text_frame
            tf.clear()
            tf.word_wrap = True
            t_size = 32.0 if len(title) > 38 else 44.0
            r = tf.paragraphs[0].add_run()
            r.text = title
            _set_run_font(r, name="Noto Sans Light", size_pt=t_size, bold=False, color_hex=title_color)
        if 11 in ph_map:
            tf = ph_map[11].text_frame
            tf.clear()
            tf.word_wrap = True
            r = tf.paragraphs[0].add_run()
            r.text = client_line
            _set_run_font(r, name="Noto Sans", size_pt=18.0, bold=False, color_hex=client_color)
        if 17 in ph_map:
            tf = ph_map[17].text_frame
            tf.clear()
            r = tf.paragraphs[0].add_run()
            r.text = date_text
            _set_run_font(r, name="Noto Sans", size_pt=14.0, bold=False, color_hex=date_color)
        return slide

    def add_toc_slide(
        self,
        items: Sequence[str],
        *,
        active_index: int | None = 0,
        title: str = "Table of Contents",
        accent_image_path: str | Path | None = None,
    ) -> Any:
        chosen = "Table of Contents-01 - IQVIA" if accent_image_path else "Table of Contents-02 - IQVIA"
        slide = self.prs.slides.add_slide(self.layout(chosen))
        if accent_image_path:
            pic_ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 14), None)
            if pic_ph is not None:
                pic_ph.insert_picture(str(accent_image_path))
        _strip_empty_picture_placeholders(slide)

        ph_map = {p.placeholder_format.idx: p for p in slide.placeholders}
        if 0 in ph_map:
            tf = ph_map[0].text_frame
            tf.clear()
            r = tf.paragraphs[0].add_run()
            r.text = title
            _set_run_font(r, name="Noto Sans Light", size_pt=32.0, bold=False, color_hex=INDIGO)
        if 1 in ph_map:
            tf = ph_map[1].text_frame
            tf.clear()
            tf.word_wrap = True
            for i, text in enumerate(items):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.space_before = Pt(18)
                pPr = p._p.get_or_add_pPr()
                pPr.set("marL", str(int(Inches(0.22))))
                pPr.set("indent", str(-int(Inches(0.18))))
                for old in list(pPr):
                    if old.tag.endswith(("buNone", "buChar", "buAutoNum")):
                        pPr.remove(old)
                buFont = etree.SubElement(pPr, qn("a:buFont"))
                buFont.set("typeface", "Noto Sans")
                buChar = etree.SubElement(pPr, qn("a:buChar"))
                buChar.set("char", "•")
                is_active = active_index is not None and i == active_index
                r = p.add_run()
                r.text = text
                _set_run_font(
                    r,
                    name="Noto Sans",
                    size_pt=18.0,
                    bold=is_active,
                    color_hex=CYAN if is_active else CHARCOAL,
                )
        return slide

    def add_divider_slide(
        self,
        *,
        eyebrow: str,
        title: str,
        image_path: str | Path | None = None,
        layout_name: str | None = None,
    ) -> Any:
        chosen = layout_name or ("Divider 2026-02 - IQVIA" if image_path else "Divider 2026-08 - IQVIA")
        slide = self.prs.slides.add_slide(self.layout(chosen))
        if image_path:
            pic_ph = next((p for p in slide.placeholders if "PICTURE" in str(p.placeholder_format.type)), None)
            if pic_ph is not None:
                pic_ph.insert_picture(str(image_path))
        _strip_empty_picture_placeholders(slide)

        is_dark = chosen in {"Divider 2026-08 - IQVIA"}
        ph_map = {p.placeholder_format.idx: p for p in slide.placeholders}
        if 1 in ph_map:
            tf = ph_map[1].text_frame
            tf.clear()
            r = tf.paragraphs[0].add_run()
            r.text = eyebrow
            _set_run_font(
                r, name="Noto Sans", size_pt=12.0, bold=True, color_hex=BRIGHT_BLUE if is_dark else DEEP_NAVY
            )
        if 0 in ph_map:
            tf = ph_map[0].text_frame
            tf.clear()
            tf.word_wrap = True
            t_size = 32.0 if len(title) > 55 else (36.0 if len(title) > 36 else 44.0)
            r = tf.paragraphs[0].add_run()
            r.text = title
            _set_run_font(
                r, name="Noto Sans Light", size_pt=t_size, bold=False, color_hex=WHITE if is_dark else INDIGO
            )
        return slide

    def add_closing_slide(
        self,
        *,
        title: str = "Thank you",
        contacts: Sequence[tuple[str, str]] | None = None,
        layout_name: str = "Closing 2026-02 - IQVIA",
    ) -> Any:
        slide = self.prs.slides.add_slide(self.layout(layout_name))
        _strip_empty_picture_placeholders(slide)
        is_dark = layout_name == "Closing 2026-02 - IQVIA"
        txt_color = WHITE if is_dark else INDIGO

        title_ph = next((p for p in slide.placeholders if p.placeholder_format.idx == 0), None)
        if title_ph is not None:
            if contacts:
                title_ph.left = Inches(0.798)
                title_ph.width = Inches(7.077)
                title_ph.top = Inches(1.45)
                title_ph.height = Inches(1.10)
            tf = title_ph.text_frame
            tf.clear()
            r = tf.paragraphs[0].add_run()
            r.text = title
            _set_run_font(r, name="Noto Sans Light", size_pt=44.0, bold=False, color_hex=txt_color)

        if contacts:
            line = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0.798), Inches(2.65), Inches(7.40), Inches(0.02)
            )
            _set_shape_fill(line, BRIGHT_BLUE if is_dark else CYAN)
            _set_shape_border(line, None)

            tb = slide.shapes.add_textbox(Inches(0.798), Inches(2.90), Inches(7.40), Inches(3.80))
            tf = tb.text_frame
            tf.word_wrap = True
            for i, (name, meta) in enumerate(contacts):
                p1 = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p1.space_before = Pt(10 if i > 0 else 0)
                r1 = p1.add_run()
                r1.text = name
                _set_run_font(r1, name="Noto Sans", size_pt=14.0, bold=True, color_hex=txt_color)
                p2 = tf.add_paragraph()
                p2.space_after = Pt(6)
                r2 = p2.add_run()
                r2.text = meta
                _set_run_font(r2, name="Noto Sans", size_pt=13.0, bold=False, color_hex=BRIGHT_BLUE if is_dark else CHARCOAL)
        return slide

    # ------------------------------------------------------------------
    # Consulting Pitch & Assessment Slide Archetypes
    # ------------------------------------------------------------------

    def add_background_questions_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        top_banner: str = "Project background",
        top_bullets: Sequence[Any],
        bottom_banner: str = "Key business questions",
        questions: Sequence[Any],
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA stacked banner + outlined card Background & Key Business Questions slide."""
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer)
        ban_h = 0.40
        top_card_h = 1.95

        # Top cyan banner + outlined white card
        b1 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(y0), Inches(12.400), Inches(ban_h))
        _set_shape_fill(b1, CYAN)
        _set_shape_border(b1, None)
        tf1 = b1.text_frame
        tf1.vertical_anchor = MSO_ANCHOR.MIDDLE
        p1 = tf1.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = top_banner
        _set_run_font(r1, name="Noto Sans", size_pt=14.0, bold=True, color_hex=WHITE)

        c1 = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.421), Inches(y0 + ban_h + 0.04), Inches(12.400), Inches(top_card_h)
        )
        _set_round_adj(c1, 5000)
        _set_shape_fill(c1, WHITE)
        _set_shape_border(c1, "#7FD1EF", 1.5)
        ctf1 = c1.text_frame
        ctf1.word_wrap = True
        ctf1.vertical_anchor = MSO_ANCHOR.MIDDLE
        ctf1.margin_left = ctf1.margin_right = Inches(0.20)
        _write_rich_paragraphs(ctf1, top_bullets, size_pt=12.0, color_hex=CHARCOAL, bullet=True, space_after_pt=6.0)

        # Bottom cyan/navy banner + light-outlined question card
        y2 = y0 + ban_h + 0.04 + top_card_h + 0.14
        b2 = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(y2), Inches(12.400), Inches(ban_h))
        _set_shape_fill(b2, DEEP_NAVY)
        _set_shape_border(b2, None)
        tf2 = b2.text_frame
        tf2.vertical_anchor = MSO_ANCHOR.MIDDLE
        p2 = tf2.paragraphs[0]
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = bottom_banner
        _set_run_font(r2, name="Noto Sans", size_pt=14.0, bold=True, color_hex=WHITE)

        c2_y = y2 + ban_h + 0.04
        c2_h = 6.86 - c2_y
        c2 = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.421), Inches(c2_y), Inches(12.400), Inches(c2_h)
        )
        _set_round_adj(c2, 5000)
        _set_shape_fill(c2, LIGHT_GRAY)
        _set_shape_border(c2, "#7FD1EF", 1.5)
        ctf2 = c2.text_frame
        ctf2.word_wrap = True
        ctf2.vertical_anchor = MSO_ANCHOR.MIDDLE
        ctf2.margin_left = ctf2.margin_right = Inches(0.20)
        _write_rich_paragraphs(ctf2, questions, size_pt=11.5, color_hex=CHARCOAL, bullet=True, space_after_pt=5.0)
        return slide

    def add_objectives_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        top_header: str,
        top_bullets: Sequence[Any],
        bottom_header: str,
        bottom_bullets: Sequence[Any],
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer)

        # Top Objective Card (#CCEDF9 fill + 2.25 pt #005587 border)
        top_h = 1.44
        top_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.421), Inches(y0), Inches(12.400), Inches(top_h)
        )
        _set_round_adj(top_card, 6503)
        _set_shape_fill(top_card, CYAN_TINT_20)
        _set_shape_border(top_card, DEEP_NAVY, 2.25)
        tf = top_card.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        tf.margin_left = Inches(0.22)
        tf.margin_right = Inches(0.22)
        tf.margin_top = Inches(0.14)
        p_hdr = tf.paragraphs[0]
        p_hdr.alignment = PP_ALIGN.LEFT
        p_hdr.space_after = Pt(6)
        r_hdr = p_hdr.add_run()
        r_hdr.text = top_header
        _set_run_font(r_hdr, name="Noto Sans", size_pt=15.0, bold=True, color_hex=DEEP_NAVY)
        for item in top_bullets:
            p = tf.add_paragraph()
            p.space_after = Pt(4)
            _write_rich_paragraphs_append(p, item, size_pt=13.5, color_hex=CHARCOAL, bullet=len(top_bullets) > 1)

        # Downward pointer triangle (#005587)
        tri_y = y0 + top_h + 0.12
        tri = slide.shapes.add_shape(
            MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(0.421), Inches(tri_y), Inches(2.463), Inches(0.240)
        )
        tri.rotation = 180.0
        _set_shape_fill(tri, DEEP_NAVY)
        _set_shape_border(tri, None)

        # Bottom Sub-Objectives Card (white fill + 2.25 pt #7FD1EF border)
        bot_y = tri_y + 0.36
        bot_h = 6.86 - bot_y
        bot_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.421), Inches(bot_y), Inches(12.400), Inches(bot_h)
        )
        _set_round_adj(bot_card, 6503)
        _set_shape_fill(bot_card, WHITE)
        _set_shape_border(bot_card, "#7FD1EF", 2.25)
        btf = bot_card.text_frame
        btf.word_wrap = True
        btf.vertical_anchor = MSO_ANCHOR.TOP
        btf.margin_left = Inches(0.22)
        btf.margin_right = Inches(0.22)
        btf.margin_top = Inches(0.16)
        bp_hdr = btf.paragraphs[0]
        bp_hdr.alignment = PP_ALIGN.LEFT
        bp_hdr.space_after = Pt(8)
        br_hdr = bp_hdr.add_run()
        br_hdr.text = bottom_header
        _set_run_font(br_hdr, name="Noto Sans", size_pt=15.0, bold=True, color_hex=CYAN)
        for item in bottom_bullets:
            p = btf.add_paragraph()
            p.space_after = Pt(6)
            _write_rich_paragraphs_append(p, item, size_pt=13.0, color_hex=CHARCOAL, bullet=True)
        return slide

    def add_chevron_approach_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        phases: Sequence[dict[str, Any]],
        row_labels: Sequence[str] = ("Key Activities", "Deliverables"),
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA Phased Chevron Ribbon + Column Matrix.

        Each phase dict: `{"title": str, "activities": [...], "deliverables": [...], "duration": optional str}`.
        """
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer)
        n = len(phases)
        if not 2 <= n <= 5:
            raise ValueError("Chevron approach supports 2 to 5 phases")

        label_w = 0.44
        grid_x = 0.421 + label_w
        grid_w = 12.400 - label_w
        col_w = grid_w / n
        chev_h = 0.80

        for i, ph in enumerate(phases):
            x = grid_x + i * col_w
            shp_type = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
            color = CHEVRON_CYCLE[i % len(CHEVRON_CYCLE)]
            chev = slide.shapes.add_shape(shp_type, Inches(x), Inches(y0), Inches(col_w + 0.04), Inches(chev_h))
            _set_shape_fill(chev, color)
            _set_shape_border(chev, WHITE, 2.25)
            tf = chev.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.36)
            tf.margin_right = Inches(0.22)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = ph["title"]
            _set_run_font(r, name="Noto Sans", size_pt=11.5, bold=True, color_hex=WHITE)

            # Numbered circle badge inside left edge of chevron
            badge = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(x + 0.06 if i == 0 else x + 0.14), Inches(y0 + (chev_h - 0.26) / 2), Inches(0.26), Inches(0.26)
            )
            _set_shape_fill(badge, color)
            _set_shape_border(badge, WHITE, 2.0)
            btf = badge.text_frame
            btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            bp = btf.paragraphs[0]
            bp.alignment = PP_ALIGN.CENTER
            br = bp.add_run()
            br.text = str(ph.get("badge", i + 1))
            _set_run_font(br, name="Noto Sans", size_pt=10.5, bold=True, color_hex=WHITE)

        # Body table rows beneath chevrons (with clean vert270 left row labels)
        tbl_y = y0 + chev_h + 0.10
        tbl_h = 6.86 - tbl_y
        num_rows = len(row_labels)
        table_shape = slide.shapes.add_table(num_rows, n, Inches(grid_x), Inches(tbl_y), Inches(grid_w), Inches(tbl_h))
        tbl = table_shape.table
        for c in range(n):
            tbl.columns[c].width = Inches(col_w)

        row_keys = ["activities", "deliverables"]
        row_h_in = tbl_h / num_rows
        for r_idx, r_label in enumerate(row_labels):
            # Vertical rail strip (`vert="vert270"` prevents narrow-box letter wrapping)
            rail = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(tbl_y + r_idx * row_h_in), Inches(label_w - 0.04), Inches(row_h_in)
            )
            _set_shape_fill(rail, INDIGO if num_rows == 1 else ICE_BLUE)
            _set_shape_border(rail, None)
            ltf = rail.text_frame
            ltf.word_wrap = False
            ltf.vertical_anchor = MSO_ANCHOR.MIDDLE
            ltf.margin_left = ltf.margin_right = ltf.margin_top = ltf.margin_bottom = 0
            body_pr = ltf._txBody.find(qn("a:bodyPr"))
            if body_pr is not None:
                body_pr.set("vert", "vert270")
            lp = ltf.paragraphs[0]
            lp.alignment = PP_ALIGN.CENTER
            lr = lp.add_run()
            lr.text = r_label
            _set_run_font(lr, name="Noto Sans", size_pt=11.0, bold=True, color_hex=WHITE if num_rows == 1 else DEEP_NAVY)

            key = row_keys[r_idx] if r_idx < len(row_keys) else r_label.lower()
            for c_idx, ph in enumerate(phases):
                cell = tbl.cell(r_idx, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(LIGHT_GRAY if r_idx % 2 == 0 else WHITE)
                cell.vertical_anchor = MSO_ANCHOR.TOP
                _set_cell_margins(cell, 0.08, 0.08, 0.08, 0.08)
                _set_cell_borders(
                    cell,
                    top=(GRID_GRAY, 1.0),
                    bottom=(CHARCOAL if r_idx == num_rows - 1 else GRID_GRAY, 1.0),
                    left=(WHITE, 1.5),
                    right=(WHITE, 1.5),
                )
                bullets = ph.get(key)
                if bullets is None and r_idx == 0:
                    bullets = ph.get("description") or ph.get("bullets") or ph.get(r_label.lower(), [])
                bullets = bullets or []
                cell.text_frame.clear()
                _write_rich_paragraphs(
                    cell.text_frame, bullets, size_pt=10.5, color_hex=CHARCOAL, bullet=True, space_after_pt=4.0
                )

        # Optional per-phase bottom callout box or embedded mini_table inside last row
        for c_idx, ph in enumerate(phases):
            cx = grid_x + c_idx * col_w + 0.12
            cw = col_w - 0.24
            if ph.get("callout"):
                c_spec = ph["callout"]
                c_fill = AMBER_CALLOUT
                c_border = CHEVRON_CYCLE[c_idx % len(CHEVRON_CYCLE)]
                c_text: Any = c_spec
                if isinstance(c_spec, dict):
                    c_fill = c_spec.get("fill", AMBER_CALLOUT)
                    c_border = c_spec.get("border", c_border)
                    c_text = (c_spec["lead"], c_spec.get("text", "")) if "lead" in c_spec else c_spec.get("text", "")
                elif isinstance(c_spec, (tuple, list)) and len(c_spec) == 2:
                    c_text = (c_spec[0] + " ", c_spec[1])
                ch = 0.88
                cy = 6.86 - ch - 0.12
                cbox = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(cw), Inches(ch))
                _set_round_adj(cbox, 6503)
                _set_shape_fill(cbox, c_fill)
                _set_shape_border(cbox, c_border, 1.25)
                ctf = cbox.text_frame
                ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
                ctf.margin_left = ctf.margin_right = Inches(0.10)
                _write_rich_paragraphs(ctf, [c_text], size_pt=9.5, color_hex=CHARCOAL, bullet=False)

            if ph.get("mini_table"):
                mt = ph["mini_table"]
                mt_rows = mt["rows"]
                mt_hdrs = mt["headers"]
                mh = min(1.85, 0.36 * (len(mt_rows) + 1))
                my = 6.86 - mh - 0.14
                self._add_iqvia_table(
                    slide,
                    x=cx,
                    y=my,
                    w=cw,
                    h=mh,
                    headers=mt_hdrs,
                    rows=mt_rows,
                    col_widths=mt.get("col_widths"),
                    header_color=mt.get("header_color", CHEVRON_CYCLE[c_idx % len(CHEVRON_CYCLE)]),
                    font_pt=9.0,
                    header_pt=9.5,
                )
        return slide

    def add_columns_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        columns: Sequence[dict[str, Any]],
        subhead: str | None = None,
        top_banner: str | None = None,
        style: str = "header_card",
        item_style: str = "bullets",
        header_height: float | None = None,
        corner_tag: tuple[str, str] | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build 2, 3, or 4 column consulting layout (`header_card` or `outlined`).

        Supports multi-line auto-sizing headers, optional un-bulleted `intro` framing text,
        `item_style="bullets" | "numbered"`, nested sub-bullets, and optional per-column
        `bottom_callout` strip (e.g., "What has to change").
        """
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer, corner_tag=corner_tag)
        if top_banner:
            ban = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(y0), Inches(12.400), Inches(0.44))
            _set_shape_fill(ban, DEEP_NAVY)
            _set_shape_border(ban, None)
            tf = ban.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.14)
            r = tf.paragraphs[0].add_run()
            r.text = top_banner
            _set_run_font(r, name="Noto Sans", size_pt=13.5, bold=True, color_hex=WHITE)
            y0 += 0.56

        n = len(columns)
        gutter = {2: 0.300, 3: 0.260, 4: 0.133}.get(n, 0.22)
        col_w = (12.400 - gutter * (n - 1)) / n
        col_h = 6.86 - y0
        body_pt = 10.5 if n >= 4 else 11.5
        hdr_pt = 13.0 if n <= 3 else 12.0

        # Auto-size unified header height across columns so 2-line titles never clip
        chars_per_line = max(14.0, (col_w - 0.24) * 7.8)
        max_lines = max(
            1,
            *(math.ceil(len(str(col.get("header", ""))) / chars_per_line) for col in columns),
        )
        hdr_h = header_height if header_height is not None else (0.48 if max_lines == 1 else (0.68 if max_lines == 2 else 0.84))

        for i, col in enumerate(columns):
            x = 0.421 + i * (col_w + gutter)
            hdr_color = col.get("color", COLUMN_HEADER_CYCLE[i % len(COLUMN_HEADER_CYCLE)])
            bottom_callout = col.get("bottom_callout")
            bot_h = 1.05 if bottom_callout else 0.0
            card_h = col_h - (bot_h + 0.12 if bottom_callout else 0.0)

            if style == "outlined":
                # Sharp RECTANGLE avoids protruding sharp header corners over rounded card corners
                card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y0), Inches(col_w), Inches(card_h))
                _set_shape_fill(card, WHITE)
                _set_shape_border(card, hdr_color, 1.5)
            else:
                card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y0), Inches(col_w), Inches(card_h))
                _set_shape_fill(card, LIGHT_GRAY)
                _set_shape_border(card, None)

            hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y0), Inches(col_w), Inches(hdr_h))
            _set_shape_fill(hdr, hdr_color)
            _set_shape_border(hdr, None)
            htf = hdr.text_frame
            htf.word_wrap = True
            htf.vertical_anchor = MSO_ANCHOR.MIDDLE
            htf.margin_left = htf.margin_right = Inches(0.10)
            hp = htf.paragraphs[0]
            hp.alignment = PP_ALIGN.CENTER
            hr = hp.add_run()
            hr.text = col["header"]
            _set_run_font(hr, name="Noto Sans", size_pt=hdr_pt, bold=True, color_hex=WHITE)

            cur_y = y0 + hdr_h + 0.12
            bullets = col.get("bullets", [])

            if col.get("intro"):
                intro_lines = max(1, math.ceil(len(str(col["intro"])) / max(20.0, (col_w - 0.24) * 9.2)))
                ih = 0.20 * intro_lines + 0.04
                itb = slide.shapes.add_textbox(Inches(x + 0.12), Inches(cur_y), Inches(col_w - 0.24), Inches(ih))
                itf = itb.text_frame
                itf.word_wrap = True
                itf.margin_left = itf.margin_right = itf.margin_top = itf.margin_bottom = 0
                ir = itf.paragraphs[0].add_run()
                ir.text = str(col["intro"])
                _set_run_font(ir, name="Noto Sans", size_pt=body_pt, bold=True, color_hex=DEEP_NAVY)
                cur_y += ih + 0.04

            if item_style == "numbered" and bullets:
                avail_h = (y0 + card_h - 0.10) - cur_y
                row_h = avail_h / len(bullets)
                for b_idx, item in enumerate(bullets):
                    ry = cur_y + b_idx * row_h
                    badge_sz = 0.34
                    badge = slide.shapes.add_shape(
                        MSO_SHAPE.OVAL, Inches(x + 0.14), Inches(ry + 0.06), Inches(badge_sz), Inches(badge_sz)
                    )
                    _set_shape_fill(badge, hdr_color)
                    _set_shape_border(badge, None)
                    btf = badge.text_frame
                    btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
                    btf.vertical_anchor = MSO_ANCHOR.MIDDLE
                    bp = btf.paragraphs[0]
                    bp.alignment = PP_ALIGN.CENTER
                    br = bp.add_run()
                    br.text = str(b_idx + 1)
                    _set_run_font(br, name="Noto Sans", size_pt=11.0, bold=True, color_hex=WHITE)

                    btb = slide.shapes.add_textbox(
                        Inches(x + 0.14 + badge_sz + 0.10), Inches(ry + 0.02), Inches(col_w - 0.34 - badge_sz), Inches(row_h - 0.08)
                    )
                    btf2 = btb.text_frame
                    btf2.margin_left = btf2.margin_right = btf2.margin_top = btf2.margin_bottom = 0
                    _write_rich_paragraphs(btf2, [item], size_pt=min(11.0, body_pt), color_hex=CHARCOAL, bullet=False, space_after_pt=2.0)

                    if b_idx < len(bullets) - 1:
                        rule = slide.shapes.add_connector(
                            1, Inches(x + 0.14), Inches(ry + row_h - 0.04), Inches(x + col_w - 0.14), Inches(ry + row_h - 0.04)
                        )
                        rule.line.color.rgb = rgb(GRID_GRAY)
                        rule.line.width = Pt(0.75)
            else:
                avail_h = (y0 + card_h - 0.10) - cur_y
                cpl_b = max(24.0, (col_w - 0.44) * 8.4)
                est_lines = sum(
                    max(1, math.ceil(len(("".join(map(str, it)) if isinstance(it, (list, tuple)) else str(it))) / cpl_b))
                    for it in bullets
                )
                col_pt = body_pt
                sp_pt = 6.0
                if est_lines * 0.24 + max(0, len(bullets) - 1) * 0.08 > avail_h:
                    col_pt = min(body_pt, 10.2)
                    sp_pt = 3.5
                if est_lines * 0.20 + max(0, len(bullets) - 1) * 0.05 > avail_h:
                    col_pt = min(col_pt, 9.5)
                    sp_pt = 2.2
                tb = slide.shapes.add_textbox(Inches(x + 0.12), Inches(cur_y), Inches(col_w - 0.24), Inches(avail_h))
                tb.text_frame.margin_top = tb.text_frame.margin_bottom = 0
                _write_rich_paragraphs(tb.text_frame, bullets, size_pt=col_pt, color_hex=CHARCOAL, bullet=True, space_after_pt=sp_pt)

            if bottom_callout:
                by = y0 + card_h + 0.12
                b_fill = ICE_BLUE
                b_accent = hdr_color
                b_content: Any = bottom_callout
                if isinstance(bottom_callout, dict):
                    b_fill = bottom_callout.get("fill", ICE_BLUE)
                    b_accent = bottom_callout.get("accent", hdr_color)
                    title_s = bottom_callout.get("title", "")
                    body_s = bottom_callout.get("text", "")
                    b_content = (title_s + " ", body_s) if title_s else body_s
                elif isinstance(bottom_callout, (tuple, list)) and len(bottom_callout) == 2:
                    b_content = (str(bottom_callout[0]) + " ", str(bottom_callout[1]))
                bbox = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(by), Inches(col_w), Inches(bot_h))
                _set_shape_fill(bbox, b_fill)
                _set_shape_border(bbox, None)
                bar_l = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(by), Inches(0.06), Inches(bot_h))
                _set_shape_fill(bar_l, b_accent)
                _set_shape_border(bar_l, None)
                btf = bbox.text_frame
                btf.word_wrap = True
                btf.vertical_anchor = MSO_ANCHOR.MIDDLE
                btf.margin_left = Inches(0.14)
                btf.margin_right = Inches(0.10)
                _write_rich_paragraphs(btf, [b_content], size_pt=10.0, color_hex=CHARCOAL, bullet=False, space_after_pt=2.0)
        return slide

    def add_kpi_strip_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        kpis: Sequence[dict[str, str]],
        pillars: Sequence[dict[str, Any]] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer)
        n = len(kpis)
        gutter = 0.24
        card_w = (12.400 - gutter * (n - 1)) / n
        card_h = 1.65 if pillars else 2.20

        for i, k in enumerate(kpis):
            x = 0.421 + i * (card_w + gutter)
            accent = k.get("color", COLUMN_HEADER_CYCLE[i % len(COLUMN_HEADER_CYCLE)])
            card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y0), Inches(card_w), Inches(card_h))
            _set_shape_fill(card, LIGHT_GRAY)
            _set_shape_border(card, None)

            top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y0), Inches(card_w), Inches(0.08))
            _set_shape_fill(top_bar, accent)
            _set_shape_border(top_bar, None)

            tb = slide.shapes.add_textbox(Inches(x + 0.14), Inches(y0 + 0.18), Inches(card_w - 0.28), Inches(card_h - 0.28))
            tf = tb.text_frame
            tf.word_wrap = True
            p_val = tf.paragraphs[0]
            p_val.space_after = Pt(4)
            r_val = p_val.add_run()
            r_val.text = k["value"]
            _set_run_font(r_val, name="Noto Sans", size_pt=30.0, bold=True, color_hex=accent)

            p_lbl = tf.add_paragraph()
            r_lbl = p_lbl.add_run()
            r_lbl.text = k["label"]
            _set_run_font(r_lbl, name="Noto Sans", size_pt=11.5, bold=True, color_hex=CHARCOAL)

            if k.get("sublabel"):
                p_sub = tf.add_paragraph()
                r_sub = p_sub.add_run()
                r_sub.text = k["sublabel"]
                _set_run_font(r_sub, name="Noto Sans", size_pt=10.0, bold=False, color_hex=CHARCOAL)

        if pillars:
            py = y0 + card_h + 0.25
            ph = 6.86 - py
            pn = len(pillars)
            pg = 0.26
            pw = (12.400 - pg * (pn - 1)) / pn
            for i, pil in enumerate(pillars):
                px = 0.421 + i * (pw + pg)
                box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(px), Inches(py), Inches(pw), Inches(ph))
                _set_shape_fill(box, WHITE)
                _set_shape_border(box, GRID_GRAY, 1.0)
                ptb = slide.shapes.add_textbox(Inches(px + 0.14), Inches(py + 0.12), Inches(pw - 0.28), Inches(ph - 0.22))
                tf = ptb.text_frame
                tf.word_wrap = True
                h_p = tf.paragraphs[0]
                h_p.space_after = Pt(6)
                hr = h_p.add_run()
                hr.text = pil["header"]
                _set_run_font(hr, name="Noto Sans", size_pt=13.5, bold=True, color_hex=DEEP_NAVY)
                for b in pil.get("bullets", []):
                    bp = tf.add_paragraph()
                    bp.space_after = Pt(5)
                    _write_rich_paragraphs_append(bp, b, size_pt=11.5, color_hex=CHARCOAL, bullet=True)
        return slide

    def add_chart_table_split_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        chart_spec: dict[str, Any],
        table_spec: dict[str, Any] | None = None,
        callout: tuple[str, str] | None = None,
        chart_position: str = "left",
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA Chart + Table + Callout split slide (`chart_position='left' | 'right'`).

        Supports `column_stacked`, `column_stacked_100`, `bar_stacked`, `bar_stacked_100`,
        `bar_clustered`, `line`, and `doughnut`. Enforces `has_legend = False`, hidden `valAx`,
        no gridlines, centered data labels, and a crisp borderless color-key legend strip.
        """
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer)
        has_other = bool(table_spec or callout)
        pane_h = 6.86 - y0
        gutter = 0.26

        if not has_other:
            chart_x, chart_w = 0.421, 12.400
            other_x, other_w = 0.0, 0.0
        elif chart_position == "right":
            other_w = float(chart_spec.get("other_width", 7.05))
            other_x = 0.421
            chart_x = other_x + other_w + gutter
            chart_w = 12.821 - chart_x
        else:
            chart_x = 0.421
            chart_w = float(chart_spec.get("chart_width", 6.25))
            other_x = chart_x + chart_w + gutter
            other_w = 12.821 - other_x

        # Chart background card (#F2F2F2, no border)
        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(chart_x), Inches(y0), Inches(chart_w), Inches(pane_h))
        _set_shape_fill(card, LIGHT_GRAY)
        _set_shape_border(card, None)

        chart_top = y0 + 0.12
        if chart_spec.get("title"):
            ctb = slide.shapes.add_textbox(Inches(chart_x + 0.14), Inches(chart_top), Inches(chart_w - 0.28), Inches(0.32))
            cr = ctb.text_frame.paragraphs[0].add_run()
            cr.text = chart_spec["title"]
            _set_run_font(cr, name="Noto Sans", size_pt=12.5, bold=True, color_hex=DEEP_NAVY if chart_position == "right" else CHARCOAL)
            chart_top += 0.34

        # Custom borderless horizontal color-key legend (replaces native legend)
        series_list = chart_spec["series"]
        colors = chart_spec.get("colors") or _default_series_colors(len(series_list))
        if len(series_list) > 1 and not chart_spec.get("hide_legend"):
            self.add_legend_strip(
                slide,
                x=chart_x + 0.14,
                y=chart_top,
                w=chart_w - 0.28,
                items=[(s_name, colors[idx % len(colors)]) for idx, (s_name, _) in enumerate(series_list)],
                h=0.28,
            )
            chart_top += 0.32

        # Native Chart
        kind = chart_spec.get("kind", "column_stacked")
        if kind == "waterfall" and chart_spec.get("waterfall_steps"):
            cats, wf_series, wf_colors = _build_waterfall_series(chart_spec["waterfall_steps"])
            chart_data = CategoryChartData()
            chart_data.categories = cats
            for s_name, s_vals in wf_series:
                chart_data.add_series(s_name, s_vals)
            colors = wf_colors
        else:
            norm_series = _normalize_chart_series(series_list, kind, chart_spec.get("data_label_fmt"))
            chart_data = CategoryChartData()
            chart_data.categories = chart_spec["categories"]
            for s_name, s_vals in norm_series:
                chart_data.add_series(s_name, s_vals)
        xl_type = _XL_CHART_MAP[kind]

        ch_h = (y0 + pane_h - 0.12) - chart_top
        graphic = slide.shapes.add_chart(
            xl_type, Inches(chart_x + 0.12), Inches(chart_top), Inches(chart_w - 0.24), Inches(ch_h), chart_data
        )
        chart = graphic.chart
        chart.has_legend = False
        chart.has_title = False
        default_fmt = "0%" if kind.endswith("_100") else "#,##0.##"
        _style_iqvia_chart(
            chart,
            kind,
            colors,
            chart_spec.get("data_label_fmt", default_fmt),
            reverse_categories=chart_spec.get("reverse_categories", kind.startswith("bar_")),
            point_colors=chart_spec.get("point_colors"),
            show_markers=bool(chart_spec.get("show_markers", False)),
            hide_val_axis=bool(chart_spec.get("hide_val_axis", True)),
        )

        # Other side: Table + Optional Callout
        if has_other:
            callout_h = 1.30 if callout else 0.0
            tbl_h = pane_h - (callout_h + 0.18 if callout else 0.0)
            if table_spec:
                self._add_iqvia_table(
                    slide,
                    x=other_x,
                    y=y0,
                    w=other_w,
                    h=tbl_h,
                    headers=table_spec["headers"],
                    rows=table_spec["rows"],
                    col_widths=table_spec.get("col_widths"),
                    col_aligns=table_spec.get("col_aligns"),
                    rag_cells=table_spec.get("rag_cells"),
                    merge_spans=table_spec.get("merge_spans"),
                    header_color=table_spec.get("header_color", DEEP_NAVY),
                    total_row=table_spec.get("total_row", False),
                )
            if callout:
                cy = (y0 + tbl_h + 0.18) if table_spec else y0
                ch = callout_h if table_spec else pane_h
                cbox = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(other_x), Inches(cy), Inches(other_w), Inches(ch))
                _set_round_adj(cbox, 6503)
                _set_shape_fill(cbox, ICE_BLUE if chart_position == "right" else AMBER_CALLOUT)
                _set_shape_border(cbox, None)
                ctf = cbox.text_frame
                ctf.word_wrap = True
                ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
                ctf.margin_left = ctf.margin_right = Inches(0.14)
                c_item = (callout[0] + " ", callout[1]) if isinstance(callout, (tuple, list)) and len(callout) == 2 else callout
                _write_rich_paragraphs(ctf, [c_item], size_pt=10.5, color_hex=CHARCOAL, bullet=False)
        return slide

    def add_matrix_table_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        headers: Sequence[str],
        rows: Sequence[Sequence[Any]],
        col_widths: Sequence[float] | None = None,
        col_aligns: Sequence[str] | None = None,
        harvey_cols: Sequence[int] | None = None,
        rag_cells: dict[tuple[int, int], str] | None = None,
        merge_spans: Sequence[tuple[int, int, int, int]] | None = None,
        header_color: str = DEEP_NAVY,
        takeaway_strip: tuple[str, str] | None = None,
        sidebar: dict[str, Any] | None = None,
        total_row: bool = False,
        corner_tag: tuple[str, str] | None = None,
        breadcrumb_tabs: tuple[Sequence[str], int] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build structured consulting table with optional Harvey balls, RAG tints, merged cells, and sidebar."""
        slide, y0 = self._new_content_slide(
            eyebrow, takeaway, subhead=subhead, footer=footer, corner_tag=corner_tag, breadcrumb_tabs=breadcrumb_tabs
        )
        strip_h = 0.72 if takeaway_strip else 0.0
        tbl_h = (6.86 - y0) - (strip_h + 0.16 if takeaway_strip else 0.0)
        tbl_w = 8.92 if sidebar else 12.400

        # Replace numeric harvey values in cells with blank text so we overlay exact Harvey balls
        harvey_set = set(harvey_cols or [])
        cleaned_rows = []
        harvey_vals: list[tuple[int, int, int]] = []
        for r_i, row in enumerate(rows):
            new_row = []
            for c_i, val in enumerate(row):
                if c_i in harvey_set and isinstance(val, (int, float)):
                    harvey_vals.append((r_i + 1, c_i, int(val)))
                    new_row.append("")
                else:
                    new_row.append(val)
            cleaned_rows.append(new_row)

        tbl_shape = self._add_iqvia_table(
            slide,
            x=0.421,
            y=y0,
            w=tbl_w,
            h=tbl_h,
            headers=headers,
            rows=cleaned_rows,
            col_widths=col_widths,
            col_aligns=col_aligns,
            rag_cells=rag_cells,
            merge_spans=merge_spans,
            header_color=header_color,
            total_row=total_row,
        )
        tbl = tbl_shape.table

        if harvey_vals:
            # Explicit row heights set in _add_iqvia_table guarantee exact vertical alignment
            xs = [0.421]
            for c in tbl.columns:
                xs.append(xs[-1] + c.width / 914400.0)
            hdr_h_in = tbl.rows[0].height / 914400.0
            row_h_in = (tbl_h - hdr_h_in) / max(1, len(rows))
            for r_idx, c_idx, pct in harvey_vals:
                col_w_in = xs[c_idx + 1] - xs[c_idx]
                cx = xs[c_idx] + col_w_in / 2.0
                cy = y0 + hdr_h_in + (r_idx - 0.5) * row_h_in
                _draw_harvey_ball(slide, cx=cx, cy=cy, diameter_in=0.26, pct=pct)

        if sidebar:
            sx = 0.421 + tbl_w + 0.24
            sw = 12.821 - sx
            sh = tbl_h
            s_card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(sx), Inches(y0), Inches(sw), Inches(sh))
            _set_shape_fill(s_card, ICE_BLUE)
            _set_shape_border(s_card, header_color, 1.25)

            s_hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(sx), Inches(y0), Inches(sw), Inches(0.46))
            _set_shape_fill(s_hdr, header_color)
            _set_shape_border(s_hdr, None)
            htf = s_hdr.text_frame
            htf.vertical_anchor = MSO_ANCHOR.MIDDLE
            hp = htf.paragraphs[0]
            hp.alignment = PP_ALIGN.CENTER
            hr = hp.add_run()
            hr.text = sidebar.get("title", "KEY TAKEAWAY")
            _set_run_font(hr, name="Noto Sans", size_pt=11.5, bold=True, color_hex=WHITE)

            body_h = sh - 0.56 - (1.15 if sidebar.get("harvey_legend") else 0.0)
            stb = slide.shapes.add_textbox(Inches(sx + 0.14), Inches(y0 + 0.56), Inches(sw - 0.28), Inches(body_h))
            stf = stb.text_frame
            stf.word_wrap = True
            items_to_write: list[Any] = []
            if sidebar.get("headline"):
                items_to_write.append({"text": sidebar["headline"], "bold": True, "color": header_color, "size_pt": 12.0, "bullet": False})
            for b in sidebar.get("bullets", []):
                items_to_write.append(b)
            _write_rich_paragraphs(stf, items_to_write, size_pt=10.5, color_hex=CHARCOAL, bullet=True, space_after_pt=6.0)

            if sidebar.get("harvey_legend"):
                ly = y0 + sh - 1.05
                div_line = slide.shapes.add_connector(1, Inches(sx + 0.14), Inches(ly - 0.08), Inches(sx + sw - 0.14), Inches(ly - 0.08))
                div_line.line.color.rgb = rgb(GRID_GRAY)
                div_line.line.width = Pt(0.75)
                ltb = slide.shapes.add_textbox(Inches(sx + 0.14), Inches(ly), Inches(sw - 0.28), Inches(0.26))
                lr = ltb.text_frame.paragraphs[0].add_run()
                lr.text = sidebar.get("harvey_legend_title", "Alignment Scale")
                _set_run_font(lr, name="Noto Sans", size_pt=9.5, bold=True, color_hex=header_color)
                scale_items = [(100, "Full (4/4)"), (75, "High (3/4)"), (50, "Med (2/4)"), (25, "Low (1/4)")]
                for k_i, (pct_v, lbl_s) in enumerate(scale_items):
                    row_k, col_k = k_i // 2, k_i % 2
                    bx = sx + 0.26 + col_k * (sw / 2.0 - 0.10)
                    by_k = ly + 0.36 + row_k * 0.32
                    _draw_harvey_ball(slide, cx=bx, cy=by_k, diameter_in=0.18, pct=pct_v)
                    ktx = slide.shapes.add_textbox(Inches(bx + 0.13), Inches(by_k - 0.12), Inches(1.25), Inches(0.24))
                    kr = ktx.text_frame.paragraphs[0].add_run()
                    kr.text = lbl_s
                    _set_run_font(kr, name="Noto Sans", size_pt=9.0, color_hex=CHARCOAL)

        if takeaway_strip:
            sy = y0 + tbl_h + 0.16
            strip = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.421), Inches(sy), Inches(12.400), Inches(strip_h))
            _set_round_adj(strip, 5000)
            _set_shape_fill(strip, ICE_BLUE)
            _set_shape_border(strip, None)
            stf = strip.text_frame
            stf.word_wrap = True
            stf.vertical_anchor = MSO_ANCHOR.MIDDLE
            stf.margin_left = stf.margin_right = Inches(0.16)
            _write_rich_paragraphs(stf, [(takeaway_strip[0] + " ", takeaway_strip[1])], size_pt=11.5, color_hex=CHARCOAL)
        return slide

    def add_2x2_matrix_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        quadrants: Sequence[dict[str, Any]],
        corner_tag: tuple[str, str] | None = None,
        breadcrumb_tabs: tuple[Sequence[str], int] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        slide, y0 = self._new_content_slide(
            eyebrow, takeaway, subhead=subhead, footer=footer, corner_tag=corner_tag, breadcrumb_tabs=breadcrumb_tabs
        )
        hg = 0.40
        vg = 0.24
        qw = (12.400 - hg) / 2.0
        qh = (6.86 - y0 - vg) / 2.0
        for i, q in enumerate(quadrants[:4]):
            col_i, row_i = i % 2, i // 2
            x = 0.421 + col_i * (qw + hg)
            y = y0 + row_i * (qh + vg)
            accent = q.get("color", COLUMN_HEADER_CYCLE[i % len(COLUMN_HEADER_CYCLE)])
            card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(qw), Inches(qh))
            _set_shape_fill(card, LIGHT_GRAY)
            _set_shape_border(card, None)
            bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(qw), Inches(0.38))
            _set_shape_fill(bar, accent)
            _set_shape_border(bar, None)
            btf = bar.text_frame
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            btf.margin_left = Inches(0.14)
            br = btf.paragraphs[0].add_run()
            br.text = q["header"]
            _set_run_font(br, name="Noto Sans", size_pt=12.5, bold=True, color_hex=WHITE)

            tb = slide.shapes.add_textbox(Inches(x + 0.14), Inches(y + 0.46), Inches(qw - 0.28), Inches(qh - 0.56))
            _write_rich_paragraphs(tb.text_frame, q.get("bullets", []), size_pt=11.5, color_hex=CHARCOAL, bullet=True, space_after_pt=4.0)
        return slide

    def add_process_steps_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        steps: Sequence[dict[str, Any]],
        banner: str | None = None,
        direction: str = "vertical",
        corner_tag: tuple[str, str] | None = None,
        breadcrumb_tabs: tuple[Sequence[str], int] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA Sequential Process / Methodology Flow (`direction='vertical' | 'horizontal'`)."""
        slide, y0 = self._new_content_slide(
            eyebrow, takeaway, subhead=subhead, footer=footer, corner_tag=corner_tag, breadcrumb_tabs=breadcrumb_tabs
        )
        if banner:
            ban = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(y0), Inches(12.400), Inches(0.42))
            _set_shape_fill(ban, DEEP_NAVY)
            _set_shape_border(ban, None)
            btf = ban.text_frame
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            bp = btf.paragraphs[0]
            bp.alignment = PP_ALIGN.CENTER
            br = bp.add_run()
            br.text = banner
            _set_run_font(br, name="Noto Sans", size_pt=13.5, bold=True, color_hex=WHITE)
            y0 += 0.54

        n = len(steps)
        if n == 0:
            return slide

        if direction == "horizontal":
            gap = 0.28
            cw = (12.400 - gap * (n - 1)) / n
            ch = 6.86 - y0
            for i, st in enumerate(steps):
                x = 0.421 + i * (cw + gap)
                col = st.get("color", CHEVRON_CYCLE[i % len(CHEVRON_CYCLE)])
                card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y0), Inches(cw), Inches(ch))
                _set_shape_fill(card, LIGHT_GRAY)
                _set_shape_border(card, None)
                top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y0), Inches(cw), Inches(0.50))
                _set_shape_fill(top_bar, col)
                _set_shape_border(top_bar, None)
                htf = top_bar.text_frame
                htf.vertical_anchor = MSO_ANCHOR.MIDDLE
                hp = htf.paragraphs[0]
                hp.alignment = PP_ALIGN.CENTER
                hr = hp.add_run()
                hr.text = st.get("badge", f"Step {i + 1}")
                _set_run_font(hr, name="Noto Sans", size_pt=12.5, bold=True, color_hex=WHITE)

                tb = slide.shapes.add_textbox(Inches(x + 0.14), Inches(y0 + 0.64), Inches(cw - 0.28), Inches(ch - 0.78))
                items: list[Any] = []
                if st.get("title"):
                    items.append({"text": st["title"], "bold": True, "color": DEEP_NAVY, "size_pt": 12.5, "bullet": False})
                if st.get("text"):
                    items.append({"text": st["text"], "bullet": False, "size_pt": 11.0})
                for b in st.get("bullets", []):
                    items.append(b)
                _write_rich_paragraphs(tb.text_frame, items, size_pt=11.0, color_hex=CHARCOAL, bullet=True, space_after_pt=6.0)
                if i < n - 1:
                    arr = slide.shapes.add_shape(
                        MSO_SHAPE.RIGHT_TRIANGLE, Inches(x + cw + 0.05), Inches(y0 + ch / 2 - 0.12), Inches(0.18), Inches(0.24)
                    )
                    _set_shape_fill(arr, CHARCOAL)
                    _set_shape_border(arr, None)
            return slide

        # Default vertical stacked methodology flow (Step 1..N with downward triangles)
        gap = 0.20 if n <= 5 else 0.14
        row_h = ((6.86 - y0) - gap * (n - 1)) / n
        badge_w = 1.48
        for i, st in enumerate(steps):
            ry = y0 + i * (row_h + gap)
            col = st.get("color", CHEVRON_CYCLE[i % len(CHEVRON_CYCLE)])

            badge = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.421), Inches(ry), Inches(badge_w), Inches(row_h)
            )
            _set_round_adj(badge, 6503)
            _set_shape_fill(badge, col)
            _set_shape_border(badge, None)
            btf = badge.text_frame
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            bp = btf.paragraphs[0]
            bp.alignment = PP_ALIGN.CENTER
            br = bp.add_run()
            br.text = st.get("badge", f"Step {i + 1}")
            _set_run_font(br, name="Noto Sans", size_pt=12.5, bold=True, color_hex=WHITE)

            card_x = 0.421 + badge_w + 0.14
            card_w = 12.821 - card_x
            card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(card_x), Inches(ry), Inches(card_w), Inches(row_h))
            _set_shape_fill(card, LIGHT_GRAY)
            _set_shape_border(card, GRID_GRAY, 0.75)
            ctf = card.text_frame
            ctf.word_wrap = True
            ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
            ctf.margin_left = Inches(0.18)
            ctf.margin_right = Inches(0.16)
            title_s = st.get("title", "")
            text_s = st.get("text", "")
            item: Any = (f"{title_s}: ", text_s) if (title_s and text_s) else (title_s or text_s)
            _write_rich_paragraphs(ctf, [item], size_pt=11.5 if n <= 5 else 10.5, color_hex=CHARCOAL, bullet=False)

            if i < n - 1:
                tri = slide.shapes.add_shape(
                    MSO_SHAPE.ISOSCELES_TRIANGLE,
                    Inches(0.421 + badge_w / 2 - 0.11),
                    Inches(ry + row_h + (gap - 0.13) / 2),
                    Inches(0.22),
                    Inches(0.13),
                )
                tri.rotation = 180.0
                _set_shape_fill(tri, DEEP_NAVY)
                _set_shape_border(tri, None)
        return slide

    def add_action_rows_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        items: Sequence[dict[str, Any]],
        style: str = "rows",
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build numbered Key Actionables rows (`style='rows'`) or 4/6 Deliverable tiles (`style='tiles'`)."""
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer)
        n = len(items)
        if n == 0:
            return slide

        if style == "tiles":
            cols = 2 if n == 4 else min(3, max(1, n))
            rows = math.ceil(n / cols)
            hg, vg = 0.34, 0.24
            tw = (12.400 - hg * (cols - 1)) / cols
            th = (6.86 - y0 - vg * (rows - 1)) / rows
            for i, it in enumerate(items):
                ci, ri = i % cols, i // cols
                x = 0.421 + ci * (tw + hg)
                y = y0 + ri * (th + vg)
                col = it.get("color", COLUMN_HEADER_CYCLE[i % len(COLUMN_HEADER_CYCLE)])

                card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(tw), Inches(th))
                _set_shape_fill(card, LIGHT_GRAY)
                _set_shape_border(card, None)
                top_b = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(tw), Inches(0.08))
                _set_shape_fill(top_b, col)
                _set_shape_border(top_b, None)

                badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.22), Inches(y + 0.26), Inches(0.56), Inches(0.56))
                _set_shape_fill(badge, col)
                _set_shape_border(badge, None)
                btf = badge.text_frame
                btf.vertical_anchor = MSO_ANCHOR.MIDDLE
                btf.margin_left = btf.margin_right = 0
                bp = btf.paragraphs[0]
                bp.alignment = PP_ALIGN.CENTER
                br = bp.add_run()
                br.text = str(it.get("badge", f"{i + 1:02d}"))
                _set_run_font(br, name="Noto Sans", size_pt=14.0, bold=True, color_hex=WHITE)

                htb = slide.shapes.add_textbox(Inches(x + 0.92), Inches(y + 0.24), Inches(tw - 1.12), Inches(0.62))
                htf = htb.text_frame
                htf.word_wrap = True
                htf.vertical_anchor = MSO_ANCHOR.MIDDLE
                hr = htf.paragraphs[0].add_run()
                hr.text = it.get("headline", it.get("title", ""))
                _set_run_font(hr, name="Noto Sans", size_pt=15.0, bold=True, color_hex=DEEP_NAVY)

                body_items: list[Any] = []
                if it.get("text"):
                    body_items.append({"text": it["text"], "bullet": False, "size_pt": 11.5})
                for b in it.get("bullets", []):
                    body_items.append(b)
                if body_items:
                    btb = slide.shapes.add_textbox(Inches(x + 0.22), Inches(y + 0.96), Inches(tw - 0.44), Inches(th - 1.08))
                    _write_rich_paragraphs(btb.text_frame, body_items, size_pt=11.5, color_hex=CHARCOAL, bullet=True, space_after_pt=5.0)
            return slide

        # Stacked horizontal action rows with circular numbered badges + bottom accent line
        gap = 0.24
        row_h = ((6.86 - y0) - gap * (n - 1)) / n
        for i, it in enumerate(items):
            ry = y0 + i * (row_h + gap)
            col = it.get("color", COLUMN_HEADER_CYCLE[i % len(COLUMN_HEADER_CYCLE)])
            badge_sz = min(0.74, row_h * 0.56)
            badge = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(0.421), Inches(ry + (row_h - badge_sz) / 2 - 0.04), Inches(badge_sz), Inches(badge_sz)
            )
            _set_shape_fill(badge, col)
            _set_shape_border(badge, None)
            btf = badge.text_frame
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            btf.margin_left = btf.margin_right = 0
            bp = btf.paragraphs[0]
            bp.alignment = PP_ALIGN.CENTER
            br = bp.add_run()
            br.text = str(it.get("badge", f"{i + 1:02d}"))
            _set_run_font(br, name="Noto Sans", size_pt=15.0, bold=True, color_hex=WHITE)

            tx = 0.421 + badge_sz + 0.28
            tw = 12.821 - tx
            tb = slide.shapes.add_textbox(Inches(tx), Inches(ry + 0.04), Inches(tw), Inches(row_h - 0.16))
            tf = tb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            rich_items: list[Any] = [
                {"text": it.get("headline", it.get("title", "")), "bold": True, "color": DEEP_NAVY, "size_pt": 14.5, "bullet": False}
            ]
            if it.get("text"):
                rich_items.append({"text": it["text"], "bullet": False, "size_pt": 12.0})
            for b in it.get("bullets", []):
                rich_items.append(b)
            _write_rich_paragraphs(tf, rich_items, size_pt=12.0, color_hex=CHARCOAL, bullet=True, space_after_pt=4.0)

            rule = slide.shapes.add_connector(
                1, Inches(0.421), Inches(ry + row_h - 0.03), Inches(12.821), Inches(ry + row_h - 0.03)
            )
            rule.line.color.rgb = rgb(col)
            rule.line.width = Pt(1.25)
        return slide

    def add_bubble_quadrant_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        x_axis: dict[str, Any],
        y_axis: dict[str, Any],
        quadrants: dict[str, Any],
        bubbles: Sequence[dict[str, Any]],
        sweet_spot: str | None = "top_right",
        legend_groups: Sequence[tuple[str, str]] | None = None,
        size_note: str | None = "Bubble size represents relative market size",
        footnote: str | None = None,
        corner_tag: tuple[str, str] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA Quantitative 2x2 Strategic Positioning Bubble Quadrant Slide.

        Expects normalized coordinates `x` in `[0, 100]` and `y` in `[0, 100]` (with crosshair
        defaults at 50/50 unless `mid` is specified) and relative `size` in `[1, 100]`.
        """
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer, corner_tag=corner_tag)

        # Optional group legend + size note along top of chart
        if legend_groups:
            self.add_legend_strip(slide, x=0.92, y=y0, w=8.30, items=legend_groups, size_pt=9.5, h=0.24)
        if size_note:
            ntb = slide.shapes.add_textbox(Inches(9.25), Inches(y0), Inches(3.57), Inches(0.24))
            ntf = ntb.text_frame
            ntf.margin_left = ntf.margin_right = ntf.margin_top = ntf.margin_bottom = 0
            np = ntf.paragraphs[0]
            np.alignment = PP_ALIGN.RIGHT
            nr = np.add_run()
            nr.text = size_note
            _set_run_font(nr, name="Noto Sans", size_pt=9.0, italic=True, color_hex=CHARCOAL)
        if legend_groups or size_note:
            y0 += 0.30

        foot_h = 0.50 if footnote else 0.0
        x_lbl_h = 0.32
        px = 0.94
        pw = 12.821 - px
        py = y0
        ph = (6.86 - foot_h - (0.10 if footnote else 0.0) - x_lbl_h) - py

        mid_x_pct = float(x_axis.get("mid", 50.0))
        mid_y_pct = float(y_axis.get("mid", 50.0))
        mid_x = px + (mid_x_pct / 100.0) * pw
        mid_y = py + (1.0 - mid_y_pct / 100.0) * ph

        quad_boxes = {
            "top_left": (px, py, mid_x - px, mid_y - py, PP_ALIGN.LEFT),
            "top_right": (mid_x, py, (px + pw) - mid_x, mid_y - py, PP_ALIGN.RIGHT),
            "bottom_left": (px, mid_y, mid_x - px, (py + ph) - mid_y, PP_ALIGN.LEFT),
            "bottom_right": (mid_x, mid_y, (px + pw) - mid_x, (py + ph) - mid_y, PP_ALIGN.RIGHT),
        }
        for qkey, (qx, qy, qw, qh, qalign) in quad_boxes.items():
            fill_c = SWEET_SPOT_GREEN if qkey == sweet_spot else "#F8F9FA"
            qrect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(qx), Inches(qy), Inches(qw), Inches(qh))
            _set_shape_fill(qrect, fill_c)
            _set_shape_border(qrect, GRID_GRAY, 0.75)

            qspec = quadrants.get(qkey, "")
            q_lbl = qspec.get("label", "") if isinstance(qspec, dict) else str(qspec)
            q_sub = qspec.get("subtitle", "") if isinstance(qspec, dict) else ""
            if q_lbl:
                is_bottom = qkey.startswith("bottom")
                ly_q = (qy + qh - 0.50) if is_bottom else (qy + 0.08)
                qtb = slide.shapes.add_textbox(Inches(qx + 0.12), Inches(ly_q), Inches(qw - 0.24), Inches(0.44))
                qtf = qtb.text_frame
                qtf.margin_left = qtf.margin_right = qtf.margin_top = qtf.margin_bottom = 0
                qp = qtf.paragraphs[0]
                qp.alignment = qalign
                qr = qp.add_run()
                qr.text = q_lbl
                qcol = DARK_GREEN if qkey == sweet_spot else (CYAN if "build" in q_lbl.lower() else (DEEP_NAVY if "maintain" in q_lbl.lower() else CHARCOAL))
                _set_run_font(qr, name="Noto Sans", size_pt=11.0, bold=True, color_hex=qcol)
                if q_sub:
                    qp2 = qtf.add_paragraph()
                    qp2.alignment = qalign
                    qr2 = qp2.add_run()
                    qr2.text = q_sub
                    _set_run_font(qr2, name="Noto Sans", size_pt=8.5, italic=True, color_hex=CHARCOAL)

        # Crosshair lines
        v_line = slide.shapes.add_connector(1, Inches(mid_x), Inches(py), Inches(mid_x), Inches(py + ph))
        v_line.line.color.rgb = rgb(CHARCOAL)
        v_line.line.width = Pt(1.0)
        h_line = slide.shapes.add_connector(1, Inches(px), Inches(mid_y), Inches(px + pw), Inches(mid_y))
        h_line.line.color.rgb = rgb(CHARCOAL)
        h_line.line.width = Pt(1.0)

        # Vertical Y-axis label (`vert="vert270"`)
        ytb = slide.shapes.add_textbox(Inches(0.421), Inches(py), Inches(0.42), Inches(ph))
        ytf = ytb.text_frame
        ytf.vertical_anchor = MSO_ANCHOR.MIDDLE
        ytf.margin_left = ytf.margin_right = ytf.margin_top = ytf.margin_bottom = 0
        bpr = ytf._txBody.find(qn("a:bodyPr"))
        if bpr is not None:
            bpr.set("vert", "vert270")
        yp = ytf.paragraphs[0]
        yp.alignment = PP_ALIGN.CENTER
        yr = yp.add_run()
        yr.text = y_axis.get("label", "Market Attractiveness") + "  →"
        _set_run_font(yr, name="Noto Sans", size_pt=10.5, bold=True, color_hex=CHARCOAL)

        # Horizontal X-axis label
        xtb = slide.shapes.add_textbox(Inches(px), Inches(py + ph + 0.04), Inches(pw), Inches(0.28))
        xtf = xtb.text_frame
        xtf.margin_left = xtf.margin_right = xtf.margin_top = xtf.margin_bottom = 0
        xp = xtf.paragraphs[0]
        xp.alignment = PP_ALIGN.CENTER
        xr = xp.add_run()
        low_s = x_axis.get("low_label", "Low")
        high_s = x_axis.get("high_label", "High")
        xr.text = f"{low_s}  ←    {x_axis.get('label', 'Competitive Intensity')}    →  {high_s}"
        _set_run_font(xr, name="Noto Sans", size_pt=10.5, bold=True, color_hex=CHARCOAL)

        # Draw proportional bubbles clamped inside quadrant frame
        for b in bubbles:
            bx_pct = max(6.0, min(94.0, float(b["x"])))
            by_pct = max(8.0, min(92.0, float(b["y"])))
            sz_val = max(1.0, min(100.0, float(b.get("size", 40.0))))
            diam = 0.24 + 0.56 * math.sqrt(sz_val / 100.0)
            cx = px + (bx_pct / 100.0) * pw
            cy = py + (1.0 - by_pct / 100.0) * ph
            b_fill = b.get("color", DEEP_NAVY)
            b_edge = ALERT_RED if b.get("highlight_border") else CHARCOAL
            b_edge_w = 2.0 if b.get("highlight_border") else 1.0

            oval = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(cx - diam / 2), Inches(cy - diam / 2), Inches(diam), Inches(diam)
            )
            _set_shape_fill(oval, b_fill)
            _set_shape_border(oval, b_edge, b_edge_w)
            if b.get("in_label"):
                otf = oval.text_frame
                otf.vertical_anchor = MSO_ANCHOR.MIDDLE
                otf.margin_left = otf.margin_right = otf.margin_top = otf.margin_bottom = 0
                op = otf.paragraphs[0]
                op.alignment = PP_ALIGN.CENTER
                orun = op.add_run()
                orun.text = str(b["in_label"])
                is_dark = b_fill.upper() in {DEEP_NAVY, CYAN, DEEP_TEAL, DARK_GREEN, GREEN, INDIGO}
                _set_run_font(orun, name="Noto Sans", size_pt=8.5, bold=True, color_hex=WHITE if is_dark else CHARCOAL)

            # Label below bubble (place above if near bottom edge OR right above horizontal crosshair)
            place_above = (by_pct < 16.0) or (mid_y_pct <= by_pct <= mid_y_pct + 11.5)
            lbl_y = (cy - diam / 2 - 0.25) if place_above else (cy + diam / 2 + 0.02)
            lbl_w = 1.85
            lbl_x = max(px + 0.04, min(px + pw - lbl_w - 0.04, cx - lbl_w / 2))
            ltb = slide.shapes.add_textbox(Inches(lbl_x), Inches(lbl_y), Inches(lbl_w), Inches(0.24))
            ltf = ltb.text_frame
            ltf.word_wrap = True
            ltf.margin_left = ltf.margin_right = ltf.margin_top = ltf.margin_bottom = 0
            lp = ltf.paragraphs[0]
            lp.alignment = PP_ALIGN.CENTER
            lr = lp.add_run()
            lr.text = b["label"]
            _set_run_font(lr, name="Noto Sans", size_pt=9.5, bold=True, color_hex=CHARCOAL)

        if footnote:
            fy = py + ph + x_lbl_h + 0.06
            fbox = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(fy), Inches(12.400), Inches(foot_h))
            _set_shape_fill(fbox, LIGHT_GRAY)
            _set_shape_border(fbox, GRID_GRAY, 0.75)
            ftf = fbox.text_frame
            ftf.word_wrap = True
            ftf.vertical_anchor = MSO_ANCHOR.MIDDLE
            ftf.margin_left = ftf.margin_right = Inches(0.12)
            _write_rich_paragraphs(ftf, [footnote], size_pt=9.0, color_hex=CHARCOAL, bullet=False)
        return slide

    def add_line_chart_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        categories: Sequence[str],
        series: Sequence[tuple[str, Sequence[float]]],
        chart_title: str | None = None,
        colors: Sequence[str] | None = None,
        data_label_fmt: str = "#,##0.0",
        show_markers: bool = False,
        hide_val_axis: bool = True,
        highlight_windows: Sequence[dict[str, Any]] | None = None,
        callout: Any = None,
        callout_position: str = "inside",
        corner_tag: tuple[str, str] | None = None,
        breadcrumb_tabs: tuple[Sequence[str], int] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA Multi-Series Line Graph slide (seasonality, volume/Rx trajectories).

        Supports optional dashed highlight windows (`highlight_windows`), centered bottom
        color-line key legend (`NO_LEGEND` native), bold data labels, and `#FCF0D3` callout.
        """
        slide, y0 = self._new_content_slide(
            eyebrow,
            takeaway,
            subhead=subhead,
            footer=footer,
            corner_tag=corner_tag,
            breadcrumb_tabs=breadcrumb_tabs,
        )
        split_right = bool(callout and callout_position == "right")
        card_w = 8.95 if split_right else 12.400
        bot_callout_h = 0.86 if (callout and callout_position == "bottom") else 0.0
        card_h = (6.86 - y0) - (bot_callout_h + 0.14 if bot_callout_h else 0.0)

        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(y0), Inches(card_w), Inches(card_h))
        _set_shape_fill(card, LIGHT_GRAY)
        _set_shape_border(card, None)

        ch_top = y0 + 0.10
        if chart_title:
            ttb = slide.shapes.add_textbox(Inches(0.58), Inches(ch_top), Inches(card_w - 0.32), Inches(0.32))
            tp = ttb.text_frame.paragraphs[0]
            tp.alignment = PP_ALIGN.CENTER
            tr = tp.add_run()
            tr.text = chart_title
            _set_run_font(tr, name="Noto Sans", size_pt=12.5, bold=True, color_hex=CHARCOAL)
            ch_top += 0.34

        leg_h = 0.30 if len(series) > 1 else 0.0
        ch_h = (y0 + card_h - leg_h - 0.12) - ch_top
        s_colors = list(colors or [CYAN, DEEP_NAVY, DEEP_TEAL, GREEN, CHARCOAL])

        chart_data = CategoryChartData()
        chart_data.categories = categories
        for s_name, s_vals in series:
            chart_data.add_series(s_name, [float(v) for v in s_vals])

        graphic = slide.shapes.add_chart(
            XL_CHART_TYPE.LINE, Inches(0.56), Inches(ch_top), Inches(card_w - 0.28), Inches(ch_h), chart_data
        )
        chart = graphic.chart
        chart.has_legend = False
        chart.has_title = False
        _style_iqvia_chart(
            chart,
            "line",
            s_colors,
            data_label_fmt,
            show_markers=show_markers,
            hide_val_axis=hide_val_axis,
            label_pt=10.0,
        )

        # Optional dashed peak/inflection highlight frames centered on category slots
        if highlight_windows and len(categories) > 1:
            cat_idx = {str(c): i for i, c in enumerate(categories)}
            plot_x = 0.56 + 0.16
            plot_w = card_w - 0.28 - 0.32
            n_cats = len(categories)
            for hw in highlight_windows:
                s_i = cat_idx.get(str(hw.get("start_cat")), hw.get("start_idx", 0))
                e_i = cat_idx.get(str(hw.get("end_cat")), hw.get("end_idx", n_cats - 1))
                cx1 = plot_x + ((s_i + 0.5) / n_cats) * plot_w
                cx2 = plot_x + ((e_i + 0.5) / n_cats) * plot_w
                pad_x = max(0.32, (plot_w / n_cats) * 0.48)
                x1 = max(0.56, cx1 - pad_x)
                x2 = min(0.421 + card_w - 0.14, cx2 + pad_x)
                hy = ch_top + float(hw.get("top_frac", 0.02)) * ch_h
                hh = float(hw.get("height_frac", 0.42)) * ch_h
                hframe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x1), Inches(hy), Inches(max(0.45, x2 - x1)), Inches(hh))
                _set_shape_fill(hframe, None)
                _set_shape_border(hframe, hw.get("color", "#DA291C"), 1.5, dash="dash")

        if len(series) > 1:
            self.add_legend_strip(
                slide,
                x=0.58,
                y=y0 + card_h - 0.34,
                w=card_w - 0.32,
                items=[(s_name, s_colors[idx % len(s_colors)]) for idx, (s_name, _) in enumerate(series)],
                size_pt=10.0,
                h=0.26,
                marker="line",
            )

        if callout:
            c_items = _normalize_callout_items(callout)
            if split_right:
                cx = 0.421 + card_w + 0.24
                cw = 12.821 - cx
                cy, ch = y0, card_h
            elif callout_position == "bottom":
                cx, cy, cw, ch = 0.421, y0 + card_h + 0.14, 12.400, bot_callout_h
            else:
                cx, cy, cw, ch = 0.421 + card_w * 0.32, ch_top + ch_h * 0.44, min(4.35, card_w * 0.38), min(1.38, ch_h * 0.34)
            cbox = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cy), Inches(cw), Inches(ch))
            _set_round_adj(cbox, 6503)
            _set_shape_fill(cbox, AMBER_CALLOUT)
            _set_shape_border(cbox, None)
            ctf = cbox.text_frame
            ctf.word_wrap = True
            ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
            ctf.margin_left = ctf.margin_right = Inches(0.14)
            _write_rich_paragraphs(ctf, c_items, size_pt=10.5, color_hex=CHARCOAL, bullet=len(c_items) > 1, space_after_pt=4.0)
        return slide

    def add_bar_chart_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        kind: str = "column_stacked",
        categories: Sequence[str] = (),
        series: Sequence[tuple[str, Sequence[float]]] = (),
        waterfall_steps: Sequence[dict[str, Any]] | None = None,
        chart_title: str | None = None,
        colors: Sequence[str] | None = None,
        point_colors: Sequence[str] | None = None,
        totals: Sequence[Any] | None = None,
        totals_fmt: str | None = None,
        cagr_pill: str | None = None,
        cagr_column: dict[str, Any] | None = None,
        data_label_fmt: str | None = None,
        table_spec: dict[str, Any] | None = None,
        callout: Any = None,
        corner_tag: tuple[str, str] | None = None,
        breadcrumb_tabs: tuple[Sequence[str], int] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA Column, Bar, 100%-Stacked, or Waterfall Bridge Chart slide.

        Supports trend CAGR arrow pills (`cagr_pill`), right-side CAGR metric rails (`cagr_column`),
        optional companion table (`table_spec`), and `#FCF0D3` amber callout.
        """
        slide, y0 = self._new_content_slide(
            eyebrow,
            takeaway,
            subhead=subhead,
            footer=footer,
            corner_tag=corner_tag,
            breadcrumb_tabs=breadcrumb_tabs,
        )
        has_right = bool(table_spec or callout)
        card_w = 6.25 if has_right else 12.400
        card_h = 6.86 - y0
        cagr_col_w = 1.35 if cagr_column else 0.0

        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(y0), Inches(card_w), Inches(card_h))
        _set_shape_fill(card, LIGHT_GRAY)
        _set_shape_border(card, None)

        ch_top = y0 + 0.12
        if chart_title:
            ttb = slide.shapes.add_textbox(Inches(0.56), Inches(ch_top), Inches(card_w - 0.28), Inches(0.30))
            tr = ttb.text_frame.paragraphs[0].add_run()
            tr.text = chart_title
            _set_run_font(tr, name="Noto Sans", size_pt=12.0, bold=True, color_hex=CHARCOAL)
            ch_top += 0.34

        if kind == "waterfall" and waterfall_steps:
            cats, s_list, s_colors = _build_waterfall_series(waterfall_steps)
            show_leg = False
        else:
            cats = list(categories)
            s_list = _normalize_chart_series(series, kind, data_label_fmt)
            s_colors = list(colors or _default_series_colors(len(s_list)))
            show_leg = len(s_list) > 1

        if show_leg:
            self.add_legend_strip(
                slide,
                x=0.56,
                y=ch_top,
                w=card_w - 0.28 - cagr_col_w,
                items=[(s_name, s_colors[idx % len(s_colors)]) for idx, (s_name, _) in enumerate(s_list)],
                size_pt=9.0,
                h=0.26,
            )
            ch_top += 0.30

        cagr_h = 0.42 if cagr_pill else 0.0
        tot_h = 0.24 if totals else 0.0
        plot_top = ch_top + cagr_h + tot_h
        plot_w = card_w - 0.28 - cagr_col_w
        ch_h = (y0 + card_h - 0.12) - plot_top

        chart_data = CategoryChartData()
        chart_data.categories = cats
        for s_name, s_vals in s_list:
            chart_data.add_series(s_name, s_vals)

        graphic = slide.shapes.add_chart(
            _XL_CHART_MAP[kind], Inches(0.54), Inches(plot_top), Inches(plot_w), Inches(ch_h), chart_data
        )
        chart = graphic.chart
        chart.has_legend = False
        chart.has_title = False
        default_fmt = _smart_num_fmt(s_list, kind)
        _style_iqvia_chart(
            chart,
            kind,
            s_colors,
            data_label_fmt or default_fmt,
            reverse_categories=kind.startswith("bar_"),
            point_colors=point_colors,
        )

        if cagr_pill:
            _draw_cagr_trend_pill(slide, 0.72, ch_top + 0.34, 0.54 + plot_w - 0.22, ch_top + 0.06, cagr_pill)

        if totals and len(cats) > 0:
            slot_w = (plot_w - 0.22) / len(cats)
            for t_idx, t_val in enumerate(totals):
                tx = 0.65 + t_idx * slot_w
                ttb = slide.shapes.add_textbox(Inches(tx), Inches(ch_top + cagr_h), Inches(slot_w), Inches(0.24))
                ttf = ttb.text_frame
                ttf.margin_left = ttf.margin_right = ttf.margin_top = ttf.margin_bottom = 0
                tp = ttf.paragraphs[0]
                tp.alignment = PP_ALIGN.CENTER
                tr = tp.add_run()
                tr.text = totals_fmt.format(t_val) if (totals_fmt and isinstance(t_val, (int, float))) else str(t_val)
                _set_run_font(tr, name="Noto Sans", size_pt=9.5, bold=True, color_hex=CHARCOAL)

        if cagr_column:
            rx_c = 0.421 + card_w - cagr_col_w - 0.08
            htb = slide.shapes.add_textbox(Inches(rx_c), Inches(ch_top), Inches(cagr_col_w), Inches(0.46))
            htf = htb.text_frame
            htf.word_wrap = True
            hp = htf.paragraphs[0]
            hp.alignment = PP_ALIGN.CENTER
            hr = hp.add_run()
            hr.text = cagr_column.get("header", "CAGR (%)")
            _set_run_font(hr, name="Noto Sans", size_pt=9.5, bold=True, italic=True, color_hex=CHARCOAL)
            c_items = cagr_column.get("items", [])
            item_h = ch_h / max(1, len(c_items))
            for ci_idx, cit in enumerate(c_items):
                c_txt, c_col = (cit[0], cit[1]) if isinstance(cit, (list, tuple)) else (str(cit), DEEP_NAVY)
                itb = slide.shapes.add_textbox(Inches(rx_c), Inches(plot_top + ci_idx * item_h), Inches(cagr_col_w), Inches(item_h))
                itf = itb.text_frame
                itf.vertical_anchor = MSO_ANCHOR.MIDDLE
                ip = itf.paragraphs[0]
                ip.alignment = PP_ALIGN.CENTER
                ir = ip.add_run()
                ir.text = str(c_txt)
                _set_run_font(ir, name="Noto Sans", size_pt=10.5, bold=True, color_hex=c_col)

        if has_right:
            rx = 0.421 + card_w + 0.26
            rw = 12.821 - rx
            c_items = _normalize_callout_items(callout) if callout else []
            ch_box = min(1.85, max(1.15, 0.42 + 0.34 * len(c_items))) if callout else 0.0
            tbl_h = card_h - (ch_box + 0.18 if callout else 0.0)
            if table_spec:
                self._add_iqvia_table(
                    slide,
                    x=rx,
                    y=y0,
                    w=rw,
                    h=tbl_h,
                    headers=table_spec["headers"],
                    rows=table_spec["rows"],
                    col_widths=table_spec.get("col_widths"),
                    col_aligns=table_spec.get("col_aligns"),
                    rag_cells=table_spec.get("rag_cells"),
                    merge_spans=table_spec.get("merge_spans"),
                    header_color=table_spec.get("header_color", DEEP_NAVY),
                    total_row=table_spec.get("total_row", False),
                )
            if callout:
                cy = (y0 + tbl_h + 0.18) if table_spec else y0
                cbox = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx), Inches(cy), Inches(rw), Inches(ch_box if table_spec else card_h))
                _set_round_adj(cbox, 6503)
                _set_shape_fill(cbox, AMBER_CALLOUT)
                _set_shape_border(cbox, None)
                ctf = cbox.text_frame
                ctf.word_wrap = True
                ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
                ctf.margin_left = ctf.margin_right = Inches(0.14)
                _write_rich_paragraphs(ctf, c_items, size_pt=10.5, color_hex=CHARCOAL, bullet=len(c_items) > 1, space_after_pt=4.0)
        return slide

    def add_small_multiples_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        charts: Sequence[dict[str, Any]],
        cols: int | None = None,
        top_banner: str | None = None,
        shared_legend: Sequence[tuple[str, str]] | None = None,
        legend_position: str = "top",
        sidebar: Any = None,
        bottom_table: dict[str, Any] | None = None,
        corner_tag: tuple[str, str] | None = None,
        breadcrumb_tabs: tuple[Sequence[str], int] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA 2 to 8 panel Small-Multiples Chart Grid (1-row or 2-row) with optional sidebar & table."""
        slide, y0 = self._new_content_slide(
            eyebrow,
            takeaway,
            subhead=subhead,
            footer=footer,
            corner_tag=corner_tag,
            breadcrumb_tabs=breadcrumb_tabs,
        )
        if top_banner:
            ban = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(y0), Inches(12.400), Inches(0.42))
            _set_shape_fill(ban, DEEP_NAVY)
            _set_shape_border(ban, None)
            btf = ban.text_frame
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            bp = btf.paragraphs[0]
            bp.alignment = PP_ALIGN.CENTER
            br = bp.add_run()
            br.text = top_banner
            _set_run_font(br, name="Noto Sans", size_pt=13.5, bold=True, color_hex=WHITE)
            y0 += 0.48

        sidebar_w = 3.25 if sidebar else 0.0
        grid_total_w = 12.400 - (sidebar_w + 0.24 if sidebar else 0.0)

        if shared_legend and legend_position == "top":
            self.add_legend_strip(slide, x=0.421, y=y0, w=grid_total_w, items=shared_legend, size_pt=9.5, h=0.26)
            y0 += 0.30

        leg_bot_h = 0.30 if (shared_legend and legend_position == "bottom") else 0.0
        tbl_h = 0.0
        if bottom_table:
            n_trows = len(bottom_table["rows"]) + 1
            tbl_h = min(2.45, max(1.60, 0.40 * n_trows))

        panels_bottom = 6.86 - leg_bot_h - (tbl_h + 0.14 if bottom_table else 0.0)
        grid_h = panels_bottom - y0

        n = len(charts)
        n_cols = cols if cols else n
        n_rows = max(1, math.ceil(n / max(1, n_cols)))
        hg = {2: 0.28, 3: 0.20, 4: 0.16, 5: 0.14, 6: 0.12}.get(n_cols, 0.16)
        vg = 0.16 if n_rows > 1 else 0.0
        pw = (grid_total_w - hg * (n_cols - 1)) / max(1, n_cols)
        ph = (grid_h - vg * (n_rows - 1)) / n_rows

        for i, ch_spec in enumerate(charts):
            ci = i % n_cols
            ri = i // n_cols
            px = 0.421 + ci * (pw + hg)
            py = y0 + ri * (ph + vg)
            hdr_color = ch_spec.get("header_color", COLUMN_HEADER_CYCLE[i % len(COLUMN_HEADER_CYCLE)])
            use_hdr_bar = (n_rows == 1 and n >= 3) and bool(ch_spec.get("title"))

            card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(px), Inches(py), Inches(pw), Inches(ph))
            _set_shape_fill(card, LIGHT_GRAY)
            _set_shape_border(card, GRID_GRAY if n >= 3 else None, 0.75)

            inner_top = py + 0.05
            if use_hdr_bar:
                hbar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(px), Inches(py), Inches(pw), Inches(0.36))
                _set_shape_fill(hbar, hdr_color)
                _set_shape_border(hbar, None)
                htf = hbar.text_frame
                htf.vertical_anchor = MSO_ANCHOR.MIDDLE
                hp = htf.paragraphs[0]
                hp.alignment = PP_ALIGN.CENTER
                hr = hp.add_run()
                hr.text = ch_spec["title"]
                _set_run_font(hr, name="Noto Sans", size_pt=10.5 if n_cols >= 5 else 11.5, bold=True, color_hex=WHITE)
                inner_top = py + 0.40
            elif ch_spec.get("title"):
                badge_w = 0.96 if n_rows > 1 else 1.25
                ttb = slide.shapes.add_textbox(
                    Inches(px + 0.10), Inches(py + 0.05), Inches(pw - (badge_w + 0.24) if ch_spec.get("badge") else pw - 0.20), Inches(0.28)
                )
                tp = ttb.text_frame.paragraphs[0]
                tp.alignment = PP_ALIGN.CENTER if (n_rows > 1 and not ch_spec.get("badge")) else PP_ALIGN.LEFT
                tr = tp.add_run()
                tr.text = ch_spec["title"]
                _set_run_font(tr, name="Noto Sans", size_pt=10.5 if n_rows > 1 else 12.0, bold=True, color_hex=DEEP_NAVY)
                inner_top = py + 0.34

            if ch_spec.get("badge"):
                bw = 0.96 if n_rows > 1 else 1.25
                bx = px + pw - bw - 0.08
                pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(py + 0.05), Inches(bw), Inches(0.25))
                _set_round_adj(pill, 50000)
                _set_shape_fill(pill, WHITE)
                _set_shape_border(pill, DEEP_NAVY, 1.0)
                ptf = pill.text_frame
                ptf.vertical_anchor = MSO_ANCHOR.MIDDLE
                ptf.margin_left = ptf.margin_right = 0
                pp = ptf.paragraphs[0]
                pp.alignment = PP_ALIGN.CENTER
                pr = pp.add_run()
                pr.text = ch_spec["badge"]
                _set_run_font(pr, name="Noto Sans", size_pt=8.0 if n_rows > 1 else 9.0, bold=True, color_hex=DEEP_NAVY)

            if ch_spec.get("subtitle"):
                stb = slide.shapes.add_textbox(Inches(px + 0.06), Inches(inner_top), Inches(pw - 0.12), Inches(0.22))
                stp = stb.text_frame.paragraphs[0]
                stp.alignment = PP_ALIGN.CENTER if not ch_spec.get("badge") else PP_ALIGN.RIGHT
                strun = stp.add_run()
                strun.text = ch_spec["subtitle"]
                _set_run_font(strun, name="Noto Sans", size_pt=8.5, italic=True, color_hex=CHARCOAL)
                inner_top += 0.22

            kind = ch_spec.get("kind", "column_stacked")
            if kind == "waterfall" and ch_spec.get("waterfall_steps"):
                cats, s_list, colors = _build_waterfall_series(ch_spec["waterfall_steps"])
            else:
                cats = ch_spec["categories"]
                raw_fmt = ch_spec.get("data_label_fmt")
                s_list = _normalize_chart_series(ch_spec["series"], kind, raw_fmt)
                colors = ch_spec.get("colors") or _default_series_colors(len(s_list))

            if ch_spec.get("legend"):
                leg_items = (
                    [(str(c), colors[idx % len(colors)]) for idx, c in enumerate(cats)]
                    if kind == "doughnut"
                    else [(s_name, colors[idx % len(colors)]) for idx, (s_name, _) in enumerate(s_list)]
                )
                self.add_legend_strip(
                    slide, x=px + 0.10, y=inner_top, w=pw - 0.20, items=leg_items, size_pt=8.5, h=0.24
                )
                inner_top += 0.26

            p_callout = ch_spec.get("callout")
            p_callout_h = 0.85 if p_callout else 0.0

            totals = ch_spec.get("totals")
            tot_h = 0.22 if totals else 0.0
            cagr_h = 0.34 if ch_spec.get("cagr_pill") else 0.0

            chart_data = CategoryChartData()
            chart_data.categories = cats
            for s_name, s_vals in s_list:
                chart_data.add_series(s_name, s_vals)

            ch_top = inner_top + cagr_h + tot_h
            ch_h = (py + ph - 0.06 - p_callout_h) - ch_top
            graphic = slide.shapes.add_chart(
                _XL_CHART_MAP[kind], Inches(px + 0.06), Inches(ch_top), Inches(pw - 0.12), Inches(max(0.8, ch_h)), chart_data
            )
            chart = graphic.chart
            chart.has_legend = False
            chart.has_title = False
            default_fmt = _smart_num_fmt(s_list, kind)
            _style_iqvia_chart(
                chart,
                kind,
                colors,
                ch_spec.get("data_label_fmt", default_fmt),
                reverse_categories=ch_spec.get("reverse_categories", kind.startswith("bar_")),
                point_colors=ch_spec.get("point_colors"),
                label_pt=8.0 if (n_cols >= 4 or n_rows > 1) else 9.0,
                show_markers=bool(ch_spec.get("show_markers", False)),
                hide_val_axis=bool(ch_spec.get("hide_val_axis", True)),
            )

            if ch_spec.get("center_kpi") and kind == "doughnut":
                ktb = slide.shapes.add_textbox(
                    Inches(px + pw * 0.25), Inches(ch_top + ch_h * 0.34), Inches(pw * 0.50), Inches(ch_h * 0.32)
                )
                ktf = ktb.text_frame
                ktf.vertical_anchor = MSO_ANCHOR.MIDDLE
                kp = ktf.paragraphs[0]
                kp.alignment = PP_ALIGN.CENTER
                kr = kp.add_run()
                kr.text = str(ch_spec["center_kpi"])
                _set_run_font(kr, name="Noto Sans", size_pt=14.0 if n_cols >= 3 else 18.0, bold=True, color_hex=DEEP_NAVY)

            if ch_spec.get("cagr_pill"):
                _draw_cagr_trend_pill(slide, px + 0.22, inner_top + 0.26, px + pw - 0.22, inner_top + 0.04, ch_spec["cagr_pill"])

            if totals and len(cats) > 0:
                t_fmt = ch_spec.get("totals_fmt")
                slot_w = (pw - 0.32) / len(cats)
                for t_idx, t_val in enumerate(totals):
                    tx = px + 0.16 + t_idx * slot_w
                    ttb = slide.shapes.add_textbox(Inches(tx), Inches(inner_top + cagr_h), Inches(slot_w), Inches(0.22))
                    ttf = ttb.text_frame
                    ttf.margin_left = ttf.margin_right = ttf.margin_top = ttf.margin_bottom = 0
                    tp = ttf.paragraphs[0]
                    tp.alignment = PP_ALIGN.CENTER
                    tr = tp.add_run()
                    tr.text = t_fmt.format(t_val) if (t_fmt and isinstance(t_val, (int, float))) else str(t_val)
                    _set_run_font(tr, name="Noto Sans", size_pt=8.5 if n_rows > 1 else 9.0, bold=True, color_hex=CHARCOAL)

            if p_callout:
                c_items = _normalize_callout_items(p_callout)
                cbox = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE, Inches(px + 0.14), Inches(py + ph - p_callout_h - 0.04), Inches(pw - 0.28), Inches(p_callout_h - 0.04)
                )
                _set_round_adj(cbox, 6503)
                _set_shape_fill(cbox, AMBER_CALLOUT)
                _set_shape_border(cbox, None)
                ctf = cbox.text_frame
                ctf.word_wrap = True
                ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
                ctf.margin_left = ctf.margin_right = Inches(0.10)
                _write_rich_paragraphs(ctf, c_items, size_pt=9.5, color_hex=CHARCOAL, bullet=len(c_items) > 1, space_after_pt=2.5)

        if sidebar:
            sx = 0.421 + grid_total_w + 0.24
            s_items = _normalize_callout_items(sidebar.get("bullets", []) if isinstance(sidebar, dict) else sidebar)
            s_hdr = sidebar.get("headline") if isinstance(sidebar, dict) else None
            scard = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(sx), Inches(y0), Inches(sidebar_w), Inches(grid_h))
            _set_round_adj(scard, 6503)
            _set_shape_fill(scard, sidebar.get("fill", AMBER_CALLOUT) if isinstance(sidebar, dict) else AMBER_CALLOUT)
            _set_shape_border(scard, None)
            stf = scard.text_frame
            stf.word_wrap = True
            stf.vertical_anchor = MSO_ANCHOR.MIDDLE
            stf.margin_left = stf.margin_right = Inches(0.16)
            rich_side: list[Any] = []
            if s_hdr:
                rich_side.append({"text": s_hdr, "bold": True, "color": DEEP_NAVY, "size_pt": 12.0, "bullet": False})
            rich_side.extend(s_items)
            _write_rich_paragraphs(stf, rich_side, size_pt=10.5, color_hex=CHARCOAL, bullet=True, space_after_pt=7.0)

        if shared_legend and legend_position == "bottom":
            self.add_legend_strip(
                slide, x=0.421, y=panels_bottom + 0.04, w=grid_total_w, items=shared_legend, size_pt=9.5, h=0.26
            )

        if bottom_table:
            ty = panels_bottom + leg_bot_h + 0.14
            self._add_iqvia_table(
                slide,
                x=0.421,
                y=ty,
                w=12.400,
                h=tbl_h,
                headers=bottom_table["headers"],
                rows=bottom_table["rows"],
                col_widths=bottom_table.get("col_widths"),
                col_aligns=bottom_table.get("col_aligns"),
                rag_cells=bottom_table.get("rag_cells"),
                merge_spans=bottom_table.get("merge_spans"),
                header_color=bottom_table.get("header_color", DEEP_NAVY),
                total_row=bottom_table.get("total_row", False),
                font_pt=bottom_table.get("font_pt", 10.0),
                header_pt=bottom_table.get("header_pt", 10.5),
            )
        return slide

    def add_gantt_timeline_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        num_weeks: int,
        phases: Sequence[dict[str, Any]],
        milestones: Sequence[dict[str, Any]] | None = None,
        phase_gates: Sequence[int] | None = None,
        governance_note: str | None = None,
        corner_tag: tuple[str, str] | None = None,
        breadcrumb_tabs: tuple[Sequence[str], int] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA 10-12 Week Phase-Gate Gantt Slide matching empirical V4.0.0 structure."""
        slide, y0 = self._new_content_slide(
            eyebrow, takeaway, subhead=subhead, footer=footer, corner_tag=corner_tag, breadcrumb_tabs=breadcrumb_tabs
        )
        label_w = 5.40
        grid_x = 0.421 + label_w
        grid_w = 12.400 - label_w
        wk_w = grid_w / num_weeks
        hdr_h = 0.44

        # Left "Activity" and "Week #" header labels
        act_tb = slide.shapes.add_textbox(Inches(0.421), Inches(y0 + 0.08), Inches(3.80), Inches(0.36))
        ar = act_tb.text_frame.paragraphs[0].add_run()
        ar.text = "Activity"
        _set_run_font(ar, name="Noto Sans", size_pt=13.5, bold=True, color_hex=CHARCOAL)

        wk_tb = slide.shapes.add_textbox(Inches(grid_x - 1.05), Inches(y0 + 0.10), Inches(1.00), Inches(0.32))
        wp = wk_tb.text_frame.paragraphs[0]
        wp.alignment = PP_ALIGN.RIGHT
        wr = wp.add_run()
        wr.text = "Week #"
        _set_run_font(wr, name="Noto Sans", size_pt=11.5, bold=True, italic=True, color_hex=CHARCOAL)

        # Week header boxes
        for w in range(num_weeks):
            wx = grid_x + w * wk_w
            box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(wx), Inches(y0), Inches(wk_w), Inches(hdr_h))
            _set_shape_fill(box, WHITE)
            _set_shape_border(box, CHARCOAL, 0.75)
            tf = box.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = tf.margin_right = 0
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = f"W{w + 1}"
            _set_run_font(r, name="Noto Sans", size_pt=11.0, bold=True, color_hex=CHARCOAL)

        lanes_y = y0 + hdr_h
        gov_h = 0.50 if governance_note else 0.0
        max_grid_bottom = 6.86 - (0.38 + gov_h + (0.10 if governance_note else 0.0))
        ms_hdr_h = 0.34
        ms_count = max(1, len(milestones or []))
        phase_area_h = min(2.35, 0.56 * max(1, len(phases)))
        ms_row_h = 0.36
        if lanes_y + phase_area_h + ms_hdr_h + ms_row_h * ms_count > max_grid_bottom:
            avail_rows = max(1.2, max_grid_bottom - lanes_y - ms_hdr_h)
            phase_area_h = min(phase_area_h, avail_rows * 0.46)
            ms_row_h = min(0.36, (avail_rows - phase_area_h) / ms_count)
        row_h = phase_area_h / max(1, len(phases))
        grid_bottom = lanes_y + phase_area_h + ms_hdr_h + ms_row_h * ms_count

        # Outer Gantt frame (0.75 pt #2B3A42)
        frame = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(lanes_y), Inches(12.400), Inches(grid_bottom - lanes_y))
        _set_shape_fill(frame, None)
        _set_shape_border(frame, CHARCOAL, 0.75)

        # Vertical week gridlines (connectors)
        for w in range(num_weeks + 1):
            vx = grid_x + w * wk_w
            conn = slide.shapes.add_connector(1, Inches(vx), Inches(lanes_y), Inches(vx), Inches(grid_bottom))
            conn.line.color.rgb = rgb(CHARCOAL if w == 0 else GRID_GRAY)
            conn.line.width = Pt(0.75 if w == 0 else 0.5)

        # Horizontal separator between Phase lanes and Milestone rows
        sep_y = lanes_y + phase_area_h
        hconn = slide.shapes.add_connector(1, Inches(0.421), Inches(sep_y), Inches(12.821), Inches(sep_y))
        hconn.line.color.rgb = rgb(CHARCOAL)
        hconn.line.width = Pt(0.75)

        # Phase lanes & homePlate duration bars
        for i, ph in enumerate(phases):
            ry = lanes_y + i * row_h
            ltb = slide.shapes.add_textbox(Inches(0.50), Inches(ry), Inches(label_w - 0.16), Inches(row_h))
            tf = ltb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            r1 = tf.paragraphs[0].add_run()
            r1.text = ph["name"]
            _set_run_font(r1, name="Noto Sans", size_pt=11.5, bold=True, color_hex=CYAN)
            if ph.get("subtitle"):
                p2 = tf.add_paragraph()
                r2 = p2.add_run()
                r2.text = ph["subtitle"]
                _set_run_font(r2, name="Noto Sans", size_pt=9.5, bold=False, color_hex=CHARCOAL)

            start_w = ph["start_week"]
            end_w = ph["end_week"]
            bx = grid_x + (start_w - 1) * wk_w + 0.03
            bw = (end_w - start_w + 1) * wk_w - 0.06
            bar = slide.shapes.add_shape(MSO_SHAPE.PENTAGON, Inches(bx), Inches(ry + (row_h - 0.30) / 2), Inches(bw), Inches(0.30))
            _set_shape_fill(bar, GANTT_SKY)
            _set_shape_border(bar, CHARCOAL, 0.75)

        # Milestone sub-header & individual milestone rows with triangle markers
        mhdr = slide.shapes.add_textbox(Inches(0.50), Inches(sep_y), Inches(label_w - 0.16), Inches(ms_hdr_h))
        mhtf = mhdr.text_frame
        mhtf.vertical_anchor = MSO_ANCHOR.MIDDLE
        mhr = mhtf.paragraphs[0].add_run()
        mhr.text = "Key milestones / meetings"
        _set_run_font(mhr, name="Noto Sans", size_pt=11.5, bold=True, color_hex=CHARCOAL)

        # Dashed vertical phase-gate lines (1.25 pt lgDash)
        for gw in phase_gates or []:
            gx = grid_x + gw * wk_w
            is_final = gw == num_weeks
            gconn = slide.shapes.add_connector(1, Inches(gx), Inches(lanes_y), Inches(gx), Inches(grid_bottom))
            gconn.line.color.rgb = rgb(TEAL if is_final else CHARCOAL)
            gconn.line.width = Pt(1.25)
            ln = gconn.line._get_or_add_ln()
            prst = etree.SubElement(ln, qn("a:prstDash"))
            prst.set("val", "lgDash")

        for m_idx, ms in enumerate(milestones or []):
            my = sep_y + ms_hdr_h + m_idx * ms_row_h
            mtb = slide.shapes.add_textbox(Inches(0.50), Inches(my), Inches(label_w - 0.16), Inches(ms_row_h))
            mtf = mtb.text_frame
            mtf.vertical_anchor = MSO_ANCHOR.MIDDLE
            mr = mtf.paragraphs[0].add_run()
            mr.text = ms["label"]
            _set_run_font(mr, name="Noto Sans", size_pt=11.0, bold=False, color_hex=CYAN)

            is_final = (ms.get("kind") == "final") or (ms["week"] == num_weeks)
            is_workshop = ms.get("kind") == "workshop"
            mx = grid_x + (ms["week"] - 0.5) * wk_w - 0.08
            if is_workshop:
                marker = slide.shapes.add_shape(MSO_SHAPE.STAR_5_POINT, Inches(mx), Inches(my + 0.08), Inches(0.20), Inches(0.20))
                _set_shape_fill(marker, DEEP_NAVY)
                _set_shape_border(marker, None)
            else:
                marker = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(mx), Inches(my + 0.10), Inches(0.15), Inches(0.15))
                _set_shape_fill(marker, TEAL if is_final else CHARCOAL)
                _set_shape_border(marker, None)

        # Bottom legend (native shapes — no Unicode symbol/emoji characters)
        leg_y = min(6.48, grid_bottom + 0.14)
        leg_bar = slide.shapes.add_shape(MSO_SHAPE.PENTAGON, Inches(0.421), Inches(leg_y + 0.04), Inches(0.30), Inches(0.15))
        _set_shape_fill(leg_bar, GANTT_SKY)
        _set_shape_border(leg_bar, CHARCOAL, 0.75)

        t1 = slide.shapes.add_textbox(Inches(0.78), Inches(leg_y - 0.02), Inches(1.40), Inches(0.28))
        r_a = t1.text_frame.paragraphs[0].add_run()
        r_a.text = "Phase Duration"
        _set_run_font(r_a, name="Noto Sans", size_pt=10.0, bold=True, color_hex=DEEP_NAVY)

        leg_tri = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(2.28), Inches(leg_y + 0.04), Inches(0.15), Inches(0.15))
        _set_shape_fill(leg_tri, CHARCOAL)
        _set_shape_border(leg_tri, None)

        t2 = slide.shapes.add_textbox(Inches(2.48), Inches(leg_y - 0.02), Inches(1.55), Inches(0.28))
        r_b = t2.text_frame.paragraphs[0].add_run()
        r_b.text = "Interim Milestone"
        _set_run_font(r_b, name="Noto Sans", size_pt=10.0, bold=False, color_hex=CHARCOAL)

        leg_final = slide.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(4.12), Inches(leg_y + 0.04), Inches(0.15), Inches(0.15))
        _set_shape_fill(leg_final, TEAL)
        _set_shape_border(leg_final, None)

        t3 = slide.shapes.add_textbox(Inches(4.32), Inches(leg_y - 0.02), Inches(1.55), Inches(0.28))
        r_c = t3.text_frame.paragraphs[0].add_run()
        r_c.text = "Final Deliverable"
        _set_run_font(r_c, name="Noto Sans", size_pt=10.0, bold=False, color_hex=CHARCOAL)

        leg_star = slide.shapes.add_shape(MSO_SHAPE.STAR_5_POINT, Inches(5.95), Inches(leg_y + 0.03), Inches(0.18), Inches(0.18))
        _set_shape_fill(leg_star, DEEP_NAVY)
        _set_shape_border(leg_star, None)

        t4 = slide.shapes.add_textbox(Inches(6.18), Inches(leg_y - 0.02), Inches(1.80), Inches(0.28))
        r_d = t4.text_frame.paragraphs[0].add_run()
        r_d.text = "Client Workshop"
        _set_run_font(r_d, name="Noto Sans", size_pt=10.0, bold=False, color_hex=CHARCOAL)

        if governance_note:
            gy = min(6.36, leg_y + 0.34)
            gh = 6.86 - gy
            gbox = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.421), Inches(gy), Inches(12.400), Inches(max(0.40, gh)))
            _set_round_adj(gbox, 6503)
            _set_shape_fill(gbox, ICE_BLUE)
            _set_shape_border(gbox, DEEP_NAVY, 1.0)
            gtf = gbox.text_frame
            gtf.word_wrap = True
            gtf.vertical_anchor = MSO_ANCHOR.MIDDLE
            gtf.margin_left = gtf.margin_right = Inches(0.14)
            gov_item: Any = (
                ("Ongoing Governance: ", governance_note)
                if ":" not in governance_note
                else (governance_note.split(":", 1)[0] + ":", governance_note.split(":", 1)[1])
            )
            _write_rich_paragraphs(gtf, [gov_item], size_pt=10.5, color_hex=CHARCOAL, bullet=False)
        return slide

    def add_case_study_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        case_number: int,
        summary_label: str,
        summary_text: str,
        left_title: str,
        left_bullets: Sequence[Any],
        right_title: str,
        right_bullets: Sequence[Any],
        footer: str | None = None,
    ) -> Any:
        slide, y0 = self._new_content_slide(
            eyebrow, takeaway, footer=footer, corner_tag=(f"CASE STUDY {case_number}", DEEP_NAVY)
        )
        # Top summary strip with vertical cyan divider
        sum_h = 0.88
        lbl_tb = slide.shapes.add_textbox(Inches(0.421), Inches(y0), Inches(3.25), Inches(sum_h))
        ltf = lbl_tb.text_frame
        ltf.word_wrap = True
        ltf.vertical_anchor = MSO_ANCHOR.MIDDLE
        lr = ltf.paragraphs[0].add_run()
        lr.text = summary_label
        _set_run_font(lr, name="Noto Sans", size_pt=15.0, bold=True, color_hex=CHARCOAL)

        div = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.75), Inches(y0 + 0.05), Inches(0.02), Inches(sum_h - 0.10))
        _set_shape_fill(div, CYAN)
        _set_shape_border(div, None)

        sum_tb = slide.shapes.add_textbox(Inches(3.92), Inches(y0), Inches(8.90), Inches(sum_h))
        stf = sum_tb.text_frame
        stf.word_wrap = True
        stf.vertical_anchor = MSO_ANCHOR.MIDDLE
        sr = stf.paragraphs[0].add_run()
        sr.text = summary_text
        _set_run_font(sr, name="Noto Sans", size_pt=14.0, bold=False, color_hex=CHARCOAL)

        # Two equal columns: Our Work / Our Impact (clean white layout matching V4.0.0 case study)
        cy = y0 + sum_h + 0.24
        ch = 6.86 - cy
        cw = 5.95
        for idx, (col_t, col_b) in enumerate(((left_title, left_bullets), (right_title, right_bullets))):
            cx = 0.421 + idx * (cw + 0.50)
            hdr_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx), Inches(cy), Inches(cw), Inches(0.03))
            _set_shape_fill(hdr_line, CYAN)
            _set_shape_border(hdr_line, None)
            tb = slide.shapes.add_textbox(Inches(cx), Inches(cy + 0.12), Inches(cw), Inches(ch - 0.16))
            tf = tb.text_frame
            tf.word_wrap = True
            hp = tf.paragraphs[0]
            hp.space_after = Pt(10)
            hr = hp.add_run()
            hr.text = col_t
            _set_run_font(hr, name="Noto Sans", size_pt=16.0, bold=True, color_hex=CYAN)
            for b in col_b:
                p = tf.add_paragraph()
                p.space_after = Pt(9)
                _write_rich_paragraphs_append(p, b, size_pt=13.0, color_hex=CHARCOAL, bullet=True)
        return slide

    def add_team_bio_table_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        members: Sequence[dict[str, str]],
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build compact single-slide team credentials table (`Role | Team Member | Areas of Expertise`)."""
        rows = [[m["role"], m["name_title"], m["expertise"]] for m in members]
        return self.add_matrix_table_slide(
            eyebrow=eyebrow,
            takeaway=takeaway,
            headers=["Project Role", "Team Member", "Relevant Experience & Credentials"],
            rows=rows,
            col_widths=[2.10, 3.60, 6.70],
            subhead=subhead,
            footer=footer,
        )

    # ------------------------------------------------------------------
    # Internal Table Helper
    # ------------------------------------------------------------------

    def _add_iqvia_table(
        self,
        slide: Any,
        *,
        x: float,
        y: float,
        w: float,
        h: float,
        headers: Sequence[str],
        rows: Sequence[Sequence[Any]],
        col_widths: Sequence[float] | None = None,
        col_aligns: Sequence[str] | None = None,
        rag_cells: dict[tuple[int, int], str] | None = None,
        merge_spans: Sequence[tuple[int, int, int, int]] | None = None,
        header_color: str = DEEP_NAVY,
        total_row: bool = False,
        font_pt: float = 10.5,
        header_pt: float = 11.5,
    ) -> Any:
        n_rows = len(rows) + 1
        n_cols = len(headers)
        tbl_shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(w), Inches(h))
        tbl = tbl_shape.table
        tbl.first_row = True
        tbl.horz_banding = True

        if col_widths and len(col_widths) == n_cols:
            scale = w / sum(col_widths)
            for ci, cw in enumerate(col_widths):
                tbl.columns[ci].width = Inches(cw * scale)

        # Explicit compact header + uniform data row heights so PowerPoint & Harvey overlays align pixel-for-pixel
        if len(rows) > 0:
            hdr_row_h = min(0.56, h / n_rows)
            data_row_h = (h - hdr_row_h) / len(rows)
            tbl.rows[0].height = Inches(hdr_row_h)
            for r_i in range(len(rows)):
                tbl.rows[r_i + 1].height = Inches(data_row_h)

        # Smart per-column horizontal alignment (left on Col 0 & prose/bullet cols; center on numbers/tags)
        align_enum = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
        resolved_aligns: list[PP_ALIGN] = []
        for ci in range(n_cols):
            if col_aligns and ci < len(col_aligns) and str(col_aligns[ci]).lower() in align_enum:
                resolved_aligns.append(align_enum[str(col_aligns[ci]).lower()])
                continue
            if ci == 0:
                resolved_aligns.append(PP_ALIGN.LEFT)
                continue
            col_vals = [row[ci] for row in rows if ci < len(row)]
            is_prose = any(
                isinstance(v, (list, dict))
                or (isinstance(v, str) and ("\n" in v or len(v) > 36))
                for v in col_vals
            )
            resolved_aligns.append(PP_ALIGN.LEFT if is_prose else PP_ALIGN.CENTER)

        # Header row (#005587 or #00A3E0 fill, Bold #FFFFFF)
        for ci, htext in enumerate(headers):
            cell = tbl.cell(0, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(header_color)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            _set_cell_margins(cell, 0.06, 0.06, 0.02, 0.02)
            _set_cell_borders(
                cell,
                top=(CHARCOAL, 1.0),
                bottom=(CHARCOAL, 1.0),
                left=(CHARCOAL if ci == 0 else GRID_GRAY, 1.0),
                right=(CHARCOAL if ci == n_cols - 1 else GRID_GRAY, 1.0),
            )
            tf = cell.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            p.alignment = resolved_aligns[ci]
            r = p.add_run()
            r.text = str(htext)
            _set_run_font(r, name="Noto Sans", size_pt=header_pt, bold=True, color_hex=WHITE)

        rag_map = {
            "green": RAG_GREEN_FILL,
            "amber": RAG_AMBER_FILL,
            "red": RAG_RED_FILL,
        }
        for ri, row in enumerate(rows):
            is_last = ri == len(rows) - 1
            is_total = total_row and is_last
            bg = header_color if is_total else (WHITE if ri % 2 == 0 else LIGHT_GRAY)
            txt_col = WHITE if is_total else CHARCOAL
            for ci, val in enumerate(row):
                cell = tbl.cell(ri + 1, ci)
                cell_bg = bg
                if not is_total and rag_cells and (ri, ci) in rag_cells:
                    tag = rag_cells[(ri, ci)]
                    cell_bg = rag_map.get(tag, tag)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(cell_bg)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                _set_cell_margins(cell, 0.06, 0.06, 0.02, 0.02)
                _set_cell_borders(
                    cell,
                    top=(GRID_GRAY, 1.0),
                    bottom=(CHARCOAL if is_last else GRID_GRAY, 1.0),
                    left=(CHARCOAL if ci == 0 else GRID_GRAY, 1.0),
                    right=(CHARCOAL if ci == n_cols - 1 else GRID_GRAY, 1.0),
                )
                tf = cell.text_frame
                tf.clear()
                tf.word_wrap = True
                col_al = resolved_aligns[ci]

                if isinstance(val, dict):
                    # Structured rich cell: {"text": ..., "subnote": ..., "subnote_color": ..., "bullets": [...]}
                    items: list[Any] = []
                    if "text" in val:
                        items.append({"text": val["text"], "bold": val.get("bold", ci == 0), "size_pt": font_pt, "color": txt_col, "bullet": False})
                    if "subnote" in val:
                        items.append({"text": val["subnote"], "bold": False, "italic": True, "size_pt": max(8.5, font_pt - 1.5), "color": val.get("subnote_color", ALERT_RED), "bullet": False})
                    for b in val.get("bullets", []):
                        items.append(b)
                    _write_rich_paragraphs(tf, items, size_pt=font_pt, color_hex=txt_col, bullet=bool(val.get("bullets")), align=col_al, space_after_pt=2.0)
                elif isinstance(val, (list, tuple)):
                    is_bullets = any(isinstance(v, str) and not (len(val) == 2 and v is val[0]) for v in val)
                    _write_rich_paragraphs(tf, val, size_pt=max(9.0, font_pt - 0.5), color_hex=txt_col, bullet=is_bullets, align=PP_ALIGN.LEFT, space_after_pt=2.0)
                elif isinstance(val, str) and "\n" in val and any(ln.lstrip().startswith(("•", "- ")) for ln in val.splitlines()):
                    lines = [ln.lstrip("• ").strip() for ln in val.splitlines() if ln.strip()]
                    _write_rich_paragraphs(tf, lines, size_pt=max(9.0, font_pt - 0.5), color_hex=txt_col, bullet=True, align=PP_ALIGN.LEFT, space_after_pt=2.0)
                else:
                    p = tf.paragraphs[0]
                    p.alignment = col_al
                    r = p.add_run()
                    r.text = str(val)
                    _set_run_font(r, name="Noto Sans", size_pt=font_pt, bold=(ci == 0 or is_total), color_hex=txt_col)

        for r1, c1, r2, c2 in merge_spans or []:
            if 0 <= r1 <= r2 < len(rows) and 0 <= c1 <= c2 < n_cols:
                tbl.cell(r1 + 1, c1).merge(tbl.cell(r2 + 1, c2))
        return tbl_shape


def _write_rich_paragraphs_append(
    p: Any,
    item: Any,
    *,
    font_name: str = "Noto Sans",
    size_pt: float = 12.0,
    color_hex: str = CHARCOAL,
    bullet: bool = False,
) -> None:
    p.alignment = PP_ALIGN.LEFT
    if bullet:
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(int(Inches(0.18))))
        pPr.set("indent", str(-int(Inches(0.14))))
        for old in list(pPr):
            if old.tag.endswith(("buNone", "buChar", "buAutoNum")):
                pPr.remove(old)
        buFont = etree.SubElement(pPr, qn("a:buFont"))
        buFont.set("typeface", font_name)
        buChar = etree.SubElement(pPr, qn("a:buChar"))
        buChar.set("char", "•")
    if isinstance(item, (tuple, list)) and len(item) == 2:
        lead, rest = item
        r1 = p.add_run()
        r1.text = str(lead)
        _set_run_font(r1, name=font_name, size_pt=size_pt, bold=True, color_hex=color_hex)
        if rest:
            r2 = p.add_run()
            r2.text = str(rest)
            _set_run_font(r2, name=font_name, size_pt=size_pt, bold=False, color_hex=color_hex)
    else:
        r = p.add_run()
        r.text = str(item)
        _set_run_font(r, name=font_name, size_pt=size_pt, bold=False, color_hex=color_hex)


def _normalize_callout_items(callout: Any) -> list[Any]:
    """Convert string, `(bold, body)`, dict, or list of items into `_write_rich_paragraphs` items."""
    if isinstance(callout, str):
        return [callout]
    if isinstance(callout, dict):
        if "bullets" in callout:
            out: list[Any] = []
            if callout.get("title"):
                out.append({"text": callout["title"], "bold": True, "color": DEEP_NAVY, "bullet": False})
            out.extend(callout["bullets"])
            return out
        return [callout]
    if isinstance(callout, (tuple, list)):
        if len(callout) == 2 and all(isinstance(x, str) for x in callout):
            return [(callout[0].rstrip() + " ", callout[1])]
        return list(callout)
    return [str(callout)]


def _build_waterfall_series(
    steps: Sequence[dict[str, Any]],
) -> tuple[list[str], list[tuple[str, list[float]]], list[str]]:
    """Convert sequential waterfall steps into stacked-column bridge series (`_Base`, `Total`, `Increase`, `Decrease`)."""
    cats: list[str] = []
    base_vals: list[float] = []
    tot_vals: list[float] = []
    pos_vals: list[float] = []
    neg_vals: list[float] = []
    running = 0.0
    for st in steps:
        cats.append(str(st["label"]))
        val = float(st["value"])
        skind = st.get("kind", "delta")
        if skind == "total":
            running = val
            base_vals.append(0.0)
            tot_vals.append(val)
            pos_vals.append(0.0)
            neg_vals.append(0.0)
        elif val >= 0:
            base_vals.append(max(0.0, running))
            tot_vals.append(0.0)
            pos_vals.append(val)
            neg_vals.append(0.0)
            running += val
        else:
            nxt = running + val
            base_vals.append(max(0.0, nxt))
            tot_vals.append(0.0)
            pos_vals.append(0.0)
            neg_vals.append(abs(val))
            running = nxt
    series = [
        ("_Base", base_vals),
        ("Total", tot_vals),
        ("Increase", pos_vals),
        ("Decrease", neg_vals),
    ]
    colors = [WHITE, DEEP_NAVY, GREEN, "#DA291C"]
    return cats, series, colors


def _draw_cagr_trend_pill(
    slide: Any, x1: float, y1: float, x2: float, y2: float, text: str
) -> None:
    """Draw a dark `#2B3A42` trend arrow between `(x1, y1)` and `(x2, y2)` with centered CAGR pill."""
    conn = slide.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.line.color.rgb = rgb(CHARCOAL)
    conn.line.width = Pt(1.75)
    ln = conn.line._get_or_add_ln()
    tail = etree.SubElement(ln, qn("a:tailEnd"))
    tail.set("type", "triangle")
    tail.set("w", "med")
    tail.set("len", "med")

    mx, my = (x1 + x2) / 2.0, (y1 + y2) / 2.0
    pw, ph = 1.05, 0.25
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(mx - pw / 2), Inches(my - ph / 2), Inches(pw), Inches(ph))
    _set_round_adj(pill, 50000)
    _set_shape_fill(pill, WHITE)
    _set_shape_border(pill, CHARCOAL, 0.75)
    tf = pill.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    _set_run_font(r, name="Noto Sans", size_pt=9.0, bold=True, color_hex=CHARCOAL)


def _smart_num_fmt(series_list: Sequence[tuple[str, Sequence[float]]], kind: str) -> str:
    """Return crisp integer/float/percentage Excel format without ugly trailing dots on integers."""
    if kind.endswith("_100"):
        return '[>=0.05]0%;""'
    if kind == "doughnut":
        return "0%"
    has_frac = any(abs(float(v) - round(float(v))) > 1e-4 for _, vals in series_list for v in vals)
    base = "#,##0.0" if has_frac else "#,##0"
    return f'{base};;""' if kind == "waterfall" else base


def _normalize_chart_series(
    series_list: Sequence[tuple[str, Sequence[float]]], kind: str, explicit_fmt: str | None = None
) -> list[tuple[str, list[float]]]:
    """Scale 0..100 integer percentages to 0.0..1.0 fractions unless caller passed literal `'0\"%\"'`."""
    out: list[tuple[str, list[float]]] = [(name, [float(v) for v in vals]) for name, vals in series_list]
    uses_literal_pct = bool(explicit_fmt and '"%"' in explicit_fmt)
    if out and not uses_literal_pct and (kind.endswith("_100") or kind == "doughnut"):
        max_v = max((v for _, vals in out for v in vals), default=0.0)
        if max_v > 1.5:
            out = [(name, [v / 100.0 for v in vals]) for name, vals in out]
    return out


def _default_series_colors(count: int) -> list[str]:
    palettes = {
        1: [CYAN],
        2: [DEEP_NAVY, CYAN],
        3: [DEEP_NAVY, DEEP_TEAL, CYAN],
        4: [GREEN, DEEP_TEAL, DEEP_NAVY, CYAN],
        5: [DARK_GREEN, GREEN, DEEP_TEAL, DEEP_NAVY, CYAN],
        6: [DARK_GREEN, GREEN, DEEP_TEAL, TEAL, DEEP_NAVY, CYAN],
    }
    if count in palettes:
        return palettes[count]
    base = [NEUTRAL_OTHERS, DARK_GREEN, GREEN, DEEP_TEAL, TEAL, DEEP_NAVY, CYAN]
    return [base[i % len(base)] for i in range(count)]


def _style_iqvia_chart(
    chart: Any,
    kind: str,
    colors: Sequence[str],
    num_fmt: str,
    *,
    reverse_categories: bool = False,
    point_colors: Sequence[str] | None = None,
    label_pt: float = 9.5,
    show_markers: bool = False,
    hide_val_axis: bool = True,
) -> None:
    plot = chart.plots[0]
    if kind in (
        "column_clustered",
        "column_stacked",
        "column_stacked_100",
        "bar_stacked",
        "bar_stacked_100",
        "bar_clustered",
        "waterfall",
    ):
        plot.gap_width = 75 if "bar_" in kind else 80
        plot.overlap = 0 if kind.endswith("_clustered") else 100
        # Configure axes per Phase 1 OOXML rules: 0.75 pt #2B3A42 catAx, hidden valAx, no gridlines
        cat_ax = chart.category_axis
        cat_ax.has_major_gridlines = False
        cat_ax.has_minor_gridlines = False
        if reverse_categories:
            cat_ax.reverse_order = True
        cat_ax.format.line.color.rgb = rgb(CHARCOAL)
        cat_ax.format.line.width = Pt(0.75)
        cat_ax.tick_labels.font.name = "Noto Sans"
        cat_ax.tick_labels.font.size = Pt(10)
        cat_ax.tick_labels.font.bold = True
        cat_ax.tick_labels.font.color.rgb = rgb(CHARCOAL)

        val_ax = chart.value_axis
        val_ax.visible = False
        val_ax.has_major_gridlines = False
        val_ax.has_minor_gridlines = False
        val_ax.tick_label_position = XL_TICK_LABEL_POSITION.NONE
        val_ax.format.line.fill.background()

    elif kind == "line":
        cat_ax = chart.category_axis
        cat_ax.has_major_gridlines = False
        cat_ax.has_minor_gridlines = False
        cat_ax.format.line.color.rgb = rgb(CHARCOAL)
        cat_ax.format.line.width = Pt(0.75)
        cat_ax.tick_labels.font.name = "Noto Sans"
        cat_ax.tick_labels.font.size = Pt(10)
        cat_ax.tick_labels.font.bold = True
        cat_ax.tick_labels.font.color.rgb = rgb(CHARCOAL)

        val_ax = chart.value_axis
        val_ax.has_major_gridlines = False
        val_ax.has_minor_gridlines = False
        val_ax.format.line.color.rgb = rgb(CHARCOAL)
        val_ax.format.line.width = Pt(0.75)
        if hide_val_axis:
            val_ax.visible = False
            val_ax.tick_label_position = XL_TICK_LABEL_POSITION.NONE
        else:
            val_ax.tick_labels.font.name = "Noto Sans"
            val_ax.tick_labels.font.size = Pt(9.5)
            val_ax.tick_labels.font.color.rgb = rgb(CHARCOAL)

    elif kind == "doughnut":
        d_el = plot._element
        hole = d_el.find(qn("c:holeSize"))
        if hole is None:
            hole = etree.SubElement(d_el, qn("c:holeSize"))
        hole.set("val", "65")

    plot.has_data_labels = True
    dlbls = plot.data_labels
    dlbls.show_value = True
    dlbls.show_category_name = kind == "doughnut"
    if kind.endswith("_clustered"):
        dlbls.position = XL_LABEL_POSITION.OUTSIDE_END
    elif kind == "line":
        dlbls.position = XL_LABEL_POSITION.ABOVE
    else:
        dlbls.position = XL_LABEL_POSITION.CENTER
    dlbls.number_format = num_fmt
    dlbls.font.name = "Noto Sans"
    dlbls.font.size = Pt(label_pt)
    dlbls.font.bold = True

    dark_set = {DEEP_NAVY, CYAN, DEEP_TEAL, DARK_GREEN, GREEN, INDIGO, "#DA291C", ALERT_RED}
    for idx, ser in enumerate(plot.series):
        c_hex = colors[idx % len(colors)]
        if kind == "line":
            ser.format.line.color.rgb = rgb(c_hex)
            ser.format.line.width = Pt(1.75)
            ser.marker.style = XL_MARKER_STYLE.CIRCLE if show_markers else XL_MARKER_STYLE.NONE
            if show_markers:
                ser.marker.size = 6
            ser.has_data_labels = True
            sdl = ser.data_labels
            sdl.show_value = True
            sdl.position = XL_LABEL_POSITION.ABOVE
            sdl.number_format = num_fmt
            sdl.font.name = "Noto Sans"
            sdl.font.size = Pt(label_pt)
            sdl.font.bold = True
            sdl.font.color.rgb = rgb(CHARCOAL)
        elif kind == "doughnut":
            for p_i, pt in enumerate(ser.points):
                pc = colors[p_i % len(colors)]
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = rgb(pc)
                pt.format.line.color.rgb = rgb(WHITE)
                pt.format.line.width = Pt(1.5)
            ser.has_data_labels = True
            sdl = ser.data_labels
            sdl.show_value = True
            sdl.show_category_name = True
            sdl.separator = "\n"
            sdl.number_format = num_fmt
            sdl.font.name = "Noto Sans"
            sdl.font.size = Pt(label_pt)
            sdl.font.bold = True
            sdl.font.color.rgb = rgb(WHITE)
        elif kind == "waterfall" and idx == 0:
            # Hide invisible waterfall spacer series & its data labels completely
            ser.format.fill.background()
            ser.format.line.fill.background()
            ser.has_data_labels = True
            sdl = ser.data_labels
            sdl.show_value = False
            sdl.show_category_name = False
            sdl.show_series_name = False
            sdl.number_format = '""'
        else:
            if point_colors and len(plot.series) == 1:
                for p_i, pt in enumerate(ser.points):
                    pc = point_colors[p_i % len(point_colors)]
                    pt.format.fill.solid()
                    pt.format.fill.fore_color.rgb = rgb(pc)
                    pt.format.line.fill.background()
            else:
                ser.format.fill.solid()
                ser.format.fill.fore_color.rgb = rgb(c_hex)
                ser.format.line.fill.background()
            is_dark_fill = c_hex.upper() in dark_set
            lbl_pos = XL_LABEL_POSITION.OUTSIDE_END if kind.endswith("_clustered") and not (point_colors and "bar_" in kind) else XL_LABEL_POSITION.CENTER
            lbl_color = CHARCOAL if lbl_pos == XL_LABEL_POSITION.OUTSIDE_END else (WHITE if (is_dark_fill or point_colors) else CHARCOAL)
            if kind == "waterfall":
                is_frac = any(abs(float(v) - round(float(v))) > 1e-4 for v in ser.values)
                base_n = "#,##0.0" if is_frac else "#,##0"
                if idx == 3:  # Decrease
                    eff_fmt = f'-{base_n};;""'
                elif idx == 2:  # Increase
                    eff_fmt = f'+{base_n};;""'
                else:
                    eff_fmt = f'{base_n};;""'
            else:
                eff_fmt = num_fmt
            ser.has_data_labels = True
            sdl = ser.data_labels
            sdl.show_value = True
            sdl.position = lbl_pos
            sdl.number_format = eff_fmt
            sdl.font.name = "Noto Sans"
            sdl.font.size = Pt(label_pt)
            sdl.font.bold = True
            sdl.font.color.rgb = rgb(lbl_color)


def _draw_harvey_ball(slide: Any, *, cx: float, cy: float, diameter_in: float, pct: int) -> None:
    """Draw native OOXML Harvey ball (ellipse outline + arc wedge) matching Phase 1 specs."""
    x = cx - diameter_in / 2.0
    y = cy - diameter_in / 2.0
    base = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(diameter_in), Inches(diameter_in))
    _set_shape_fill(base, CHARCOAL if pct >= 100 else WHITE)
    _set_shape_border(base, CHARCOAL, 0.75)

    if pct <= 0 or pct >= 100:
        return

    # Map pct -> arc adj2 (adj1=16200000 is 12 o'clock; 21600000 = 360 deg)
    arc_end_map = {25: 0, 50: 5400000, 75: 10800000}
    adj2 = arc_end_map.get(pct, int((16200000 + pct * 216000) % 21600000))
    wedge = slide.shapes.add_shape(MSO_SHAPE.PIE, Inches(x), Inches(y), Inches(diameter_in), Inches(diameter_in))
    _set_shape_fill(wedge, CHARCOAL)
    _set_shape_border(wedge, CHARCOAL, 0.75)
    spPr = wedge._element.spPr
    prstGeom = spPr.find(qn("a:prstGeom"))
    if prstGeom is not None:
        avLst = prstGeom.find(qn("a:avLst"))
        if avLst is None:
            avLst = etree.SubElement(prstGeom, qn("a:avLst"))
        for gd in list(avLst):
            avLst.remove(gd)
        g1 = etree.SubElement(avLst, qn("a:gd"))
        g1.set("name", "adj1")
        g1.set("fmla", "val 16200000")
        g2 = etree.SubElement(avLst, qn("a:gd"))
        g2.set("name", "adj2")
        g2.set("fmla", f"val {adj2}")
