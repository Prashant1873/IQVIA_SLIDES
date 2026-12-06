"""IQVIA 2026 (V4.0.0) Programmatic Pitch Deck Builder.

Pure-Python (python-pptx + lxml + stdlib) deck generator grounded in the
empirical IQVIA 2026 (V4.0.0) design specification (`design-spec.json`).
Compatible with Antigravity, Claude, and ChatGPT Code Interpreter.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Iterable, Sequence

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION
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
RAG_GREEN_FILL = "#D7F4D0"
RAG_AMBER_FILL = "#FCF0D3"
RAG_RED_FILL = "#FFCCCC"
ALERT_RED = "#C00000"
NEUTRAL_OTHERS = "#C0C0C0"
INACTIVE_SLICE = "#C3CFE1"

CHEVRON_CYCLE = [CYAN, DEEP_NAVY, GREEN, TEAL]
COLUMN_HEADER_CYCLE = [DEEP_NAVY, CYAN, DEEP_TEAL, GREEN]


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
    """Write paragraphs supporting plain strings or (bold_lead, body_text) tuples."""
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(space_after_pt)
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

    def _new_content_slide(
        self,
        eyebrow: str | None,
        takeaway: str,
        *,
        subhead: str | None = None,
        footer: str | None = None,
        corner_tag: tuple[str, str] | None = None,
    ) -> tuple[Any, float]:
        lay_name = "Title and Subhead_Only - IQVIA" if subhead else "Title Only - IQVIA"
        slide = self.prs.slides.add_slide(self.layout(lay_name))
        self.set_action_title(slide, eyebrow, takeaway)
        if subhead:
            self.set_subhead(slide, subhead)
        self.set_footer(slide, footer)
        if corner_tag:
            self.add_corner_tag(slide, corner_tag[0], corner_tag[1])
        body_top = 1.862 if subhead else 1.407
        return slide, body_top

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
            tf = ph_map[1].text_frame
            tf.clear()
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
            r = tf.paragraphs[0].add_run()
            r.text = title
            _set_run_font(
                r, name="Noto Sans Light", size_pt=44.0, bold=False, color_hex=WHITE if is_dark else INDIGO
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
                title_ph.top = Inches(1.45)
                title_ph.height = Inches(1.10)
            tf = title_ph.text_frame
            tf.clear()
            r = tf.paragraphs[0].add_run()
            r.text = title
            _set_run_font(r, name="Noto Sans Light", size_pt=44.0, bold=False, color_hex=txt_color)

        if contacts:
            line = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0.798), Inches(2.65), Inches(6.50), Inches(0.02)
            )
            _set_shape_fill(line, BRIGHT_BLUE if is_dark else CYAN)
            _set_shape_border(line, None)

            tb = slide.shapes.add_textbox(Inches(0.798), Inches(2.90), Inches(6.80), Inches(3.80))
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
        top_h = 1.65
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

        # Bottom Sub-Objectives Card (white fill + 2.25 pt #CED9DF border)
        bot_y = tri_y + 0.36
        bot_h = 6.86 - bot_y
        bot_card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.421), Inches(bot_y), Inches(12.400), Inches(bot_h)
        )
        _set_round_adj(bot_card, 6503)
        _set_shape_fill(bot_card, WHITE)
        _set_shape_border(bot_card, GRID_GRAY, 2.25)
        btf = bot_card.text_frame
        btf.word_wrap = True
        btf.vertical_anchor = MSO_ANCHOR.TOP
        btf.margin_left = Inches(0.22)
        btf.margin_right = Inches(0.22)
        btf.margin_top = Inches(0.16)
        bp_hdr = btf.paragraphs[0]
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

        label_w = 0.55
        grid_x = 0.421 + label_w
        grid_w = 12.400 - label_w
        col_w = grid_w / n
        chev_h = 0.78

        for i, ph in enumerate(phases):
            x = grid_x + i * col_w
            shp_type = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
            color = CHEVRON_CYCLE[i % len(CHEVRON_CYCLE)]
            chev = slide.shapes.add_shape(shp_type, Inches(x), Inches(y0), Inches(col_w + 0.06), Inches(chev_h))
            _set_shape_fill(chev, color)
            _set_shape_border(chev, WHITE, 2.25)
            tf = chev.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf.margin_left = Inches(0.28 if i > 0 else 0.22)
            tf.margin_right = Inches(0.22)
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = ph["title"]
            _set_run_font(r, name="Noto Sans", size_pt=12.0, bold=True, color_hex=WHITE)

            # Numbered circle badge at left seam
            badge = slide.shapes.add_shape(
                MSO_SHAPE.OVAL, Inches(x - 0.10), Inches(y0 + (chev_h - 0.26) / 2), Inches(0.26), Inches(0.26)
            )
            _set_shape_fill(badge, color)
            _set_shape_border(badge, WHITE, 2.0)
            btf = badge.text_frame
            btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
            btf.vertical_anchor = MSO_ANCHOR.MIDDLE
            bp = btf.paragraphs[0]
            bp.alignment = PP_ALIGN.CENTER
            br = bp.add_run()
            br.text = str(i + 1)
            _set_run_font(br, name="Noto Sans", size_pt=10.5, bold=True, color_hex=WHITE)

        # Body table rows beneath chevrons
        tbl_y = y0 + chev_h + 0.14
        tbl_h = 6.86 - tbl_y
        num_rows = len(row_labels)
        table_shape = slide.shapes.add_table(num_rows, n + 1, Inches(0.421), Inches(tbl_y), Inches(12.400), Inches(tbl_h))
        tbl = table_shape.table
        tbl.columns[0].width = Inches(label_w)
        for c in range(n):
            tbl.columns[c + 1].width = Inches(col_w)

        row_keys = ["activities", "deliverables"]
        for r_idx, r_label in enumerate(row_labels):
            l_cell = tbl.cell(r_idx, 0)
            l_cell.fill.solid()
            l_cell.fill.fore_color.rgb = rgb(DEEP_NAVY if r_idx == 0 else CYAN)
            l_cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            _set_cell_margins(l_cell, 0.03, 0.03, 0.05, 0.05)
            _set_cell_borders(l_cell, top=(WHITE, 1.5), bottom=(WHITE, 1.5), left=None, right=(WHITE, 1.5))
            ltf = l_cell.text_frame
            ltf.clear()
            lp = ltf.paragraphs[0]
            lp.alignment = PP_ALIGN.CENTER
            lr = lp.add_run()
            lr.text = r_label
            _set_run_font(lr, name="Noto Sans", size_pt=10.0, bold=True, color_hex=WHITE)

            key = row_keys[r_idx] if r_idx < len(row_keys) else r_label.lower()
            for c_idx, ph in enumerate(phases):
                cell = tbl.cell(r_idx, c_idx + 1)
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
                bullets = ph.get(key, [])
                cell.text_frame.clear()
                _write_rich_paragraphs(
                    cell.text_frame, bullets, size_pt=10.5, color_hex=CHARCOAL, bullet=True, space_after_pt=4.0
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
        corner_tag: tuple[str, str] | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build 2, 3, or 4 column consulting layout (`header_card` or `outlined`)."""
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
        body_pt = 10.5 if n >= 4 else 12.0

        for i, col in enumerate(columns):
            x = 0.421 + i * (col_w + gutter)
            hdr_color = col.get("color", COLUMN_HEADER_CYCLE[i % len(COLUMN_HEADER_CYCLE)])

            if style == "outlined":
                card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y0), Inches(col_w), Inches(col_h))
                _set_round_adj(card, 6503)
                _set_shape_fill(card, WHITE)
                _set_shape_border(card, hdr_color, 1.5)
            else:
                card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y0), Inches(col_w), Inches(col_h))
                _set_shape_fill(card, LIGHT_GRAY)
                _set_shape_border(card, None)

            hdr_h = 0.48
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
            _set_run_font(hr, name="Noto Sans", size_pt=13.0 if n <= 3 else 12.0, bold=True, color_hex=WHITE)

            tb = slide.shapes.add_textbox(Inches(x + 0.12), Inches(y0 + hdr_h + 0.12), Inches(col_w - 0.24), Inches(col_h - hdr_h - 0.22))
            _write_rich_paragraphs(tb.text_frame, col.get("bullets", []), size_pt=body_pt, color_hex=CHARCOAL, bullet=True, space_after_pt=6.0)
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
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y0), Inches(card_w), Inches(card_h))
            _set_round_adj(card, 6503)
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
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA 50/50 or 60/40 Chart + Table + Amber/Ice-Blue Takeaway slide.

        Enforces `has_legend = False`, hidden `valAx`, no gridlines, centered data labels,
        and a borderless color-key legend table above/beside the chart.
        """
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer)
        has_right = bool(table_spec or callout)
        left_w = 6.25 if has_right else 12.400
        left_h = 6.86 - y0

        # Left chart background card (#F2F2F2, no border)
        card = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.421), Inches(y0), Inches(left_w), Inches(left_h))
        _set_shape_fill(card, LIGHT_GRAY)
        _set_shape_border(card, None)

        chart_top = y0 + 0.12
        if chart_spec.get("title"):
            ctb = slide.shapes.add_textbox(Inches(0.56), Inches(chart_top), Inches(left_w - 0.28), Inches(0.32))
            cr = ctb.text_frame.paragraphs[0].add_run()
            cr.text = chart_spec["title"]
            _set_run_font(cr, name="Noto Sans", size_pt=12.5, bold=True, color_hex=CHARCOAL)
            chart_top += 0.34

        # Custom borderless horizontal color-key legend (replaces native legend)
        series_list = chart_spec["series"]
        colors = chart_spec.get("colors") or _default_series_colors(len(series_list))
        if len(series_list) > 1:
            leg_tbl_shp = slide.shapes.add_table(
                1, len(series_list), Inches(0.56), Inches(chart_top), Inches(left_w - 0.28), Inches(0.28)
            )
            ltbl = leg_tbl_shp.table
            for idx, (s_name, _) in enumerate(series_list):
                cell = ltbl.cell(0, idx)
                cell.fill.background()
                _set_cell_margins(cell, 0.02, 0.02, 0.0, 0.0)
                _set_cell_borders(cell, top=None, bottom=None, left=None, right=None)
                tf = cell.text_frame
                tf.clear()
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER
                r_dot = p.add_run()
                r_dot.text = "■ "
                _set_run_font(r_dot, name="Noto Sans", size_pt=10.0, bold=True, color_hex=colors[idx])
                r_txt = p.add_run()
                r_txt.text = s_name
                _set_run_font(r_txt, name="Noto Sans", size_pt=9.5, bold=True, color_hex=CHARCOAL)
            chart_top += 0.32

        # Native Chart
        chart_data = CategoryChartData()
        chart_data.categories = chart_spec["categories"]
        for s_name, s_vals in series_list:
            chart_data.add_series(s_name, s_vals)

        kind = chart_spec.get("kind", "column_stacked")
        xl_type = {
            "column_stacked": XL_CHART_TYPE.COLUMN_STACKED,
            "bar_stacked": XL_CHART_TYPE.BAR_STACKED,
            "line": XL_CHART_TYPE.LINE,
            "doughnut": XL_CHART_TYPE.DOUGHNUT,
        }[kind]

        ch_h = (y0 + left_h - 0.12) - chart_top
        graphic = slide.shapes.add_chart(
            xl_type, Inches(0.54), Inches(chart_top), Inches(left_w - 0.24), Inches(ch_h), chart_data
        )
        chart = graphic.chart
        chart.has_legend = False
        chart.has_title = False
        _style_iqvia_chart(chart, kind, colors, chart_spec.get("data_label_fmt", "#,##0"))

        # Right side: Table + Optional Callout
        if has_right:
            rx = 0.421 + left_w + 0.26
            rw = 12.821 - rx
            callout_h = 1.30 if callout else 0.0
            tbl_h = (6.86 - y0) - (callout_h + 0.18 if callout else 0.0)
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
                )
            if callout:
                cy = (y0 + tbl_h + 0.18) if table_spec else y0
                ch = callout_h if table_spec else (6.86 - y0)
                cbox = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx), Inches(cy), Inches(rw), Inches(ch))
                _set_round_adj(cbox, 6503)
                _set_shape_fill(cbox, AMBER_CALLOUT)
                _set_shape_border(cbox, None)
                ctf = cbox.text_frame
                ctf.word_wrap = True
                ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
                ctf.margin_left = ctf.margin_right = Inches(0.14)
                _write_rich_paragraphs(ctf, [(callout[0] + " ", callout[1])], size_pt=11.0, color_hex=CHARCOAL, bullet=False)
        return slide

    def add_matrix_table_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        headers: Sequence[str],
        rows: Sequence[Sequence[Any]],
        col_widths: Sequence[float] | None = None,
        harvey_cols: Sequence[int] | None = None,
        rag_cells: dict[tuple[int, int], str] | None = None,
        takeaway_strip: tuple[str, str] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build full-width structured consulting table with optional Harvey balls & RAG tints."""
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer)
        strip_h = 0.72 if takeaway_strip else 0.0
        tbl_h = (6.86 - y0) - (strip_h + 0.16 if takeaway_strip else 0.0)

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
            w=12.400,
            h=tbl_h,
            headers=headers,
            rows=cleaned_rows,
            col_widths=col_widths,
            rag_cells=rag_cells,
        )
        tbl = tbl_shape.table

        if harvey_vals:
            row_h = tbl_h / (len(rows) + 1)
            xs = [0.421]
            for c in tbl.columns:
                xs.append(xs[-1] + c.width / 914400.0)
            for r_idx, c_idx, pct in harvey_vals:
                col_w_in = xs[c_idx + 1] - xs[c_idx]
                cx = xs[c_idx] + col_w_in / 2.0
                cy = y0 + (r_idx + 0.5) * row_h
                _draw_harvey_ball(slide, cx=cx, cy=cy, diameter_in=0.26, pct=pct)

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
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer)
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

    def add_gantt_timeline_slide(
        self,
        *,
        eyebrow: str | None,
        takeaway: str,
        num_weeks: int,
        phases: Sequence[dict[str, Any]],
        milestones: Sequence[dict[str, Any]] | None = None,
        phase_gates: Sequence[int] | None = None,
        subhead: str | None = None,
        footer: str | None = None,
    ) -> Any:
        """Build IQVIA 10-12 Week Phase-Gate Gantt Slide (`#88D4FF` homePlates + `#005587` stars)."""
        slide, y0 = self._new_content_slide(eyebrow, takeaway, subhead=subhead, footer=footer)
        label_w = 5.40
        grid_x = 0.421 + label_w
        grid_w = 12.400 - label_w
        wk_w = grid_w / num_weeks
        hdr_h = 0.44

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

        lanes_y = y0 + hdr_h + 0.10
        row_h = min(0.88, (5.75 - lanes_y) / max(1, len(phases)))

        # Vertical week gridlines
        grid_bottom = lanes_y + row_h * len(phases) + 0.45
        for w in range(num_weeks + 1):
            vx = grid_x + w * wk_w
            vline = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(vx), Inches(lanes_y), Inches(0.01), Inches(grid_bottom - lanes_y))
            _set_shape_fill(vline, GRID_GRAY)
            _set_shape_border(vline, None)

        # Phase lanes & homePlate duration bars
        for i, ph in enumerate(phases):
            ry = lanes_y + i * row_h
            ltb = slide.shapes.add_textbox(Inches(0.421), Inches(ry), Inches(label_w - 0.15), Inches(row_h))
            tf = ltb.text_frame
            tf.word_wrap = True
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            r1 = tf.paragraphs[0].add_run()
            r1.text = ph["name"]
            _set_run_font(r1, name="Noto Sans", size_pt=12.0, bold=True, color_hex=CYAN)
            if ph.get("subtitle"):
                p2 = tf.add_paragraph()
                r2 = p2.add_run()
                r2.text = ph["subtitle"]
                _set_run_font(r2, name="Noto Sans", size_pt=10.0, bold=False, color_hex=CHARCOAL)

            start_w = ph["start_week"]
            end_w = ph["end_week"]
            bx = grid_x + (start_w - 1) * wk_w + 0.04
            bw = (end_w - start_w + 1) * wk_w - 0.08
            bar = slide.shapes.add_shape(MSO_SHAPE.PENTAGON, Inches(bx), Inches(ry + (row_h - 0.34) / 2), Inches(bw), Inches(0.34))
            _set_shape_fill(bar, GANTT_SKY)
            _set_shape_border(bar, CHARCOAL, 0.75)

        # Milestone row
        my = lanes_y + len(phases) * row_h + 0.08
        mtb = slide.shapes.add_textbox(Inches(0.421), Inches(my), Inches(label_w - 0.15), Inches(0.40))
        mtf = mtb.text_frame
        mtf.vertical_anchor = MSO_ANCHOR.MIDDLE
        mr = mtf.paragraphs[0].add_run()
        mr.text = "Key milestones / governance gates"
        _set_run_font(mr, name="Noto Sans", size_pt=12.0, bold=True, color_hex=DEEP_NAVY)

        for ms in milestones or []:
            mx = grid_x + (ms["week"] - 0.5) * wk_w - 0.11
            star = slide.shapes.add_shape(MSO_SHAPE.STAR_5_POINT, Inches(mx), Inches(my + 0.08), Inches(0.22), Inches(0.22))
            _set_shape_fill(star, DEEP_NAVY)
            _set_shape_border(star, None)

        # Dashed phase-gate lines
        for gw in phase_gates or []:
            gx = grid_x + gw * wk_w
            gline = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(gx), Inches(lanes_y), Inches(0.02), Inches(grid_bottom - lanes_y))
            _set_shape_fill(gline, TEAL)
            _set_shape_border(gline, None)

        # Bottom legend (native shapes — no Unicode symbol/emoji characters)
        leg_y = 6.32
        leg_bar = slide.shapes.add_shape(MSO_SHAPE.PENTAGON, Inches(0.421), Inches(leg_y + 0.04), Inches(0.32), Inches(0.16))
        _set_shape_fill(leg_bar, GANTT_SKY)
        _set_shape_border(leg_bar, CHARCOAL, 0.75)

        t1 = slide.shapes.add_textbox(Inches(0.80), Inches(leg_y - 0.02), Inches(1.45), Inches(0.28))
        r_a = t1.text_frame.paragraphs[0].add_run()
        r_a.text = "Phase Duration"
        _set_run_font(r_a, name="Noto Sans", size_pt=10.5, bold=True, color_hex=DEEP_NAVY)

        leg_star = slide.shapes.add_shape(MSO_SHAPE.STAR_5_POINT, Inches(2.35), Inches(leg_y + 0.03), Inches(0.18), Inches(0.18))
        _set_shape_fill(leg_star, DEEP_NAVY)
        _set_shape_border(leg_star, None)

        leg_txt = "Steering / Client Milestone"
        if milestones:
            leg_txt += ":  " + " | ".join(f"W{m['week']}: {m['label']}" for m in milestones)
        t2 = slide.shapes.add_textbox(Inches(2.58), Inches(leg_y - 0.02), Inches(10.20), Inches(0.32))
        t2.text_frame.word_wrap = True
        r_b = t2.text_frame.paragraphs[0].add_run()
        r_b.text = leg_txt
        _set_run_font(r_b, name="Noto Sans", size_pt=10.0, bold=False, color_hex=CHARCOAL)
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

        # Two equal columns: Our Work / Our Impact
        cy = y0 + sum_h + 0.28
        ch = 6.86 - cy
        cw = 5.95
        for idx, (col_t, col_b) in enumerate(((left_title, left_bullets), (right_title, right_bullets))):
            cx = 0.421 + idx * (cw + 0.50)
            box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(cx), Inches(cy), Inches(cw), Inches(ch))
            _set_shape_fill(box, LIGHT_GRAY)
            _set_shape_border(box, None)
            tb = slide.shapes.add_textbox(Inches(cx + 0.18), Inches(cy + 0.14), Inches(cw - 0.36), Inches(ch - 0.28))
            tf = tb.text_frame
            tf.word_wrap = True
            hp = tf.paragraphs[0]
            hp.space_after = Pt(8)
            hr = hp.add_run()
            hr.text = col_t
            _set_run_font(hr, name="Noto Sans", size_pt=15.5, bold=True, color_hex=CYAN)
            for b in col_b:
                p = tf.add_paragraph()
                p.space_after = Pt(6)
                _write_rich_paragraphs_append(p, b, size_pt=12.5, color_hex=CHARCOAL, bullet=True)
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
        rag_cells: dict[tuple[int, int], str] | None = None,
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

        # Header row (#005587 fill, 11.5 pt Bold #FFFFFF)
        for ci, htext in enumerate(headers):
            cell = tbl.cell(0, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(DEEP_NAVY)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            _set_cell_margins(cell, 0.055, 0.055, 0.02, 0.02)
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
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(htext)
            _set_run_font(r, name="Noto Sans", size_pt=11.5, bold=True, color_hex=WHITE)

        rag_map = {
            "green": RAG_GREEN_FILL,
            "amber": RAG_AMBER_FILL,
            "red": RAG_RED_FILL,
        }
        for ri, row in enumerate(rows):
            bg = WHITE if ri % 2 == 0 else LIGHT_GRAY
            is_last = ri == len(rows) - 1
            for ci, val in enumerate(row):
                cell = tbl.cell(ri + 1, ci)
                cell_bg = bg
                if rag_cells and (ri, ci) in rag_cells:
                    tag = rag_cells[(ri, ci)]
                    cell_bg = rag_map.get(tag, tag)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(cell_bg)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                _set_cell_margins(cell, 0.055, 0.055, 0.015, 0.015)
                _set_cell_borders(
                    cell,
                    top=(GRID_GRAY, 1.0),
                    bottom=(CHARCOAL if is_last else GRID_GRAY, 1.0),
                    left=(CHARCOAL if ci == 0 else GRID_GRAY, 1.0),
                    right=(CHARCOAL if ci == n_cols - 1 else GRID_GRAY, 1.0),
                )
                tf = cell.text_frame
                tf.clear()
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
                r = p.add_run()
                r.text = str(val)
                _set_run_font(r, name="Noto Sans", size_pt=10.5, bold=(ci == 0), color_hex=CHARCOAL)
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


def _style_iqvia_chart(chart: Any, kind: str, colors: Sequence[str], num_fmt: str) -> None:
    plot = chart.plots[0]
    if kind in ("column_stacked", "bar_stacked"):
        plot.gap_width = 80
        plot.overlap = 100
        # Configure axes per Phase 1 OOXML rules: 0.75 pt #2B3A42 catAx, hidden valAx, no gridlines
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
        val_ax.visible = False
        val_ax.has_major_gridlines = False
        val_ax.has_minor_gridlines = False
        val_ax.tick_label_position = XL_TICK_LABEL_POSITION.NONE
        val_ax.format.line.fill.background()

    elif kind == "line":
        chart.category_axis.has_major_gridlines = False
        chart.category_axis.format.line.color.rgb = rgb(CHARCOAL)
        chart.category_axis.format.line.width = Pt(0.75)
        chart.category_axis.tick_labels.font.name = "Noto Sans"
        chart.category_axis.tick_labels.font.size = Pt(10)
        chart.value_axis.has_major_gridlines = False
        chart.value_axis.format.line.color.rgb = rgb(CHARCOAL)
        chart.value_axis.format.line.width = Pt(0.75)
        chart.value_axis.tick_labels.font.name = "Noto Sans"
        chart.value_axis.tick_labels.font.size = Pt(9.5)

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
    dlbls.position = XL_LABEL_POSITION.CENTER if kind != "line" else XL_LABEL_POSITION.ABOVE
    dlbls.number_format = num_fmt
    dlbls.font.name = "Noto Sans"
    dlbls.font.size = Pt(9.5)
    dlbls.font.bold = True

    for idx, ser in enumerate(plot.series):
        c_hex = colors[idx % len(colors)]
        if kind == "line":
            ser.format.line.color.rgb = rgb(c_hex)
            ser.format.line.width = Pt(1.5)
            ser.marker.style = 0  # NONE
        elif kind != "doughnut":
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = rgb(c_hex)
            ser.format.line.fill.background()
            is_dark_fill = c_hex.upper() in {DEEP_NAVY, CYAN, DEEP_TEAL, DARK_GREEN, GREEN, INDIGO}
            ser.data_labels.font.color.rgb = rgb(WHITE if is_dark_fill else CHARCOAL)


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
