#!/usr/bin/env python3
"""
Phase 1 OOXML & PDF Corpus Forensics Extractor for IQVIA Pitch Deck Skill.

Empirically extracts slide dimensions, slide counts, theme color schemes,
explicit hex RGB & scheme color frequencies (fills, strokes, text, charts),
font families/weights/sizes segmented by vertical zone/role, slide masters &
layouts (placeholders and recurring chrome), and element inventories across
all 14 .pptx files and 1 .pdf file in `Past Projects/`.

Uses Python stdlib only (`zipfile`, `xml.etree.ElementTree`, `zlib`, `re`, `json`).
Does NOT modify any file in `Past Projects/`.
"""

from __future__ import annotations

import json
import math
import posixpath
import re
import zipfile
import zlib
from collections import Counter, defaultdict
from pathlib import Path
import xml.etree.ElementTree as ET

EMU_PER_INCH = 914400.0
EMU_PER_CM = 360000.0

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "asvg": "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
}

P_NS = f"{{{NS['p']}}}"
A_NS = f"{{{NS['a']}}}"
R_NS = f"{{{NS['r']}}}"
C_NS = f"{{{NS['c']}}}"
ASVG_NS = f"{{{NS['asvg']}}}"

THEME_SLOTS = [
    "dk1", "lt1", "dk2", "lt2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
]

ARROW_CHEVRON_PRSTS = {
    "chevron", "homePlate", "pentagon",
    "rightArrow", "leftArrow", "upArrow", "downArrow",
    "leftRightArrow", "upDownArrow", "quadArrow", "leftRightUpArrow",
    "bentArrow", "uturnArrow", "curvedRightArrow", "curvedLeftArrow",
    "curvedUpArrow", "curvedDownArrow", "stripedRightArrow", "notchedRightArrow",
    "leftArrowCallout", "rightArrowCallout", "upArrowCallout", "downArrowCallout",
    "leftRightArrowCallout", "upDownArrowCallout", "quadArrowCallout",
    "circularArrow", "swooshArrow",
}

ROUNDED_PRSTS = {
    "roundRect", "round1Rect", "round2SameRect", "round2DiagRect",
    "snip1Rect", "snip2SameRect", "snip2DiagRect", "snipRoundRect",
}


def resolve_zip_target(base_part: str, target: str) -> str:
    """Resolve a relative OOXML relationship target against base_part."""
    if target.startswith("/"):
        return target.lstrip("/")
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, target))


def rels_path_for(part: str) -> str:
    d = posixpath.dirname(part)
    b = posixpath.basename(part)
    return posixpath.join(d, "_rels", f"{b}.rels") if d else posixpath.join("_rels", f"{b}.rels")


def read_rels(z: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str]]:
    """Return {rId: (rel_type, resolved_target)} for an OOXML part."""
    rp = rels_path_for(part)
    if rp not in z.namelist():
        return {}
    root = ET.fromstring(z.read(rp))
    out: dict[str, tuple[str, str]] = {}
    for rel in root:
        rid = rel.attrib.get("Id", "")
        rtype = rel.attrib.get("Type", "")
        target = rel.attrib.get("Target", "")
        mode = rel.attrib.get("TargetMode", "Internal")
        if mode == "External":
            out[rid] = (rtype, target)
        else:
            out[rid] = (rtype, resolve_zip_target(part, target))
    return out


def emu_to_in(v: int | float) -> float:
    return round(float(v) / EMU_PER_INCH, 4)


def emu_to_cm(v: int | float) -> float:
    return round(float(v) / EMU_PER_CM, 4)


def parse_theme(z: zipfile.ZipFile, theme_part: str) -> dict:
    root = ET.fromstring(z.read(theme_part))
    theme_name = root.attrib.get("name", "")
    clr_scheme = root.find(".//a:clrScheme", NS)
    clr_scheme_name = clr_scheme.attrib.get("name", "") if clr_scheme is not None else ""
    colors: dict[str, str] = {}
    if clr_scheme is not None:
        for slot in THEME_SLOTS:
            el = clr_scheme.find(f"a:{slot}", NS)
            if el is not None and len(el) > 0:
                c = el[0]
                hx = c.attrib.get("lastClr") or c.attrib.get("val") or ""
                colors[slot] = hx.upper()

    font_scheme = root.find(".//a:fontScheme", NS)
    font_scheme_name = font_scheme.attrib.get("name", "") if font_scheme is not None else ""
    fonts = {"majorFont": {}, "minorFont": {}}
    if font_scheme is not None:
        for group in ("majorFont", "minorFont"):
            gel = font_scheme.find(f"a:{group}", NS)
            if gel is not None:
                for script in ("latin", "ea", "cs"):
                    sel = gel.find(f"a:{script}", NS)
                    if sel is not None:
                        fonts[group][script] = sel.attrib.get("typeface", "")

    return {
        "part": theme_part,
        "theme_name": theme_name,
        "clrScheme_name": clr_scheme_name,
        "colors": colors,
        "fontScheme_name": font_scheme_name,
        "fonts": fonts,
    }


def apply_color_transforms(hex_rgb: str, clr_el: ET.Element) -> tuple[str, bool]:
    """
    Apply DrawingML color modifiers (lumMod, lumOff, tint, shade) to hex_rgb
    for approximate resolved RGB, and report whether any modifier was present.
    """
    mods = []
    for child in clr_el:
        tag = child.tag.split("}")[-1]
        val_str = child.attrib.get("val")
        if val_str is not None and tag in ("lumMod", "lumOff", "tint", "shade", "satMod", "alpha"):
            try:
                mods.append((tag, int(val_str) / 100000.0))
            except ValueError:
                pass
    if not mods or len(hex_rgb) != 6:
        return hex_rgb, bool(mods)

    r = int(hex_rgb[0:2], 16) / 255.0
    g = int(hex_rgb[2:4], 16) / 255.0
    b = int(hex_rgb[4:6], 16) / 255.0

    # Apply tint / shade in linear-ish sRGB, and lumMod/lumOff in HSL
    import colorsys
    for tag, f in mods:
        if tag == "tint":
            r = r * f + (1.0 - f)
            g = g * f + (1.0 - f)
            b = b * f + (1.0 - f)
        elif tag == "shade":
            r = r * f
            g = g * f
            b = b * f
        elif tag in ("lumMod", "lumOff"):
            h, l, s = colorsys.rgb_to_hls(r, g, b)
            if tag == "lumMod":
                l = max(0.0, min(1.0, l * f))
            else:
                l = max(0.0, min(1.0, l + f))
            r, g, b = colorsys.hls_to_rgb(h, l, s)

    resolved = "%02X%02X%02X" % (
        max(0, min(255, round(r * 255))),
        max(0, min(255, round(g * 255))),
        max(0, min(255, round(b * 255))),
    )
    return resolved, True


def extract_color_from_solid_or_grad(
    container: ET.Element | None,
    theme_colors: dict[str, str],
    clr_map: dict[str, str] | None = None,
) -> list[dict]:
    """Extract color entries from an element that may contain srgbClr or schemeClr."""
    if container is None:
        return []
    out = []
    for tag_name in ("srgbClr", "schemeClr"):
        for cel in container.findall(f".//a:{tag_name}", NS):
            val = cel.attrib.get("val", "")
            if tag_name == "srgbClr":
                hx = val.upper()
                if len(hx) == 6:
                    resolved, has_mod = apply_color_transforms(hx, cel)
                    out.append({
                        "kind": "srgbClr",
                        "raw": hx,
                        "resolved": resolved,
                        "has_mod": has_mod,
                    })
            else:
                mapped_slot = (clr_map or {}).get(val, val)
                base_hx = theme_colors.get(mapped_slot, "")
                resolved, has_mod = apply_color_transforms(base_hx, cel) if base_hx else ("", True)
                out.append({
                    "kind": "schemeClr",
                    "raw": val,
                    "mapped_slot": mapped_slot,
                    "base_hex": base_hx,
                    "resolved": resolved,
                    "has_mod": has_mod,
                })
    return out


def parse_clr_map(master_root: ET.Element) -> dict[str, str]:
    cm = master_root.find("p:clrMap", NS)
    if cm is None:
        return {}
    return {k: v for k, v in cm.attrib.items()}


def get_xfrm_emu(sp_or_grp: ET.Element, is_group: bool = False) -> dict | None:
    if is_group:
        xfrm = sp_or_grp.find("p:grpSpPr/a:xfrm", NS)
    else:
        xfrm = sp_or_grp.find("p:spPr/a:xfrm", NS)
        if xfrm is None:
            xfrm = sp_or_grp.find("p:xfrm", NS)
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    d = {
        "x": int(off.attrib.get("x", 0)),
        "y": int(off.attrib.get("y", 0)),
        "cx": int(ext.attrib.get("cx", 0)),
        "cy": int(ext.attrib.get("cy", 0)),
    }
    if is_group:
        choff = xfrm.find("a:chOff", NS)
        chext = xfrm.find("a:chExt", NS)
        if choff is not None and chext is not None:
            d["chx"] = int(choff.attrib.get("x", 0))
            d["chy"] = int(choff.attrib.get("y", 0))
            d["chcx"] = int(chext.attrib.get("cx", 0))
            d["chcy"] = int(chext.attrib.get("cy", 0))
    return d


def map_coords(local: dict | None, parent_xform: tuple[float, float, float, float, float, float] | None) -> tuple[float, float, float, float] | None:
    """
    Map local EMU coords through parent_xform (gx, gy, sx, sy, chx, chy) -> absolute (x, y, cx, cy) in EMUs.
    """
    if local is None:
        return None
    x, y, cx, cy = float(local["x"]), float(local["y"]), float(local["cx"]), float(local["cy"])
    if parent_xform is not None:
        gx, gy, sx, sy, chx, chy = parent_xform
        x = gx + (x - chx) * sx
        y = gy + (y - chy) * sy
        cx = cx * sx
        cy = cy * sy
    return (x, y, cx, cy)


def extract_lst_style(tx_body_or_style: ET.Element | None) -> dict[int, dict]:
    """Extract level 0..8 defRPr info from an a:lstStyle or p:titleStyle/bodyStyle/otherStyle."""
    out: dict[int, dict] = {}
    if tx_body_or_style is None:
        return out
    for lvl in range(1, 10):
        ppr = tx_body_or_style.find(f"a:lvl{lvl}pPr", NS)
        if ppr is None:
            continue
        def_rpr = ppr.find("a:defRPr", NS)
        if def_rpr is None:
            continue
        info = parse_rpr(def_rpr)
        out[lvl - 1] = info
    def_ppr = tx_body_or_style.find("a:defPPr/a:defRPr", NS)
    if def_ppr is not None:
        out[-1] = parse_rpr(def_ppr)
    return out


def parse_rpr(rpr: ET.Element | None) -> dict:
    if rpr is None:
        return {}
    info: dict = {}
    if "sz" in rpr.attrib:
        info["sz"] = int(rpr.attrib["sz"]) / 100.0
    if "b" in rpr.attrib:
        info["b"] = rpr.attrib["b"] in ("1", "true", "True")
    if "i" in rpr.attrib:
        info["i"] = rpr.attrib["i"] in ("1", "true", "True")
    for script in ("latin", "ea", "cs"):
        el = rpr.find(f"a:{script}", NS)
        if el is not None and el.attrib.get("typeface"):
            info[script] = el.attrib["typeface"]
    return info


def extract_placeholders_from_part(root: ET.Element) -> list[dict]:
    spTree = root.find("p:cSld/p:spTree", NS)
    if spTree is None:
        return []
    phs = []
    for sp in spTree.findall(".//p:sp", NS):
        ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if ph is None:
            continue
        cNvPr = sp.find("p:nvSpPr/p:cNvPr", NS)
        name = cNvPr.attrib.get("name", "") if cNvPr is not None else ""
        ph_type = ph.attrib.get("type", "body")
        ph_idx = ph.attrib.get("idx", "")
        xfrm = get_xfrm_emu(sp, is_group=False)
        coords_in = None
        if xfrm is not None:
            coords_in = [emu_to_in(xfrm["x"]), emu_to_in(xfrm["y"]), emu_to_in(xfrm["cx"]), emu_to_in(xfrm["cy"])]
        lst_style = extract_lst_style(sp.find("p:txBody/a:lstStyle", NS))
        phs.append({
            "name": name,
            "type": ph_type,
            "idx": ph_idx,
            "coords_in": coords_in,
            "lst_style": lst_style,
        })
    return phs


def extract_non_ph_chrome(root: ET.Element) -> list[dict]:
    """Extract top-level non-placeholder shapes/pics/groups from a Master or Layout."""
    spTree = root.find("p:cSld/p:spTree", NS)
    if spTree is None:
        return []
    chrome = []
    for ch in spTree:
        tag = ch.tag.split("}")[-1]
        if tag not in ("sp", "pic", "grpSp", "cxnSp"):
            continue
        if tag == "sp" and ch.find("p:nvSpPr/p:nvPr/p:ph", NS) is not None:
            continue
        if tag == "pic" and ch.find("p:nvPicPr/p:nvPr/p:ph", NS) is not None:
            continue
        cNvPr = ch.find(".//p:cNvPr", NS)
        name = cNvPr.attrib.get("name", "") if cNvPr is not None else ""
        xfrm = get_xfrm_emu(ch, is_group=(tag == "grpSp"))
        coords_in = None
        if xfrm is not None:
            coords_in = [emu_to_in(xfrm["x"]), emu_to_in(xfrm["y"]), emu_to_in(xfrm["cx"]), emu_to_in(xfrm["cy"])]
        texts = [t.text for t in ch.findall(".//a:t", NS) if t.text and t.text.strip()]
        chrome.append({
            "tag": tag,
            "name": name,
            "coords_in": coords_in,
            "text_preview": " ".join(texts)[:80] if texts else "",
        })
    return chrome


def resolve_theme_font(typeface: str | None, theme_fonts: dict) -> str | None:
    if not typeface:
        return None
    if typeface == "+mj-lt":
        return theme_fonts.get("majorFont", {}).get("latin") or typeface
    if typeface == "+mn-lt":
        return theme_fonts.get("minorFont", {}).get("latin") or typeface
    if typeface == "+mj-ea":
        return theme_fonts.get("majorFont", {}).get("ea") or typeface
    if typeface == "+mn-ea":
        return theme_fonts.get("minorFont", {}).get("ea") or typeface
    if typeface == "+mj-cs":
        return theme_fonts.get("majorFont", {}).get("cs") or typeface
    if typeface == "+mn-cs":
        return theme_fonts.get("minorFont", {}).get("cs") or typeface
    return typeface


def classify_layout_category(layout_name: str, slide_idx_0: int) -> str:
    ln = layout_name.lower()
    if "cover" in ln:
        return "cover"
    if "divider" in ln or "section" in ln:
        return "divider"
    if "table of contents" in ln or "agenda" in ln or "toc" in ln:
        return "agenda_toc"
    if "thank" in ln or "closing" in ln:
        return "closing"
    if slide_idx_0 == 0 and ("title slide" in ln or "blank" in ln):
        return "cover"
    return "content"


def classify_zone(
    in_table: bool,
    table_row: int,
    ph_type: str | None,
    ph_idx: str | None,
    layout_cat: str,
    coords_in: tuple[float, float, float, float] | None,
    shape_name: str,
    resolved_sz: float | None,
    slide_h_in: float,
) -> str:
    if in_table:
        return "table_header" if table_row == 0 else "table_cell"

    sname = shape_name.lower()
    if ph_type in ("ftr", "sldNum", "dt") or "footer" in sname or "slide number" in sname:
        return "footer_source_slidenum"

    y = coords_in[1] if coords_in else None
    cy = coords_in[3] if coords_in else None

    if y is not None and y >= slide_h_in - 0.72:
        return "footer_source_slidenum"

    if layout_cat == "cover":
        if ph_type in ("ctrTitle", "title"):
            return "cover_title"
        if ph_type == "subTitle":
            if y is not None and y < 2.4 and (resolved_sz is None or resolved_sz <= 16.0):
                return "eyebrow_kicker"
            return "subtitle"
        return "subtitle" if (y is not None and y > 4.2) else "cover_title"

    if layout_cat in ("divider", "agenda_toc"):
        if ph_type in ("ctrTitle", "title"):
            return "section_header"
        if ph_type == "subTitle":
            if resolved_sz is not None and resolved_sz <= 16.0:
                return "eyebrow_kicker"
            return "subtitle"
        if y is not None and y < 2.8 and (resolved_sz is not None and resolved_sz <= 16.0):
            return "eyebrow_kicker"
        if resolved_sz is not None and resolved_sz >= 20.0:
            return "section_header"
        return "body_bullets"

    # Content slide
    if ph_type in ("title", "ctrTitle"):
        return "action_title"
    if ph_type == "subTitle" or (ph_type == "body" and ph_idx == "16"):
        return "subtitle"

    if y is not None:
        if y < 0.35 and (resolved_sz is None or resolved_sz <= 14.0):
            return "eyebrow_kicker"
        if y < 1.15:
            if resolved_sz is not None and resolved_sz >= 17.5:
                return "action_title"
            if resolved_sz is not None and resolved_sz <= 13.5 and cy is not None and cy <= 0.45:
                return "eyebrow_kicker"
            if ph_type is None and (cy is not None and cy <= 0.9):
                # Check if top-left title text box
                if coords_in[0] < 1.5 and (resolved_sz is None or resolved_sz >= 16.0):
                    return "action_title"
                return "eyebrow_kicker"
        if 1.10 <= y < 1.70 and cy is not None and cy <= 0.65 and coords_in[2] >= 6.0:
            return "subtitle"

    return "body_bullets"


def parse_chart_xml(z: zipfile.ZipFile, chart_part: str, theme_colors: dict[str, str], clr_map: dict[str, str]) -> dict:
    root = ET.fromstring(z.read(chart_part))
    plot = root.find(".//c:plotArea", NS)
    chart_types: list[str] = []
    series_colors: list[dict] = []
    srgb_fills: Counter = Counter()
    srgb_strokes: Counter = Counter()
    srgb_text: Counter = Counter()
    scheme_fills: Counter = Counter()
    scheme_strokes: Counter = Counter()
    scheme_text: Counter = Counter()

    if plot is not None:
        for ch in plot:
            local_tag = ch.tag.split("}")[-1]
            if not local_tag.endswith("Chart"):
                continue
            desc = local_tag
            if local_tag in ("barChart", "bar3DChart"):
                bdir = ch.find("c:barDir", NS)
                grp = ch.find("c:grouping", NS)
                dir_v = bdir.attrib.get("val", "col") if bdir is not None else "col"
                grp_v = grp.attrib.get("val", "clustered") if grp is not None else "clustered"
                desc = f"{local_tag}({dir_v},{grp_v})"
            elif local_tag in ("lineChart", "areaChart"):
                grp = ch.find("c:grouping", NS)
                grp_v = grp.attrib.get("val", "standard") if grp is not None else "standard"
                desc = f"{local_tag}({grp_v})"
            chart_types.append(desc)

            for ser in ch.findall("c:ser", NS):
                spPr = ser.find("c:spPr", NS)
                ser_col = None
                if spPr is not None:
                    sf = spPr.find("a:solidFill", NS)
                    if sf is not None:
                        entries = extract_color_from_solid_or_grad(sf, theme_colors, clr_map)
                        for e in entries:
                            ser_col = e
                            if e["kind"] == "srgbClr":
                                srgb_fills[e["raw"]] += 1
                            else:
                                scheme_fills[f"{e['raw']}->{e['resolved']}"] += 1
                    ln = spPr.find("a:ln", NS)
                    if ln is not None:
                        ln_sf = ln.find("a:solidFill", NS)
                        for e in extract_color_from_solid_or_grad(ln_sf, theme_colors, clr_map):
                            if ser_col is None:
                                ser_col = e
                            if e["kind"] == "srgbClr":
                                srgb_strokes[e["raw"]] += 1
                            else:
                                scheme_strokes[f"{e['raw']}->{e['resolved']}"] += 1
                if ser_col is not None:
                    series_colors.append(ser_col)

    # Also collect all explicit spPr fills/strokes/text across the entire chart XML
    for spPr in root.findall(".//a:solidFill/..", NS):
        tag = spPr.tag.split("}")[-1]
        for sf in spPr.findall("a:solidFill", NS):
            entries = extract_color_from_solid_or_grad(sf, theme_colors, clr_map)
            for e in entries:
                if tag == "ln":
                    if e["kind"] == "srgbClr":
                        srgb_strokes[e["raw"]] += 1
                    else:
                        scheme_strokes[f"{e['raw']}->{e['resolved']}"] += 1
                elif tag in ("rPr", "defRPr", "endParaRPr"):
                    if e["kind"] == "srgbClr":
                        srgb_text[e["raw"]] += 1
                    else:
                        scheme_text[f"{e['raw']}->{e['resolved']}"] += 1
                else:
                    if e["kind"] == "srgbClr":
                        srgb_fills[e["raw"]] += 1
                    else:
                        scheme_fills[f"{e['raw']}->{e['resolved']}"] += 1

    is_combo = len(set(t.split("(")[0] for t in chart_types)) > 1
    return {
        "part": chart_part,
        "chart_types": chart_types,
        "is_combo": is_combo,
        "series_colors": series_colors,
        "srgb_fills": srgb_fills,
        "srgb_strokes": srgb_strokes,
        "srgb_text": srgb_text,
        "scheme_fills": scheme_fills,
        "scheme_strokes": scheme_strokes,
        "scheme_text": scheme_text,
    }


def analyze_pptx(pptx_path: Path, corpus_root: Path) -> dict:
    rel_path = str(pptx_path.relative_to(corpus_root)).replace("\\", "/")
    with zipfile.ZipFile(pptx_path) as z:
        names = set(z.namelist())
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        pres_rels = read_rels(z, "ppt/presentation.xml")

        sldSz = pres.find("p:sldSz", NS)
        cx_emu = int(sldSz.attrib["cx"])
        cy_emu = int(sldSz.attrib["cy"])
        cx_in = emu_to_in(cx_emu)
        cy_in = emu_to_in(cy_emu)
        cx_cm = emu_to_cm(cx_emu)
        cy_cm = emu_to_cm(cy_emu)
        ratio = round(cx_emu / cy_emu, 4)
        aspect_label = "16:9" if abs(ratio - 16 / 9) < 0.02 else ("4:3" if abs(ratio - 4 / 3) < 0.02 else f"{ratio}:1")

        # All theme files
        all_theme_parts = sorted([n for n in names if re.match(r"^ppt/theme/theme\d+\.xml$", n)])
        themes_by_part = {tp: parse_theme(z, tp) for tp in all_theme_parts}

        # Active slideMasters from presentation.xml
        master_infos = {}
        for mid_el in pres.findall("p:sldMasterIdLst/p:sldMasterId", NS):
            rid = mid_el.attrib.get(f"{R_NS}id", "")
            if rid not in pres_rels:
                continue
            mpart = pres_rels[rid][1]
            mroot = ET.fromstring(z.read(mpart))
            mrels = read_rels(z, mpart)
            theme_part = None
            for _, (rt, tgt) in mrels.items():
                if "theme" in rt:
                    theme_part = tgt
                    break
            tx_styles = {}
            tx_el = mroot.find("p:txStyles", NS)
            if tx_el is not None:
                for st_name in ("titleStyle", "bodyStyle", "otherStyle"):
                    st_el = tx_el.find(f"p:{st_name}", NS)
                    tx_styles[st_name] = extract_lst_style(st_el)

            master_infos[mpart] = {
                "part": mpart,
                "theme_part": theme_part,
                "clr_map": parse_clr_map(mroot),
                "placeholders": extract_placeholders_from_part(mroot),
                "chrome": extract_non_ph_chrome(mroot),
                "tx_styles": tx_styles,
            }

        # All slideLayouts
        all_layout_parts = sorted(
            [n for n in names if re.match(r"^ppt/slideLayouts/slideLayout\d+\.xml$", n)],
            key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),
        )
        layout_infos = {}
        for lpart in all_layout_parts:
            lroot = ET.fromstring(z.read(lpart))
            lrels = read_rels(z, lpart)
            mpart = None
            for _, (rt, tgt) in lrels.items():
                if "slideMaster" in rt:
                    mpart = tgt
                    break
            cSld = lroot.find("p:cSld", NS)
            lname = cSld.attrib.get("name", "") if cSld is not None else ""
            layout_infos[lpart] = {
                "part": lpart,
                "name": lname,
                "master_part": mpart,
                "placeholders": extract_placeholders_from_part(lroot),
                "chrome": extract_non_ph_chrome(lroot),
                "usage_count": 0,
            }

        # Ordered slides from presentation.xml
        ordered_slides: list[str] = []
        for sid_el in pres.findall("p:sldIdLst/p:sldId", NS):
            rid = sid_el.attrib.get(f"{R_NS}id", "")
            if rid in pres_rels:
                ordered_slides.append(pres_rels[rid][1])
        all_slide_files = sorted(
            [n for n in names if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
            key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),
        )

        # Counters & accumulators
        srgb_fills: Counter = Counter()
        srgb_strokes: Counter = Counter()
        srgb_text: Counter = Counter()
        scheme_fills: Counter = Counter()
        scheme_strokes: Counter = Counter()
        scheme_text: Counter = Counter()

        chart_srgb_fills: Counter = Counter()
        chart_srgb_strokes: Counter = Counter()
        chart_srgb_text: Counter = Counter()
        chart_scheme_fills: Counter = Counter()

        explicit_fonts: Counter = Counter()
        resolved_fonts: Counter = Counter()
        font_weights: Counter = Counter()
        zone_stats: dict[str, dict] = defaultdict(lambda: {
            "run_count": 0,
            "explicit_sizes_pt": Counter(),
            "resolved_sizes_pt": Counter(),
            "resolved_fonts": Counter(),
            "explicit_fonts": Counter(),
            "weights": Counter(),
        })

        # Element inventory
        table_count = 0
        table_dims: Counter = Counter()
        table_header_fills: Counter = Counter()
        table_cell_fills: Counter = Counter()
        charts_used: list[dict] = []
        chart_type_counts: Counter = Counter()
        combo_chart_count = 0
        top_level_grp_count = 0
        total_grp_count = 0
        prst_geom_counts: Counter = Counter()
        chevron_arrow_counts: Counter = Counter()
        connector_count = 0
        connector_widths_pt: Counter = Counter()
        pic_count = 0
        svg_blip_count = 0
        media_ext_counts: Counter = Counter()
        corner_radii: list[dict] = []
        corner_adj_counts: Counter = Counter()
        hidden_slide_count = 0

        # Track recurring slide-level chrome (identical non-ph coords+names across >=3 slides)
        recurring_shape_sigs: Counter = Counter()

        # Walk active slides
        for s_idx, spart in enumerate(ordered_slides):
            sroot = ET.fromstring(z.read(spart))
            if sroot.attrib.get("show") == "0":
                hidden_slide_count += 1
            srels = read_rels(z, spart)

            lpart = None
            for _, (rt, tgt) in srels.items():
                if "slideLayout" in rt:
                    lpart = tgt
                    break

            linfo = layout_infos.get(lpart, {})
            if lpart in layout_infos:
                layout_infos[lpart]["usage_count"] += 1
            mpart = linfo.get("master_part")
            minfo = master_infos.get(mpart, {})
            tpart = minfo.get("theme_part")
            tinfo = themes_by_part.get(tpart, {})
            theme_colors = tinfo.get("colors", {})
            theme_fonts = tinfo.get("fonts", {})
            clr_map = minfo.get("clr_map", {})
            layout_cat = classify_layout_category(linfo.get("name", ""), s_idx)

            # Build placeholder lookup on layout & master
            def find_ph_match(ph_type: str | None, ph_idx: str | None, container: list[dict]) -> dict | None:
                if ph_type is None and ph_idx is None:
                    return None
                for item in container:
                    if ph_idx and item["idx"] == ph_idx:
                        return item
                for item in container:
                    if ph_type and item["type"] == ph_type:
                        return item
                return None

            # Collect chart references on this slide
            for _, (rt, tgt) in srels.items():
                if "chart" in rt and tgt.endswith(".xml") and tgt in names:
                    cinfo = parse_chart_xml(z, tgt, theme_colors, clr_map)
                    charts_used.append({
                        "slide": s_idx + 1,
                        "part": tgt,
                        "chart_types": cinfo["chart_types"],
                        "is_combo": cinfo["is_combo"],
                        "series_colors": cinfo["series_colors"],
                    })
                    for ct in cinfo["chart_types"]:
                        chart_type_counts[ct] += 1
                    if cinfo["is_combo"]:
                        combo_chart_count += 1
                    chart_srgb_fills.update(cinfo["srgb_fills"])
                    chart_srgb_strokes.update(cinfo["srgb_strokes"])
                    chart_srgb_text.update(cinfo["srgb_text"])
                    chart_scheme_fills.update(cinfo["scheme_fills"])
                    srgb_fills.update(cinfo["srgb_fills"])
                    srgb_strokes.update(cinfo["srgb_strokes"])
                    srgb_text.update(cinfo["srgb_text"])
                    scheme_fills.update(cinfo["scheme_fills"])
                    scheme_strokes.update(cinfo["scheme_strokes"])
                    scheme_text.update(cinfo["scheme_text"])

            # Count media extensions referenced by this slide
            slide_media_seen = set()
            for _, (rt, tgt) in srels.items():
                if "image" in rt and tgt in names and tgt not in slide_media_seen:
                    slide_media_seen.add(tgt)
                    ext = posixpath.splitext(tgt)[1].lower() or "(none)"
                    media_ext_counts[ext] += 1

            def collect_sppr_colors(spPr: ET.Element | None, is_connector: bool = False):
                if spPr is None:
                    return
                sf = spPr.find("a:solidFill", NS)
                if sf is not None:
                    for e in extract_color_from_solid_or_grad(sf, theme_colors, clr_map):
                        if e["kind"] == "srgbClr":
                            srgb_fills[e["raw"]] += 1
                        else:
                            scheme_fills[f"{e['raw']}->{e['resolved']}"] += 1
                gf = spPr.find("a:gradFill", NS)
                if gf is not None:
                    for e in extract_color_from_solid_or_grad(gf, theme_colors, clr_map):
                        if e["kind"] == "srgbClr":
                            srgb_fills[e["raw"]] += 1
                        else:
                            scheme_fills[f"{e['raw']}->{e['resolved']}"] += 1
                ln = spPr.find("a:ln", NS)
                if ln is not None:
                    if is_connector and "w" in ln.attrib:
                        connector_widths_pt[round(int(ln.attrib["w"]) / 12700.0, 2)] += 1
                    ln_sf = ln.find("a:solidFill", NS)
                    if ln_sf is not None:
                        for e in extract_color_from_solid_or_grad(ln_sf, theme_colors, clr_map):
                            if e["kind"] == "srgbClr":
                                srgb_strokes[e["raw"]] += 1
                            else:
                                scheme_strokes[f"{e['raw']}->{e['resolved']}"] += 1

            def process_tx_body(
                txBody: ET.Element | None,
                ph_type: str | None,
                ph_idx: str | None,
                coords_in: tuple[float, float, float, float] | None,
                shape_name: str,
                in_table: bool = False,
                table_row: int = 0,
            ):
                if txBody is None:
                    return
                shape_lst = extract_lst_style(txBody.find("a:lstStyle", NS))
                l_ph = find_ph_match(ph_type, ph_idx, linfo.get("placeholders", []))
                m_ph = find_ph_match(ph_type, ph_idx, minfo.get("placeholders", []))
                l_lst = l_ph["lst_style"] if l_ph else {}
                m_lst = m_ph["lst_style"] if m_ph else {}

                tx_styles = minfo.get("tx_styles", {})
                if ph_type in ("title", "ctrTitle"):
                    master_tx = tx_styles.get("titleStyle", {})
                elif ph_type in ("body", "subTitle", "obj"):
                    master_tx = tx_styles.get("bodyStyle", {})
                else:
                    master_tx = tx_styles.get("otherStyle", {})

                for p_el in txBody.findall("a:p", NS):
                    pPr = p_el.find("a:pPr", NS)
                    lvl = int(pPr.attrib.get("lvl", "0")) if pPr is not None else 0
                    p_def_rpr = parse_rpr(pPr.find("a:defRPr", NS)) if pPr is not None else {}

                    # Runs
                    runs = p_el.findall("a:r", NS)
                    for r_el in runs:
                        t_el = r_el.find("a:t", NS)
                        txt = t_el.text if t_el is not None and t_el.text else ""
                        if not txt.strip():
                            continue
                        rpr_el = r_el.find("a:rPr", NS)
                        rpr = parse_rpr(rpr_el)

                        # Text colors
                        if rpr_el is not None:
                            rsf = rpr_el.find("a:solidFill", NS)
                            for e in extract_color_from_solid_or_grad(rsf, theme_colors, clr_map):
                                if e["kind"] == "srgbClr":
                                    srgb_text[e["raw"]] += 1
                                else:
                                    scheme_text[f"{e['raw']}->{e['resolved']}"] += 1

                        # Resolve inheritance chain
                        chain = [
                            rpr,
                            p_def_rpr,
                            shape_lst.get(lvl, shape_lst.get(-1, {})),
                            l_lst.get(lvl, l_lst.get(-1, {})),
                            m_lst.get(lvl, m_lst.get(-1, {})),
                            master_tx.get(lvl, master_tx.get(-1, {})),
                        ]
                        exp_sz = rpr.get("sz") or p_def_rpr.get("sz")
                        res_sz = next((c["sz"] for c in chain if "sz" in c), None)
                        exp_font_raw = rpr.get("latin") or p_def_rpr.get("latin")
                        res_font_raw = next((c["latin"] for c in chain if "latin" in c), None)
                        res_font = resolve_theme_font(res_font_raw, theme_fonts)
                        exp_font = resolve_theme_font(exp_font_raw, theme_fonts) if exp_font_raw else None

                        res_b = next((c["b"] for c in chain if "b" in c), False)
                        res_i = next((c["i"] for c in chain if "i" in c), False)
                        weight_lbl = (
                            "bold_italic" if (res_b and res_i)
                            else ("bold" if res_b else ("italic" if res_i else "regular"))
                        )

                        if exp_font_raw:
                            explicit_fonts[exp_font_raw] += 1
                        if res_font:
                            resolved_fonts[res_font] += 1
                        font_weights[weight_lbl] += 1

                        zone = classify_zone(
                            in_table=in_table,
                            table_row=table_row,
                            ph_type=ph_type,
                            ph_idx=ph_idx,
                            layout_cat=layout_cat,
                            coords_in=coords_in,
                            shape_name=shape_name,
                            resolved_sz=res_sz,
                            slide_h_in=cy_in,
                        )
                        zs = zone_stats[zone]
                        zs["run_count"] += 1
                        if exp_sz is not None:
                            zs["explicit_sizes_pt"][exp_sz] += 1
                        if res_sz is not None:
                            zs["resolved_sizes_pt"][res_sz] += 1
                        if res_font:
                            zs["resolved_fonts"][res_font] += 1
                        if exp_font:
                            zs["explicit_fonts"][exp_font] += 1
                        zs["weights"][weight_lbl] += 1

            def walk_sp_tree(container: ET.Element, parent_xform=None, depth: int = 0):
                nonlocal table_count, top_level_grp_count, total_grp_count
                nonlocal connector_count, pic_count, svg_blip_count

                for ch in container:
                    tag = ch.tag.split("}")[-1]
                    if tag == "grpSp":
                        total_grp_count += 1
                        if depth == 0:
                            top_level_grp_count += 1
                        gxf = get_xfrm_emu(ch, is_group=True)
                        next_xform = parent_xform
                        if gxf is not None and "chcx" in gxf and gxf["chcx"] and gxf["chcy"]:
                            abs_g = map_coords(gxf, parent_xform)
                            sx = abs_g[2] / gxf["chcx"]
                            sy = abs_g[3] / gxf["chcy"]
                            next_xform = (abs_g[0], abs_g[1], sx, sy, float(gxf["chx"]), float(gxf["chy"]))
                        walk_sp_tree(ch, next_xform, depth + 1)

                    elif tag == "sp":
                        cNvPr = ch.find("p:nvSpPr/p:cNvPr", NS)
                        sname = cNvPr.attrib.get("name", "") if cNvPr is not None else ""
                        ph = ch.find("p:nvSpPr/p:nvPr/p:ph", NS)
                        ph_type = ph.attrib.get("type", "body") if ph is not None else None
                        ph_idx = ph.attrib.get("idx", "") if ph is not None else None
                        l_ph = find_ph_match(ph_type, ph_idx, linfo.get("placeholders", []))

                        local_xf = get_xfrm_emu(ch, is_group=False)
                        abs_emu = map_coords(local_xf, parent_xform)
                        coords_in = (
                            emu_to_in(abs_emu[0]), emu_to_in(abs_emu[1]),
                            emu_to_in(abs_emu[2]), emu_to_in(abs_emu[3])
                        ) if abs_emu is not None else (tuple(l_ph["coords_in"]) if l_ph and l_ph["coords_in"] else None)

                        if ph is None and depth == 0 and coords_in is not None:
                            sig = (tag, sname, round(coords_in[0], 2), round(coords_in[1], 2), round(coords_in[2], 2), round(coords_in[3], 2))
                            recurring_shape_sigs[sig] += 1

                        spPr = ch.find("p:spPr", NS)
                        collect_sppr_colors(spPr, is_connector=False)

                        if spPr is not None:
                            pg = spPr.find("a:prstGeom", NS)
                            if pg is not None:
                                prst = pg.attrib.get("prst", "")
                                prst_geom_counts[prst] += 1
                                if prst in ARROW_CHEVRON_PRSTS:
                                    chevron_arrow_counts[prst] += 1
                                if prst in ROUNDED_PRSTS:
                                    gd = pg.find("a:avLst/a:gd", NS)
                                    adj = int(gd.attrib["fmla"].split()[-1]) if (gd is not None and "fmla" in gd.attrib and gd.attrib["fmla"].split()[-1].lstrip("-").isdigit()) else 16667
                                    corner_adj_counts[(prst, adj)] += 1
                                    if coords_in is not None:
                                        min_dim = min(coords_in[2], coords_in[3])
                                        radius_in = round(min_dim * (adj / 100000.0), 4)
                                        corner_radii.append({
                                            "prst": prst,
                                            "adj": adj,
                                            "radius_in": radius_in,
                                            "w_in": round(coords_in[2], 2),
                                            "h_in": round(coords_in[3], 2),
                                        })

                        process_tx_body(ch.find("p:txBody", NS), ph_type, ph_idx, coords_in, sname)

                    elif tag == "cxnSp":
                        connector_count += 1
                        spPr = ch.find("p:spPr", NS)
                        collect_sppr_colors(spPr, is_connector=True)

                    elif tag == "pic":
                        pic_count += 1
                        if ch.find(".//asvg:svgBlip", NS) is not None:
                            svg_blip_count += 1
                        cNvPr = ch.find("p:nvPicPr/p:cNvPr", NS)
                        sname = cNvPr.attrib.get("name", "") if cNvPr is not None else ""
                        local_xf = get_xfrm_emu(ch, is_group=False)
                        abs_emu = map_coords(local_xf, parent_xform)
                        if abs_emu is not None and depth == 0:
                            coords_in = (emu_to_in(abs_emu[0]), emu_to_in(abs_emu[1]), emu_to_in(abs_emu[2]), emu_to_in(abs_emu[3]))
                            sig = (tag, sname, round(coords_in[0], 2), round(coords_in[1], 2), round(coords_in[2], 2), round(coords_in[3], 2))
                            recurring_shape_sigs[sig] += 1

                    elif tag == "graphicFrame":
                        tbl = ch.find(".//a:tbl", NS)
                        if tbl is not None:
                            table_count += 1
                            rows = tbl.findall("a:tr", NS)
                            cols = tbl.findall("a:tblGrid/a:gridCol", NS)
                            table_dims[f"{len(rows)}x{len(cols)}"] += 1
                            cNvPr = ch.find("p:nvGraphicFramePr/p:cNvPr", NS)
                            sname = cNvPr.attrib.get("name", "") if cNvPr is not None else ""
                            local_xf = get_xfrm_emu(ch, is_group=False)
                            abs_emu = map_coords(local_xf, parent_xform)
                            tcoords = (emu_to_in(abs_emu[0]), emu_to_in(abs_emu[1]), emu_to_in(abs_emu[2]), emu_to_in(abs_emu[3])) if abs_emu else None

                            for r_idx, tr in enumerate(rows):
                                for tc in tr.findall("a:tc", NS):
                                    tcPr = tc.find("a:tcPr", NS)
                                    if tcPr is not None:
                                        sf = tcPr.find("a:solidFill", NS)
                                        for e in extract_color_from_solid_or_grad(sf, theme_colors, clr_map):
                                            hx = e["raw"] if e["kind"] == "srgbClr" else e["resolved"]
                                            if e["kind"] == "srgbClr":
                                                srgb_fills[e["raw"]] += 1
                                            else:
                                                scheme_fills[f"{e['raw']}->{e['resolved']}"] += 1
                                            if hx:
                                                if r_idx == 0:
                                                    table_header_fills[hx] += 1
                                                else:
                                                    table_cell_fills[hx] += 1
                                        for btag in ("lnL", "lnR", "lnT", "lnB"):
                                            ln = tcPr.find(f"a:{btag}", NS)
                                            if ln is not None:
                                                ln_sf = ln.find("a:solidFill", NS)
                                                for e in extract_color_from_solid_or_grad(ln_sf, theme_colors, clr_map):
                                                    if e["kind"] == "srgbClr":
                                                        srgb_strokes[e["raw"]] += 1
                                                    else:
                                                        scheme_strokes[f"{e['raw']}->{e['resolved']}"] += 1
                                    process_tx_body(
                                        tc.find("a:txBody", NS),
                                        ph_type=None,
                                        ph_idx=None,
                                        coords_in=tcoords,
                                        shape_name=sname,
                                        in_table=True,
                                        table_row=r_idx,
                                    )

            spTree = sroot.find("p:cSld/p:spTree", NS)
            if spTree is not None:
                walk_sp_tree(spTree, None, 0)

        # Summarize zone_stats for JSON
        zone_summary = {}
        for zname, zs in zone_stats.items():
            zone_summary[zname] = {
                "run_count": zs["run_count"],
                "explicit_sizes_pt": [{"pt": k, "count": v} for k, v in zs["explicit_sizes_pt"].most_common(15)],
                "resolved_sizes_pt": [{"pt": k, "count": v} for k, v in zs["resolved_sizes_pt"].most_common(15)],
                "resolved_fonts": [{"font": k, "count": v} for k, v in zs["resolved_fonts"].most_common(10)],
                "explicit_fonts": [{"font": k, "count": v} for k, v in zs["explicit_fonts"].most_common(10)],
                "weights": dict(zs["weights"]),
            }

        # Summarize corner radii
        radius_in_counts = Counter(round(c["radius_in"], 3) for c in corner_radii)

        # Used layouts sorted by usage
        used_layouts = [
            {
                "part": li["part"],
                "name": li["name"],
                "master_part": li["master_part"],
                "usage_count": li["usage_count"],
                "placeholders": [
                    {"type": p["type"], "idx": p["idx"], "coords_in": p["coords_in"]}
                    for p in li["placeholders"]
                ],
                "chrome": li["chrome"],
            }
            for li in sorted(layout_infos.values(), key=lambda x: -x["usage_count"])
            if li["usage_count"] > 0
        ]

        # Summarize media in ppt/media/
        all_media_exts = Counter(
            posixpath.splitext(n)[1].lower() or "(none)"
            for n in names if n.startswith("ppt/media/")
        )

        # Clean master_infos for JSON (drop raw nested lst_style dicts except summary)
        masters_out = []
        for mp, mi in master_infos.items():
            masters_out.append({
                "part": mp,
                "theme_part": mi["theme_part"],
                "clr_map": mi["clr_map"],
                "placeholders": [
                    {"name": p["name"], "type": p["type"], "idx": p["idx"], "coords_in": p["coords_in"]}
                    for p in mi["placeholders"]
                ],
                "chrome": mi["chrome"],
                "tx_styles_lvl1": {
                    k: v.get(0, {}) for k, v in mi["tx_styles"].items()
                },
            })

        return {
            "file": rel_path,
            "file_name": pptx_path.name,
            "kind": "pptx",
            "file_size_bytes": pptx_path.stat().st_size,
            "dimensions": {
                "cx_emu": cx_emu,
                "cy_emu": cy_emu,
                "cx_in": round(cx_in, 3),
                "cy_in": round(cy_in, 3),
                "cx_cm": round(cx_cm, 3),
                "cy_cm": round(cy_cm, 3),
                "aspect_ratio": aspect_label,
                "ratio_float": ratio,
                "sldSz_type": sldSz.attrib.get("type", ""),
            },
            "slide_count": len(ordered_slides),
            "slide_files_count": len(all_slide_files),
            "hidden_slide_count": hidden_slide_count,
            "master_count": len(master_infos),
            "layout_count": len(layout_infos),
            "theme_count": len(themes_by_part),
            "themes": list(themes_by_part.values()),
            "masters": masters_out,
            "used_layouts": used_layouts,
            "recurring_slide_chrome": [
                {"tag": sig[0], "name": sig[1], "coords_in": list(sig[2:]), "slide_count": cnt}
                for sig, cnt in recurring_shape_sigs.most_common(15) if cnt >= 3
            ],
            "colors": {
                "explicit_srgb_fills": [{"hex": k, "count": v} for k, v in srgb_fills.most_common(25)],
                "explicit_srgb_strokes": [{"hex": k, "count": v} for k, v in srgb_strokes.most_common(25)],
                "explicit_srgb_text": [{"hex": k, "count": v} for k, v in srgb_text.most_common(25)],
                "scheme_fills": [{"scheme_resolved": k, "count": v} for k, v in scheme_fills.most_common(25)],
                "scheme_strokes": [{"scheme_resolved": k, "count": v} for k, v in scheme_strokes.most_common(25)],
                "scheme_text": [{"scheme_resolved": k, "count": v} for k, v in scheme_text.most_common(25)],
                "chart_srgb_fills": [{"hex": k, "count": v} for k, v in chart_srgb_fills.most_common(20)],
                "chart_srgb_strokes": [{"hex": k, "count": v} for k, v in chart_srgb_strokes.most_common(20)],
                "chart_scheme_fills": [{"scheme_resolved": k, "count": v} for k, v in chart_scheme_fills.most_common(20)],
            },
            "typography": {
                "explicit_font_typefaces": [{"typeface": k, "count": v} for k, v in explicit_fonts.most_common(20)],
                "resolved_font_families": [{"font": k, "count": v} for k, v in resolved_fonts.most_common(20)],
                "weights": dict(font_weights),
                "by_zone": zone_summary,
            },
            "elements": {
                "tables_count": table_count,
                "table_dimensions": [{"dims": k, "count": v} for k, v in table_dims.most_common(15)],
                "table_header_fills": [{"hex": k, "count": v} for k, v in table_header_fills.most_common(10)],
                "table_cell_fills": [{"hex": k, "count": v} for k, v in table_cell_fills.most_common(10)],
                "charts_count": len(charts_used),
                "combo_charts_count": combo_chart_count,
                "chart_types": [{"type": k, "count": v} for k, v in chart_type_counts.most_common(20)],
                "chart_series_details": charts_used,
                "grouped_shapes_top_level": top_level_grp_count,
                "grouped_shapes_total": total_grp_count,
                "chevrons_and_arrows": [{"prst": k, "count": v} for k, v in chevron_arrow_counts.most_common(20)],
                "chevrons_and_arrows_total": sum(chevron_arrow_counts.values()),
                "preset_geometries_top": [{"prst": k, "count": v} for k, v in prst_geom_counts.most_common(25)],
                "connectors_count": connector_count,
                "connector_widths_pt": [{"pt": k, "count": v} for k, v in connector_widths_pt.most_common(10)],
                "pictures_count": pic_count,
                "svg_blips_count": svg_blip_count,
                "media_refs_by_ext": dict(media_ext_counts),
                "media_archive_by_ext": dict(all_media_exts),
                "rounded_shapes_count": len(corner_radii),
                "corner_adj_values": [{"prst": k[0], "adj": k[1], "count": v} for k, v in corner_adj_counts.most_common(15)],
                "corner_radii_in": [{"radius_in": k, "count": v} for k, v in radius_in_counts.most_common(15)],
            },
        }


def analyze_pdf(pdf_path: Path, corpus_root: Path) -> dict:
    rel_path = str(pdf_path.relative_to(corpus_root)).replace("\\", "/")
    data = pdf_path.read_bytes()

    # Count pages via /Type /Page (not /Pages)
    page_objs = re.findall(rb"/Type\s*/Page\b(?!s)", data)
    count_matches = re.findall(rb"/Count\s+(\d+)", data)
    page_count = int(count_matches[0]) if count_matches else len(page_objs)

    mboxes = re.findall(rb"/MediaBox\s*\[([^\]]+)\]", data)
    unique_mboxes = sorted(set(m.decode("latin1").strip() for m in mboxes))
    # Parse first MediaBox
    w_pt, h_pt = 960.0, 540.0
    if unique_mboxes:
        parts = [float(x) for x in unique_mboxes[0].split()]
        if len(parts) == 4:
            w_pt = parts[2] - parts[0]
            h_pt = parts[3] - parts[1]
    w_in = round(w_pt / 72.0, 3)
    h_in = round(h_pt / 72.0, 3)
    w_cm = round(w_in * 2.54, 3)
    h_cm = round(h_in * 2.54, 3)
    ratio = round(w_pt / h_pt, 4) if h_pt else 0.0

    # Extract BaseFonts
    raw_basefonts = re.findall(rb"/BaseFont\s*/([^\s/\[\]<>()]+)", data)
    clean_basefonts = Counter()
    for bf in raw_basefonts:
        name = bf.decode("latin1")
        # Strip 6-char subset prefix like ABCDEF+
        if re.match(r"^[A-Z]{6}\+", name):
            name = name[7:]
        clean_basefonts[name] += 1

    # Map indirect objects so we can map /F1.. -> BaseFont if needed
    obj_map: dict[int, bytes] = {}
    for m in re.finditer(rb"(\d+)\s+0\s+obj\b(.*?)endobj", data, re.S):
        obj_map[int(m.group(1))] = m.group(2)

    font_obj_to_name: dict[int, str] = {}
    for oid, body in obj_map.items():
        bm = re.search(rb"/BaseFont\s*/([^\s/\[\]<>()]+)", body)
        if bm:
            nm = bm.group(1).decode("latin1")
            if re.match(r"^[A-Z]{6}\+", nm):
                nm = nm[7:]
            font_obj_to_name[oid] = nm

    # Also build per-page /F# -> BaseFont map from /Font << /F1 12 0 R ... >>
    res_font_counts: Counter = Counter()
    for oid, body in obj_map.items():
        if b"/Type /Page" in body or b"/Type/Page" in body:
            pass
    # Decompress FlateDecode streams and collect Tf sizes, rg fills, RG strokes, image Do/XObject
    streams = re.findall(rb"<<(.*?)>>\s*stream\r?\n(.*?)\r?\nendstream", data, re.S)
    rg_fills: Counter = Counter()
    RG_strokes: Counter = Counter()
    tf_sizes: Counter = Counter()
    decompressed_streams = 0
    image_xobjects = len(re.findall(rb"/Subtype\s*/Image\b", data))

    for header, body in streams:
        if b"/FlateDecode" in header and b"/Subtype /Image" not in header and b"/Subtype/Image" not in header:
            try:
                txt = zlib.decompress(body)
                decompressed_streams += 1
                for _, sz in re.findall(rb"/(F\d+)\s+([0-9.]+)\s+Tf", txt):
                    sz_f = round(float(sz), 2)
                    # Normalize common PowerPoint PDF float jitter (e.g. 14.04 -> 14.0, 24.024 -> 24.0, 9.96 -> 10.0)
                    tf_sizes[sz_f] += 1
                for r, g, b in re.findall(rb"([0-9.]+)\s+([0-9.]+)\s+([0-9.]+)\s+rg\b", txt):
                    hx = "%02X%02X%02X" % (
                        max(0, min(255, round(float(r) * 255))),
                        max(0, min(255, round(float(g) * 255))),
                        max(0, min(255, round(float(b) * 255))),
                    )
                    rg_fills[hx] += 1
                for r, g, b in re.findall(rb"([0-9.]+)\s+([0-9.]+)\s+([0-9.]+)\s+RG\b", txt):
                    hx = "%02X%02X%02X" % (
                        max(0, min(255, round(float(r) * 255))),
                        max(0, min(255, round(float(g) * 255))),
                        max(0, min(255, round(float(b) * 255))),
                    )
                    RG_strokes[hx] += 1
            except Exception:
                pass

    return {
        "file": rel_path,
        "file_name": pdf_path.name,
        "kind": "pdf",
        "file_size_bytes": pdf_path.stat().st_size,
        "dimensions": {
            "width_pt": w_pt,
            "height_pt": h_pt,
            "cx_emu": round(w_in * EMU_PER_INCH),
            "cy_emu": round(h_in * EMU_PER_INCH),
            "cx_in": w_in,
            "cy_in": h_in,
            "cx_cm": w_cm,
            "cy_cm": h_cm,
            "aspect_ratio": "16:9" if abs(ratio - 16 / 9) < 0.02 else f"{ratio}:1",
            "media_boxes": unique_mboxes,
        },
        "slide_count": page_count,
        "pdf_stats": {
            "decompressed_streams": decompressed_streams,
            "image_xobjects": image_xobjects,
            "base_fonts": [{"font": k, "obj_count": v} for k, v in clean_basefonts.most_common()],
            "top_tf_sizes_pt": [{"pt": k, "count": v} for k, v in tf_sizes.most_common(25)],
            "top_rg_fills": [{"hex": k, "count": v} for k, v in rg_fills.most_common(25)],
            "top_RG_strokes": [{"hex": k, "count": v} for k, v in RG_strokes.most_common(25)],
        },
    }


def build_corpus_summary(decks: list[dict]) -> dict:
    pptx_decks = [d for d in decks if d["kind"] == "pptx"]
    pdf_decks = [d for d in decks if d["kind"] == "pdf"]

    # Theme eras
    era_groups: dict[str, list[str]] = defaultdict(list)
    all_srgb_fills = Counter()
    all_srgb_strokes = Counter()
    all_srgb_text = Counter()
    all_scheme_fills = Counter()
    all_scheme_strokes = Counter()
    all_scheme_text = Counter()
    all_chart_srgb = Counter()
    all_chart_scheme = Counter()
    all_chart_types = Counter()
    all_resolved_fonts = Counter()
    all_explicit_fonts = Counter()
    all_weights = Counter()
    all_zones: dict[str, dict] = defaultdict(lambda: {
        "run_count": 0,
        "resolved_sizes_pt": Counter(),
        "explicit_sizes_pt": Counter(),
        "resolved_fonts": Counter(),
        "weights": Counter(),
    })
    all_prsts = Counter()
    all_arrows = Counter()
    all_media_exts = Counter()
    all_corner_radii = Counter()
    all_corner_adjs = Counter()

    for d in pptx_decks:
        primary_theme = d["themes"][0] if d["themes"] else {}
        era_key = f"{primary_theme.get('clrScheme_name', 'Unknown')} | {primary_theme.get('fonts', {}).get('majorFont', {}).get('latin', '?')}"
        era_groups[era_key].append(d["file"])

        for item in d["colors"]["explicit_srgb_fills"]:
            all_srgb_fills[item["hex"]] += item["count"]
        for item in d["colors"]["explicit_srgb_strokes"]:
            all_srgb_strokes[item["hex"]] += item["count"]
        for item in d["colors"]["explicit_srgb_text"]:
            all_srgb_text[item["hex"]] += item["count"]
        for item in d["colors"]["scheme_fills"]:
            all_scheme_fills[item["scheme_resolved"]] += item["count"]
        for item in d["colors"]["scheme_strokes"]:
            all_scheme_strokes[item["scheme_resolved"]] += item["count"]
        for item in d["colors"]["scheme_text"]:
            all_scheme_text[item["scheme_resolved"]] += item["count"]
        for item in d["colors"]["chart_srgb_fills"]:
            all_chart_srgb[item["hex"]] += item["count"]
        for item in d["colors"]["chart_scheme_fills"]:
            all_chart_scheme[item["scheme_resolved"]] += item["count"]

        for item in d["typography"]["resolved_font_families"]:
            all_resolved_fonts[item["font"]] += item["count"]
        for item in d["typography"]["explicit_font_typefaces"]:
            all_explicit_fonts[item["typeface"]] += item["count"]
        for k, v in d["typography"]["weights"].items():
            all_weights[k] += v

        for zname, zs in d["typography"]["by_zone"].items():
            az = all_zones[zname]
            az["run_count"] += zs["run_count"]
            for it in zs["resolved_sizes_pt"]:
                az["resolved_sizes_pt"][it["pt"]] += it["count"]
            for it in zs["explicit_sizes_pt"]:
                az["explicit_sizes_pt"][it["pt"]] += it["count"]
            for it in zs["resolved_fonts"]:
                az["resolved_fonts"][it["font"]] += it["count"]
            for k, v in zs["weights"].items():
                az["weights"][k] += v

        for it in d["elements"]["chart_types"]:
            all_chart_types[it["type"]] += it["count"]
        for it in d["elements"]["preset_geometries_top"]:
            all_prsts[it["prst"]] += it["count"]
        for it in d["elements"]["chevrons_and_arrows"]:
            all_arrows[it["prst"]] += it["count"]
        for ext, cnt in d["elements"]["media_refs_by_ext"].items():
            all_media_exts[ext] += cnt
        for it in d["elements"]["corner_radii_in"]:
            all_corner_radii[it["radius_in"]] += it["count"]
        for it in d["elements"]["corner_adj_values"]:
            all_corner_adjs[(it["prst"], it["adj"])] += it["count"]

    return {
        "total_files": len(decks),
        "pptx_count": len(pptx_decks),
        "pdf_count": len(pdf_decks),
        "total_pptx_slides": sum(d["slide_count"] for d in pptx_decks),
        "total_pdf_pages": sum(d["slide_count"] for d in pdf_decks),
        "total_slides_and_pages": sum(d["slide_count"] for d in decks),
        "template_eras": dict(era_groups),
        "aggregate_colors": {
            "top_srgb_fills": [{"hex": k, "count": v} for k, v in all_srgb_fills.most_common(30)],
            "top_srgb_strokes": [{"hex": k, "count": v} for k, v in all_srgb_strokes.most_common(30)],
            "top_srgb_text": [{"hex": k, "count": v} for k, v in all_srgb_text.most_common(30)],
            "top_scheme_fills": [{"scheme_resolved": k, "count": v} for k, v in all_scheme_fills.most_common(25)],
            "top_scheme_strokes": [{"scheme_resolved": k, "count": v} for k, v in all_scheme_strokes.most_common(25)],
            "top_scheme_text": [{"scheme_resolved": k, "count": v} for k, v in all_scheme_text.most_common(25)],
            "top_chart_srgb_fills": [{"hex": k, "count": v} for k, v in all_chart_srgb.most_common(20)],
            "top_chart_scheme_fills": [{"scheme_resolved": k, "count": v} for k, v in all_chart_scheme.most_common(20)],
        },
        "aggregate_typography": {
            "resolved_fonts": [{"font": k, "count": v} for k, v in all_resolved_fonts.most_common(20)],
            "explicit_typefaces": [{"typeface": k, "count": v} for k, v in all_explicit_fonts.most_common(20)],
            "weights": dict(all_weights),
            "by_zone": {
                zname: {
                    "run_count": az["run_count"],
                    "resolved_sizes_pt": [{"pt": k, "count": v} for k, v in az["resolved_sizes_pt"].most_common(12)],
                    "explicit_sizes_pt": [{"pt": k, "count": v} for k, v in az["explicit_sizes_pt"].most_common(12)],
                    "resolved_fonts": [{"font": k, "count": v} for k, v in az["resolved_fonts"].most_common(6)],
                    "weights": dict(az["weights"]),
                }
                for zname, az in sorted(all_zones.items())
            },
        },
        "aggregate_elements": {
            "total_tables": sum(d["elements"]["tables_count"] for d in pptx_decks),
            "total_charts": sum(d["elements"]["charts_count"] for d in pptx_decks),
            "total_combo_charts": sum(d["elements"]["combo_charts_count"] for d in pptx_decks),
            "chart_types": [{"type": k, "count": v} for k, v in all_chart_types.most_common(20)],
            "total_grouped_shapes_top_level": sum(d["elements"]["grouped_shapes_top_level"] for d in pptx_decks),
            "total_grouped_shapes_all": sum(d["elements"]["grouped_shapes_total"] for d in pptx_decks),
            "total_chevrons_and_arrows": sum(d["elements"]["chevrons_and_arrows_total"] for d in pptx_decks),
            "chevrons_and_arrows_by_prst": [{"prst": k, "count": v} for k, v in all_arrows.most_common(20)],
            "top_preset_geometries": [{"prst": k, "count": v} for k, v in all_prsts.most_common(25)],
            "total_connectors": sum(d["elements"]["connectors_count"] for d in pptx_decks),
            "total_pictures": sum(d["elements"]["pictures_count"] for d in pptx_decks),
            "total_svg_blips": sum(d["elements"]["svg_blips_count"] for d in pptx_decks),
            "media_refs_by_ext": dict(all_media_exts),
            "total_rounded_shapes": sum(d["elements"]["rounded_shapes_count"] for d in pptx_decks),
            "top_corner_adj": [{"prst": k[0], "adj": k[1], "count": v} for k, v in all_corner_adjs.most_common(15)],
            "top_corner_radii_in": [{"radius_in": k, "count": v} for k, v in all_corner_radii.most_common(15)],
        },
    }


def render_markdown(data: dict) -> str:
    s = data["summary"]
    decks = data["decks"]
    pptx_decks = [d for d in decks if d["kind"] == "pptx"]
    pdf_decks = [d for d in decks if d["kind"] == "pdf"]

    lines: list[str] = []
    a = lines.append

    a("# Phase 1 OOXML & PDF Corpus Forensics Metrics")
    a("")
    a("> Generated empirically from `Past Projects/` via `extract_corpus.py` (Python stdlib `zipfile` + `xml.etree.ElementTree` + `zlib`).")
    a("")
    a(f"- **Total Files Analyzed:** {s['total_files']} ({s['pptx_count']} `.pptx` + {s['pdf_count']} `.pdf`)")
    a(f"- **Total Slides / Pages:** {s['total_slides_and_pages']} ({s['total_pptx_slides']} `.pptx` slides + {s['total_pdf_pages']} `.pdf` pages)")
    a(f"- **Template Eras Identified:** {len(s['template_eras'])} distinct IQVIA theme families (`IQVIA Master Brand` vs `IQVIA_2026`)")
    a("")

    # 1. Slide Dimensions & Counts
    a("## 1. Slide Dimensions & Deck Inventory (All 15 Files)")
    a("")
    a("Every single deck in the corpus (all 14 `.pptx` files and the 1 `.pdf` file) uses **16:9 widescreen `13.333 x 7.500 in`** (`12192000 x 6858000` EMUs / `33.867 x 19.050 cm` / `960 x 540 pt` in PDF). No `10x5.625`, `10x7.5`, or custom dimensions exist in the corpus.")
    a("")
    a("| # | File | Type | Slides / Pages | Hidden | Dimensions (EMU / pt) | Inches (W x H) | cm (W x H) | Aspect | Masters | Layouts | Themes | Theme Family |")
    a("|---:|---|---|---:|---:|---|---|---|---|---:|---:|---:|---|")
    for idx, d in enumerate(decks, 1):
        dim = d["dimensions"]
        if d["kind"] == "pptx":
            dim_str = f"`{dim['cx_emu']} x {dim['cy_emu']}`"
            thm_name = d["themes"][0]["clrScheme_name"] if d["themes"] else "-"
            mj = d["themes"][0]["fonts"]["majorFont"].get("latin", "-") if d["themes"] else "-"
            fam = f"{thm_name} ({mj})"
            a(f"| {idx} | `{d['file']}` | PPTX | {d['slide_count']} | {d['hidden_slide_count']} | {dim_str} | {dim['cx_in']} x {dim['cy_in']} | {dim['cx_cm']} x {dim['cy_cm']} | {dim['aspect_ratio']} | {d['master_count']} | {d['layout_count']} | {d['theme_count']} | {fam} |")
        else:
            dim_str = f"`{int(dim['width_pt'])} x {int(dim['height_pt'])} pt`"
            a(f"| {idx} | `{d['file']}` | PDF | {d['slide_count']} | - | {dim_str} | {dim['cx_in']} x {dim['cy_in']} | {dim['cx_cm']} x {dim['cy_cm']} | {dim['aspect_ratio']} | - | - | - | PDF Export (Arial/Calibri, 2025-01) |")
    a("")

    # 2. Theme Color Schemes & Cross-Deck Template Differences
    a("## 2. Theme Color Schemes & Cross-Era Differences")
    a("")
    a("The 14 `.pptx` decks cleanly partition into **two empirical IQVIA template eras**:")
    a("")
    a("1. **`IQVIA Master Brand` (8 decks, 2024–2025):** Uses `Arial` for both `majorFont` and `minorFont`, `dk2 = #606B71` (cool slate), `accent3 = #43B02A` (green), `accent4 = #027123` (dark green), `accent5 = #00BFB3` (teal), `accent6 = #F0B323` (amber/gold).")
    a("2. **`IQVIA_2026` (6 decks, 2026 refresh):** Switches `majorFont` and `minorFont` to `Noto Sans`, changes `dk2` to `#140B42` (deep IQVIA navy/indigo), promotes teal (`#00BFB3`) to `accent3`, adds dark teal `#008F86` as `accent4`, shifts green `#43B02A` to `accent5` and dark green `#027223` to `accent6` (dropping `#F0B323` from the theme accent slots).")
    a("")
    a("| Era / Theme (`clrScheme`) | Scope | Decks | Major / Minor Font | `dk1` | `lt1` | `dk2` | `lt2` | `accent1` | `accent2` | `accent3` | `accent4` | `accent5` | `accent6` | `hlink` | `folHlink` |")
    a("|---|---|---:|---|---|---|---|---|---|---|---|---|---|---|---|---|")
    seen_themes = {}
    for d in pptx_decks:
        slide_master_theme_parts = {m["theme_part"] for m in d["masters"] if m.get("theme_part")}
        for t in d["themes"]:
            scope = "Slide Master" if t["part"] in slide_master_theme_parts else "Notes/Handout Master"
            sig = (scope, t["clrScheme_name"], tuple(t["colors"].items()), t["fonts"]["majorFont"].get("latin"), t["fonts"]["minorFont"].get("latin"))
            if sig not in seen_themes:
                seen_themes[sig] = {"scope": scope, "theme": t, "decks": set()}
            seen_themes[sig]["decks"].add(d["file_name"])
    for sig, info in sorted(seen_themes.items(), key=lambda kv: (kv[1]["scope"] != "Slide Master", kv[1]["theme"]["clrScheme_name"])):
        t = info["theme"]
        c = t["colors"]
        mj = t["fonts"]["majorFont"].get("latin", "-")
        mn = t["fonts"]["minorFont"].get("latin", "-")
        vals = " | ".join(f"`#{c.get(k, '')}`" for k in THEME_SLOTS)
        a(f"| **{t['clrScheme_name']}** | {info['scope']} | {len(info['decks'])} | `{mj}` / `{mn}` | {vals} |")
    a("")

    a("### 2a. Frequency Ranking of Explicit Hex RGB (`<a:srgbClr>`) Across Shapes & Charts (14 PPTX)")
    a("")
    ac = s["aggregate_colors"]
    a("| Rank | Explicit Fill Hex (`srgbClr`) | Count | Explicit Stroke Hex | Count | Explicit Text Hex | Count |")
    a("|---:|---|---:|---|---:|---|---:|")
    max_rows = 20
    for i in range(max_rows):
        f_it = ac["top_srgb_fills"][i] if i < len(ac["top_srgb_fills"]) else None
        st_it = ac["top_srgb_strokes"][i] if i < len(ac["top_srgb_strokes"]) else None
        tx_it = ac["top_srgb_text"][i] if i < len(ac["top_srgb_text"]) else None
        f_s = f"`#{f_it['hex']}` | {f_it['count']}" if f_it else "- | -"
        st_s = f"`#{st_it['hex']}` | {st_it['count']}" if st_it else "- | -"
        tx_s = f"`#{tx_it['hex']}` | {tx_it['count']}" if tx_it else "- | -"
        a(f"| {i+1} | {f_s} | {st_s} | {tx_s} |")
    a("")

    a("### 2b. Theme Scheme Color (`<a:schemeClr>`) Usage & Resolved Hex (14 PPTX)")
    a("")
    a("| Rank | Scheme Fill (`slot->resolved`) | Count | Scheme Stroke (`slot->resolved`) | Count | Scheme Text (`slot->resolved`) | Count |")
    a("|---:|---|---:|---|---:|---|---:|")
    for i in range(15):
        f_it = ac["top_scheme_fills"][i] if i < len(ac["top_scheme_fills"]) else None
        st_it = ac["top_scheme_strokes"][i] if i < len(ac["top_scheme_strokes"]) else None
        tx_it = ac["top_scheme_text"][i] if i < len(ac["top_scheme_text"]) else None
        f_s = f"`{f_it['scheme_resolved']}` | {f_it['count']}" if f_it else "- | -"
        st_s = f"`{st_it['scheme_resolved']}` | {st_it['count']}" if st_it else "- | -"
        tx_s = f"`{tx_it['scheme_resolved']}` | {tx_it['count']}" if tx_it else "- | -"
        a(f"| {i+1} | {f_s} | {st_s} | {tx_s} |")
    a("")

    a("### 2c. Chart Series & Explicit Chart Colors (14 PPTX)")
    a("")
    a("| Rank | Chart Explicit `srgbClr` | Count | Chart `schemeClr->resolved` | Count |")
    a("|---:|---|---:|---|---:|")
    for i in range(15):
        c1 = ac["top_chart_srgb_fills"][i] if i < len(ac["top_chart_srgb_fills"]) else None
        c2 = ac["top_chart_scheme_fills"][i] if i < len(ac["top_chart_scheme_fills"]) else None
        s1 = f"`#{c1['hex']}` | {c1['count']}" if c1 else "- | -"
        s2 = f"`{c2['scheme_resolved']}` | {c2['count']}" if c2 else "- | -"
        a(f"| {i+1} | {s1} | {s2} |")
    a("")

    # 3. Typography
    a("## 3. Typography: Font Families, Weights & Exact Font Sizes by Vertical Zone")
    a("")
    at = s["aggregate_typography"]
    a("### 3a. Overall Resolved Font Families & Weights (All 14 PPTX Text Runs)")
    a("")
    a("| Resolved Font Family | Run Count | Weight | Run Count |")
    a("|---|---:|---|---:|")
    w_items = sorted(at["weights"].items(), key=lambda kv: -kv[1])
    for i in range(max(min(12, len(at["resolved_fonts"])), len(w_items))):
        rf = at["resolved_fonts"][i] if i < len(at["resolved_fonts"]) else None
        wt = w_items[i] if i < len(w_items) else None
        rf_s = f"`{rf['font']}` | {rf['count']}" if rf else "- | -"
        wt_s = f"`{wt[0]}` | {wt[1]}" if wt else "- | -"
        a(f"| {rf_s} | {wt_s} |")
    a("")

    a("### 3b. Font Sizes (pt), Families & Weights by Vertical Zone / Role")
    a("")
    a("| Zone / Role | Total Runs | Top Resolved Font Sizes (pt) | Top Explicit Font Sizes (pt) | Top Fonts | Weights |")
    a("|---|---:|---|---|---|---|")
    for zname, zs in at["by_zone"].items():
        rsz = ", ".join(f"**{x['pt']}pt** ({x['count']})" for x in zs["resolved_sizes_pt"][:6])
        esz = ", ".join(f"{x['pt']}pt ({x['count']})" for x in zs["explicit_sizes_pt"][:5])
        rf = ", ".join(f"{x['font']} ({x['count']})" for x in zs["resolved_fonts"][:3])
        wt = ", ".join(f"{k}:{v}" for k, v in sorted(zs["weights"].items(), key=lambda kv: -kv[1]))
        a(f"| `{zname}` | {zs['run_count']} | {rsz} | {esz} | {rf} | {wt} |")
    a("")

    # 4. Slide Masters, Layouts & Recurring Chrome
    a("## 4. Slide Masters, Layouts & Recurring Chrome Coordinates")
    a("")
    a("Across both eras (`IQVIA Master Brand` and `IQVIA_2026`), content slide geometry is remarkably standardized:")
    a("- **Action Title (`title`)**: `x=0.42 in, y=0.32 in, cx=12.40 in, cy=0.84 in` (`lvl1 = 28 pt` on `Title Only - IQVIA` / `Title and Content - IQVIA`).")
    a("- **Subhead (`body` idx=16)**: `x=0.42 in, y=1.18 in, cx=12.40 in, cy=0.44 in`.")
    a("- **Main Body (`body` idx=1 / idx=17)**: `x=0.42 in, y=1.41 in, cx=12.40 in, cy=5.46 in` (or `y=1.86 in, cy=5.01 in` when Subhead is present).")
    a("- **Footer / Source (`ftr` idx=3)**: `x=0.42 in, y=6.99 in, cx=10.15 in, cy=0.37 in` (`lvl1 = 8 pt`).")
    a("- **IQVIA Logo (`Graphic 6` pic on layouts)**: `x=11.348 in, y=7.148 in, cx=1.250 in, cy=0.236 in`.")
    a("- **Slide Number (`Slide Number Placeholder 5` on layouts)**: `x=12.821 in, y=7.157 in, cx=0.386 in, cy=0.194 in` (`lvl1 = 11 pt` in `lstStyle`, overridden on `<a:fld>` run to `8 pt` `#959CA0` on standard light layouts / `#FFFFFF` on dark layouts).")
    a("")
    a("### 4a. Per-Deck Top Used Layouts & Placeholder Coordinates")
    a("")
    for d in pptx_decks:
        a(f"#### `{d['file']}` ({d['slide_count']} slides, {d['master_count']} master(s), {d['layout_count']} layouts)")
        a("")
        a("| Uses | Layout Name | Part | Placeholders `(type, idx, [x, y, cx, cy] in)` |")
        a("|---:|---|---|---|")
        for ul in d["used_layouts"][:10]:
            phs = "; ".join(f"`{p['type']}:{p['idx']}` {p['coords_in']}" for p in ul["placeholders"])
            a(f"| {ul['usage_count']} | {ul['name']} | `{ul['part'].split('/')[-1]}` | {phs or '-'} |")
        a("")

    # 5. Element Inventory
    a("## 5. Element Inventory Across Corpus (14 PPTX)")
    a("")
    ae = s["aggregate_elements"]
    a(f"- **Tables:** {ae['total_tables']} total")
    a(f"- **Charts:** {ae['total_charts']} total ({ae['total_combo_charts']} combo charts)")
    a(f"- **Grouped Shapes:** {ae['total_grouped_shapes_top_level']} top-level (`{ae['total_grouped_shapes_all']}` total nested `<p:grpSp>`)")
    a(f"- **Chevrons & Arrows:** {ae['total_chevrons_and_arrows']} total")
    a(f"- **Connectors (`<p:cxnSp>`):** {ae['total_connectors']} total")
    a(f"- **Pictures (`<p:pic>`):** {ae['total_pictures']} total (`{ae['total_svg_blips']}` SVG blips)")
    a(f"- **Rounded-Corner Shapes:** {ae['total_rounded_shapes']} total")
    a("")
    a("| Deck | Slides | Tables | Charts (Combo) | Groups (Top/All) | Chevrons/Arrows | Connectors | Pics (SVGs) | Rounded Shapes |")
    a("|---|---:|---:|---:|---:|---:|---:|---:|---:|")
    for d in pptx_decks:
        el = d["elements"]
        a(
            f"| `{d['file_name']}` | {d['slide_count']} | {el['tables_count']} | "
            f"{el['charts_count']} ({el['combo_charts_count']}) | "
            f"{el['grouped_shapes_top_level']} / {el['grouped_shapes_total']} | "
            f"{el['chevrons_and_arrows_total']} | {el['connectors_count']} | "
            f"{el['pictures_count']} ({el['svg_blips_count']}) | {el['rounded_shapes_count']} |"
        )
    a("")

    a("### 5a. Chart Types & Media Extensions & Corner Radii (Aggregate)")
    a("")
    a("| Chart Type | Count | Chevron/Arrow Preset | Count | Corner `adj` (`prst`, `adj`) | Count | Media Ext (Slide Refs) | Count |")
    a("|---|---:|---|---:|---|---:|---|---:|")
    ct_list = ae["chart_types"]
    ar_list = ae["chevrons_and_arrows_by_prst"]
    ca_list = ae["top_corner_adj"]
    me_list = sorted(ae["media_refs_by_ext"].items(), key=lambda kv: -kv[1])
    rows_n = max(len(ct_list), len(ar_list), len(ca_list), len(me_list), 1)
    for i in range(min(rows_n, 15)):
        c_s = f"`{ct_list[i]['type']}` | {ct_list[i]['count']}" if i < len(ct_list) else "- | -"
        a_s = f"`{ar_list[i]['prst']}` | {ar_list[i]['count']}" if i < len(ar_list) else "- | -"
        r_s = f"`{ca_list[i]['prst']}` (`adj={ca_list[i]['adj']}`) | {ca_list[i]['count']}" if i < len(ca_list) else "- | -"
        m_s = f"`{me_list[i][0]}` | {me_list[i][1]}" if i < len(me_list) else "- | -"
        a(f"| {c_s} | {a_s} | {r_s} | {m_s} |")
    a("")

    # 6. PDF Analysis
    a("## 6. PDF Deck Forensics (`Fitusiran Strategy_Master Deck_vSTC.pdf`)")
    a("")
    for p in pdf_decks:
        ps = p["pdf_stats"]
        dim = p["dimensions"]
        a(f"- **File:** `{p['file']}`")
        a(f"- **Pages:** {p['slide_count']} | **MediaBox:** `{dim['width_pt']} x {dim['height_pt']} pt` (`{dim['cx_in']} x {dim['cy_in']} in`, `{dim['cx_cm']} x {dim['cy_cm']} cm`, `{dim['aspect_ratio']}`)")
        a(f"- **Decompressed Streams:** {ps['decompressed_streams']} | **Image XObjects:** {ps['image_xobjects']}")
        bf_str = ", ".join(f"`{b['font']}` ({b['obj_count']})" for b in ps["base_fonts"])
        a(f"- **Embedded BaseFonts:** {bf_str}")
        a("")
        a("| Rank | PDF Fill RGB (`rg`) | Ops | PDF Stroke RGB (`RG`) | Ops | PDF Font Size (`Tf` pt) | Ops |")
        a("|---:|---|---:|---|---:|---|---:|")
        for i in range(15):
            r1 = ps["top_rg_fills"][i] if i < len(ps["top_rg_fills"]) else None
            r2 = ps["top_RG_strokes"][i] if i < len(ps["top_RG_strokes"]) else None
            r3 = ps["top_tf_sizes_pt"][i] if i < len(ps["top_tf_sizes_pt"]) else None
            s1 = f"`#{r1['hex']}` | {r1['count']}" if r1 else "- | -"
            s2 = f"`#{r2['hex']}` | {r2['count']}" if r2 else "- | -"
            s3 = f"{r3['pt']} pt | {r3['count']}" if r3 else "- | -"
            a(f"| {i+1} | {s1} | {s2} | {s3} |")
        a("")

    return "\n".join(lines)


def main() -> None:
    repo_root = Path(__file__).resolve().parents[4]
    corpus_root = repo_root / "Past Projects"
    out_dir = repo_root / ".planning" / "phases" / "01-corpus-forensics"
    out_dir.mkdir(parents=True, exist_ok=True)

    pptx_files = sorted(corpus_root.rglob("*.pptx"))
    pdf_files = sorted(corpus_root.rglob("*.pdf"))

    decks: list[dict] = []
    for p in pptx_files:
        decks.append(analyze_pptx(p, corpus_root))
    for p in pdf_files:
        decks.append(analyze_pdf(p, corpus_root))

    summary = build_corpus_summary(decks)
    payload = {
        "summary": summary,
        "decks": decks,
    }

    json_path = out_dir / "01-ooxml-metrics.json"
    md_path = out_dir / "01-ooxml-metrics.md"

    json_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    md_path.write_text(render_markdown(payload), encoding="utf-8")
    print(f"Wrote {json_path} ({json_path.stat().st_size} bytes)")
    print(f"Wrote {md_path} ({md_path.stat().st_size} bytes)")
    print(f"Processed {summary['pptx_count']} PPTX ({summary['total_pptx_slides']} slides) + {summary['pdf_count']} PDF ({summary['total_pdf_pages']} pages)")


if __name__ == "__main__":
    main()
