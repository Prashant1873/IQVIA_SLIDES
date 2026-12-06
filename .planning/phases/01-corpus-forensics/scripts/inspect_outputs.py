"""Deep OOXML element-level forensic inspector for IQVIA consulting output decks.

Reads the 10 target .pptx files directly via zipfile + xml.etree.ElementTree
without modifying any source files, and outputs empirical measurements for:
  1. Deck overview: dimensions, theme palettes, font schemes, masters/layouts
  2. Chrome & footer/header conventions (titles, kickers, dividers, footers, page nums, logos)
  3. Layout grids & multi-column archetypes (2-col, 3-col, 4-col, split chart+takeaway, 2x2)
  4. Native charts (types, series colors, axes, gridlines, data labels, legends)
  5. Tables & comparison matrices (fills, borders, fonts, alignment, cell padding)
  6. Consulting visual idioms (callouts, KPI strips, Harvey balls/dots/RAG, chevrons, icons)
"""

from __future__ import annotations

import argparse
import colorsys
import json
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from typing import Any

EMU_PER_INCH = 914400
EMU_PER_PT = 12700

TARGET_DECKS = [
    "Past Projects/Anti-allergy market assessment_20072026 (1).pptx",
    "Past Projects/Benchmarking_Phase 2_IQVIA_KO_06102026.pptx",
    "Past Projects/Brand Diagnosis_Anti-allergy market assessment_vP.pptx",
    "Past Projects/COPY_IOC Meeting_08122026_v0.1.pptx",
    "Past Projects/IOC Meeting_Module 1_DRL Competitor Benchmarking_08092026.pptx",
    "Past Projects/Ajanta Brand Strategy/Output_Met XL Growth Strategy_22Oct24_vF 2.pptx",
    "Past Projects/Ajanta Brand Strategy/Output_Statins Portfolio Strategy_22Oct24_vF 1.pptx",
    "Past Projects/Sanofi Market Access/Rezurock_BMT Landscape & PMR Insights_Day2_07May2025_STC 2.pptx",
    "Past Projects/Sanofi Market Access/Sanofi_Market Access Strategy_2103_v0.3.pptx",
    "Past Projects/Sanofi RSV/Sanofi_GTM Strategy RSV Vaccines_0511_STC 1.pptx",
]

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "p14": "http://schemas.microsoft.com/office/powerpoint/2010/main",
}


def emu_to_in(val: int | str | None) -> float | None:
    if val is None:
        return None
    return round(int(val) / EMU_PER_INCH, 3)


def emu_to_pt(val: int | str | None) -> float | None:
    if val is None:
        return None
    return round(int(val) / EMU_PER_PT, 2)


def _clamp01(x: float) -> float:
    return max(0.0, min(1.0, x))


def apply_color_transforms(hex_rgb: str, clr_elem: ET.Element) -> str:
    """Apply OOXML lumMod/lumOff/tint/shade transforms to a 6-char hex RGB."""
    hex_rgb = hex_rgb.strip().lstrip("#").upper()
    if len(hex_rgb) != 6:
        return hex_rgb
    r = int(hex_rgb[0:2], 16) / 255.0
    g = int(hex_rgb[2:4], 16) / 255.0
    b = int(hex_rgb[4:6], 16) / 255.0

    lum_mod = None
    lum_off = None
    tint = None
    shade = None
    for child in clr_elem:
        tag = child.tag.split("}")[-1]
        val = child.attrib.get("val")
        if val is None:
            continue
        fval = int(val) / 100000.0
        if tag == "lumMod":
            lum_mod = fval
        elif tag == "lumOff":
            lum_off = fval
        elif tag == "tint":
            tint = fval
        elif tag == "shade":
            shade = fval

    if tint is not None:
        r = r * tint + (1.0 - tint)
        g = g * tint + (1.0 - tint)
        b = b * tint + (1.0 - tint)
    if shade is not None:
        r = r * shade
        g = g * shade
        b = b * shade
    if lum_mod is not None or lum_off is not None:
        h, l, s = colorsys.rgb_to_hls(r, g, b)
        if lum_mod is not None:
            l = l * lum_mod
        if lum_off is not None:
            l = l + lum_off
        l = _clamp01(l)
        r, g, b = colorsys.hls_to_rgb(h, l, s)

    return "#{:02X}{:02X}{:02X}".format(
        int(round(_clamp01(r) * 255)),
        int(round(_clamp01(g) * 255)),
        int(round(_clamp01(b) * 255)),
    )


def resolve_color(elem: ET.Element | None, theme_colors: dict[str, str], clr_map: dict[str, str]) -> dict[str, Any] | None:
    if elem is None:
        return None
    srgb = elem.find("a:srgbClr", NS)
    if srgb is not None:
        base = "#" + srgb.attrib.get("val", "").upper()
        resolved = apply_color_transforms(base, srgb)
        alpha_el = srgb.find("a:alpha", NS)
        alpha = int(alpha_el.attrib["val"]) / 1000.0 if alpha_el is not None and "val" in alpha_el.attrib else None
        return {"type": "srgb", "raw": base, "hex": resolved, "alpha_pct": alpha}
    scheme = elem.find("a:schemeClr", NS)
    if scheme is not None:
        key = scheme.attrib.get("val", "")
        mapped = clr_map.get(key, key)
        base = theme_colors.get(mapped, "")
        resolved = apply_color_transforms(base, scheme) if base else f"scheme:{key}"
        mods = {c.tag.split("}")[-1]: int(c.attrib["val"]) / 1000.0 for c in scheme if "val" in c.attrib}
        return {"type": "scheme", "scheme": key, "mapped": mapped, "base": base, "mods": mods, "hex": resolved}
    prst = elem.find("a:prstClr", NS)
    if prst is not None:
        return {"type": "prst", "val": prst.attrib.get("val", ""), "hex": prst.attrib.get("val", "")}
    return None


def parse_theme(zf: zipfile.ZipFile) -> tuple[dict[str, str], dict[str, str]]:
    colors: dict[str, str] = {}
    fonts: dict[str, str] = {}
    if "ppt/theme/theme1.xml" not in zf.namelist():
        return colors, fonts
    root = ET.fromstring(zf.read("ppt/theme/theme1.xml"))
    clr_scheme = root.find(".//a:clrScheme", NS)
    if clr_scheme is not None:
        for child in clr_scheme:
            name = child.tag.split("}")[-1]
            srgb = child.find("a:srgbClr", NS)
            sys_clr = child.find("a:sysClr", NS)
            if srgb is not None:
                colors[name] = "#" + srgb.attrib.get("val", "").upper()
            elif sys_clr is not None:
                colors[name] = "#" + sys_clr.attrib.get("lastClr", "000000").upper()
    font_scheme = root.find(".//a:fontScheme", NS)
    if font_scheme is not None:
        maj = font_scheme.find("a:majorFont/a:latin", NS)
        min_f = font_scheme.find("a:minorFont/a:latin", NS)
        if maj is not None:
            fonts["major"] = maj.attrib.get("typeface", "")
        if min_f is not None:
            fonts["minor"] = min_f.attrib.get("typeface", "")
    return colors, fonts


def parse_rels(zf: zipfile.ZipFile, part_path: str) -> dict[str, dict[str, str]]:
    d = os.path.dirname(part_path)
    b = os.path.basename(part_path)
    rels_path = f"{d}/_rels/{b}.rels" if d else f"_rels/{b}.rels"
    rels: dict[str, dict[str, str]] = {}
    if rels_path not in zf.namelist():
        return rels
    root = ET.fromstring(zf.read(rels_path))
    for rel in root:
        rid = rel.attrib.get("Id", "")
        target = rel.attrib.get("Target", "")
        rtype = rel.attrib.get("Type", "")
        if target and not target.startswith("http") and not target.startswith("mailto"):
            joined = os.path.normpath(os.path.join(d, target)).replace("\\", "/")
        else:
            joined = target
        rels[rid] = {"type": rtype.split("/")[-1], "target": joined, "raw_target": target}
    return rels


def parse_slide_order(zf: zipfile.ZipFile) -> tuple[dict[str, Any], list[str]]:
    pres = ET.fromstring(zf.read("ppt/presentation.xml"))
    pres_rels = parse_rels(zf, "ppt/presentation.xml")
    sld_sz = pres.find("p:sldSz", NS)
    cx = int(sld_sz.attrib["cx"]) if sld_sz is not None else 0
    cy = int(sld_sz.attrib["cy"]) if sld_sz is not None else 0
    slide_paths: list[str] = []
    for sld_id in pres.findall(".//p:sldIdLst/p:sldId", NS):
        rid = sld_id.attrib.get(f"{{{NS['r']}}}id", "")
        if rid in pres_rels:
            slide_paths.append(pres_rels[rid]["target"])
    info = {
        "cx_emu": cx,
        "cy_emu": cy,
        "w_in": emu_to_in(cx),
        "h_in": emu_to_in(cy),
        "sld_type": sld_sz.attrib.get("type", "") if sld_sz is not None else "",
        "slide_count": len(slide_paths),
    }
    return info, slide_paths


def parse_clr_map(zf: zipfile.ZipFile) -> dict[str, str]:
    cmap: dict[str, str] = {}
    masters = sorted(n for n in zf.namelist() if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n))
    if not masters:
        return cmap
    root = ET.fromstring(zf.read(masters[0]))
    el = root.find("p:clrMap", NS)
    if el is not None:
        cmap.update(el.attrib)
    return cmap


def parse_table_styles(zf: zipfile.ZipFile) -> dict[str, Any]:
    if "ppt/tableStyles.xml" not in zf.namelist():
        return {}
    root = ET.fromstring(zf.read("ppt/tableStyles.xml"))
    styles: dict[str, Any] = {"default": root.attrib.get("def", "")}
    for st in root.findall("a:tblStyle", NS):
        sid = st.attrib.get("styleId", "")
        sname = st.attrib.get("styleName", "")
        styles[sid] = {"name": sname}
    return styles


def extract_xfrm(xfrm: ET.Element | None) -> dict[str, Any] | None:
    if xfrm is None:
        return None
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    if off is None or ext is None:
        return None
    x = emu_to_in(off.attrib.get("x"))
    y = emu_to_in(off.attrib.get("y"))
    w = emu_to_in(ext.attrib.get("cx"))
    h = emu_to_in(ext.attrib.get("cy"))
    rot = xfrm.attrib.get("rot")
    return {
        "x": x,
        "y": y,
        "w": w,
        "h": h,
        "x2": round((x or 0) + (w or 0), 3),
        "y2": round((y or 0) + (h or 0), 3),
        "rot_deg": round(int(rot) / 60000.0, 1) if rot else 0.0,
    }


def extract_ln(ln: ET.Element | None, theme_colors: dict[str, str], clr_map: dict[str, str]) -> dict[str, Any] | None:
    if ln is None:
        return None
    if ln.find("a:noFill", NS) is not None:
        return {"noFill": True}
    w_pt = emu_to_pt(ln.attrib.get("w")) if "w" in ln.attrib else None
    clr = resolve_color(ln.find("a:solidFill", NS), theme_colors, clr_map)
    dash_el = ln.find("a:prstDash", NS)
    dash = dash_el.attrib.get("val") if dash_el is not None else None
    head_end = ln.find("a:headEnd", NS)
    tail_end = ln.find("a:tailEnd", NS)
    return {
        "w_pt": w_pt,
        "color": clr,
        "dash": dash,
        "head": head_end.attrib.get("type") if head_end is not None else None,
        "tail": tail_end.attrib.get("type") if tail_end is not None else None,
    }


def extract_fill(spPr: ET.Element | None, theme_colors: dict[str, str], clr_map: dict[str, str]) -> dict[str, Any] | None:
    if spPr is None:
        return None
    if spPr.find("a:noFill", NS) is not None:
        return {"type": "noFill"}
    sf = spPr.find("a:solidFill", NS)
    if sf is not None:
        c = resolve_color(sf, theme_colors, clr_map)
        return {"type": "solid", "color": c}
    gf = spPr.find("a:gradFill", NS)
    if gf is not None:
        stops = []
        for gs in gf.findall(".//a:gs", NS):
            pos = int(gs.attrib.get("pos", 0)) / 1000.0
            stops.append({"pos_pct": pos, "color": resolve_color(gs, theme_colors, clr_map)})
        return {"type": "grad", "stops": stops}
    return None


def extract_text_runs(txBody: ET.Element | None, theme_colors: dict[str, str], clr_map: dict[str, str], theme_fonts: dict[str, str]) -> dict[str, Any]:
    if txBody is None:
        return {"text": "", "paras": [], "bodyPr": {}}
    paras = []
    full_lines = []
    body_pr = txBody.find("a:bodyPr", NS)
    margins = {}
    if body_pr is not None:
        for attr in ("lIns", "rIns", "tIns", "bIns"):
            if attr in body_pr.attrib:
                margins[attr] = emu_to_in(body_pr.attrib[attr])
        if "anchor" in body_pr.attrib:
            margins["anchor"] = body_pr.attrib["anchor"]

    for p in txBody.findall("a:p", NS):
        pPr = p.find("a:pPr", NS)
        algn = pPr.attrib.get("algn") if pPr is not None else None
        lvl = pPr.attrib.get("lvl") if pPr is not None else None
        has_bu = False
        bu_char = None
        if pPr is not None:
            if pPr.find("a:buNone", NS) is not None:
                has_bu = False
            elif pPr.find("a:buChar", NS) is not None:
                has_bu = True
                bu_char = pPr.find("a:buChar", NS).attrib.get("char")
            elif pPr.find("a:buAutoNum", NS) is not None:
                has_bu = True
                bu_char = "autoNum"

        runs = []
        p_text_parts = []
        for r in p.findall("a:r", NS):
            t_el = r.find("a:t", NS)
            txt = t_el.text if t_el is not None and t_el.text is not None else ""
            p_text_parts.append(txt)
            rPr = r.find("a:rPr", NS)
            sz = int(rPr.attrib["sz"]) / 100.0 if rPr is not None and "sz" in rPr.attrib else None
            b = rPr.attrib.get("b") == "1" if rPr is not None and "b" in rPr.attrib else None
            it = rPr.attrib.get("i") == "1" if rPr is not None and "i" in rPr.attrib else None
            latin = rPr.find("a:latin", NS) if rPr is not None else None
            font = latin.attrib.get("typeface") if latin is not None else None
            if font == "+mj-lt":
                font = f"+mj-lt({theme_fonts.get('major', '')})"
            elif font == "+mn-lt":
                font = f"+mn-lt({theme_fonts.get('minor', '')})"
            clr = resolve_color(rPr.find("a:solidFill", NS), theme_colors, clr_map) if rPr is not None else None
            runs.append({"text": txt, "sz": sz, "bold": b, "italic": it, "font": font, "color": clr})
        for fld in p.findall("a:fld", NS):
            t_el = fld.find("a:t", NS)
            txt = t_el.text if t_el is not None and t_el.text is not None else ""
            ftype = fld.attrib.get("type", "")
            p_text_parts.append(f"<fld:{ftype}={txt}>")
            rPr = fld.find("a:rPr", NS)
            sz = int(rPr.attrib["sz"]) / 100.0 if rPr is not None and "sz" in rPr.attrib else None
            latin = rPr.find("a:latin", NS) if rPr is not None else None
            font = latin.attrib.get("typeface") if latin is not None else None
            clr = resolve_color(rPr.find("a:solidFill", NS), theme_colors, clr_map) if rPr is not None else None
            runs.append({"text": f"<fld:{ftype}={txt}>", "sz": sz, "font": font, "color": clr})

        line = "".join(p_text_parts)
        if line.strip():
            full_lines.append(line)
        paras.append({"text": line, "algn": algn, "lvl": lvl, "bullet": has_bu, "bu_char": bu_char, "runs": runs})
    return {"text": "\n".join(full_lines), "paras": paras, "bodyPr": margins}


def extract_chart_txpr(txPr: ET.Element | None, theme_colors: dict[str, str], clr_map: dict[str, str]) -> dict[str, Any] | None:
    if txPr is None:
        return None
    defRPr = txPr.find(".//a:defRPr", NS)
    if defRPr is None:
        defRPr = txPr.find(".//a:rPr", NS)
    if defRPr is None:
        return None
    sz = int(defRPr.attrib["sz"]) / 100.0 if "sz" in defRPr.attrib else None
    b = defRPr.attrib.get("b") == "1" if "b" in defRPr.attrib else None
    latin = defRPr.find("a:latin", NS)
    font = latin.attrib.get("typeface") if latin is not None else None
    clr = resolve_color(defRPr.find("a:solidFill", NS), theme_colors, clr_map)
    return {"sz": sz, "bold": b, "font": font, "color": clr}


def parse_dlbls(dlbls: ET.Element, theme_colors: dict[str, str], clr_map: dict[str, str]) -> dict[str, Any]:
    info: dict[str, Any] = {}
    for tag in ("dLblPos", "showVal", "showPercent", "showCatName", "showSerName", "showLeaderLines"):
        el = dlbls.find(f"c:{tag}", NS)
        if el is not None:
            info[tag] = el.attrib.get("val")
    nf = dlbls.find("c:numFmt", NS)
    if nf is not None:
        info["numFmt"] = nf.attrib.get("formatCode")
    tx = extract_chart_txpr(dlbls.find("c:txPr", NS), theme_colors, clr_map)
    if tx:
        info["font"] = tx
    return info


def parse_chart(zf: zipfile.ZipFile, chart_path: str, theme_colors: dict[str, str], clr_map: dict[str, str], theme_fonts: dict[str, str]) -> dict[str, Any]:
    root = ET.fromstring(zf.read(chart_path))
    plot_area = root.find(".//c:plotArea", NS)
    chart_types = []
    series_list = []
    chart_dlbls = []
    axes = []

    pa_spPr = plot_area.find("c:spPr", NS) if plot_area is not None else None
    pa_fill = extract_fill(pa_spPr, theme_colors, clr_map)
    pa_ln = extract_ln(pa_spPr.find("a:ln", NS) if pa_spPr is not None else None, theme_colors, clr_map)

    cs_spPr = root.find("c:chartSpace/c:spPr", NS)
    if cs_spPr is None:
        cs_spPr = root.find("c:spPr", NS)
    cs_fill = extract_fill(cs_spPr, theme_colors, clr_map)
    cs_ln = extract_ln(cs_spPr.find("a:ln", NS) if cs_spPr is not None else None, theme_colors, clr_map)

    if plot_area is not None:
        for child in plot_area:
            tag = child.tag.split("}")[-1]
            if tag.endswith("Chart"):
                grouping_el = child.find("c:grouping", NS)
                bar_dir_el = child.find("c:barDir", NS)
                gap_el = child.find("c:gapWidth", NS)
                overlap_el = child.find("c:overlap", NS)
                hole_el = child.find("c:holeSize", NS)
                chart_types.append({
                    "type": tag,
                    "grouping": grouping_el.attrib.get("val") if grouping_el is not None else None,
                    "barDir": bar_dir_el.attrib.get("val") if bar_dir_el is not None else None,
                    "gapWidth": gap_el.attrib.get("val") if gap_el is not None else None,
                    "overlap": overlap_el.attrib.get("val") if overlap_el is not None else None,
                    "holeSize": hole_el.attrib.get("val") if hole_el is not None else None,
                })
                dl = child.find("c:dLbls", NS)
                if dl is not None:
                    chart_dlbls.append(parse_dlbls(dl, theme_colors, clr_map))
                for ser in child.findall("c:ser", NS):
                    idx = ser.find("c:idx", NS)
                    spPr = ser.find("c:spPr", NS)
                    fill = extract_fill(spPr, theme_colors, clr_map)
                    ln = extract_ln(spPr.find("a:ln", NS) if spPr is not None else None, theme_colors, clr_map)
                    marker = ser.find("c:marker", NS)
                    marker_sym = marker.find("c:symbol", NS).attrib.get("val") if marker is not None and marker.find("c:symbol", NS) is not None else None
                    marker_sz = marker.find("c:size", NS).attrib.get("val") if marker is not None and marker.find("c:size", NS) is not None else None
                    dLbls = ser.find("c:dLbls", NS)
                    dl_info = parse_dlbls(dLbls, theme_colors, clr_map) if dLbls is not None else None
                    dpt_colors = []
                    for dpt in ser.findall("c:dPt", NS):
                        d_spPr = dpt.find("c:spPr", NS)
                        d_fill = extract_fill(d_spPr, theme_colors, clr_map)
                        if d_fill and d_fill.get("type") == "solid" and d_fill.get("color"):
                            dpt_colors.append(d_fill["color"].get("hex"))
                    series_list.append({
                        "chart_type": tag,
                        "idx": idx.attrib.get("val") if idx is not None else None,
                        "fill": fill,
                        "ln": ln,
                        "marker": {"symbol": marker_sym, "size": marker_sz} if marker_sym or marker_sz else None,
                        "dLbls": dl_info,
                        "dPt_colors_sample": dpt_colors[:10],
                    })

        for ax_tag in ("catAx", "valAx", "dateAx", "serAx"):
            for ax in plot_area.findall(f"c:{ax_tag}", NS):
                del_el = ax.find("c:delete", NS)
                deleted = del_el.attrib.get("val") == "1" if del_el is not None else False
                pos_el = ax.find("c:axPos", NS)
                maj_grid = ax.find("c:majorGridlines", NS)
                grid_ln = None
                if maj_grid is not None:
                    g_spPr = maj_grid.find("c:spPr", NS)
                    grid_ln = extract_ln(g_spPr.find("a:ln", NS) if g_spPr is not None else None, theme_colors, clr_map)
                ax_spPr = ax.find("c:spPr", NS)
                ax_ln = extract_ln(ax_spPr.find("a:ln", NS) if ax_spPr is not None else None, theme_colors, clr_map)
                txPr = ax.find("c:txPr", NS)
                ax_font = extract_chart_txpr(txPr, theme_colors, clr_map)
                maj_tick = ax.find("c:majorTickMark", NS)
                num_fmt = ax.find("c:numFmt", NS)
                axes.append({
                    "kind": ax_tag,
                    "deleted": deleted,
                    "pos": pos_el.attrib.get("val") if pos_el is not None else None,
                    "has_majorGridlines": maj_grid is not None,
                    "grid_ln": grid_ln,
                    "ax_ln": ax_ln,
                    "tick": maj_tick.attrib.get("val") if maj_tick is not None else None,
                    "numFmt": num_fmt.attrib.get("formatCode") if num_fmt is not None else None,
                    "font": ax_font,
                })

    legend = root.find(".//c:legend", NS)
    leg_info = None
    if legend is not None:
        leg_pos = legend.find("c:legendPos", NS)
        leg_overlay = legend.find("c:overlay", NS)
        leg_font = extract_chart_txpr(legend.find("c:txPr", NS), theme_colors, clr_map)
        leg_info = {
            "pos": leg_pos.attrib.get("val") if leg_pos is not None else None,
            "overlay": leg_overlay.attrib.get("val") if leg_overlay is not None else None,
            "font": leg_font,
        }

    title_el = root.find(".//c:chart/c:title", NS)
    auto_title_del = root.find(".//c:chart/c:autoTitleDeleted", NS)

    return {
        "chart_types": chart_types,
        "chartSpace_fill": cs_fill,
        "chartSpace_ln": cs_ln,
        "plotArea_fill": pa_fill,
        "plotArea_ln": pa_ln,
        "series_count": len(series_list),
        "series": series_list,
        "chart_dLbls": chart_dlbls,
        "axes": axes,
        "legend": leg_info,
        "has_title": title_el is not None,
        "autoTitleDeleted": auto_title_del.attrib.get("val") if auto_title_del is not None else None,
    }


def parse_table(tbl: ET.Element, theme_colors: dict[str, str], clr_map: dict[str, str], theme_fonts: dict[str, str]) -> dict[str, Any]:
    tblPr = tbl.find("a:tblPr", NS)
    tbl_attrs = dict(tblPr.attrib) if tblPr is not None else {}
    style_id_el = tblPr.find("a:tableStyleId", NS) if tblPr is not None else None
    style_id = style_id_el.text if style_id_el is not None else None

    grid_cols = [emu_to_in(c.attrib.get("w")) for c in tbl.findall("a:tblGrid/a:gridCol", NS)]
    rows_info = []
    for r_idx, tr in enumerate(tbl.findall("a:tr", NS)):
        h_in = emu_to_in(tr.attrib.get("h"))
        cells_info = []
        for c_idx, tc in enumerate(tr.findall("a:tc", NS)):
            if tc.attrib.get("hMerge") == "1" or tc.attrib.get("vMerge") == "1":
                continue
            tcPr = tc.find("a:tcPr", NS)
            fill = extract_fill(tcPr, theme_colors, clr_map)
            margins = {}
            borders = {}
            anchor = None
            if tcPr is not None:
                for attr in ("marL", "marR", "marT", "marB"):
                    if attr in tcPr.attrib:
                        margins[attr] = emu_to_in(tcPr.attrib[attr])
                anchor = tcPr.attrib.get("anchor")
                for b_tag in ("lnL", "lnR", "lnT", "lnB"):
                    b_el = tcPr.find(f"a:{b_tag}", NS)
                    if b_el is not None:
                        borders[b_tag] = extract_ln(b_el, theme_colors, clr_map)
            txt = extract_text_runs(tc.find("a:txBody", NS), theme_colors, clr_map, theme_fonts)
            first_sz = None
            first_b = None
            first_font = None
            first_clr = None
            first_algn = None
            for p in txt["paras"]:
                if first_algn is None and p.get("algn"):
                    first_algn = p["algn"]
                for run in p["runs"]:
                    if run.get("text", "").strip():
                        first_sz = run.get("sz")
                        first_b = run.get("bold")
                        first_font = run.get("font")
                        first_clr = run.get("color", {}).get("hex") if run.get("color") else None
                        break
                if first_sz is not None or first_clr is not None:
                    break
            cells_info.append({
                "col": c_idx,
                "fill": fill,
                "margins_in": margins,
                "anchor": anchor,
                "algn": first_algn,
                "borders": borders,
                "font": first_font,
                "sz": first_sz,
                "bold": first_b,
                "text_color": first_clr,
                "text_len": len(txt["text"]),
            })
        rows_info.append({"row": r_idx, "h_in": h_in, "cells": cells_info})

    return {
        "rows": len(rows_info),
        "cols": len(grid_cols),
        "col_widths_in": grid_cols,
        "tbl_attrs": tbl_attrs,
        "style_id": style_id,
        "row_samples": rows_info[:6],
    }


def walk_sp_tree(
    spTree: ET.Element,
    slide_rels: dict[str, dict[str, str]],
    zf: zipfile.ZipFile,
    theme_colors: dict[str, str],
    clr_map: dict[str, str],
    theme_fonts: dict[str, str],
    in_group: bool = False,
) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []
    for child in spTree:
        tag = child.tag.split("}")[-1]
        if tag == "sp":
            nv = child.find("p:nvSpPr/p:cNvPr", NS)
            nvPr = child.find("p:nvSpPr/p:nvPr", NS)
            ph = nvPr.find("p:ph", NS) if nvPr is not None else None
            spPr = child.find("p:spPr", NS)
            xfrm = extract_xfrm(spPr.find("a:xfrm", NS) if spPr is not None else None)
            prst = spPr.find("a:prstGeom", NS) if spPr is not None else None
            geom = prst.attrib.get("prst") if prst is not None else ("custGeom" if spPr is not None and spPr.find("a:custGeom", NS) is not None else None)
            adj = {}
            if prst is not None:
                for gd in prst.findall(".//a:gd", NS):
                    adj[gd.attrib.get("name", "")] = gd.attrib.get("fmla", "")
            fill = extract_fill(spPr, theme_colors, clr_map)
            ln = extract_ln(spPr.find("a:ln", NS) if spPr is not None else None, theme_colors, clr_map)
            tx = extract_text_runs(child.find("p:txBody", NS), theme_colors, clr_map, theme_fonts)
            items.append({
                "kind": "sp",
                "in_group": in_group,
                "name": nv.attrib.get("name", "") if nv is not None else "",
                "ph_type": ph.attrib.get("type", "body") if ph is not None else None,
                "ph_idx": ph.attrib.get("idx") if ph is not None else None,
                "geom": geom,
                "adj": adj,
                "xfrm": xfrm,
                "fill": fill,
                "ln": ln,
                "text_info": tx,
            })
        elif tag == "pic":
            nv = child.find("p:nvPicPr/p:cNvPr", NS)
            spPr = child.find("p:spPr", NS)
            xfrm = extract_xfrm(spPr.find("a:xfrm", NS) if spPr is not None else None)
            blip = child.find(".//a:blip", NS)
            rid = blip.attrib.get(f"{{{NS['r']}}}embed", "") if blip is not None else ""
            target = slide_rels.get(rid, {}).get("target", "")
            svg_blip = child.find(".//{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip")
            items.append({
                "kind": "pic",
                "in_group": in_group,
                "name": nv.attrib.get("name", "") if nv is not None else "",
                "xfrm": xfrm,
                "target": target,
                "is_svg": svg_blip is not None,
            })
        elif tag == "cxnSp":
            nv = child.find("p:nvCxnSpPr/p:cNvPr", NS)
            spPr = child.find("p:spPr", NS)
            xfrm = extract_xfrm(spPr.find("a:xfrm", NS) if spPr is not None else None)
            prst = spPr.find("a:prstGeom", NS) if spPr is not None else None
            ln = extract_ln(spPr.find("a:ln", NS) if spPr is not None else None, theme_colors, clr_map)
            items.append({
                "kind": "cxnSp",
                "in_group": in_group,
                "name": nv.attrib.get("name", "") if nv is not None else "",
                "geom": prst.attrib.get("prst") if prst is not None else None,
                "xfrm": xfrm,
                "ln": ln,
            })
        elif tag == "graphicFrame":
            nv = child.find("p:nvGraphicFramePr/p:cNvPr", NS)
            xfrm = extract_xfrm(child.find("p:xfrm", NS))
            tbl = child.find(".//a:tbl", NS)
            chart_ref = child.find(".//c:chart", NS)
            if tbl is not None:
                items.append({
                    "kind": "table",
                    "in_group": in_group,
                    "name": nv.attrib.get("name", "") if nv is not None else "",
                    "xfrm": xfrm,
                    "table": parse_table(tbl, theme_colors, clr_map, theme_fonts),
                })
            elif chart_ref is not None:
                rid = chart_ref.attrib.get(f"{{{NS['r']}}}id", "")
                chart_path = slide_rels.get(rid, {}).get("target", "")
                cdata = parse_chart(zf, chart_path, theme_colors, clr_map, theme_fonts) if chart_path in zf.namelist() else {}
                items.append({
                    "kind": "chart",
                    "in_group": in_group,
                    "name": nv.attrib.get("name", "") if nv is not None else "",
                    "xfrm": xfrm,
                    "chart_path": chart_path,
                    "chart": cdata,
                })
            else:
                gd = child.find(".//a:graphicData", NS)
                items.append({
                    "kind": "graphicFrame_other",
                    "in_group": in_group,
                    "name": nv.attrib.get("name", "") if nv is not None else "",
                    "xfrm": xfrm,
                    "uri": gd.attrib.get("uri", "") if gd is not None else "",
                })
        elif tag == "grpSp":
            nv = child.find("p:nvGrpSpPr/p:cNvPr", NS)
            grpSpPr = child.find("p:grpSpPr", NS)
            xfrm = extract_xfrm(grpSpPr.find("a:xfrm", NS) if grpSpPr is not None else None)
            sub = walk_sp_tree(child, slide_rels, zf, theme_colors, clr_map, theme_fonts, in_group=True)
            items.append({
                "kind": "grpSp",
                "in_group": in_group,
                "name": nv.attrib.get("name", "") if nv is not None else "",
                "xfrm": xfrm,
                "children": sub,
            })
    return items


def flatten_items(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    out = []
    for it in items:
        out.append(it)
        if it["kind"] == "grpSp":
            out.extend(flatten_items(it["children"]))
    return out


def analyze_deck(deck_path: str) -> dict[str, Any]:
    with zipfile.ZipFile(deck_path, "r") as zf:
        theme_colors, theme_fonts = parse_theme(zf)
        clr_map = parse_clr_map(zf)
        tbl_styles = parse_table_styles(zf)
        pres_info, slide_paths = parse_slide_order(zf)

        masters_info = {}
        for mname in sorted(n for n in zf.namelist() if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n)):
            mroot = ET.fromstring(zf.read(mname))
            mrels = parse_rels(zf, mname)
            spTree = mroot.find("p:cSld/p:spTree", NS)
            m_items = walk_sp_tree(spTree, mrels, zf, theme_colors, clr_map, theme_fonts) if spTree is not None else []
            masters_info[mname] = {"items": m_items}

        layouts_info = {}
        for lname in sorted(n for n in zf.namelist() if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n)):
            lroot = ET.fromstring(zf.read(lname))
            cSld = lroot.find("p:cSld", NS)
            layout_name = cSld.attrib.get("name", "") if cSld is not None else ""
            lrels = parse_rels(zf, lname)
            spTree = cSld.find("p:spTree", NS) if cSld is not None else None
            l_items = walk_sp_tree(spTree, lrels, zf, theme_colors, clr_map, theme_fonts) if spTree is not None else []
            layouts_info[lname] = {"layout_name": layout_name, "items": l_items}

        slides_data = []
        for idx, spath in enumerate(slide_paths, 1):
            sroot = ET.fromstring(zf.read(spath))
            srels = parse_rels(zf, spath)
            layout_target = next((v["target"] for v in srels.values() if v["type"] == "slideLayout"), "")
            cSld = sroot.find("p:cSld", NS)
            spTree = cSld.find("p:spTree", NS) if cSld is not None else None
            items = walk_sp_tree(spTree, srels, zf, theme_colors, clr_map, theme_fonts) if spTree is not None else []
            slides_data.append({
                "slide_num": idx,
                "path": spath,
                "layout_path": layout_target,
                "layout_name": layouts_info.get(layout_target, {}).get("layout_name", ""),
                "items": items,
            })

    return {
        "deck": deck_path,
        "pres_info": pres_info,
        "theme_colors": theme_colors,
        "theme_fonts": theme_fonts,
        "clr_map": clr_map,
        "table_styles": tbl_styles,
        "masters_info": masters_info,
        "layouts_info": layouts_info,
        "slides": slides_data,
    }


def _short_color(c: dict[str, Any] | None) -> str:
    if not c:
        return "none"
    return c.get("hex", str(c))


def report_charts(all_data: list[dict[str, Any]]) -> None:
    print("### NATIVE CHARTS REPORT ###")
    for d in all_data:
        bname = os.path.basename(d["deck"])
        charts = []
        for sl in d["slides"]:
            for it in flatten_items(sl["items"]):
                if it["kind"] == "chart":
                    charts.append((sl["slide_num"], it["xfrm"], it["chart"]))
        print(f"\n== {bname} ({len(charts)} charts) ==")
        type_counter = Counter()
        series_palette_counter = Counter()
        for snum, xf, ch in charts:
            ctypes = [ct["type"] + (f"[{ct['grouping']}/{ct['barDir']}]" if ct.get("grouping") or ct.get("barDir") else "") for ct in ch.get("chart_types", [])]
            type_counter[tuple(ctypes)] += 1
            scolors = []
            for s in ch.get("series", []):
                fc = _short_color(s.get("fill", {}).get("color") if s.get("fill") else None)
                lc = _short_color(s.get("ln", {}).get("color") if s.get("ln") and not s["ln"].get("noFill") else None)
                if fc != "none":
                    scolors.append(fc)
                elif lc != "none":
                    scolors.append(f"ln:{lc}")
                elif s.get("dPt_colors_sample"):
                    scolors.append("dPt:" + ",".join(s["dPt_colors_sample"][:6]))
            if scolors:
                series_palette_counter[tuple(scolors)] += 1
            print(f"  S{snum:02d} {ctypes} pos={xf} gap/ovl={[(ct.get('gapWidth'), ct.get('overlap'), ct.get('holeSize')) for ct in ch.get('chart_types', [])]}")
            print(f"       series({ch.get('series_count')}): {scolors}")
            print(f"       chart_dLbls={ch.get('chart_dLbls')} | ser_dLbls={[s.get('dLbls') for s in ch.get('series', []) if s.get('dLbls')][:2]}")
            print(f"       axes={[(a['kind'], a['pos'], 'del' if a['deleted'] else 'vis', 'grid' if a['has_majorGridlines'] else 'nogrid', _short_color(a['grid_ln'].get('color')) if a.get('grid_ln') else None, a['grid_ln'].get('w_pt') if a.get('grid_ln') else None, a['font']) for a in ch.get('axes', [])]}")
            print(f"       legend={ch.get('legend')} | title={ch.get('has_title')}")
        print(f"  Summary chart types: {dict(type_counter)}")
        print(f"  Top palettes: {series_palette_counter.most_common(5)}")


def report_tables(all_data: list[dict[str, Any]]) -> None:
    print("### TABLES & COMPARISON MATRICES REPORT ###")
    for d in all_data:
        bname = os.path.basename(d["deck"])
        tables = []
        for sl in d["slides"]:
            for it in flatten_items(sl["items"]):
                if it["kind"] == "table":
                    tables.append((sl["slide_num"], it["xfrm"], it["table"]))
        print(f"\n== {bname} ({len(tables)} tables) ==")
        for snum, xf, tbl in tables[:12]:
            r0 = tbl["row_samples"][0] if tbl["row_samples"] else None
            r1 = tbl["row_samples"][1] if len(tbl["row_samples"]) > 1 else None
            r2 = tbl["row_samples"][2] if len(tbl["row_samples"]) > 2 else None
            def _row_sig(r):
                if not r:
                    return None
                fills = Counter(_short_color(c["fill"].get("color") if c["fill"] and c["fill"].get("type") == "solid" else None) for c in r["cells"])
                tcols = Counter(c["text_color"] for c in r["cells"])
                szs = Counter(c["sz"] for c in r["cells"])
                fonts = Counter(c["font"] for c in r["cells"])
                algn = Counter((c["algn"], c["anchor"]) for c in r["cells"])
                margs = [c["margins_in"] for c in r["cells"] if c["margins_in"]][:1]
                brds = []
                for c in r["cells"][:2]:
                    for bk, bv in c["borders"].items():
                        if bv and not bv.get("noFill"):
                            brds.append((bk, bv.get("w_pt"), _short_color(bv.get("color"))))
                        elif bv and bv.get("noFill"):
                            brds.append((bk, "noFill"))
                return {
                    "h": r["h_in"],
                    "fills": dict(fills),
                    "tcols": dict(tcols),
                    "szs": dict(szs),
                    "fonts": dict(fonts),
                    "algn": dict(algn),
                    "margins": margs,
                    "borders_sample": brds[:6],
                }
            print(f"  S{snum:02d} {tbl['rows']}x{tbl['cols']} pos={xf} style={tbl['style_id']} attrs={tbl['tbl_attrs']}")
            print(f"       colW={tbl['col_widths_in']}")
            print(f"       R0(hdr): {_row_sig(r0)}")
            print(f"       R1(bdy): {_row_sig(r1)}")
            print(f"       R2(bdy): {_row_sig(r2)}")


def report_chrome(all_data: list[dict[str, Any]]) -> None:
    print("### CHROME / HEADER / FOOTER / ACCENT BARS REPORT ###")
    for d in all_data:
        bname = os.path.basename(d["deck"])
        pi = d["pres_info"]
        print(f"\n== {bname} ({pi['w_in']}x{pi['h_in']} in, {pi['slide_count']} slides) ==")
        # Master chrome
        for mname, minfo in d["masters_info"].items():
            m_flat = flatten_items(minfo["items"])
            print(f"  Master {os.path.basename(mname)} ({len(m_flat)} items):")
            for it in m_flat:
                if it["kind"] in ("sp", "pic", "cxnSp"):
                    xf = it.get("xfrm")
                    ti = it.get("text_info", {})
                    txt = ti.get("text", "").replace("\n", " | ")[:60]
                    fc = _short_color(it.get("fill", {}).get("color") if it.get("fill") and it["fill"].get("type") == "solid" else None)
                    lc = _short_color(it.get("ln", {}).get("color") if it.get("ln") and not it["ln"].get("noFill") else None)
                    print(f"    [{it['kind']}] ph={it.get('ph_type')} geom={it.get('geom')} xf={xf} fill={fc} ln={lc} txt={txt!r}")
        # Sample slides (first 4 content slides)
        for sl in d["slides"][:6]:
            flat = flatten_items(sl["items"])
            hdr_items = []
            ftr_items = []
            for it in flat:
                xf = it.get("xfrm")
                if not xf or xf["y"] is None:
                    continue
                if xf["y"] < 1.35:
                    ti = it.get("text_info", {})
                    runs = [(r.get("font"), r.get("sz"), r.get("bold"), _short_color(r.get("color"))) for p in ti.get("paras", []) for r in p.get("runs", []) if r.get("text", "").strip()]
                    fc = _short_color(it.get("fill", {}).get("color") if it.get("fill") and it["fill"].get("type") == "solid" else None)
                    lc = _short_color(it.get("ln", {}).get("color") if it.get("ln") and not it["ln"].get("noFill") else None)
                    lw = it.get("ln", {}).get("w_pt") if it.get("ln") else None
                    hdr_items.append((it["kind"], it.get("ph_type"), it.get("geom"), xf, fc, lc, lw, runs[:2], ti.get("text", "")[:45]))
                if xf["y"] >= pi["h_in"] - 0.75:
                    ti = it.get("text_info", {})
                    runs = [(r.get("font"), r.get("sz"), r.get("bold"), _short_color(r.get("color"))) for p in ti.get("paras", []) for r in p.get("runs", []) if r.get("text", "").strip()]
                    ftr_items.append((it["kind"], it.get("ph_type"), xf, runs[:2], ti.get("text", "")[:50]))
            print(f"  Slide {sl['slide_num']:02d} (layout={sl['layout_name']!r}):")
            for h in hdr_items:
                print(f"    TOP: {h}")
            for f in ftr_items:
                print(f"    BOT: {f}")


def report_grids_and_idioms(all_data: list[dict[str, Any]]) -> None:
    print("### LAYOUT GRIDS & CONSULTING VISUAL IDIOMS ###")
    for d in all_data:
        bname = os.path.basename(d["deck"])
        pi = d["pres_info"]
        print(f"\n== {bname} ({pi['w_in']}x{pi['h_in']} in) ==")
        geom_counter = Counter()
        round_rect_radii = Counter()
        chevron_samples = []
        circle_samples = []
        callout_samples = []
        grid_slides = []

        for sl in d["slides"]:
            flat = flatten_items(sl["items"])
            # Content-zone large containers (potential columns/cards/banners/matrices)
            cards = []
            charts_pos = []
            tables_pos = []
            for it in flat:
                xf = it.get("xfrm")
                if not xf or xf["w"] is None or xf["h"] is None:
                    continue
                if it["kind"] == "chart":
                    charts_pos.append(xf)
                elif it["kind"] == "table":
                    tables_pos.append(xf)
                elif it["kind"] == "sp":
                    g = it.get("geom")
                    if g:
                        geom_counter[g] += 1
                    if g == "roundRect" and it.get("adj"):
                        round_rect_radii[tuple(sorted(it["adj"].items()))] += 1
                    if g in ("chevron", "homePlate", "rightArrow", "pentagon", "leftRightArrow", "notchedRightArrow", "upArrow", "downArrow"):
                        fc = _short_color(it.get("fill", {}).get("color") if it.get("fill") and it["fill"].get("type") == "solid" else None)
                        ti = it.get("text_info", {})
                        runs = [(r.get("font"), r.get("sz"), r.get("bold"), _short_color(r.get("color"))) for p in ti.get("paras", []) for r in p.get("runs", []) if r.get("text", "").strip()]
                        chevron_samples.append((sl["slide_num"], g, xf, fc, runs[:1], ti.get("text", "")[:30]))
                    if g in ("ellipse", "pie", "arc", "chord", "donut") and xf["w"] <= 0.8 and xf["h"] <= 0.8:
                        fc = _short_color(it.get("fill", {}).get("color") if it.get("fill") and it["fill"].get("type") == "solid" else None)
                        lc = _short_color(it.get("ln", {}).get("color") if it.get("ln") and not it["ln"].get("noFill") else None)
                        circle_samples.append((sl["slide_num"], g, xf["w"], xf["h"], fc, lc, it.get("adj"), it.get("text_info", {}).get("text", "")[:15]))
                    # Cards / columns / callout boxes in body region
                    if xf["y"] >= 0.8 and xf["y2"] <= pi["h_in"] - 0.35 and xf["w"] >= 1.2 and xf["h"] >= 0.45:
                        fc = _short_color(it.get("fill", {}).get("color") if it.get("fill") and it["fill"].get("type") == "solid" else None)
                        lc = _short_color(it.get("ln", {}).get("color") if it.get("ln") and not it["ln"].get("noFill") else None)
                        lw = it.get("ln", {}).get("w_pt") if it.get("ln") else None
                        ti = it.get("text_info", {})
                        runs = [(r.get("font"), r.get("sz"), r.get("bold"), _short_color(r.get("color"))) for p in ti.get("paras", []) for r in p.get("runs", []) if r.get("text", "").strip()]
                        if fc != "none" or lc != "none":
                            cards.append((g, xf, fc, lc, lw, runs[:2], len(ti.get("text", ""))))

            if len(cards) >= 2 or charts_pos or tables_pos:
                grid_slides.append((sl["slide_num"], sl["layout_name"], len(cards), len(charts_pos), len(tables_pos), cards[:8], charts_pos, tables_pos))

        print(f"  Geometries: {dict(geom_counter.most_common(15))}")
        print(f"  RoundRect adj: {round_rect_radii.most_common(6)}")
        print(f"  Chevrons/Arrows ({len(chevron_samples)}): {chevron_samples[:8]}")
        print(f"  Small ellipses/pies/harvey ({len(circle_samples)}): {circle_samples[:12]}")
        print(f"  Sample structured slides ({len(grid_slides)} total):")
        for gs in grid_slides[:10]:
            snum, lname, nc, nch, ntb, crds, chps, tbps = gs
            print(f"    S{snum:02d} ({lname}) cards={nc} charts={nch} tables={ntb}")
            for c in crds[:6]:
                print(f"      card: geom={c[0]} xf=({c[1]['x']},{c[1]['y']},{c[1]['w']}x{c[1]['h']}) fill={c[2]} ln=({c[3]},{c[4]}pt) runs={c[5]} tlen={c[6]}")
            for ch in chps:
                print(f"      chart: xf=({ch['x']},{ch['y']},{ch['w']}x{ch['h']})")
            for tb in tbps:
                print(f"      table: xf=({tb['x']},{tb['y']},{tb['w']}x{tb['h']})")


def report_deep(all_data: list[dict[str, Any]]) -> None:
    """Comprehensive cross-corpus quantitative breakdown of all 5 catalog areas."""
    print("### DEEP CROSS-CORPUS FORENSIC AGGREGATION ###")
    total_slides = sum(d["pres_info"]["slide_count"] for d in all_data)
    print(f"Total decks: {len(all_data)} | Total slides: {total_slides}")

    # 1. Chrome, Title, Subhead, Footer, Slide Number, Divider, Logo, Top Tag
    print("\n--- 1. CHROME & LAYOUT PLACEHOLDERS ---")
    for d in all_data:
        bname = os.path.basename(d["deck"])
        ver = ""
        for m in d["masters_info"].values():
            for it in flatten_items(m["items"]):
                t = it.get("text_info", {}).get("text", "")
                if "IQVIA Template" in t:
                    ver = t.strip()
        # Check key layouts
        key_layouts = {}
        for lname, linfo in d["layouts_info"].items():
            nm = linfo["layout_name"]
            if nm in ("Title Only - IQVIA", "Title and Content - IQVIA", "Title and Content_Subhead - IQVIA", "Title and Subhead_Only - IQVIA", "1_Title and Content - IQVIA"):
                phs = []
                pics = []
                lines = []
                for it in flatten_items(linfo["items"]):
                    if it.get("ph_type"):
                        ti = it.get("text_info", {})
                        phs.append((it["ph_type"], it.get("ph_idx"), it["xfrm"]))
                    elif it["kind"] == "pic":
                        pics.append((it["name"], it["xfrm"], it["is_svg"], os.path.basename(it["target"])))
                    elif it["kind"] in ("sp", "cxnSp") and it.get("xfrm") and (it["xfrm"]["h"] or 9) < 0.08:
                        lines.append((it["kind"], it["xfrm"], _short_color(it.get("fill", {}).get("color") if it.get("fill") else None), _short_color(it.get("ln", {}).get("color") if it.get("ln") else None)))
                key_layouts[nm] = {"phs": phs, "pics": pics, "lines": lines}
        # Check actual slide title/subhead/footer/slide-num styling across slides
        title_runs = Counter()
        sub_runs = Counter()
        ftr_runs = Counter()
        sld_num_boxes = []
        top_tags = []
        dividers = []
        gf_uris = Counter()
        for sl in d["slides"]:
            for it in flatten_items(sl["items"]):
                if it["kind"] == "graphicFrame_other":
                    gf_uris[it.get("uri", "")] += 1
                xf = it.get("xfrm")
                if not xf:
                    continue
                ph = it.get("ph_type")
                ti = it.get("text_info", {})
                runs = [(r.get("font"), r.get("sz"), r.get("bold"), _short_color(r.get("color"))) for p in ti.get("paras", []) for r in p.get("runs", []) if r.get("text", "").strip()]
                if ph == "title":
                    for rn in runs[:2]:
                        title_runs[(xf["x"], xf["y"], xf["w"], xf["h"], rn)] += 1
                elif ph == "sldNum":
                    sld_num_boxes.append((xf, runs[:1]))
                elif ph == "ftr":
                    for rn in runs[:1]:
                        ftr_runs[(xf["x"], xf["y"], rn)] += 1
                elif it["kind"] == "sp" and xf["y"] is not None and 0.8 <= xf["y"] <= 1.35 and xf["w"] and xf["w"] >= 5.0 and xf["h"] and xf["h"] <= 0.6 and ti.get("text", "").strip():
                    for rn in runs[:1]:
                        sub_runs[(xf["x"], xf["y"], rn)] += 1
                elif it["kind"] == "sp" and xf["y"] is not None and xf["y"] <= 0.15 and xf["x"] is not None and xf["x"] >= 10.0 and xf["h"] and xf["h"] <= 0.45:
                    fc = _short_color(it.get("fill", {}).get("color") if it.get("fill") else None)
                    top_tags.append((sl["slide_num"], xf, fc, runs[:1], ti.get("text", "")[:25]))
                elif it["kind"] in ("cxnSp", "sp") and xf["w"] and xf["w"] >= 8.0 and (xf["h"] or 0) <= 0.05 and xf["y"] and xf["y"] <= 1.6:
                    lc = _short_color(it.get("ln", {}).get("color") if it.get("ln") else None)
                    lw = it.get("ln", {}).get("w_pt") if it.get("ln") else None
                    dividers.append((sl["slide_num"], xf["x"], xf["y"], xf["w"], lc, lw))
        print(f"\n  DECK: {bname} | Template={ver} | gf_uris={dict(gf_uris)}")
        print(f"    Key layouts: {key_layouts}")
        print(f"    Top title styles: {title_runs.most_common(3)}")
        print(f"    Subhead styles: {sub_runs.most_common(3)}")
        print(f"    Footer styles: {ftr_runs.most_common(3)}")
        print(f"    SlideNum samples: {sld_num_boxes[:2]} (count={len(sld_num_boxes)})")
        print(f"    Top-right section pills ({len(top_tags)}): {top_tags[:3]}")
        print(f"    Header dividers ({len(dividers)}): {dividers[:3]}")

    # 2. Detailed Charts
    print("\n--- 2. NATIVE CHARTS DEEP STATS ---")
    chart_type_cnt = Counter()
    gap_cnt = Counter()
    ovl_cnt = Counter()
    hole_cnt = Counter()
    grid_ln_cnt = Counter()
    ax_ln_cnt = Counter()
    ax_font_cnt = Counter()
    dlbl_cnt = Counter()
    leg_cnt = Counter()
    line_styles = []
    bubble_styles = []
    chart_space_fonts = Counter()

    for d in all_data:
        with zipfile.ZipFile(d["deck"], "r") as zf:
            tc, tf = d["theme_colors"], d["theme_fonts"]
            cm = d["clr_map"]
            for sl in d["slides"]:
                for it in flatten_items(sl["items"]):
                    if it["kind"] != "chart":
                        continue
                    ch = it["chart"]
                    cpath = it.get("chart_path", "")
                    if cpath in zf.namelist():
                        croot = ET.fromstring(zf.read(cpath))
                        cs_tx = extract_chart_txpr(croot.find("c:txPr", NS), tc, cm)
                        if cs_tx:
                            chart_space_fonts[(cs_tx.get("font"), cs_tx.get("sz"), _short_color(cs_tx.get("color")))] += 1
                    for ct in ch.get("chart_types", []):
                        chart_type_cnt[(ct["type"], ct.get("grouping"), ct.get("barDir"))] += 1
                        if ct.get("gapWidth"):
                            gap_cnt[ct["gapWidth"]] += 1
                        if ct.get("overlap"):
                            ovl_cnt[ct["overlap"]] += 1
                        if ct.get("holeSize"):
                            hole_cnt[ct["holeSize"]] += 1
                        if ct["type"] == "lineChart":
                            for s in ch.get("series", []):
                                if s["chart_type"] == "lineChart":
                                    ln = s.get("ln") or {}
                                    line_styles.append((os.path.basename(d["deck"]), sl["slide_num"], ln.get("w_pt"), _short_color(ln.get("color")), ln.get("dash"), s.get("marker")))
                        if ct["type"] == "bubbleChart":
                            for s in ch.get("series", []):
                                if s["chart_type"] == "bubbleChart":
                                    fc = s.get("fill", {}).get("color") if s.get("fill") else None
                                    ln = s.get("ln") or {}
                                    bubble_styles.append((os.path.basename(d["deck"]), sl["slide_num"], fc, ln.get("w_pt"), _short_color(ln.get("color")), s.get("dLbls")))
                    for ax in ch.get("axes", []):
                        if ax.get("has_majorGridlines") and ax.get("grid_ln"):
                            gl = ax["grid_ln"]
                            grid_ln_cnt[(ax["kind"], gl.get("w_pt"), _short_color(gl.get("color")), gl.get("dash"))] += 1
                        elif ax.get("has_majorGridlines"):
                            grid_ln_cnt[(ax["kind"], "default_grid")] += 1
                        if ax.get("ax_ln"):
                            al = ax["ax_ln"]
                            ax_ln_cnt[(ax["kind"], al.get("noFill"), al.get("w_pt"), _short_color(al.get("color")))] += 1
                        if ax.get("font"):
                            af = ax["font"]
                            ax_font_cnt[(ax["kind"], af.get("font"), af.get("sz"), af.get("bold"), _short_color(af.get("color")))] += 1
                    for dl in ch.get("chart_dLbls", []):
                        f = dl.get("font") or {}
                        dlbl_cnt[(dl.get("dLblPos"), dl.get("showVal"), dl.get("showPercent"), dl.get("numFmt"), f.get("font"), f.get("sz"), f.get("bold"), _short_color(f.get("color")))] += 1
                    for s in ch.get("series", []):
                        if s.get("dLbls"):
                            dl = s["dLbls"]
                            f = dl.get("font") or {}
                            dlbl_cnt[("ser", dl.get("dLblPos"), dl.get("showVal"), dl.get("showPercent"), dl.get("numFmt"), f.get("font"), f.get("sz"), f.get("bold"), _short_color(f.get("color")))] += 1
                    leg = ch.get("legend")
                    if leg:
                        lf = leg.get("font") or {}
                        leg_cnt[(leg.get("pos"), leg.get("overlay"), lf.get("font"), lf.get("sz"), _short_color(lf.get("color")))] += 1
                    else:
                        leg_cnt["NO_LEGEND"] += 1

    print(f"  Chart types: {chart_type_cnt.most_common()}")
    print(f"  gapWidth: {gap_cnt.most_common(10)} | overlap: {ovl_cnt.most_common(10)} | holeSize: {hole_cnt.most_common(10)}")
    print(f"  chartSpace txPr fonts: {chart_space_fonts.most_common(10)}")
    print(f"  Gridline styles: {grid_ln_cnt.most_common(15)}")
    print(f"  Axis line styles: {ax_ln_cnt.most_common(15)}")
    print(f"  Axis fonts: {ax_font_cnt.most_common(15)}")
    print(f"  dLbls patterns: {dlbl_cnt.most_common(15)}")
    print(f"  Legend patterns: {leg_cnt.most_common(15)}")
    print(f"  Line chart series samples ({len(line_styles)}): {line_styles[:12]}")
    print(f"  Bubble chart series samples ({len(bubble_styles)}): {bubble_styles[:10]}")

    # 3. Tables aggregate
    print("\n--- 3. TABLES DEEP STATS ---")
    tbl_styles = Counter()
    hdr_fills = Counter()
    hdr_tcols = Counter()
    hdr_szs = Counter()
    bdy_fills = Counter()
    bdy_szs = Counter()
    border_styles = Counter()
    pad_styles = Counter()
    total_tbls = 0
    for d in all_data:
        for sl in d["slides"]:
            for it in flatten_items(sl["items"]):
                if it["kind"] != "table":
                    continue
                total_tbls += 1
                tbl = it["table"]
                sname = d["table_styles"].get(tbl["style_id"], {}).get("name", tbl["style_id"])
                tbl_styles[sname] += 1
                for r in tbl["row_samples"]:
                    is_hdr = (r["row"] == 0)
                    for c in r["cells"]:
                        fc = _short_color(c["fill"].get("color") if c["fill"] and c["fill"].get("type") == "solid" else None)
                        if is_hdr:
                            hdr_fills[fc] += 1
                            hdr_tcols[c["text_color"]] += 1
                            hdr_szs[c["sz"]] += 1
                        else:
                            bdy_fills[fc] += 1
                            bdy_szs[c["sz"]] += 1
                        if c["margins_in"]:
                            pad_styles[tuple(sorted(c["margins_in"].items()))] += 1
                        for bk, bv in c["borders"].items():
                            if bv and not bv.get("noFill"):
                                border_styles[(bv.get("w_pt"), _short_color(bv.get("color")))] += 1
    print(f"  Total tables: {total_tbls}")
    print(f"  Table styles: {tbl_styles.most_common(10)}")
    print(f"  Header fills: {hdr_fills.most_common(12)}")
    print(f"  Header text colors: {hdr_tcols.most_common(10)}")
    print(f"  Header font sizes: {hdr_szs.most_common(10)}")
    print(f"  Body fills: {bdy_fills.most_common(12)}")
    print(f"  Body font sizes: {bdy_szs.most_common(10)}")
    print(f"  Cell borders (w_pt, hex): {border_styles.most_common(15)}")
    print(f"  Cell padding (in): {pad_styles.most_common(12)}")

    # 4. Consulting Visual Idioms: Callouts, KPI strips, Harvey balls, RAG badges, Icons/SVGs
    print("\n--- 4. CONSULTING VISUAL IDIOMS ---")
    callout_geoms = Counter()
    harvey_arcs = Counter()
    kpi_numbers = []
    icon_pics = Counter()
    rag_colors = Counter()
    for d in all_data:
        bname = os.path.basename(d["deck"])
        for sl in d["slides"]:
            for it in flatten_items(sl["items"]):
                if it["kind"] == "pic":
                    xf = it.get("xfrm")
                    if xf and xf["w"] and xf["h"] and xf["w"] <= 1.0 and xf["h"] <= 1.0:
                        icon_pics[(it["is_svg"], round(xf["w"], 2), round(xf["h"], 2))] += 1
                elif it["kind"] == "sp":
                    g = it.get("geom")
                    xf = it.get("xfrm")
                    fc = _short_color(it.get("fill", {}).get("color") if it.get("fill") and it["fill"].get("type") == "solid" else None)
                    lc = _short_color(it.get("ln", {}).get("color") if it.get("ln") and not it["ln"].get("noFill") else None)
                    lw = it.get("ln", {}).get("w_pt") if it.get("ln") else None
                    if g in ("wedgeRoundRectCallout", "wedgeRectCallout", "wedgeEllipseCallout", "accentBorderCallout2", "callout2"):
                        callout_geoms[(g, fc, lc, lw)] += 1
                    if g == "arc" and xf and xf["w"] and xf["w"] <= 0.6:
                        harvey_arcs[(round(xf["w"], 3), fc, lc, tuple(sorted((it.get("adj") or {}).items())))] += 1
                    if fc in ("#FCF0D3", "#FFFFCC", "#DBFFD6", "#D7F4D0", "#FFCCCC", "#E1EEF9", "#C6EFFF", "#B4E3FF", "#F2F2F2") and xf and xf["w"] and xf["w"] >= 1.5 and xf["y"] and xf["y"] >= 1.1:
                        callout_geoms[(f"tinted:{g}", fc, lc, lw)] += 1
                    ti = it.get("text_info", {})
                    for p in ti.get("paras", []):
                        for r in p.get("runs", []):
                            sz = r.get("sz")
                            txt = r.get("text", "").strip()
                            if sz and sz >= 24 and it.get("ph_type") not in ("title", "ctrTitle") and txt and len(txt) <= 18 and xf and xf["y"] and xf["y"] >= 1.1:
                                kpi_numbers.append((bname, sl["slide_num"], sz, r.get("bold"), _short_color(r.get("color")), fc, txt))
                    if fc in ("#43B02A", "#027123", "#027223", "#F0B323", "#FE8A12", "#DA291C", "#C00000", "#FF0000", "#00B050", "#FFC000") and xf and xf["w"] and xf["w"] <= 0.5 and xf["h"] and xf["h"] <= 0.5:
                        rag_colors[(g, round(xf["w"], 2), round(xf["h"], 2), fc)] += 1
    print(f"  Callout / tinted box patterns: {callout_geoms.most_common(20)}")
    print(f"  Harvey ball arcs: {harvey_arcs.most_common(15)}")
    print(f"  Small RAG dots/badges: {rag_colors.most_common(15)}")
    print(f"  Small icons/SVGs (<=1in): {icon_pics.most_common(15)}")
    print(f"  KPI big numbers (>=24pt in body, {len(kpi_numbers)}): {kpi_numbers[:20]}")


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--mode", choices=["overview", "charts", "tables", "chrome", "grids", "deep", "dump-json"], default="overview")
    parser.add_argument("--deck-idx", type=int, default=-1)
    parser.add_argument("--out", type=str, default="")
    args = parser.parse_args()

    decks = TARGET_DECKS if args.deck_idx < 0 else [TARGET_DECKS[args.deck_idx]]
    all_data = [analyze_deck(d) for d in decks]

    if args.mode == "overview":
        for d in all_data:
            pi = d["pres_info"]
            print("=" * 80)
            print(f"DECK: {os.path.basename(d['deck'])} | {pi['w_in']}x{pi['h_in']} in ({pi['slide_count']} slides)")
            print(f"  Theme Fonts: {d['theme_fonts']}")
            print(f"  Theme Colors: {d['theme_colors']}")
            print(f"  ClrMap: {d['clr_map']}")
            layouts_used = Counter(sl["layout_name"] for sl in d["slides"])
            print(f"  Layouts Used: {dict(layouts_used.most_common())}")
    elif args.mode == "charts":
        report_charts(all_data)
    elif args.mode == "tables":
        report_tables(all_data)
    elif args.mode == "chrome":
        report_chrome(all_data)
    elif args.mode == "grids":
        report_grids_and_idioms(all_data)
    elif args.mode == "deep":
        report_deep(all_data)
    elif args.mode == "dump-json":
        out_path = args.out or ".planning/phases/01-corpus-forensics/scratch_outputs.json"
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(all_data, f, indent=2)
        print(f"Wrote {out_path}")


if __name__ == "__main__":
    main()
