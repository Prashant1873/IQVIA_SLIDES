"""Forensic inspection script for IQVIA Pitch / Proposal / Approach / Framework decks.

Extracts exact OOXML coordinates, resolved theme/explicit colors, typography
(explicit + inherited), geometry primitives, table/chart structures, and PDF
page-stream geometry across the 5 assigned pitch/approach/framework files.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import zlib
import zipfile
from typing import Any
from xml.etree import ElementTree as ET

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

EMU_PER_INCH = 914400.0
EMU_PER_PT = 12700.0

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}

TARGET_PPTX = [
    r"Past Projects\Bayer_Allergy market assessment approach_1105_vF 1 (1).pptx",
    r"Past Projects\Sanofi Haemophilia\2809_IQVIA Proposal_Sanofi Hemophilia Landscape_vF.pptx",
    r"Past Projects\Sanofi RSV\Sanofi_GTM Strategy RSV Vaccines_Approach_07 08 2024 1.pptx",
    r"Past Projects\Sanofi Market Access\Market Access_Public Market Landscape_Framework_06May2025_STC.pptx",
]

TARGET_PDF = r"Past Projects\Sanofi Haemophilia\Fitusiran Strategy_Master Deck_vSTC.pdf"


def emu_to_in(val: int | float | None) -> float | None:
    if val is None:
        return None
    return round(val / EMU_PER_INCH, 3)


def emu_to_pt(val: int | float | None) -> float | None:
    if val is None:
        return None
    return round(val / EMU_PER_PT, 2)


def parse_theme(pptx_path: str) -> dict[str, Any]:
    """Extract theme color scheme and major/minor fonts from ppt/theme/theme*.xml."""
    themes: dict[str, Any] = {}
    with zipfile.ZipFile(pptx_path, "r") as zf:
        theme_files = sorted(n for n in zf.namelist() if re.match(r"ppt/theme/theme\d+\.xml", n))
        for tf in theme_files:
            root = ET.fromstring(zf.read(tf))
            clr_scheme = {}
            cs = root.find(".//a:clrScheme", NS)
            if cs is not None:
                for child in cs:
                    tag = child.tag.split("}")[-1]
                    srgb = child.find("a:srgbClr", NS)
                    sys_clr = child.find("a:sysClr", NS)
                    if srgb is not None:
                        clr_scheme[tag] = "#" + srgb.attrib.get("val", "").upper()
                    elif sys_clr is not None:
                        clr_scheme[tag] = "#" + sys_clr.attrib.get("lastClr", sys_clr.attrib.get("val", "")).upper()
            font_scheme = {}
            fs = root.find(".//a:fontScheme", NS)
            if fs is not None:
                for role in ("majorFont", "minorFont"):
                    el = fs.find(f"a:{role}/a:latin", NS)
                    if el is not None:
                        font_scheme[role] = el.attrib.get("typeface")
            themes[tf] = {
                "name": root.attrib.get("name"),
                "colors": clr_scheme,
                "fonts": font_scheme,
            }
    return themes


def resolve_color_el(clr_el: ET.Element | None, theme_colors: dict[str, str]) -> dict[str, Any] | None:
    """Resolve an <a:srgbClr> or <a:schemeClr> (with optional modifiers) to dict."""
    if clr_el is None:
        return None
    tag = clr_el.tag.split("}")[-1]
    mods = {}
    for mod in clr_el:
        mtag = mod.tag.split("}")[-1]
        mods[mtag] = mod.attrib.get("val")
    if tag == "srgbClr":
        hx = "#" + clr_el.attrib.get("val", "").upper()
        return {"type": "srgb", "hex": hx, "mods": mods or None}
    if tag == "schemeClr":
        scheme = clr_el.attrib.get("val", "")
        mapped = {
            "tx1": "dk1",
            "tx2": "dk2",
            "bg1": "lt1",
            "bg2": "lt2",
        }.get(scheme, scheme)
        base_hex = theme_colors.get(mapped)
        return {"type": "scheme", "scheme": scheme, "base_hex": base_hex, "mods": mods or None}
    if tag == "prstClr":
        return {"type": "preset", "val": clr_el.attrib.get("val"), "mods": mods or None}
    return {"type": tag, "attrib": dict(clr_el.attrib)}


def extract_fill(sp_pr: ET.Element | None, theme_colors: dict[str, str]) -> dict[str, Any] | None:
    if sp_pr is None:
        return None
    if sp_pr.find("a:noFill", NS) is not None:
        return {"kind": "noFill"}
    solid = sp_pr.find("a:solidFill", NS)
    if solid is not None and len(solid):
        return {"kind": "solid", "color": resolve_color_el(solid[0], theme_colors)}
    grad = sp_pr.find("a:gradFill", NS)
    if grad is not None:
        stops = []
        for gs in grad.findall(".//a:gs", NS):
            pos = gs.attrib.get("pos")
            clr = resolve_color_el(gs[0], theme_colors) if len(gs) else None
            stops.append({"pos": pos, "color": clr})
        return {"kind": "gradient", "stops": stops}
    if sp_pr.find("a:blipFill", NS) is not None:
        return {"kind": "blipFill"}
    if sp_pr.find("a:pattFill", NS) is not None:
        return {"kind": "pattFill"}
    return None


def extract_line(sp_pr: ET.Element | None, theme_colors: dict[str, str]) -> dict[str, Any] | None:
    if sp_pr is None:
        return None
    ln = sp_pr.find("a:ln", NS)
    if ln is None:
        return None
    if ln.find("a:noFill", NS) is not None:
        return {"kind": "noFill"}
    w_emu = ln.attrib.get("w")
    w_pt = round(int(w_emu) / EMU_PER_PT, 2) if w_emu else None
    solid = ln.find("a:solidFill", NS)
    clr = resolve_color_el(solid[0], theme_colors) if (solid is not None and len(solid)) else None
    dash_el = ln.find("a:prstDash", NS)
    dash = dash_el.attrib.get("val") if dash_el is not None else None
    return {"width_pt": w_pt, "color": clr, "dash": dash}


def extract_geom(sp_pr: ET.Element | None) -> dict[str, Any] | None:
    if sp_pr is None:
        return None
    pg = sp_pr.find("a:prstGeom", NS)
    if pg is None:
        if sp_pr.find("a:custGeom", NS) is not None:
            return {"prst": "custGeom"}
        return None
    av = {}
    av_lst = pg.find("a:avLst", NS)
    if av_lst is not None:
        for gd in av_lst.findall("a:gd", NS):
            av[gd.attrib.get("name", "")] = gd.attrib.get("fmla", "")
    return {"prst": pg.attrib.get("prst"), "av": av or None}


def extract_text_info(el: ET.Element, theme_colors: dict[str, str]) -> dict[str, Any] | None:
    tx_body = el.find("p:txBody", NS)
    if tx_body is None:
        tx_body = el.find("a:txBody", NS)
    if tx_body is None:
        return None
    body_pr = tx_body.find("a:bodyPr", NS)
    margins = None
    anchor = None
    if body_pr is not None:
        margins = {
            k: emu_to_in(int(body_pr.attrib[k]))
            for k in ("lIns", "tIns", "rIns", "bIns")
            if k in body_pr.attrib
        }
        anchor = body_pr.attrib.get("anchor")
    paras = []
    for p in tx_body.findall("a:p", NS):
        p_pr = p.find("a:pPr", NS)
        p_info: dict[str, Any] = {}
        if p_pr is not None:
            if "algn" in p_pr.attrib:
                p_info["algn"] = p_pr.attrib["algn"]
            if "lvl" in p_pr.attrib:
                p_info["lvl"] = int(p_pr.attrib["lvl"])
            bu_char = p_pr.find("a:buChar", NS)
            if bu_char is not None:
                p_info["buChar"] = bu_char.attrib.get("char")
            if p_pr.find("a:buAutoNum", NS) is not None:
                p_info["buAutoNum"] = p_pr.find("a:buAutoNum", NS).attrib.get("type")
            if p_pr.find("a:buNone", NS) is not None:
                p_info["buNone"] = True
        runs = []
        full_text_parts = []
        for child in p:
            ctag = child.tag.split("}")[-1]
            if ctag in ("r", "fld"):
                t_el = child.find("a:t", NS)
                txt = t_el.text if (t_el is not None and t_el.text) else ""
                full_text_parts.append(txt)
                r_pr = child.find("a:rPr", NS)
                r_style: dict[str, Any] = {}
                if r_pr is not None:
                    if "sz" in r_pr.attrib:
                        r_style["sz_pt"] = round(int(r_pr.attrib["sz"]) / 100.0, 2)
                    if "b" in r_pr.attrib:
                        r_style["b"] = r_pr.attrib["b"] == "1"
                    if "i" in r_pr.attrib:
                        r_style["i"] = r_pr.attrib["i"] == "1"
                    latin = r_pr.find("a:latin", NS)
                    if latin is not None:
                        r_style["font"] = latin.attrib.get("typeface")
                    sf = r_pr.find("a:solidFill", NS)
                    if sf is not None and len(sf):
                        r_style["color"] = resolve_color_el(sf[0], theme_colors)
                runs.append({"text": txt, "style": r_style})
            elif ctag == "br":
                full_text_parts.append("\n")
        full_text = "".join(full_text_parts).strip()
        if full_text or runs:
            paras.append({"text": full_text, "p_info": p_info, "runs": runs})
    if not paras:
        return None
    return {"margins_in": margins, "anchor": anchor, "paragraphs": paras}


def inspect_shape_element(sh, theme_colors: dict[str, str]) -> dict[str, Any]:
    el = sh._element
    x = emu_to_in(sh.left)
    y = emu_to_in(sh.top)
    w = emu_to_in(sh.width)
    h = emu_to_in(sh.height)
    info: dict[str, Any] = {
        "name": sh.name,
        "type": str(sh.shape_type).split(".")[-1].split(" ")[0],
        "box_in": [x, y, w, h],
    }
    if sh.is_placeholder:
        ph = sh.placeholder_format
        info["placeholder"] = {"idx": ph.idx, "type": str(ph.type).split(".")[-1].split(" ")[0]}

    sp_pr = el.find("p:spPr", NS)
    if sp_pr is not None:
        geom = extract_geom(sp_pr)
        if geom:
            info["geom"] = geom
        fill = extract_fill(sp_pr, theme_colors)
        if fill:
            info["fill"] = fill
        line = extract_line(sp_pr, theme_colors)
        if line:
            info["line"] = line

    p_style = el.find("p:style", NS)
    if p_style is not None:
        fill_ref = p_style.find("a:fillRef", NS)
        if fill_ref is not None and fill_ref.attrib.get("idx", "0") != "0" and len(fill_ref):
            info["style_fillRef"] = {
                "idx": fill_ref.attrib.get("idx"),
                "color": resolve_color_el(fill_ref[0], theme_colors),
            }

    tx = extract_text_info(el, theme_colors)
    if tx:
        info["text"] = tx

    if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
        children = [inspect_shape_element(child, theme_colors) for child in sh.shapes]
        info["children"] = children

    if sh.has_table:
        tbl = sh.table
        rows_info = []
        for row in tbl.rows:
            row_cells = []
            for cell in row.cells:
                tc = cell._tc
                tc_pr = tc.find("a:tcPr", NS)
                c_fill = extract_fill(tc_pr, theme_colors) if tc_pr is not None else None
                c_tx = extract_text_info(tc, theme_colors)
                row_cells.append({
                    "fill": c_fill,
                    "text": " | ".join(p["text"] for p in c_tx["paragraphs"]) if c_tx else "",
                    "first_run_style": (
                        c_tx["paragraphs"][0]["runs"][0]["style"]
                        if c_tx and c_tx["paragraphs"] and c_tx["paragraphs"][0]["runs"]
                        else None
                    ),
                })
            rows_info.append({"height_in": emu_to_in(row.height), "cells": row_cells})
        info["table"] = {
            "rows": len(tbl.rows),
            "cols": len(tbl.columns),
            "col_widths_in": [emu_to_in(c.width) for c in tbl.columns],
            "sample_rows": rows_info[:6],
        }

    if sh.has_chart:
        ch = sh.chart
        info["chart"] = {
            "chart_type": str(ch.chart_type),
            "has_legend": ch.has_legend,
        }

    return info


def inspect_layouts(prs: Presentation, theme_colors: dict[str, str]) -> list[dict[str, Any]]:
    layouts_data = []
    for m_idx, master in enumerate(prs.slide_masters):
        for l_idx, layout in enumerate(master.slide_layouts):
            l_el = layout._element
            bg = l_el.find("p:cSld/p:bg", NS)
            bg_info = None
            if bg is not None:
                bg_pr = bg.find("p:bgPr", NS)
                if bg_pr is not None:
                    bg_info = extract_fill(bg_pr, theme_colors)
            shapes = [inspect_shape_element(sh, theme_colors) for sh in layout.shapes]
            layouts_data.append({
                "master_idx": m_idx,
                "layout_idx": l_idx,
                "name": layout.name,
                "bg": bg_info,
                "shapes": shapes,
            })
    return layouts_data


def inspect_pptx(pptx_path: str) -> dict[str, Any]:
    themes = parse_theme(pptx_path)
    primary_theme_colors = next(iter(themes.values()))["colors"] if themes else {}
    prs = Presentation(pptx_path)

    layouts = inspect_layouts(prs, primary_theme_colors)
    slides_data = []
    for s_idx, slide in enumerate(prs.slides, 1):
        s_el = slide._element
        bg = s_el.find("p:cSld/p:bg", NS)
        bg_info = None
        if bg is not None:
            bg_pr = bg.find("p:bgPr", NS)
            if bg_pr is not None:
                bg_info = extract_fill(bg_pr, primary_theme_colors)
        slides_data.append({
            "slide_num": s_idx,
            "layout_name": slide.slide_layout.name,
            "bg": bg_info,
            "shapes": [inspect_shape_element(sh, primary_theme_colors) for sh in slide.shapes],
        })

    return {
        "file": os.path.basename(pptx_path),
        "path": pptx_path,
        "width_in": emu_to_in(prs.slide_width),
        "height_in": emu_to_in(prs.slide_height),
        "slide_count": len(prs.slides),
        "themes": themes,
        "layouts": layouts,
        "slides": slides_data,
    }


def inspect_pdf(pdf_path: str) -> dict[str, Any]:
    with open(pdf_path, "rb") as f:
        data = f.read()

    mboxes = [m.decode("latin1").strip() for m in re.findall(rb"/MediaBox\s*\[([^\]]+)\]", data)]
    fonts = sorted(set(x.decode("latin1", "replace") for x in re.findall(rb"/BaseFont\s*/([^\s/\[\]<>()]+)", data)))

    raw_titles = re.findall(rb"/Title\s*\(((?:\\.|[^\\)])*)\)", data)
    titles = []
    for rt in raw_titles:
        if rt.startswith(b"\xfe\xff"):
            try:
                t = rt[2:].decode("utf-16-be", "replace")
            except Exception:
                t = rt.decode("latin1", "replace")
        else:
            t = rt.decode("latin1", "replace")
        t = t.replace(r"\(", "(").replace(r"\)", ")").replace("\x19", "'")
        titles.append(t)

    streams = list(re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", data, re.S))
    page_streams = []
    for idx, sm in enumerate(streams):
        try:
            dec = zlib.decompress(sm.group(1)).decode("latin1", "replace")
        except Exception:
            continue
        if "BT" in dec or "re" in dec:
            rgbs = re.findall(r"([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+rg", dec)
            hex_colors = sorted({
                "#{:02X}{:02X}{:02X}".format(
                    min(255, int(round(float(r) * 255))),
                    min(255, int(round(float(g) * 255))),
                    min(255, int(round(float(b) * 255))),
                )
                for r, g, b in rgbs
            })
            font_sizes = sorted(set(re.findall(r"/F\d+\s+([\d.]+)\s+Tf", dec)))
            page_streams.append({
                "stream_idx": idx,
                "len": len(dec),
                "rgb_hex": hex_colors,
                "font_sizes_pt": font_sizes,
                "has_iqvia_template_tag": "IQVIA" in dec and "Template" in dec,
            })

    return {
        "file": os.path.basename(pdf_path),
        "media_boxes": sorted(set(mboxes)),
        "page_count_approx": len(re.findall(rb"/Type\s*/Page\b(?!s)", data)),
        "base_fonts": fonts,
        "outline_titles": titles,
        "decompressed_graphic_streams": len(page_streams),
        "sample_streams": page_streams[:10],
    }


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--deck", type=int, default=-1, help="Index 0-3 of PPTX deck, 4 for PDF, -1 for summary")
    parser.add_argument("--slides", type=str, default="", help="Comma-separated 1-based slide numbers to print")
    parser.add_argument("--layouts", action="store_true", help="Include layout details")
    parser.add_argument("--json-out", type=str, default="", help="Optional path to dump full JSON")
    args = parser.parse_args()

    if args.json_out:
        all_data = {
            "pptx": [inspect_pptx(p) for p in TARGET_PPTX],
            "pdf": inspect_pdf(TARGET_PDF),
        }
        with open(args.json_out, "w", encoding="utf-8") as f:
            json.dump(all_data, f, indent=2, ensure_ascii=False)
        print(f"Wrote {args.json_out}")
        return

    if args.deck == 4:
        print(json.dumps(inspect_pdf(TARGET_PDF), indent=2, ensure_ascii=False))
        return

    if 0 <= args.deck < len(TARGET_PPTX):
        d = inspect_pptx(TARGET_PPTX[args.deck])
        if args.slides:
            wanted = {int(x) for x in args.slides.split(",") if x.strip()}
            d["slides"] = [s for s in d["slides"] if s["slide_num"] in wanted]
        if not args.layouts:
            used = {s["layout_name"] for s in d["slides"]}
            d["layouts"] = [l for l in d["layouts"] if l["name"] in used]
        print(json.dumps(d, indent=2, ensure_ascii=False))
        return

    for i, p in enumerate(TARGET_PPTX):
        d = inspect_pptx(p)
        print(f"[{i}] {d['file']} | {d['width_in']}x{d['height_in']} in | {d['slide_count']} slides")
        for tname, tinfo in d["themes"].items():
            print(f"    Theme {tname}: fonts={tinfo['fonts']} colors={tinfo['colors']}")
    pdf_info = inspect_pdf(TARGET_PDF)
    print(f"[4] {pdf_info['file']} | pages~={pdf_info['page_count_approx']} | mbox={pdf_info['media_boxes']}")
    print(f"    Fonts: {pdf_info['base_fonts']}")


if __name__ == "__main__":
    main()
