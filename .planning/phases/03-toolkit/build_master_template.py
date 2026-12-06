"""Build the sanitized, client-data-free IQVIA 2026 (V4.0.0) master PPTX template.

Reads the local V4.0.0 source deck from Past Projects/, strips every content slide,
notes slide, chart, embedding, unused media asset, and project/author metadata,
replaces layout footer placeholder strings with generic IQVIA placeholders, and
writes toolkit/assets/iqvia_2026_master.pptx.
"""

from __future__ import annotations

import os
import re
import shutil
from lxml import etree as LET
import zipfile
from pathlib import Path

from pptx import Presentation

SOURCE_PPTX = Path("Past Projects/Brand Diagnosis_Anti-allergy market assessment_vP.pptx")
OUTPUT_PPTX = Path("toolkit/assets/iqvia_2026_master.pptx")

CLIENT_STRINGS = [
    ("Brand Diagnosis | Anti-Allergy Market Assessment | Sept 2026", "IQVIA Consulting | Presentation Title | Month 2026"),
    ("Brand Diagnosis", "Presentation Title"),
    ("Anti-Allergy Market Assessment", "Client Engagement"),
]

FORBIDDEN_KEYWORDS = [
    "bayer",
    "sanofi",
    "ajanta",
    "drl",
    "allergy",
    "fitusiran",
    "rezurock",
    "met xl",
    "statin",
    "hemophilia",
    "haemophilia",
    "rsv",
    "aditi",
    "mahek",
    "brand diagnosis",
]

STRIP_PREFIXES = (
    "ppt/slides/",
    "ppt/notesSlides/",
    "ppt/charts/",
    "ppt/embeddings/",
    "ppt/diagrams/",
    "ppt/customXml/",
    "ppt/tags/",
    "ppt/comments",
    "ppt/authors.xml",
    "ppt/changesInfos/",
    "customXml/",
    "docMetadata/",
    "docProps/custom.xml",
    "docProps/thumbnail.",
)


def _clean_presentation_xml(data: bytes) -> bytes:
    root = LET.fromstring(data)
    p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    for tag in ("sldIdLst", "custDataLst"):
        el = root.find(f"{{{p_ns}}}{tag}")
        if el is not None:
            root.remove(el)
    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


def _clean_presentation_rels(data: bytes) -> bytes:
    root = LET.fromstring(data)
    for rel in list(root):
        rtype = rel.attrib.get("Type", "")
        target = rel.attrib.get("Target", "")
        if (
            rtype.endswith("/slide")
            or "slides/" in target
            or "notesSlides" in target
            or "authors.xml" in target
            or "changesInfos" in target
            or "tags/" in target
            or "customXml" in target
        ):
            root.remove(rel)
    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


def _clean_root_rels(data: bytes) -> bytes:
    root = LET.fromstring(data)
    for rel in list(root):
        target = rel.attrib.get("Target", "").lstrip("/")
        if target.startswith(STRIP_PREFIXES) or "customXml" in target or "docMetadata" in target:
            root.remove(rel)
    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


def _clean_master_or_layout_rels(data: bytes) -> bytes:
    root = LET.fromstring(data)
    for rel in list(root):
        rtype = rel.attrib.get("Type", "")
        target = rel.attrib.get("Target", "")
        if (
            "embeddings/" in target
            or "tags/" in target
            or rtype.endswith("/oleObject")
            or rtype.endswith("/tags")
        ):
            root.remove(rel)
    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


def _clean_master_or_layout_xml(data: bytes) -> bytes:
    text = data.decode("utf-8")
    for old, new in CLIENT_STRINGS:
        text = text.replace(old, new)
    root = LET.fromstring(text.encode("utf-8"))
    # Strip <p:custDataLst> (which holds <p:tags>) and <p:graphicFrame> containing <p:oleObj>
    for el in list(root.iter()):
        local = LET.QName(el).localname if isinstance(el.tag, str) else ""
        if local in ("custDataLst", "tags"):
            parent = el.getparent()
            if parent is not None:
                parent.remove(el)
        elif local == "graphicFrame":
            has_ole = any(
                isinstance(child.tag, str) and LET.QName(child).localname == "oleObj"
                for child in el.iter()
            )
            if has_ole:
                parent = el.getparent()
                if parent is not None:
                    parent.remove(el)
    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


def _clean_content_types(data: bytes, kept_parts: set[str]) -> bytes:
    root = LET.fromstring(data)
    for elem in list(root):
        if isinstance(elem.tag, str) and elem.tag.endswith("}Override"):
            part = elem.attrib.get("PartName", "").lstrip("/")
            if part.startswith(STRIP_PREFIXES) or part not in kept_parts:
                root.remove(elem)
    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


def _sanitize_core_props() -> bytes:
    return (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        b'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        b'xmlns:dcterms="http://purl.org/dc/terms/" '
        b'xmlns:dcmitype="http://purl.org/dc/dcmitype/" '
        b'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        b"<dc:title>IQVIA 2026 Pitch Deck Master Template</dc:title>"
        b"<dc:creator>IQVIA Consulting</dc:creator>"
        b"<cp:lastModifiedBy>IQVIA Consulting</cp:lastModifiedBy>"
        b"<cp:revision>1</cp:revision>"
        b"</cp:coreProperties>"
    )


def _sanitize_app_props() -> bytes:
    return (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
        b'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
        b"<Template>IQVIA_2026_V4.0.0</Template>"
        b"<TotalTime>0</TotalTime>"
        b"<Words>0</Words>"
        b"<Application>Microsoft Office PowerPoint</Application>"
        b"<PresentationFormat>Widescreen</PresentationFormat>"
        b"<Paragraphs>0</Paragraphs>"
        b"<Slides>0</Slides>"
        b"<Notes>0</Notes>"
        b"<HiddenSlides>0</HiddenSlides>"
        b"<MMClips>0</MMClips>"
        b"<ScaleCrop>false</ScaleCrop>"
        b"<Company>IQVIA</Company>"
        b"<SharedDoc>false</SharedDoc>"
        b"<AppVersion>16.0000</AppVersion>"
        b"</Properties>"
    )


def _collect_master_layout_media(zf: zipfile.ZipFile) -> set[str]:
    referenced: set[str] = set()
    for name in zf.namelist():
        if re.match(r"ppt/(slideMasters|slideLayouts|notesMasters|handoutMasters|theme)/_rels/.*\.rels$", name):
            root = LET.fromstring(zf.read(name))
            for rel in root:
                tgt = rel.attrib.get("Target", "")
                if "media/" in tgt:
                    referenced.add("ppt/media/" + tgt.split("media/")[-1])
    return referenced


def build_sanitized_master(src: Path = SOURCE_PPTX, dst: Path = OUTPUT_PPTX) -> None:
    if not src.exists():
        raise FileNotFoundError(f"Source corpus deck not found: {src}")
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp_dst = dst.with_suffix(".tmp.pptx")

    with zipfile.ZipFile(src, "r") as zin:
        kept_media = _collect_master_layout_media(zin)
        kept_entries: dict[str, bytes] = {}

        for item in zin.infolist():
            name = item.filename
            if name.startswith(STRIP_PREFIXES):
                continue
            if name.startswith("ppt/media/") and name not in kept_media:
                continue

            raw = zin.read(name)
            if name == "ppt/presentation.xml":
                raw = _clean_presentation_xml(raw)
            elif name == "_rels/.rels":
                raw = _clean_root_rels(raw)
            elif name == "ppt/_rels/presentation.xml.rels":
                raw = _clean_presentation_rels(raw)
            elif name == "docProps/core.xml":
                raw = _sanitize_core_props()
            elif name == "docProps/app.xml":
                raw = _sanitize_app_props()
            elif name.endswith(".rels") and re.match(
                r"ppt/(slideMasters|slideLayouts|notesMasters|handoutMasters)/_rels/.*\.rels$", name
            ):
                raw = _clean_master_or_layout_rels(raw)
            elif name.endswith(".xml") and re.match(
                r"ppt/(slideMasters|slideLayouts|notesMasters|handoutMasters)/.*\.xml$", name
            ):
                raw = _clean_master_or_layout_xml(raw)

            kept_entries[name] = raw

        kept_parts = set(kept_entries.keys())
        if "[Content_Types].xml" in kept_entries:
            kept_entries["[Content_Types].xml"] = _clean_content_types(
                kept_entries["[Content_Types].xml"], kept_parts
            )

    if tmp_dst.exists():
        tmp_dst.unlink()

    with zipfile.ZipFile(tmp_dst, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in kept_entries.items():
            zout.writestr(name, data)

    shutil.move(str(tmp_dst), str(dst))

    # Validate via python-pptx and confidential keyword scan
    prs = Presentation(str(dst))
    assert len(prs.slides) == 0, f"Expected 0 slides, found {len(prs.slides)}"
    assert len(prs.slide_layouts) == 35, f"Expected 35 V4.0.0 layouts, found {len(prs.slide_layouts)}"
    assert prs.slide_width == 12192000 and prs.slide_height == 6858000, "Unexpected canvas dimensions"

    with zipfile.ZipFile(dst, "r") as zchk:
        all_names = set(zchk.namelist())
        for name in all_names:
            if name.endswith(".rels"):
                root = LET.fromstring(zchk.read(name))
                base = name.rsplit("/_rels/", 1)[0] if "/_rels/" in name else ""
                for rel in root:
                    if rel.attrib.get("TargetMode") == "External":
                        continue
                    tgt = rel.attrib.get("Target", "")
                    if tgt.startswith("/"):
                        resolved = tgt.lstrip("/")
                    else:
                        stack: list[str] = []
                        for part in (base.split("/") + tgt.split("/")):
                            if not part or part == ".":
                                continue
                            if part == "..":
                                if stack:
                                    stack.pop()
                            else:
                                stack.append(part)
                        resolved = "/".join(stack)
                    assert resolved in all_names, f"Dangling relationship in {name}: {tgt} -> {resolved}"
            if name.endswith(".xml") or name.endswith(".rels"):
                body = zchk.read(name).decode("utf-8", "ignore").lower()
                for kw in FORBIDDEN_KEYWORDS:
                    assert kw not in body, f"Confidential keyword '{kw}' leaked in {name}"

    print(
        f"Sanitized master written to {dst} "
        f"(size={dst.stat().st_size:,} bytes, slides={len(prs.slides)}, "
        f"layouts={len(prs.slide_layouts)}, media={len(kept_media)})"
    )


if __name__ == "__main__":
    build_sanitized_master()
