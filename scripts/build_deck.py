#!/usr/bin/env python3
"""build_deck.py — deterministic academic deck builder.

Reads a page-level outline (JSON) and emits an editable .pptx plus a
per-slide evidence manifest. Two engines:

  1. python-pptx engine (preferred): opens the supplied template, adds slides
     on the template's own layouts, and fills title/body/picture placeholders
     and speaker notes WITHOUT touching the master/layout definitions.
  2. Minimal-OOXML engine (fallback, stdlib only): writes a valid, openable
     .pptx with a clean built-in design and speaker notes. It cannot inherit
     the template master; it records that limitation honestly.

The outline JSON schema is documented in assets/outline.schema.json.

Usage:
  python3 build_deck.py --outline outline.json --template template.pptx \
      --out deck.pptx [--figure-dir figures] [--title "…"]

Exit codes: 0 ok, 2 usage error, 3 invalid outline, 4 write failure.
"""
from __future__ import annotations

import argparse
import json
import shutil
import sys
import zipfile
from pathlib import Path

OUTLINE_KEYS = ("case_id", "title", "slides")
SLIDE_KEYS = ("role", "title", "bullets", "notes", "evidence", "image")


# --------------------------------------------------------------------------- #
# outline helpers
# --------------------------------------------------------------------------- #
def load_outline(path: str) -> dict:
    p = Path(path)
    if not p.exists():
        raise ValueError(f"outline not found: {p}")
    try:
        data = json.loads(p.read_text(encoding="utf-8-sig"))
    except json.JSONDecodeError as e:
        raise ValueError(f"outline is not valid JSON: {e}") from e
    for key in OUTLINE_KEYS:
        if key not in data:
            raise ValueError(f"outline missing required key: {key}")
    if not isinstance(data["slides"], list) or not data["slides"]:
        raise ValueError("outline.slides must be a non-empty list")
    return data


def image_path(figure_dir: str | None, rel: str) -> Path | None:
    if not rel:
        return None
    base = Path(figure_dir) if figure_dir else Path(".")
    cand = base / rel
    if cand.exists():
        return cand
    # also try the bare relative path against cwd
    if Path(rel).exists():
        return Path(rel)
    return None


# --------------------------------------------------------------------------- #
# engine 1: python-pptx
# --------------------------------------------------------------------------- #
def build_with_python_pptx(outline: dict, template: str | None, figure_dir: str | None, out: str, title_override: str | None) -> dict:
    from pptx import Presentation
    from pptx.util import Emu, Inches, Pt
    from pptx.enum.text import PP_ALIGN
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.dml.color import RGBColor

    template_path = Path(template) if template else None
    if template_path and template_path.exists() and template_path.suffix.lower() == ".pptx":
        try:
            prs = Presentation(str(template_path))
            base = "template"
        except Exception:
            prs = Presentation()
            base = "default"
    else:
        prs = Presentation()
        base = "default"

    # 16:9 unless the template already fixed the size.
    if base == "default":
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

    SW, SH = prs.slide_width, prs.slide_height

    def find_ph(slide, *types):
        for sh in slide.placeholders:
            try:
                if sh.placeholder_format.type in types:
                    return sh
            except Exception:
                continue
        return None

    def pick_layout(role: str):
        layouts = prs.slide_layouts
        if not layouts:
            return None
        role = (role or "").lower()
        if role == "title":
            for l in layouts:
                if find_ph(l, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.TITLE) is not None:
                    return l
            return layouts[0]
        if role == "section":
            for l in layouts:
                if find_ph(l, PP_PLACEHOLDER.TITLE) is not None:
                    return l
            return layouts[0]
        # content-ish roles: prefer a layout with a body placeholder
        for l in layouts:
            if find_ph(l, PP_PLACEHOLDER.BODY) is not None:
                return l
        # fall back to any layout with a title
        for l in layouts:
            if find_ph(l, PP_PLACEHOLDER.TITLE) is not None:
                return l
        return layouts[0]

    def set_title(slide, text):
        ph = find_ph(slide, PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
        if ph is not None:
            ph.text = text
            return
        # add a fallback title box
        box = slide.shapes.add_textbox(Inches(0.6), Inches(0.35), SW - Inches(1.2), Inches(0.9))
        tf = box.text_frame
        tf.text = text
        tf.paragraphs[0].font.size = Pt(28)
        tf.paragraphs[0].font.bold = True

    def fill_body(slide, bullets):
        ph = find_ph(slide, PP_PLACEHOLDER.BODY)
        if ph is not None and bullets:
            tf = ph.text_frame
            tf.text = bullets[0]
            for b in bullets[1:]:
                p = tf.add_paragraph()
                p.text = b
                p.level = 0
            return
        if not bullets:
            return
        box = slide.shapes.add_textbox(Inches(0.6), Inches(1.5), SW - Inches(1.2), SH - Inches(2.2))
        tf = box.text_frame
        tf.word_wrap = True
        tf.text = bullets[0]
        for b in bullets[1:]:
            p = tf.add_paragraph()
            p.text = b
            p.level = 0

    def add_image(slide, img: dict):
        src = image_path(figure_dir, img.get("path", ""))
        if not src:
            return False
        ph = find_ph(slide, PP_PLACEHOLDER.PICTURE)
        max_w = int(SW * 0.62)
        max_h = int(SH * 0.62)
        if ph is not None:
            w, h = fit(Path(src), ph.width, ph.height)
            try:
                pic = ph.insert_picture(str(src))
                pic.width, pic.height = w, h
                return True
            except Exception:
                pass
        w, h = fit(Path(src), Emu(max_w), Emu(max_h))
        left = SW - w - Inches(0.5)
        top = int(SH * 0.30)
        slide.shapes.add_picture(str(src), left, top, width=w, height=h)
        return True

    def fit(src: Path, max_w, max_h) -> tuple:
        try:
            from PIL import Image
            iw, ih = Image.open(src).size
        except Exception:
            iw, ih = 4, 3
        ratio = min(max_w / iw, max_h / ih) if iw and ih else 1.0
        return int(iw * ratio), int(ih * ratio)

    def set_notes(slide, text):
        try:
            slide.notes_slide.notes_text_frame.text = text or ""
        except Exception:
            pass

    manifest = {"case_id": outline.get("case_id"), "title": title_override or outline.get("title", ""),
                "engine": "python-pptx", "template": base, "slides": []}
    deck_title = title_override or outline.get("title", "") or "Academic Presentation"

    for i, s in enumerate(outline["slides"]):
        role = s.get("role", "content")
        layout = pick_layout(role)
        slide = prs.slides.add_slide(layout)
        set_title(slide, s.get("title") or deck_title)
        fill_body(slide, [str(b) for b in (s.get("bullets") or [])])
        img_ok = False
        if s.get("image"):
            img_ok = add_image(slide, s["image"])
        notes = s.get("notes") or ""
        ev = "; ".join(f"{e.get('ref','?')} (p.{e.get('page','?')})" for e in (s.get("evidence") or []))
        set_notes(slide, (notes + (("\n\nEvidence: " + ev) if ev else "")).strip())
        manifest["slides"].append({
            "index": i + 1, "role": role, "title": s.get("title", ""),
            "bullets_count": len(s.get("bullets") or []),
            "image_inserted": img_ok, "image_requested": bool(s.get("image")),
            "evidence": s.get("evidence") or [],
            "notes_chars": len(notes),
        })

    prs.save(out)
    return manifest


# --------------------------------------------------------------------------- #
# engine 2: minimal OOXML (stdlib only)
# --------------------------------------------------------------------------- #
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"


def _esc(txt: str) -> str:
    return (txt.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;").replace("'", "&apos;"))


def build_minimal_pptx(outline: dict, figure_dir: str | None, out: str, title_override: str | None) -> dict:
    deck_title = title_override or outline.get("title", "") or "Academic Presentation"
    slides = outline["slides"]

    ct_parts = []
    rel_parts = []
    slide_xml = []
    slide_rels = []
    notes_xml = []
    notes_rels = []
    media = []

    # collect images first (deterministic order)
    for i, s in enumerate(slides):
        src = image_path(figure_dir, (s.get("image") or {}).get("path", "")) if s.get("image") else None
        if src:
            media.append((i + 1, src))

    def slides_xml():
        ids = "".join(
            f'<p:sldId id="{256 + i}" r:id="rId{3 + i}"/>' for i in range(len(slides))
        )
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<p:presentation xmlns:a="{_NS_A}" xmlns:r="{_NS_R}" xmlns:p="{_NS_P}">'
            f'<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            f'<p:sldIdLst>{ids}</p:sldIdLst>'
            f'<p:sldSz cx="12192000" cy="6858000" type="screen16x9"/>'
            f'<p:notesSz cx="6858000" cy="9144000"/>'
            f'</p:presentation>'
        )

    def pres_rels_xml():
        lines = [
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
        ]
        for i in range(len(slides)):
            lines.append(
                f'<Relationship Id="rId{3 + i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i + 1}.xml"/>'
            )
        return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{_NS_REL}">' + "".join(lines) + "</Relationships>"

    def bullet_shape_xml(bullets, x=762000, y=1371600, w=6858000, h=4800000):
        paras = []
        for b in bullets:
            paras.append(
                f'<a:p><a:r><a:rPr lang="en-US" sz="1800" dirty="0"><a:solidFill><a:srgbClr val="1F2937"/></a:solidFill></a:rPr><a:t>{_esc(b)}</a:t></a:r></a:p>'
            )
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{2}" name="Content"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr><a:lstStyle/>'
            + "".join(paras) + f'</p:txBody></p:sp>'
        )

    def title_shape_xml(title, y=274320):
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{1}" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="762000" y="{y}"/><a:ext cx="10668000" cy="731520"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr><a:lstStyle/>'
            f'<a:p><a:r><a:rPr lang="en-US" sz="2800" b="1" dirty="0"><a:solidFill><a:srgbClr val="111827"/></a:solidFill></a:rPr><a:t>{_esc(title)}</a:t></a:r></a:p>'
            f'</p:txBody></p:sp>'
        )

    def pic_shape_xml(rId, cx=5486400, cy=4114800, x=6705600, y=1676400):
        return (
            f'<p:pic><p:nvPicPr><p:cNvPr id="{3}" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="rId{rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
        )

    for i, s in enumerate(slides, start=1):
        bullets = [str(b) for b in (s.get("bullets") or [])]
        shapes = [title_shape_xml(s.get("title") or deck_title)]
        # image on the right when present
        rel_id_pic = None
        for (idx, src) in media:
            if idx == i:
                rel_id_pic = 3  # rId1 = layout, rId2 = notesSlide, rId3 = image
                shapes.append(pic_shape_xml(3))
                break
        # bullets take the left column when a picture is present
        bw = 6096000 if rel_id_pic else 6858000
        if bullets:
            shapes.append(bullet_shape_xml(bullets, w=bw))
        slide_xml.append(
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<p:sld xmlns:a="{_NS_A}" xmlns:r="{_NS_R}" xmlns:p="{_NS_P}">'
            f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            + "".join(shapes) + f'</p:spTree></p:cSld><p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>'
            f'</p:sld>'
        )
        rels = [
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>',
            f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{i}.xml"/>',
        ]
        if rel_id_pic:
            rels.append(f'<Relationship Id="rId{rel_id_pic}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image{i}.png"/>')
        slide_rels.append(f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{_NS_REL}">' + "".join(rels) + "</Relationships>")

        notes = s.get("notes") or ""
        ev = "; ".join(f"{e.get('ref','?')} (p.{e.get('page','?')})" for e in (s.get("evidence") or []))
        full_notes = (notes + (("\n\nEvidence: " + ev) if ev else "")).strip()
        notes_xml.append(
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<p:notes xmlns:a="{_NS_A}" xmlns:r="{_NS_R}" xmlns:p="{_NS_P}">'
            f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="685800" y="685800"/><a:ext cx="5943600" cy="5334000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>'
            f'<a:p><a:r><a:rPr lang="en-US" sz="1200" dirty="0"/><a:t>{_esc(full_notes)}</a:t></a:r></a:p>'
            f'</p:txBody></p:sp></p:spTree></p:cSld>'
            f'<p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>'
            f'</p:notes>'
        )
        notes_rels.append(
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{_NS_REL}">'
            f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{i}.xml"/>'
            f'</Relationships>'
        )

    ct_overrides = [
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
        '<Default Extension="png" ContentType="image/png"/>',
        '<Default Extension="jpeg" ContentType="image/jpeg"/>',
        '<Default Extension="jpg" ContentType="image/jpeg"/>',
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    for i in range(1, len(slides) + 1):
        ct_overrides.append(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')
        ct_overrides.append(f'<Override PartName="/ppt/notesSlides/notesSlide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>')

    def content_types_xml():
        return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="{_NS_CT}">' + "".join(ct_overrides) + "</Types>"

    def root_rels_xml():
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{_NS_REL}">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
            '</Relationships>'
        )

    # --- minimal master / layout / theme ---
    master_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<p:sldMaster xmlns:a="{_NS_A}" xmlns:r="{_NS_R}" xmlns:p="{_NS_P}">'
        f'<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
        f'<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        f'</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
        f'<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
        f'<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>'
        f'</p:sldMaster>'
    )
    master_rels_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{_NS_REL}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
        '</Relationships>'
    )
    layout_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<p:sldLayout xmlns:a="{_NS_A}" xmlns:r="{_NS_R}" xmlns:p="{_NS_P}">'
        f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        f'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        f'</p:spTree></p:cSld><p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>'
        f'</p:sldLayout>'
    )
    layout_rels_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="{_NS_REL}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
        '</Relationships>'
    )
    theme_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<a:theme xmlns:a="{_NS_A}" name="Minimal">'
        f'<a:themeElements><a:clrScheme name="Minimal">'
        f'<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
        f'<a:dk2><a:srgbClr val="1F2937"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>'
        f'<a:accent1><a:srgbClr val="2563EB"/></a:accent1><a:accent2><a:srgbClr val="0F766E"/></a:accent2>'
        f'<a:accent3><a:srgbClr val="B45309"/></a:accent3><a:accent4><a:srgbClr val="7C3AED"/></a:accent4>'
        f'<a:accent5><a:srgbClr val="DB2777"/></a:accent5><a:accent6><a:srgbClr val="0891B2"/></a:accent6>'
        f'<a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>'
        f'</a:clrScheme>'
        f'<a:fontScheme name="Minimal"><a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>'
        f'<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
        f'<a:fmtScheme name="Minimal"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
        f'<a:lnStyleLst><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
        f'<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
        f'<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
        f'</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>'
    )
    core_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        f'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        f'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f'<dc:title>{_esc(deck_title)}</dc:title><dc:creator>academic-slide-deck</dc:creator></cp:coreProperties>'
    )
    app_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        f'<Application>academic-slide-deck</Application></Properties>'
    )

    # assemble the zip
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types_xml())
        z.writestr("_rels/.rels", root_rels_xml())
        z.writestr("docProps/core.xml", core_xml)
        z.writestr("docProps/app.xml", app_xml)
        z.writestr("ppt/presentation.xml", slides_xml())
        z.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml())
        z.writestr("ppt/slideMasters/slideMaster1.xml", master_xml)
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rels_xml)
        z.writestr("ppt/slideLayouts/slideLayout1.xml", layout_xml)
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", layout_rels_xml)
        z.writestr("ppt/theme/theme1.xml", theme_xml)
        for i in range(len(slides)):
            z.writestr(f"ppt/slides/slide{i + 1}.xml", slide_xml[i])
            z.writestr(f"ppt/slides/_rels/slide{i + 1}.xml.rels", slide_rels[i])
            z.writestr(f"ppt/notesSlides/notesSlide{i + 1}.xml", notes_xml[i])
            z.writestr(f"ppt/notesSlides/_rels/notesSlide{i + 1}.xml.rels", notes_rels[i])
        for (idx, src) in media:
            z.write(str(src), f"ppt/media/image{idx}.png")

    manifest = {"case_id": outline.get("case_id"), "title": deck_title, "engine": "minimal-ooxml",
                "template": "none", "slides": []}
    for i, s in enumerate(slides, start=1):
        manifest["slides"].append({
            "index": i, "role": s.get("role", "content"), "title": s.get("title", ""),
            "bullets_count": len(s.get("bullets") or []),
            "image_inserted": any(idx == i for (idx, _) in media),
            "image_requested": bool(s.get("image")),
            "evidence": s.get("evidence") or [],
            "notes_chars": len(s.get("notes") or ""),
        })
    return manifest


def ensure_pptx() -> bool:
    """Return True if python-pptx is importable (installing it if feasible)."""
    try:
        import pptx  # noqa: F401
        return True
    except Exception:
        pass
    import subprocess
    try:
        p = subprocess.run(
            [sys.executable, "-m", "pip", "install", "--quiet", "python-pptx"],
            capture_output=True, text=True, timeout=120,
        )
        if p.returncode != 0:
            print(f"note: pip install python-pptx failed: {p.stderr.strip()[:160]}", file=sys.stderr)
            return False
        import importlib
        importlib.invalidate_caches()
        import pptx  # noqa: F401
        return True
    except Exception as e:
        print(f"note: cannot install python-pptx: {e}", file=sys.stderr)
        return False


# --------------------------------------------------------------------------- #
def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Build an academic deck from an outline JSON.")
    ap.add_argument("--outline", required=True)
    ap.add_argument("--template", default=None)
    ap.add_argument("--out", required=True)
    ap.add_argument("--figure-dir", default=None)
    ap.add_argument("--title", default=None)
    args = ap.parse_args(argv)

    try:
        outline = load_outline(args.outline)
    except ValueError as e:
        print(f"error: {e}", file=sys.stderr)
        return 3

    manifest = None
    used_engine = "minimal-ooxml"
    try:
        if ensure_pptx():
            manifest = build_with_python_pptx(outline, args.template, args.figure_dir, args.out, args.title)
            used_engine = manifest.get("engine", "python-pptx")
        else:
            manifest = build_minimal_pptx(outline, args.figure_dir, args.out, args.title)
    except Exception as e:
        # python-pptx failed for some reason -> fall back to the stdlib engine
        print(f"note: python-pptx engine failed ({e}); using minimal OOXML engine", file=sys.stderr)
        manifest = build_minimal_pptx(outline, args.figure_dir, args.out, args.title)
        used_engine = "minimal-ooxml"

    if manifest is None:
        print("error: no deck produced", file=sys.stderr)
        return 4

    manifest_path = Path(args.out).with_suffix(".evidence.json")
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"ok": True, "out": args.out, "engine": used_engine,
                      "evidence": str(manifest_path), "slides": len(manifest["slides"])},
                     ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
