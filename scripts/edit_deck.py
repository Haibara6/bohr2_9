#!/usr/bin/env python3
"""edit_deck.py — apply localized edits to an EXISTING deck without rebuilding it.

Use when the case provides a starting deck and asks to adapt/compress/expand
specific slides. Only the slides listed in the edit manifest are changed; all
other slides and the master/layouts stay untouched.

Requires python-pptx. If it is unavailable, run
  python3 -m pip install --quiet python-pptx
or fall back to scripts/build_deck.py with a full outline.

Usage:
  python3 edit_deck.py --deck deck.pptx --edits edits.json \
      --out deck.v2.pptx [--figure-dir figures]

edits.json:
  {"case_id":"...","slides":[
     {"index":1,"title":"new title","bullets":["b1","b2"],
      "notes":"new speaker note",
      "image":{"path":"figures/fig3.png","mode":"reuse"}}
  ]}
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def load_json(path: str) -> dict:
    p = Path(path)
    if not p.exists():
        print(f"error: not found: {p}", file=sys.stderr)
        sys.exit(2)
    return json.loads(p.read_text(encoding="utf-8-sig"))


def find_ph(slide, *types):
    try:
        for sh in slide.placeholders:
            try:
                if sh.placeholder_format.type in types:
                    return sh
            except Exception:
                continue
    except Exception:
        return None
    return None


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--edits", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--figure-dir", default=None)
    args = ap.parse_args(argv)

    try:
        from pptx import Presentation
        from pptx.util import Inches
        from pptx.enum.shapes import PP_PLACEHOLDER
    except Exception as e:
        print(f"error: python-pptx unavailable ({e}); run `pip install python-pptx` "
              f"or rebuild from scratch with build_deck.py", file=sys.stderr)
        return 3

    deck = Path(args.deck)
    if not deck.exists():
        print(f"error: deck not found: {deck}", file=sys.stderr)
        return 2

    edits = load_json(args.edits)
    slides = edits.get("slides", [])
    if not slides:
        print("error: edits.slides is empty", file=sys.stderr)
        return 2

    prs = Presentation(str(deck))
    SW, SH = prs.slide_width, prs.slide_height
    manifest = {"case_id": edits.get("case_id"), "deck": str(deck), "edited_slides": []}

    for e in slides:
        idx = int(e.get("index", 0))
        if idx < 1 or idx > len(prs.slides):
            manifest.setdefault("warnings", []).append(f"slide index {idx} out of range; skipped")
            continue
        slide = prs.slides[idx - 1]
        changed = []

        if "title" in e and e["title"] is not None:
            ph = find_ph(slide, PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
            if ph is not None:
                ph.text = str(e["title"])
                changed.append("title")
        if "bullets" in e and isinstance(e["bullets"], list):
            ph = find_ph(slide, PP_PLACEHOLDER.BODY)
            if ph is not None and e["bullets"]:
                tf = ph.text_frame
                tf.text = str(e["bullets"][0])
                for b in e["bullets"][1:]:
                    p = tf.add_paragraph()
                    p.text = str(b)
                    p.level = 0
                changed.append("bullets")
        if "notes" in e and e["notes"] is not None:
            try:
                slide.notes_slide.notes_text_frame.text = str(e["notes"])
                changed.append("notes")
            except Exception:
                pass
        img = e.get("image")
        if img and img.get("mode") in ("reuse", "redraw") and img.get("path"):
            src = Path(args.figure_dir) / img["path"] if args.figure_dir else Path(img["path"])
            if not src.exists():
                src = Path(img["path"])
            if src.exists():
                try:
                    ph = find_ph(slide, PP_PLACEHOLDER.PICTURE)
                    if ph is not None:
                        pic = ph.insert_picture(str(src))
                    else:
                        from PIL import Image
                        iw, ih = Image.open(src).size
                        ratio = min(int(SW * 0.5) / iw, int(SH * 0.55) / ih)
                        left = SW - int(iw * ratio) - Inches(0.4)
                        top = int(SH * 0.32)
                        pic = slide.shapes.add_picture(str(src), left, top, width=int(iw * ratio), height=int(ih * ratio))
                    changed.append("image")
                except Exception as ex:
                    manifest.setdefault("warnings", []).append(f"slide {idx} image failed: {ex}")

        manifest["edited_slides"].append({"index": idx, "changed": changed})

    prs.save(args.out)
    mpath = Path(args.out).with_suffix(".edit.json")
    mpath.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"ok": True, "out": args.out, "edited": manifest["edited_slides"],
                      "manifest": str(mpath)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
