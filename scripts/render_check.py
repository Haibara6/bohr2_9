#!/usr/bin/env python3
"""render_check.py — render a deck to PDF and PNG previews and record QA.

The editable deck must ship with real rendered previews for inspection.
Prefer LibreOffice (soffice) to convert pptx->pdf, then pdftoppm for PNGs.
If a renderer is missing, record it honestly instead of fabricating previews.

Usage:
  python3 render_check.py --deck deck.pptx --out work/render [--dpi 120]
"""
from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
from pathlib import Path


def have(cmd: str) -> bool:
    return shutil.which(cmd) is not None


def soffice_candidates() -> list[str]:
    for c in ("soffice", "libreoffice"):
        if have(c):
            return [c]
    # Windows common install paths, best effort
    for p in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if Path(p).exists():
            return [p]
    return []


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--dpi", type=int, default=120)
    args = ap.parse_args(argv)

    deck = Path(args.deck)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    result = {"ok": False, "deck": str(deck), "pdf": None, "images": [], "warnings": []}
    if not deck.exists():
        result["error"] = f"deck not found: {deck}"
        print(json.dumps(result, ensure_ascii=False))
        return 2

    soffice = soffice_candidates()
    pdf = None
    if soffice:
        try:
            p = subprocess.run(
                soffice + ["--headless", "--convert-to", "pdf", "--outdir", str(out), str(deck)],
                capture_output=True, text=True, timeout=180,
            )
            cand = out / (deck.stem + ".pdf")
            if cand.exists():
                pdf = cand
            else:
                result["warnings"].append(f"soffice returned {p.returncode}: {p.stderr.strip()[:200]}")
        except Exception as e:
            result["warnings"].append(f"soffice exception: {e}")
    else:
        result["warnings"].append("no office renderer found; pptx->pdf skipped")

    if pdf and have("pdftoppm"):
        try:
            p = subprocess.run(
                ["pdftoppm", "-png", "-r", str(args.dpi), str(pdf), str(out / "page")],
                capture_output=True, text=True,
            )
            result["images"] = sorted(str(f) for f in out.glob("page-*.png"))
            if not result["images"]:
                result["warnings"].append(f"pdftoppm produced no images: {p.stderr.strip()[:200]}")
        except Exception as e:
            result["warnings"].append(f"pdftoppm exception: {e}")

    result["pdf"] = str(pdf) if pdf else None
    result["page_count"] = len(result["images"])
    result["ok"] = pdf is not None and len(result["images"]) > 0

    # Lightweight overflow/clip heuristic: content touching the page edge is the
    # most common sign of clipped figures or overflowing text. It is a signal for
    # the agent to inspect that page, not a verdict.
    result["pages"] = []
    try:
        from PIL import Image
        for img_path in result["images"]:
            im = Image.open(img_path).convert("L")
            W, H = im.size
            px = im.load()
            minx, miny, maxx, maxy = W, H, -1, -1
            edge_contact = False
            for yy in range(0, H, 2):
                for xx in range(0, W, 2):
                    if px[xx, yy] < 235:
                        if xx < minx: minx = xx
                        if xx > maxx: maxx = xx
                        if yy < miny: miny = yy
                        if yy > maxy: maxy = yy
                        if xx <= 2 or xx >= W - 3 or yy <= 2 or yy >= H - 3:
                            edge_contact = True
            if maxx < minx:
                minx = miny = maxx = maxy = 0
            result["pages"].append({
                "image": img_path, "size": [W, H],
                "content_bbox": [minx, miny, maxx, maxy],
                "edge_contact": edge_contact,
            })
    except Exception as e:
        result["warnings"].append(f"page analysis skipped: {e}")

    qa = out / "qa.json"
    qa.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    result["qa"] = str(qa)
    print(json.dumps(result, ensure_ascii=False))
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())
