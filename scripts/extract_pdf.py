#!/usr/bin/env python3
"""extract_pdf.py — extract text and page images from a research PDF.

Wraps the preinstalled poppler tools (pdftotext / pdftoppm). Produces a
manifest so downstream steps know exactly which pages and images exist.

Usage:
  python3 extract_pdf.py --pdf paper.pdf --out work/extract [--dpi 150] [--first N]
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


def run(cmd: list[str]) -> subprocess.CompletedProcess:
    return subprocess.run(cmd, capture_output=True, text=True)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--dpi", type=int, default=150)
    ap.add_argument("--first", type=int, default=0, help="only render the first N pages (0 = all)")
    args = ap.parse_args(argv)

    pdf = Path(args.pdf)
    out = Path(args.out)
    text_dir = out / "text"
    img_dir = out / "images"
    text_dir.mkdir(parents=True, exist_ok=True)
    img_dir.mkdir(parents=True, exist_ok=True)

    if not pdf.exists():
        print(json.dumps({"ok": False, "error": f"pdf not found: {pdf}"}))
        return 2

    result = {"ok": True, "pdf": str(pdf), "text": [], "images": [], "page_count": None,
              "warnings": []}

    if have("pdftotext"):
        try:
            full = out / "full.txt"
            p = run(["pdftotext", "-layout", str(pdf), str(full)])
            if p.returncode == 0 and full.exists():
                result["full_text"] = str(full)
                result["text"].append(str(full))
            else:
                result["warnings"].append(f"pdftotext full failed: {p.stderr.strip()[:200]}")
            # per-page text
            per = out / "page.txt"
            p = run(["pdftotext", "-layout", str(pdf), str(per)])
            if p.returncode == 0 and per.exists():
                # split page.txt by form-feed
                content = per.read_text(encoding="utf-8", errors="replace")
                pages = content.split("\f")
                for i, pg in enumerate(pages, start=1):
                    if pg.strip():
                        f = text_dir / f"page-{i:03d}.txt"
                        f.write_text(pg, encoding="utf-8")
                        result["text"].append(str(f))
                result["page_count"] = len([x for x in pages if x.strip()])
        except Exception as e:
            result["warnings"].append(f"pdftotext exception: {e}")
    else:
        result["warnings"].append("pdftotext not found; text extraction skipped")

    if have("pdftoppm"):
        try:
            base = img_dir / "page"
            cmd = ["pdftoppm", "-png", "-r", str(args.dpi)]
            if args.first and args.first > 0:
                cmd += ["-f", "1", "-l", str(args.first)]
            cmd += [str(pdf), str(base)]
            p = run(cmd)
            if p.returncode == 0:
                for f in sorted(img_dir.glob("page-*.png")):
                    result["images"].append(str(f))
            else:
                result["warnings"].append(f"pdftoppm failed: {p.stderr.strip()[:200]}")
        except Exception as e:
            result["warnings"].append(f"pdftoppm exception: {e}")
    else:
        result["warnings"].append("pdftoppm not found; page images skipped")

    if result["page_count"] is None:
        result["page_count"] = len(result["images"])

    manifest = out / "manifest.json"
    manifest.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    result["manifest"] = str(manifest)
    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
