#!/usr/bin/env python3
"""crop_image.py — crop a figure region out of a rendered page image.

Use when the only available figure is a full-page render from pdftoppm and the
case asks to insert the actual figure. The agent determines the bounding box by
viewing the page image; this script does the deterministic crop with PIL.

Usage:
  python3 crop_image.py --in page-005.png --out figures/fig3.png --box "x,y,w,h"
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--in", dest="src", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--box", required=True, help="x,y,w,h in pixels")
    args = ap.parse_args(argv)

    try:
        from PIL import Image
    except Exception as e:
        print(json.dumps({"ok": False, "error": f"PIL unavailable: {e}"}))
        return 3

    src = Path(args.src)
    if not src.exists():
        print(json.dumps({"ok": False, "error": f"not found: {src}"}))
        return 2
    try:
        x, y, w, h = [int(v) for v in args.box.split(",")]
    except Exception:
        print(json.dumps({"ok": False, "error": "box must be x,y,w,h integers"}))
        return 2

    img = Image.open(src)
    W, H = img.size
    x = max(0, x); y = max(0, y)
    x2 = min(W, x + w); y2 = min(H, y + h)
    if x2 <= x or y2 <= y:
        print(json.dumps({"ok": False, "error": "empty crop region"}))
        return 2
    cropped = img.crop((x, y, x2, y2))
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    cropped.save(out)
    print(json.dumps({"ok": True, "out": str(out), "size": [x2 - x, y2 - y]}))
    return 0


if __name__ == "__main__":
    sys.exit(main())
