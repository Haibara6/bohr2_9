#!/usr/bin/env python3
"""write_result.py — assemble an honest result.json for a case.

The evaluator requires result.json to carry every original output_contract
field plus case_id, status, sources, uncertainty and change records. This
helper merges the agent-supplied values into a valid envelope and never
invents a field the agent did not provide.

Usage:
  python3 write_result.py --case-id CASE_ID --status success --values values.json
      --artifacts artifacts.json --sources sources.json --change-log changelog.json
      --uncertainty "..." --out result.json
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ALLOWED_STATUS = {"success", "partial", "failed"}


def read_json(path: str | None):
    if not path:
        return None
    p = Path(path)
    if not p.exists():
        print(f"error: missing {p}", file=sys.stderr)
        sys.exit(2)
    return json.loads(p.read_text(encoding="utf-8-sig"))


def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--case-id", required=True)
    ap.add_argument("--status", required=True)
    ap.add_argument("--values", default=None)
    ap.add_argument("--artifacts", default=None)
    ap.add_argument("--sources", default=None)
    ap.add_argument("--change-log", default=None)
    ap.add_argument("--uncertainty", default="")
    ap.add_argument("--out", required=True)
    args = ap.parse_args(argv)

    if args.status not in ALLOWED_STATUS:
        print(f"error: status must be one of {sorted(ALLOWED_STATUS)}", file=sys.stderr)
        return 2

    values = read_json(args.values) or {}
    if not isinstance(values, dict):
        print("error: --values must be a JSON object", file=sys.stderr)
        return 2

    result: dict = {"case_id": args.case_id, "status": args.status}
    # contract fields first, then envelope fields (envelope wins on name clash)
    result.update(values)
    result["case_id"] = args.case_id
    result["status"] = args.status

    artifacts = read_json(args.artifacts)
    if artifacts is not None:
        result["artifacts"] = artifacts
    sources = read_json(args.sources)
    if sources is not None:
        result["sources"] = sources
    change_log = read_json(args.change_log)
    if change_log is not None:
        result["change_log"] = change_log
    if args.uncertainty:
        result["uncertainty"] = args.uncertainty
    if args.status != "success" and "limitations" not in result:
        result["limitations"] = []

    out = Path(args.out)
    out.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({"ok": True, "out": str(out), "case_id": args.case_id,
                      "status": args.status, "fields": sorted(result.keys())}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
