# result.json contract

Every case must end with `/app/output/result.json`. The exact required fields
are declared in the case input (`/input/case.json`, key `output_contract` or
`expected_outputs` or `outputs`). Follow this procedure, in order.

## 1. Discover the contract

1. Read `/input/case.json` (and `/input/task.md`) first.
2. Find the output contract. Look for keys named `output_contract`,
   `expected_outputs`, `outputs`, or `output_spec`. It is an object mapping a
   field name to a description or a type.
3. If the case input does not declare a contract, fall back to these six
   fields, which the challenge statement always requires in some form:
   - `editable_deck` — path to the editable `.pptx`.
   - `page_evidence` — path to the page-level evidence mapping JSON.
   - `speaker_notes` — path to (or inline) speaker notes; may live in the deck.
   - `rendered_preview` — path to the rendered PDF and/or first-page PNG.
   - `change_log` — list of changes (at / what / why).
   - `limitations` — honest list of gaps and missing inputs.

## 2. Produce artifacts under /app/output

- Editable deck: `/app/output/deck.pptx` (built with `scripts/build_deck.py`).
- Evidence mapping: `/app/output/page_evidence.json` (the builder writes
  `deck.evidence.json`; copy it to `page_evidence.json` or keep the builder name
  and point the contract field at it).
- Renders: `/app/output/render/*.pdf`, `/app/output/render/page-*.png`
  (from `scripts/render_check.py`).
- Keep raw extracted text/images under `/app/work/` (they are provenance, not
  final deliverables).

## 3. Assemble with write_result.py

Prefer `scripts/write_result.py` so the envelope is always well-formed:

```bash
python3 scripts/write_result.py \
  --case-id "$CASE_ID" \
  --status success|partial|failed \
  --values values.json \
  --artifacts artifacts.json \
  --sources sources.json \
  --change-log changelog.json \
  --uncertainty "..." \
  --out /app/output/result.json
```

- `values.json` must contain one entry per contract field, with the actual
  produced artifact path (relative to `/app/output`) or the inline value.
- `artifacts.json` is a list of `{path, role, note}` for every deliverable,
  including the pptx, evidence json, pdf and pngs.
- `sources.json` lists `{ref, location, quote}` for the deck's key claims; this
  duplicates the per-page evidence for quick review.
- `change_log.json` lists `{at, what, why}` — one entry per edit/regeneration
  round, so a reviewer can see how the deck evolved.

## 4. Honest status

- `success` — all contract fields produced and renders succeeded.
- `partial` — some fields/renders missing or a limit was hit; **must** set
  `limitations` and name exactly what is missing.
- `failed` — no usable deck; still write `result.json` with the failure reason
  in `uncertainty` and an empty artifact list.

Never claim `success` for a deck that did not render, and never fabricate a
preview or a score. If `soffice` is missing, record
`"uncertainty": "no office renderer available; preview not generated"` and set
`status` to `partial`.
