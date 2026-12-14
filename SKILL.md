---
name: academic-slide-deck
description: Build and edit an editable academic presentation (PPTX) from a research paper or research material, with per-page evidence mapping, speaker notes, and rendered PDF/PNG previews. Use this skill whenever a case asks to turn a paper into slides, fill or adapt a slide template, add page-level claims and citations, or verify an exported deck. Do not use it for plain text summarization, data-visualization algorithms, or academic prose editing.
---

# Academic Slide Deck

Turn a paper or research material into a verifiable, editable academic deck:
every page states one claim, every claim maps to a source location, figures
are reused (not invented), the template's master survives, and the result is
rendered and checked before delivery.

Read the reference files when the step calls for them:
`references/evidence-rules.md`, `references/result-schema.md`,
`references/template-rules.md`. Scripts are in `scripts/`; the outline schema
is `assets/outline.schema.json`.

## 0. Read inputs first (do not assume)

1. Read `/input/case.json` and `/input/task.md` in full.
2. From `case.json`, record: `case_id`, the paper/material path, the template
   path, the audience, the time/slide-count limits, the language, and the
   output contract (`output_contract` / `expected_outputs` / `outputs`).
3. `task.md` may add case-specific constraints. Those override this file where
   they conflict. Never invent content from a domain label: read the actual
   files.
4. Produce the deck in the case's requested language and for the stated
   audience (advisor / committee / peers / funding panel); keep terms, symbols
   and units identical to the paper.
5. Determine the mode: **build** (make a deck from the paper) vs **edit**
   (adapt a provided starting deck). If `case.json` supplies an existing deck
   to adapt, use the edit path in step 3b.
6. Create `/app/work` and `/app/output`. Work in `/app/work`; put final
   deliverables in `/app/output`.
7. Locate this skill's directory (the one containing this `SKILL.md`; the
   evaluator typically mounts it at `/skills/weekly-skill`). Set
   `SKILL_DIR` to it and copy the scripts once:

```bash
SKILL_DIR=/skills/weekly-skill     # adjust if the harness reports another path
cp "$SKILL_DIR"/scripts/*.py /app/work/
cp "$SKILL_DIR"/assets/outline.schema.json /app/work/
```

All `scripts/…` and `assets/…` references below are relative to `SKILL_DIR`.

## 1. Extract source evidence

```bash
python3 /app/work/extract_pdf.py --pdf "$PAPER" --out /app/work/extract
```

- Use the per-page text (`extract/text/page-*.txt`) and page images
  (`extract/images/page-*.png`) as the single source of truth.
- If the PDF text layer is empty (scanned), run the OCR tool on the page images
  and record that you used OCR in the change log.
- Read the actual page images to locate figures and to confirm what each
  figure shows before you cite it.

## 2. Build the page-level outline

Create `/app/work/outline.json` following `assets/outline.schema.json`:

- **Narrative spine**: title -> agenda -> motivation/background -> methods
  (compressed) -> one slide per major result -> limitations -> conclusion.
- **One message per page**: `title` is an assertive claim; `bullets` are 3-5
  support points with verbatim numbers.
- **Evidence per page**: each slide's `evidence` lists `{kind, ref, page,
  location, quote}` pointing at the real figure/table/section. Follow
  `references/evidence-rules.md` exactly.
- **Speaker notes**: `notes` is a script — what to say, when to point at a
  figure, how to transition.
- Respect the case's slide-count limit. If over, merge the weakest slides;
  do not shrink below readable sizes.

**Prepare figures before building.** For each figure you will insert:

1. If an embedded image can be extracted directly (`pdfimages -png paper.pdf
   fig` when available), prefer it.
2. Otherwise view the rendered page (`extract/images/page-*.png`), locate the
   figure, and crop it deterministically:

```bash
python3 /app/work/crop_image.py --in /app/work/extract/images/page-005.png \
  --out /app/work/figures/fig3.png --box "x,y,w,h"
```

3. Set `image.path` to the cropped file and `image.caption` to the paper's
   verbatim caption. Only use `mode=redraw` when the numbers are present in the
   text/table; otherwise `reuse` or `reference_only` (see
   `references/evidence-rules.md`).

## 3. Build the editable deck

If the template is not a `.pptx` (e.g. `.potx`/`.odp`), convert it first with
`soffice --headless --convert-to pptx --outdir /app/work "$TEMPLATE"` and pass
the converted `.pptx` below.

```bash
python3 /app/work/build_deck.py \
  --outline /app/work/outline.json \
  --template "$TEMPLATE" \
  --figure-dir /app/work/figures \
  --out /app/output/deck.pptx
```

`build_deck.py` prefers python-pptx and opens the template's own layouts, so
the master/fonts/footer survive. If python-pptx is missing it first tries
`pip install --quiet python-pptx`; if that fails it falls back to a
stdlib-only OOXML writer and records the limitation. Read the printed JSON and
`deck.evidence.json` to confirm engine, slide count, and per-slide evidence.

## 3b. Edit an existing deck (edit mode only)

When the case gives a starting deck to adapt, change only what the task asks
and leave every other slide and the master untouched:

```bash
python3 /app/work/edit_deck.py --deck "$STARTING_DECK" \
  --edits /app/work/edits.json --figure-dir /app/work/figures \
  --out /app/output/deck.pptx
```

`edits.json` lists `{"index":N, "title":…, "bullets":[…], "notes":…,
"image":{…}}` only for the slides to change (schema mirrors the outline's slide
object). Reuse the evidence rules for any new claim. If the edit requires
re-sequencing many slides, fall back to rebuilding with `build_deck.py` from a
full outline and record why in the change log.

## 4. Render and verify

```bash
python3 /app/work/render_check.py --deck /app/output/deck.pptx --out /app/output/render
```

- A successful run yields `render/*.pdf`, `render/page-*.png` and
  `render/qa.json`. `qa.json.pages[].edge_contact=true` is a signal that text or
  a figure touches the slide edge (possible overflow/clip) — inspect that page
  closely. It is a heuristic, not a verdict.
- Inspect each `page-*.png` (open it) and check for overflow, clipped figures,
  and font fallback per `references/template-rules.md`.
- Fix at the outline level (shorten bullets, split/merge slides, adjust an
  image) and rebuild. Record every round in the change log.
- If no office renderer exists, do not fake a preview: set `status=partial` and
  name the missing renderer.

## 5. Write result.json

Follow `references/result-schema.md`. Assemble the envelope with the helper:

```bash
python3 /app/work/write_result.py \
  --case-id "$CASE_ID" \
  --status success \
  --values /app/work/values.json \
  --artifacts /app/work/artifacts.json \
  --sources /app/work/sources.json \
  --change-log /app/work/changelog.json \
  --uncertainty "any remaining doubt" \
  --out /app/output/result.json
```

- `values.json` has one entry per contract field, pointing at the produced
  artifact (e.g. `"editable_deck": "deck.pptx"`, `"page_evidence":
  "page_evidence.json"`, `"rendered_preview": "render"`).
- Copy `deck.evidence.json` to `/app/output/page_evidence.json`.
- Keep `/app/work/outline.json` (or the edits manifest) and also copy it to
  `/app/output/outline.json` — it is the page-level gold standard of what each
  page is supposed to claim. A reviewer diffing it against `deck.evidence.json`
  can see what changed between intent and delivery.
- In `change_log`, record per-page changes (page number, what, why) across every
  rebuild/edit round, so the evolution is traceable and revertible.
- Always include `case_id`, `status`, `sources`, `uncertainty`, `change_log`.
  A `partial` or `failed` result must state exactly what is missing.

## 6. Budget discipline

You have ~64 model requests and ~900 s total. Spend them on content decisions
and verification, not on re-generating boilerplate (the scripts already do the
boilerplate). Save the outline, deck, and result.json as soon as they are
produced; improve incrementally. If time is running out, ship `partial` with
honest limitations rather than nothing.

## 7. Dependencies and failure handling

- **python3** with `python-pptx` (preferred; the build/edit scripts try
  `pip install --quiet python-pptx` automatically). If it stays unavailable, the
  stdlib OOXML fallback still produces a valid editable `.pptx` but cannot
  inherit the template master, and `edit_deck.py` cannot run — record this and
  fall back to rebuilding from a full outline.
- **Pillow (PIL)** for figure cropping and render QA (usually already present).
- **pdftotext / pdftoppm** (poppler) for text and page images; **pdfimages**
  (poppler) if embedded figure images must be extracted.
- **soffice / libreoffice** for pptx->pdf rendering; **pdftoppm** for PNGs.
- If the paper has no figures: cite tables/text only; never draw invented
  curves. If figures are bitmaps with no data: `reuse` or `reference_only`.
- If the template has too few layouts: reuse the closest layout; never edit the
  master. If a required font is absent: keep the text and record the
  substitution.
- Any script that fails prints a JSON error to stderr; read it, fix the input,
  and rerun. Exit non-zero on real failure — do not silently continue.

## 8. Minimal example (illustrative, not a scored case)

Input `case.json` (abridged):

```json
{"case_id":"demo-1","paper":"/input/paper.pdf","template":"/input/template.pptx",
 "audience":"committee","duration_minutes":10,"output_contract":
 {"editable_deck":"path to pptx","page_evidence":"path to evidence json",
  "rendered_preview":"path to render dir"}}
```

Outline (abridged):

```json
{"case_id":"demo-1","title":"Demo talk","slides":[
 {"role":"title","title":"A demo result","bullets":[],"notes":"Greet and state the question.","evidence":[]},
 {"role":"result","title":"Method X improves Y to 92.4% ± 1.3%",
  "bullets":["Baseline Y = 78.1%","X reaches 92.4% ± 1.3% (Fig 3)"],
  "notes":"Walk through Fig 3 left to right.","evidence":[
    {"kind":"figure","ref":"Fig 3","page":5,"location":"Results, para 2","quote":"X reaches 92.4% ± 1.3%"},
    {"kind":"section","ref":"Sec 3.2","page":4,"location":"Methods"}]}]}
```

Run the pipeline above. Expected outputs under `/app/output`: `deck.pptx`,
`page_evidence.json`, `render/*.pdf`, `render/page-*.png`, `result.json`
(status `success`). All values are examples and must not be reused as answers.
