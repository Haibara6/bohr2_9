# Evidence fidelity rules

The deck is graded on whether page numbers, figure captions, citation
numbers and data values match the source. These rules are non-negotiable;
they exist because free-form agents round numbers from memory and mislabel
figures.

## 1. Copy, do not paraphrase numbers

- Every quantitative value in a slide bullet must be a **verbatim copy** from
  the extracted text (`extract_pdf.py` output), including units, error bars,
  and significant figures. "92.4% ± 1.3%" stays "92.4% ± 1.3%"; it is never
  "92%" or "about 92%".
- If the source value cannot be located, **do not write the number**. Write the
  qualitative claim and mark the evidence `quote` field empty with a note in
  `notes` that the exact value was not found.
- Never convert or re-derive a number in your head. If a conversion is needed
  (units, percentage), state both the original value and the explicit
  computation, and mark it as an inference in the evidence record.

## 2. Figure and table references

- Reference figures/tables by their **paper numbering** (Fig 3, Table 2), not by
  a page or a made-up order.
- The `image.caption` must be the figure caption **as written in the paper**
  (verbatim). Never write a new caption that re-describes the figure.
- Insert the original figure image when the paper provides one (mode `reuse`).
  For a bitmap figure with no extractable data, use `reuse` or
  `reference_only`; never `redraw` a curve from an unreadable image.
- Use `redraw` only when the underlying numbers are present in the text or a
  data table; the redrawn chart must be generated from those numbers, and the
  data source must be recorded in the evidence record.

## 3. Every page maps to evidence

- Each slide's `evidence` array must be non-empty except for `title`,
  `agenda`, and `conclusion` pages, where it is optional.
- `location` must be a real locator: section heading and/or paragraph index
  from the page text, e.g. "Results, para 2" or "p.5, col 2".
- `quote` is allowed only when the text is actually present in the source.
  Short quotes (<= 200 chars) only; the full sentence it came from must remain
  readable in the extracted text.

## 4. Distinguish fact from inference

- Slides present **claims from the paper** as facts.
- Your own synthesis (e.g. "this suggests the method generalizes") is allowed
  only in `notes` or in a clearly-labeled "interpretation" bullet, and its
  evidence record must carry `"kind": "inference"` (not a source ref).
- Never attribute an inference to the paper, and never present a hypothesis as
  a measured result.

## 5. Missing material

- If the paper has no figures, has low-quality bitmap figures, or the PDF text
  layer is empty (scanned), record this in `result.json` limitations and in the
  slide notes, and continue with what is verifiable. Do not invent figures or
  data to "complete" the deck.
