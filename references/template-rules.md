# Template constraints and render QA

The deck must look like it belongs to the supplied template: fonts, colors,
footers and master layouts survive, and the export does not overflow, drop
fonts, or clip figures.

## 1. Fill, do not override

- `build_deck.py` (python-pptx engine) opens the template and adds slides on
  the **template's own layouts**. It only writes title/body/picture
  placeholders and speaker notes; it never edits the slide master, layouts,
  theme, or footer.
- Do not set global fonts/colors from a script. If a slide needs emphasis,
  use bold or size within the existing placeholder, never a new palette.
- If the template has fewer layouts than the outline needs, reuse the closest
  layout (title, title+content, section, blank) rather than inventing a new
  layout.

## 2. Page limits and message titles

- Respect the case's `slide_count` / `max_slides` if present. A content slide
  carries **one** message title and 3-5 bullets. If the outline overflows the
  limit, merge weakest slides rather than shrinking the font below ~18 pt.
- Keep figure captions and axis labels legible: when reusing a figure image,
  prefer the highest-resolution page render available (>=150 dpi).

## 3. Render QA loop

After building, always run `scripts/render_check.py`:

1. `soffice --headless --convert-to pdf` then `pdftoppm -png` (the script does
   both).
2. Open the produced `page-*.png` previews (or inspect dimensions) and check
   per page:
   - text does not overflow the slide bounds or a text box;
   - figures are not clipped by the slide edge;
   - fonts did not fall back to a visibly wrong face (compare with the
     template's declared fonts).
3. If a page is broken, fix the outline (shorten bullets, resize/remove an
   image, split a slide) and rebuild — do not hand-edit the OOXML to patch
   symptoms.

## 4. Fonts

- Use only fonts declared by the template or universally available faces
  (e.g. Arial / Calibri / a CJK-safe face for Chinese text). Do not depend on a
  font you cannot verify exists at runtime.
- `font-discovery` (if available) lists installed fonts; prefer faces it
  reports. If a template font is missing, keep the text but record the
  substitution in `change_log` and `limitations`.

## 5. Versioning

- Save each build as a new file (`deck.v1.pptx`, `deck.v2.pptx`, …) or a
  versioned directory under `/app/work/versions/`. The final deliverable is a
  clean copy under `/app/output/`.
- Append one `change_log` entry per round: what changed, why, and which file is
  the current one. A reviewer must be able to see which version was delivered
  and roll back to a previous one.
