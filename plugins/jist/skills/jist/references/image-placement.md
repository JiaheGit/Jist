# Image Handling Across All 3 Input Modes (`image-placement.md`)

The step-by-step picture workflow (trim → measure → type / split / resize → re-check, with the questions to ask) is Phase 1.7 in `SKILL.md`. This file explains how each tool works.

## Situation 1: Rough Word Document (`extract-docx`)
- Extracts `<w:drawing>` elements from each `<w:p>` in `word/document.xml`.
- Also finds drawings wrapped in `mc:AlternateContent`; externally linked images are skipped.
- Preserves relative paragraph anchoring, floating `<wp:anchor>` vs. inline `<wp:inline>`, and horizontal/vertical offsets (`posH` / `posV`).
- Scales by `6.8 cm ÷ source column width` (measured from the source page size, margins and columns), so an image keeps its share of the column; anything wider than one column is clamped.

## Situation 2: `text.md` + External Loose Images (`ingest-folder`)
- `ingest-folder` contains **zero hardcoded course-specific signatures** so it works cleanly on any course or exam subject.
- **Step 1 (Manifest & Asset Copy)**:
  - Running `ingest-folder` without `--image-map` copies all images into `<work_dir>/assets/` and returns an `unplaced_images_manifest` listing every image's filename, `asset_path` (safe copied name), pixel dimensions (`width_px`, `height_px`), `aspect_ratio`, `shape` (`wide_formula_strip`, `wide_diagram`, `square_or_tall_chart`, `compact_figure`), and `suggested_spec`. Supported formats: PNG, JPEG.
- **Step 2 (Vision Inspection & `--image-map` Placement)**:
  1. Use vision (your image-viewing tool, e.g. `Read` in Claude Code) to inspect each image's content (formulas, axes, labels, diagrams).
  2. Match each image to the corresponding concept paragraph in `text.md`.
  3. Build an `image_map.json` and run `ingest-folder --image-map image_map.json`. `"match"` is literal text first, regex second; check `unmatched_mappings` and `unplaced_images_manifest` in the output.
  4. **Inserting Images When No Anchor Line Exists in `text.md`**:
     - Use `"position": "insert_after"` (or `"insert_before"`, `"append_eof"`) with an optional `"text"` field to create a new paragraph and attach one or more images (`"image"` or `"images": [...]`).
     - Use `"position": "prepend"` (default) or `"append"` to attach one or more images to an existing paragraph.

## Anti-Gap & Anti-Overflow Image Rules in Microsoft Word
1. **Attach `#full` Diagrams to Their Heading Paragraph**:
   - Place `![](assets/diagram.png#full)` on the same line as its heading text (e.g., `![](assets/er.png#full) ***ER Diagram: Library System***`). If placed on a standalone line right after a short heading, `build.py` automatically merges it onto the heading paragraph and sets `offV = heading_lines * 89535` with `cy <= 876,935 EMU` so the heading renders on Line 1 and the diagram sits immediately below it.
2. **Never Alternate `#left-XX` and `#right-YY` Across Consecutive Short Paragraphs**:
   - Blank space beside a picture is filled by **moving text, never by enlarging the picture**, automatically on every build. Text wraps beside a side picture only until the next table, heading or picture, so the rest of the strip would stay blank. The builder moves the paragraphs just before the picture beside it (nearest first, until the strip is full; text may run on below), then paragraphs after the blocker; if a heading would still be squeezed into the strip, nothing goes beside the picture (same section only, each paragraph at most once; a lead-in ending in ':' stays with the table or list it introduces). A strip under 30% of the column holds no text: nothing is put beside the picture and it keeps its size. A standalone narrow picture right before a table or heading is floated beside the text above it. `gap-check draft.md` shows the gaps and the moves; `--apply` also writes the moves into `draft.md` so it reads in printed order (`draft.pre-gapfill.md` kept).
   - Blank space at the **bottom of a column** (a picture too tall for the rest of the column jumps on) is fixed by `column-fit`, which needs Word's real layout: the text after the picture moves ahead of it.
   - Alternating left and right anchors on consecutive `1–3` line paragraphs pinches the middle text corridor to `< 1 cm`, causing Word to push text below the images and leave a 6–7 line blank white gap.
   - Always place consecutive side-wrapped images on the **same side** (`#right-35`) or attach 2 small related charts to the same paragraph (`build.py` places them side-by-side on the right with `offV = 89535`).
3. **Pair Narrow Standalone Formula Strips Side-by-Side**:
   - Consecutive standalone `#inline` formula strips (`aspect < 0.35`) are automatically paired 2-per-row (`48%` column width each) and rendered with `w:lineRule="auto"` so Word never clips inline formulas to `7pt` or wastes vertical lines.

## Blank Margins (`trim-images`)
- Screenshots often carry empty borders. `trim-images` finds the content box (background colour from the corners; transparent pixels count as blank), keeps a small pad and crops the rest.
- The tag is rescaled so the content prints at the same size: `#right-40` → `#right-21` when 47% of the width was blank, `#full` → `#w44`, explicit `cx`/`cy` scaled (right-aligned anchors stay right-aligned). `#inline` follows the pixel width by itself.
- Report first, `--apply` to write; originals in `assets/_untrimmed/`, draft backup `draft.pre-trim.md`. Images with < 5% blank area are left alone.

## Readable Size (`image-check`)
- A picture is only worth its space if its text can be read on paper. The floor is **4.5 pt** (English) / **5 pt** (Chinese) printed font size; `--floor-pt` changes it.
- `scripts/image_text.py` finds the text lines in a picture (ink vs. background, thin straight lines removed, XY-cut at blank rows/gaps) and measures their ink height. Printed size = ink height ÷ 0.95 × printed width ÷ picture width; the narrowest readable width = floor × picture width × 0.95 ÷ ink height (+5% margin).
- The smallest **essential** text decides: the smallest size that occurs on ≥ 2 lines and ≥ 15% of lines (or ≥ 3 lines), so a lone slide number or subscript does not. The agent checks by looking and can override with `text_px`.
- Five flags (`1_mostly_text`, `2_separable_text`, `3_unreadable`, `4_cannot_fit_column`, `5_bigger_than_needed`) mark pictures that need the user's decision; each needs its own answered question (Part C of the question gate).
- `--apply --only <pictures>` rewrites the approved tags to the readable width, same aspect and side. When a shorthand spec's height cap would stop it, explicit `anchor:`/`inline:` sizes are written (the shorthand flag is kept, so pairing and anti-pinch still apply). A full-width picture shrunk below 75% of the column becomes a right-hand float.
- Limits: text inside boxes or grids may merge with the borders, many sizes or few lines lower the confidence (`check_by_looking`), rotated text is not measured, photos (`kind_guess: photo`) are only measured when they hold several text lines.

## Splitting Text off a Drawing (`split-image`)
- Text **outside** the drawing (title, caption, notes, source) is cut off and typed; text **inside** the plot (axis labels, tick values, data labels) stays, because its position carries meaning.
- `image-check` proposes the cut as `separable_text` boxes: text bands above/below the drawing made of running words (not far-apart tick labels) and set off by at least ~one line of blank space.
- Each drawing piece is saved as `assets/<name>__partN.png` and sized on its own (`"size": "fit"` = narrowest readable width). Typed pieces go before the drawing (from above) or after it (from below). Pieces with unconfirmed `"uncertain"` readings are not applied.

## Formula, Table & Text Pictures → Typed Text (`transcribe-check`)
- A picture that is only a formula, a plain table or plain text can usually be typed instead: `$LaTeX$` (a native Word equation), a Markdown table, or note-style text. Charts, diagrams, annotated screenshots and anything that cannot be transcribed with certainty stay pictures (or are split, above).
- Typing is not always shorter: a side float costs few lines because text wraps beside it, while a typed tall formula or a long table may cost more. `transcribe-check` estimates the whole draft with and without each swap.
- If the picture is unreadable at its current size, it is compared with the same picture **at the readable width**, because keeping it unreadable saves nothing: `use_text` when typing costs no more than the readable picture (or the picture cannot be readable in a column at all), `ask_user` when the readable picture is cheaper.
- **Pure-text pictures** (only text, a formula/expression or code, no drawing) get `"pure_text": true`: always typed, no Part C question (the user's standing choice). Report afterwards which ones were typed.
- Every unsure character goes into `"uncertain"`; such swaps are applied only with `"confirmed": true`, after the user answered the doubt (Part E).
- With `--apply`, the approved swaps are written, `draft.pre-transcribe.md` is kept, the image file stays in `assets/`, and `<!-- transcribed-from: assets/x.png -->` marks the spot so the picture can be restored.
- Placement: a picture alone on its line is replaced by the text; a picture leading a paragraph is replaced in place by a formula, or followed by a table on its own lines.

## Situation 3: Conversational Image Add-ons (`patch-chat`)
- When the user provides an image in chat, confirm the target section/paragraph and layout mode (`#right-35`, `#left-35`, `#full`, or `#inline`), copy the image into `assets/`, and insert the image tag into `draft.md`.
