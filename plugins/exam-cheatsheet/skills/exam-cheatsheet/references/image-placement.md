# Image Handling Across All 3 Input Modes (`image-placement.md`)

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
   - Alternating left and right anchors on consecutive `1–3` line paragraphs pinches the middle text corridor to `< 1 cm`, causing Word to push text below the images and leave a 6–7 line blank white gap.
   - Always place consecutive side-wrapped images on the **same side** (`#right-35`) or attach 2 small related charts to the same paragraph (`build.py` places them side-by-side on the right with `offV = 89535`).
3. **Pair Narrow Standalone Formula Strips Side-by-Side**:
   - Consecutive standalone `#inline` formula strips (`aspect < 0.35`) are automatically paired 2-per-row (`48%` column width each) and rendered with `w:lineRule="auto"` so Word never clips inline formulas to `7pt` or wastes vertical lines.

## Blank Margins (`trim-images`)
- Screenshots often carry empty borders. `trim-images` finds the content box (background colour from the corners; transparent pixels count as blank), keeps a small pad and crops the rest.
- The tag is rescaled so the content prints at the same size: `#right-40` → `#right-21` when 47% of the width was blank, `#full` → `#w44`, explicit `cx`/`cy` scaled (right-aligned anchors stay right-aligned). `#inline` follows the pixel width by itself.
- Report first, `--apply` to write; originals in `assets/_untrimmed/`, draft backup `draft.pre-trim.md`. Images with < 5% blank area are left alone.

## Formula & Table Pictures → Typed Text (`transcribe-check`)
- A picture that is only a formula or a plain table can usually be typed instead: `$LaTeX$` (a native Word equation) or a Markdown table. Charts, diagrams, annotated screenshots and anything that cannot be transcribed with certainty stay pictures.
- Typing is not always shorter: a side float costs few lines because text wraps beside it, while a typed tall formula or a long table may cost more. `transcribe-check` estimates the whole draft with and without each swap and only recommends `use_text` when lines are saved.
- With `--apply`, the approved swaps are written, `draft.pre-transcribe.md` is kept, the image file stays in `assets/`, and `<!-- transcribed-from: assets/x.png -->` marks the spot so the picture can be restored.
- Placement: a picture alone on its line is replaced by the text; a picture leading a paragraph is replaced in place by a formula, or followed by a table on its own lines.

## Situation 3: Conversational Image Add-ons (`patch-chat`)
- When the user provides an image in chat, confirm the target section/paragraph and layout mode (`#right-35`, `#left-35`, `#full`, or `#inline`), copy the image into `assets/`, and insert the image tag into `draft.md`.
