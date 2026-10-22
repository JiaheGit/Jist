# Image Handling Across All 3 Input Modes (`image-placement.md`)

## Situation 1: Rough Word Document (`extract-docx`)
- Extracts `<w:drawing>` elements from each `<w:p>` in `word/document.xml`.
- Preserves relative paragraph anchoring, floating `<wp:anchor>` vs. inline `<wp:inline>`, and horizontal/vertical offsets (`posH` / `posV`), scaling proportionally if the rough document was in 1-column layout.

## Situation 2: `text.md` + External Loose Images (`ingest-folder`)
- `ingest-folder` contains **zero hardcoded course-specific signatures** so it works cleanly on any course or exam subject.
- **Step 1 (Manifest & Asset Copy)**:
  - Running `ingest-folder` without `--image-map` copies all images into `<work_dir>/assets/` and returns an `unplaced_images_manifest` listing every image's filename, pixel dimensions (`width_px`, `height_px`), aspect ratio, category (`formula_or_strip`, `small_icon_or_matrix`, `wide_diagram`, `square_or_portrait_chart`, `standard_figure`), and `suggested_spec`.
- **Step 2 (Vision Inspection & `--image-map` Placement)**:
  1. Use vision (your image-viewing tool, e.g. `Read` in Claude Code) to inspect each image's content (formulas, axes, labels, diagrams).
  2. Match each image to the corresponding concept paragraph in `text.md`.
  3. Build an `image_map.json` and run `ingest-folder --image-map image_map.json`.
  4. **Inserting Images When No Anchor Line Exists in `text.md`**:
     - Use `"position": "insert_after"` (or `"insert_before"`, `"append_eof"`) with an optional `"text"` field to create a new paragraph and attach one or more images (`"image"` or `"images": [...]`).
     - Use `"position": "prepend"` (default) or `"append"` to attach one or more images to an existing paragraph.

## Anti-Gap & Anti-Overflow Image Rules in Microsoft Word
1. **Attach `#full` Diagrams to Their Heading Paragraph**:
   - Place `![](assets/diagram.png#full)` on the same line as its heading text (e.g., `![](assets/fig.png#full) ***The Kraljic Portfolio Purchasing Model***`). If placed on a standalone line right after a short heading, `build.py` automatically merges it onto the heading paragraph and sets `offV = heading_lines * 89535` with `cy <= 876,935 EMU` so the heading renders on Line 1 and the diagram sits immediately below it.
2. **Never Alternate `#left-XX` and `#right-YY` Across Consecutive Short Paragraphs**:
   - Alternating left and right anchors on consecutive `1–3` line paragraphs pinches the middle text corridor to `< 1 cm`, causing Word to push text below the images and leave a 6–7 line blank white gap.
   - Always place consecutive side-wrapped images on the **same side** (`#right-35`) or attach 2 small related charts to the same paragraph (`build.py` places them side-by-side on the right with `offV = 89535`).
3. **Pair Narrow Standalone Formula Strips Side-by-Side**:
   - Consecutive standalone `#inline` formula strips (`aspect < 0.35`) are automatically paired 2-per-row (`48%` column width each) and rendered with `w:lineRule="auto"` so Word never clips inline formulas to `7pt` or wastes vertical lines.

## Situation 3: Conversational Image Add-ons (`patch-chat`)
- When the user provides an image in chat, confirm the target section/paragraph and layout mode (`#right-35`, `#left-35`, `#full`, or `#inline`), copy the image into `assets/`, and insert the image tag into `draft.md`.
