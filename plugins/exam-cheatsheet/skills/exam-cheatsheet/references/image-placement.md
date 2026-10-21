# Image Handling Across All 3 Input Modes (`image-placement.md`)

## Situation 1: Rough Word Document (`extract-docx`)
- Extracts `<w:drawing>` elements from each `<w:p>` in `word/document.xml`.
- Preserves relative paragraph anchoring, floating `<wp:anchor>` vs. inline `<wp:inline>`, and horizontal/vertical offsets (`posH` / `posV`), scaling proportionally if the rough document was in 1-column layout.

## Situation 2: `text.md` + External Loose Images (`ingest-folder`)
- When images are provided as separate files in a folder:
  1. Use vision (`read_file`) to inspect each image's content (formulas, axes, labels, diagrams).
  2. Match each image to the corresponding concept paragraph in `text.md`.
  3. Choose the layout mode that maximizes density:
     - Small/medium charts or single formulas: float on right (`#right-35` to `#right-50`) or left (`#left-40`) with `wrapTight` so text wraps alongside.
     - Wide matrices or multi-column frameworks (e.g., Kraljic Matrix): full column width (`#full`).
     - Multiple related charts or formulas for one concept: group side-by-side or in a compact vertical stack on the right half of the column.

## Situation 3: Conversational Image Add-ons (`patch-chat`)
- When the user provides an image in chat, confirm the target section/paragraph and layout mode (`#right`, `#left`, `#full`), copy the image into `assets/`, and insert the image tag into `draft.md`.
