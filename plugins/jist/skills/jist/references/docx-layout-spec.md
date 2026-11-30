# OpenXML Layout & Style Specification (`docx-layout-spec.md`)

## 1. Document Architecture
- Every generated cheat sheet is a valid `.docx` (ZIP archive) containing `word/document.xml`, `word/_rels/document.xml.rels`, `word/styles.xml`, `word/numbering.xml`, and `word/media/image*.{png,jpg}`; `[Content_Types].xml` declares every embedded image type.
- Blank Markdown lines produce no Word paragraph.
- Text-only and `<wp:anchor>` floating-image paragraphs use `<w:spacing w:after="0" w:line="140" w:lineRule="exact"/>` in English (`6 pt` font) or `w:line="120"` in Chinese (`5 pt` font) so there is zero wasted inter-paragraph gap.
- Paragraphs containing `<wp:inline>` drawings automatically use `w:lineRule="auto"` (`w:after="0"`) so Microsoft Word expands the paragraph height to fit the inline image instead of clipping it to `7pt`.

## 2. Paragraph Structure: Flush-Left & Inline Packed vs. Bullets (≤ 8% bullets)
- Bullets (`- ` → `ListParagraph`, `numId="15"`, `144 dxa` indent) are allowed but rare. The calibration sheet uses bullets for about 2% of its paragraphs; `verify` warns above 8%.
- Instead of a bullet wall:
  1. Pack 2–4 related sub-items into **one flush-left paragraph** with `1. … 2. … 3.` or `;`.
  2. Use **flush-left lines** (no `- `) when items need separate lines.
  3. Use **compact `TableGrid` tables (`3840 dxa`)** to compare 3+ items across shared attributes.

Titles (`#`/`##`, not `## Lead::`) carry `<w:keepNext/>`, and a table's header row carries `<w:cantSplit/>` + `<w:tblHeader/>` with `keepNext` on its paragraphs, so neither is left alone at a column bottom.

## 3. Color, Bold, Italic & Underline Hierarchy (`w:rPr`)
- **Class-title banner** (white `#FFFFFF` bold on teal `#3C898A` run shading `<w:shd w:fill>`): `# Class Title`, the class / module / week level. Mono print: black bold on light grey `#D9D9D9`.
- **Black bold** (`#000000` + `<w:b/>`): `__Bold Phrase__` or `[b:text]`. Rare structural contrast labels (`__Exam tip__`, `__Common mistakes__`).
- **Blue bold** (`#215E99` + `<w:b/>`): `## Concept Header`, `## Lead:: body` or `[blue-b:Header]`. Sub-topic, framework or question headers.
- **Orange bold-italic** (`#E97132` + `<w:b/>` + `<w:i/>`): `***Term***` (`**Term**` compiles identically). Orange is always italic; `verify` warns on non-italic orange.
  - Use ONLY for named concepts (`***ACID***`, `***Central Limit Theorem***`, `***Opportunity Cost***`), about one per subsection. Generic labels (`Definition:`, `Assumptions:`, `Why:`) are black bold.
  - Never for every list item, code keywords, or the parts of a ratio (`1:N`).
- **Blue underline** (`#215E99` + `<w:u w:val="single"/>`): `++text++`, or `++**Model**++` for bold + underline.
  - 0–1 exam-takeaway phrase per paragraph (about 10% of the text): `a primary key ++uniquely identifies++ each row`.
- Colours per role can be overridden by the user's `style.json` (`heading`, `key_phrase`, `concept`, `label`).

## 4. Floating Image Layout Resolution (`resolve_draft_layout_lines`)
- **`#full` Diagrams**: Height capped at `cy <= 876,935 EMU` (~9.9 lines); width shrinks proportionally so the diagram is scaled, never squashed. When attached to a paragraph with text, `offV = heading_lines * 89535` so the diagram sits below its heading and wastes no blank paragraph.
- **Side Floats (`#right-XX` / `#left-XX`)**:
  - Uses compact `distL="57150" distR="57150"` (`0.16 cm` horizontal text padding) and aspect-aware height caps (`<= 290,000 EMU` for small icons, `<= 185,000 EMU` for narrow formula strips, `<= 580,000 EMU` for square/portrait figures, `<= 480,000 EMU` for landscape figures).
  - Prevents left+right corridor pinches across consecutive short paragraphs by aligning overlapping shorthand floats to the same side (`active_side`), staggering `offV`, and clamping `offV + cy` before `<w:tbl>` tables.

## 5. Auto-Proportioned Tables (`w:tbl`)
- Tables use `<w:tblStyle w:val="TableGrid"/>` with `<w:tblCellMar>` 30 dxa left/right, 0 top/bottom (Word's default 108 dxa each side eats ~22% of a 960-dxa column). The line model uses the same padding.
- Total grid width across all columns of any table inside a cheat-sheet column MUST equal `3840 dxa`.
- You can specify explicit column widths in `draft.md` via `<!-- table-cols: 1075,2765 -->` right above a Markdown table, or let `scripts/build.py` automatically proportion column widths based on cell text lengths.

## 6. Page-Fit Measurement
- `estimate` uses a line model (characters per line, float wrap, table rows); against Word it is accurate to about ±0.025 pages.
- `verify --render` (or the `render` command) opens a copy of the `.docx` in Microsoft Word on macOS and reads the real page count plus the position of the last character, reported as `filled_pages` and `spare_lines_approx`. Word starts hidden in the background, opens a copy from its own sandbox folder (no file-access prompt) and quits again if it was not already running. When used, Word's result decides `fits_page_budget`.
