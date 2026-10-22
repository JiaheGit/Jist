# OpenXML Layout & Style Specification (`docx-layout-spec.md`)

## 1. Document Architecture
- Every generated cheat sheet is a valid `.docx` (ZIP archive) containing `word/document.xml`, `word/_rels/document.xml.rels`, `word/styles.xml`, `word/numbering.xml`, and `word/media/image*.png`.
- Text-only and `<wp:anchor>` floating-image paragraphs use `<w:spacing w:after="0" w:line="140" w:lineRule="exact"/>` in English (`6 pt` font) or `w:line="120"` in Chinese (`5 pt` font) so there is zero wasted inter-paragraph gap.
- Paragraphs containing `<wp:inline>` drawings automatically use `w:lineRule="auto"` (`w:after="0"`) so Microsoft Word expands the paragraph height to fit the inline image instead of clipping it to `7pt`.

## 2. Paragraph Structure: Flush-Left & Inline Packed vs. Bullets (`<= 8%` Bullets)
- **Quantitative Benchmark (`2025fall MGT4270 final CP.docx`)**:
  - Total body paragraphs: `159`
  - Flush-left unbulleted paragraphs: `156` (`98.1%`)
  - Bullet paragraphs (`ListParagraph`, `numId="15"`): `3` (`1.9%`)
  - Compact `TableGrid` tables: `6`
- **Anti-Pattern to Avoid ("Bullet Wall")**:
  - Never generate `- ` bullet lists for every definition, property, or step. Word `ListParagraph` adds `144 dxa` left indent and wastes vertical lines.
  - Instead:
    1. Pack 2–4 related sub-items or aspects into **one flush-left paragraph** using `1. ... 2. ... 3. ...` or `;`.
    2. Use **flush-left unbulleted lines** (no `- ` prefix) when items need separate lines.
    3. Use **compact `TableGrid` tables (`3840 dxa`)** when comparing 3+ items across shared columns.

## 3. Color, Bold, Italic & Underline Hierarchy (`w:rPr`)
- **Black Bold (`#000000` + `<w:b/>`)**:
  - Markdown: `# Module Title` or `__inline bold black__`
  - Role: Top-level module/week titles and rare structural contrast headers (`__Preventative Measures__`, `__Response strategies__`).
- **Blue Bold (`#215E99` + `<w:b/>`)**:
  - Markdown: `## Concept Header` or `## Lead-in:: body` or `[blue-b:Header]`
  - Role: Sub-topic headers, framework titles, or core question headers.
- **Orange Bold-Italic (`#E97132` + `<w:b/>` + `<w:i/>`)**:
  - Markdown: `***Term***` (or `**Term**`, which automatically compiles to Bold + Italic)
  - **100% Bound with Italics**: In the reference sample, **91 out of 91 (`100%`)** Orange Bold runs have `<w:i/>`. Non-italic Orange Bold is prohibited.
  - **Selective Usage**: Use ONLY for:
    1. Interesting small definitions / named mini-concepts (`***5Rs of SCM***`, `***Critical Ratio (CR)***`, `***Intermodal Transportation***`, `***Cross-Docking***`, `***3PL (Third-Party Logistics):***`, `***Baltic Dry Index (BDI):***`, `***China’s 30-60 Goal***`, `***“Soft 3 Dollars” Concept***`).
    2. Compact aspect cues on a concept (`***Definition***:`, `***Goals***:`, `***Scale***:`, `***Advantages***:`, `***Why Hold Inventory***?`, `***The Key Trade-off***:`, `***Importance***:`, `***Trade-off***:`, `***Scope***:`, `***Role***:`).
  - **Never** use Orange on every sub-item in a list, SQL/code keywords, or numbers inside cardinality ratios (`1:N`, `M:N`).
- **Blue Underlined (`#215E99` + `<w:u w:val="single"/>`)**:
  - Markdown: `++key takeaway or sub-item++` (or `++**Model Name**++` for bold + underlined spotlight models)
  - Role:
    1. Core exam takeaway phrases inside definitions (`defined as the ++management of flows++ ... to ++maximize total supply chain profitability++`).
    2. Sub-item terms enumerated under an Orange cue (`***Inventory related costs***: 1. ++Carrying Cost++: ... 2. ++Order/Setup Cost++: ... 3. ++Stock-Out Cost++: ...`).

## 4. Floating Image Layout Resolution (`resolve_draft_layout_lines`)
- **`#full` Diagrams**: Capped at `cy <= 876,935 EMU` (`9.86 lines`, matching the `MGT4270` sample Kraljic diagram) with `offV = heading_lines * 89535` when attached to a paragraph with text so the diagram never overlaps its heading or wastes a blank paragraph.
- **Side Floats (`#right-XX` / `#left-XX`)**:
  - Uses compact `distL="57150" distR="57150"` (`0.16 cm` horizontal text padding) and aspect-aware height caps (`<= 290,000 EMU` for small icons, `<= 185,000 EMU` for narrow formula strips, `<= 580,000 EMU` for square/portrait figures, `<= 480,000 EMU` for landscape figures).
  - Prevents left+right corridor pinches across consecutive short paragraphs by aligning overlapping shorthand floats to the same side (`active_side`), staggering `offV`, and clamping `offV + cy` before `<w:tbl>` tables.

## 5. Auto-Proportioned Tables (`w:tbl`)
- Tables use `<w:tblStyle w:val="TableGrid"/>`.
- Total grid width across all columns of any table inside a cheat-sheet column MUST equal `3840 dxa`.
- You can specify explicit column widths in `draft.md` via `<!-- table-cols: 1075,2765 -->` right above a Markdown table, or let `scripts/build.py` automatically proportion column widths based on cell text lengths.
