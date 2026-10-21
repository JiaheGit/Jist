# OpenXML Layout Specification (`docx-layout-spec.md`)

## 1. Document Architecture
- Every generated cheat sheet is a valid `.docx` (ZIP archive) containing `word/document.xml`, `word/_rels/document.xml.rels`, `word/styles.xml`, `word/numbering.xml`, and `word/media/image*.png`.
- All paragraphs use `<w:spacing w:after="0" w:line="140" w:lineRule="exact"/>` in English (`6 pt` font) or `w:line="120"` in Chinese (`5 pt` font) so there is zero wasted inter-paragraph gap.

## 2. Auto-Proportioned Tables (`w:tbl`)
- Tables use `<w:tblStyle w:val="TableGrid"/>`.
- Total grid width across all columns of any table inside a cheat-sheet column MUST equal `3840 dxa`.
- You can specify explicit column widths in `draft.md` via `<!-- table-cols: 1075,2765 -->` right above a Markdown table, or let `scripts/build.py` automatically proportion column widths based on cell text lengths.
