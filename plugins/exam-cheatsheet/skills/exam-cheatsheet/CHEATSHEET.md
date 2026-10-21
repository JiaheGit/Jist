# CHEATSHEET.md — Design System & Markdown Grammar Reference

This document defines the exact OpenXML design tokens for the 4-column A4 Landscape cheat sheet template and the Markdown syntax used in `draft.md`.

---

## 1. Page Setup & 4-Column Grid (`w:sectPr`)

| Parameter | OpenXML Value | Physical Measurement |
| :--- | :--- | :--- |
| **Paper Size** | `w:pgSz w="16838" h="11906" orient="landscape"` | A4 Landscape (`29.7 cm × 21.0 cm`) |
| **Margins** | `w:pgMar top="454" right="454" bottom="454" left="454"` | `0.8 cm` (`8 mm`) on all 4 sides |
| **Header / Footer** | `header="0" footer="0" gutter="0"` | `0 cm` |
| **Columns** | `w:cols num="4" space="176"` | 4 equal columns, `0.31 cm` gap |
| **Single Column Width** | `3850 dxa` (`2,444,750 EMU`) | `6.79 cm` (`192.5 pt`) |
| **Table Total Width** | `3840 dxa` (`TableGrid`) | Fits 100% inside 1 column |

---

## 2. Language Typography Presets (`6pt` EN vs. `5pt` CN)

| Token | English Preset (`--lang en`) | Chinese / Mixed Preset (`--lang zh`) |
| :--- | :--- | :--- |
| **Word Font Size** | **`6 pt`** (`w:sz val="12"`) | **`5 pt`** (`w:sz val="10"`, size `5` in Word) |
| **Line Spacing** | **`7 pt` exact** (`w:spacing line="140" lineRule="exact"`) | **`6 pt` exact** (`w:spacing line="120" lineRule="exact"`) |
| **ASCII / HAnsi Font** | `Times New Roman` | `Times New Roman` |
| **East Asia (CJK) Font** | `Songti SC` (`宋体`) | `Songti SC` (`宋体`) |
| **Lines per Column** | `78.55 lines` | `91.65 lines` |
| **Lines per A4 Page (4 cols)** | **`314.2 lines / page`** (~78 chars/line) | **`366.6 lines / page`** (~42 CJK chars/line) |

---

## 3. 3-Color Visual Hierarchy & Markdown Syntax in `draft.md`

| Visual Role | Word OpenXML Styling | Markdown Syntax in `draft.md` | Example |
| :--- | :--- | :--- | :--- |
| **1. Module / Week Title** | Black `#000000` Bold | `# Module Title` (or `__bold black__`) | `# Inventory (Driver 1, Week 2)` |
| **2. Concept Header (Standalone)** | Blue `#215E99` Bold | `## Concept Header` | `## Three Fundamental Questions of Inventory` |
| **3. Concept Header (Inline)** | Blue `#215E99` Bold + Black Body | `## Header:: Body text` or `[blue-b:Header]` | `## SC Definition:: System of organizations...` |
| **4. Sub-item Lead-in** | Orange `#E97132` Bold (`***` for Bold+Italic) | `**Lead-in**: Body text` | `**Scale**: 56,000 sq km; 87.34m people` |
| **5. Key Exam Takeaway** | Blue `#215E99` Underlined (`w:u="single"`) | `++key takeaway++` (or `++**bold blue u**++`) | `align with ++company's competitive strategy++` |
| **6. Subscript / Superscript** | `w:vertAlign="subscript"` / `"superscript"` | `~sub~` / `^sup^` | `F~n~: shipping rate; S^2^: variance` |

---

## 4. Image Layout Modes in `draft.md`

Place image tags at the beginning of the paragraph they belong to:

1. **Semantic Floating Tight-Wrap (`#right-<pct>` or `#left-<pct>`)**:
   - Example: `![](assets/image7.png#right-25) **Shenzhen**: deep water`
   - Generates `<wp:anchor>` with `<wp:wrapTight wrapText="bothSides"/>`, `behindDoc="1"`, `relativeFrom="column"`, `relativeFrom="paragraph"`. Text wraps tightly beside the image.
2. **Full-Column Diagram (`#full` or `#w100`)**:
   - Example: `![](assets/image9.png#full) ## The Kraljic Portfolio Purchasing Model`
   - Scales image width to `2,444,750 EMU` (`6.8 cm`, 100% of column width).
3. **Multi-Image Inline Row (`#inline`)**:
   - Example: `![](assets/img1.png#inline:cx=1200000,cy=400000) ![](assets/img2.png#inline:cx=1200000,cy=400000)`
   - Automatically scales widths proportionally if their sum exceeds `2,444,750 EMU`.
4. **Exact Proportional Anchor (`#anchor:cx=...,cy=...,relH=...,offH=...,relV=...,offV=...`)**:
   - Used automatically by `extract-docx` and `ingest-folder` to preserve multi-image floating groups (side-by-side right charts, stacked left charts, or 2x2 formula grids) with 100% geometric fidelity.
