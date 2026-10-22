# CHEATSHEET.md — Design System & Markdown Grammar Reference

This document defines the exact OpenXML design tokens for the 4-column A4 Landscape cheat sheet template (`ZG0002 cheat_sheet sample/2025fall MGT4270 final CP.docx`) and the Markdown syntax used in `draft.md`.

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

| Visual Role | Word OpenXML Styling | Markdown Syntax in `draft.md` | Authentic Sample Example (`MGT4270`) |
| :--- | :--- | :--- | :--- |
| **1. Module / Week Title** | Black `#000000` Bold (`<w:b/>`) | `# Module Title` (or `__bold black__`) | `# Inventory (Driver 1, Week 2)` |
| **2. Concept Header (Standalone)** | Blue `#215E99` Bold (`<w:b/>`) | `## Concept Header` | `## Three Fundamental Questions of Inventory Management` |
| **3. Concept Header (Inline)** | Blue `#215E99` Bold + Black Body | `## Header:: Body text` or `[blue-b:Header]` | `## SC Definition: ::System of organizations, people...` |
| **4. Small Definition / Aspect Cue** | **Orange `#E97132` Bold + Italic** (`<w:b/><w:i/>`) | `***Term***: Body` (or `**Term**`) | `***5Rs of SCM*** Right Product; cost; time; condition; quantity`<br>`***Intermodal Transportation***: The use of ++two or more modes++...`<br>`***Definition***: regional integration of 9 mainland cities...` |
| **5. Sub-Item Term / Exam Takeaway** | **Blue `#215E99` Underlined** (`<w:u w:val="single"/>`) | `++term or takeaway++` (or `++**Model**++`) | `1. ++Carrying Cost++: ... 2. ++Order/Setup Cost++: ...`<br>`align with ++company's competitive strategy++`<br>`With uncertainty – ++**News vendor model**++` |
| **6. Subscript / Superscript** | `w:vertAlign="subscript"` / `"superscript"` | `~sub~` / `^sup^` | `F~n~: shipping rate; S^2^: variance` |

---

## 4. Strict Style Rules from the Reference Sample (`2025fall MGT4270 final CP.docx`)

### Rule A: NO Bullet Walls (`<= 5%` Bullets; `98%` Flush-Left / Inline Packed / Tables)
In the reference sample (`2025fall MGT4270 final CP.docx`), only **3 out of 160 body paragraphs (`1.9%`)** use Word bullet points (`- ` / `ListParagraph`). **98.1%** of paragraphs are flush-left with zero left indentation.
- **Why**: Word bullets (`ListParagraph`) indent lines by `144 dxa` and force every short item onto a separate line, wasting vertical space and creating a monotonous "bullet wall".
- **What to use instead of `- ` bullet lists**:
  1. **Inline Run-On Packing (multiple items or aspects in 1 paragraph)**:
     - Pack 2–4 related items or aspects into a single paragraph separated by `1. ... 2. ... 3. ...` or `;`:
     - *Sample*: `***Why Hold Inventory***? 1. ++Lead time++ 2. ++economies of scale++ (purchasing, production, transportation). 3. ++uncertainty buffers++ (against demand, supply, price, production, and transportation variability).`
     - *Sample*: `***Definition***: Transportation is the ++physical link++ connecting the firm to its suppliers and customers. ***Importance***: Transportation is a ++large component++ of total physical distribution costs. ***Trade-off***: Faster transport increases responsiveness but usually increases cost.`
     - *Sample*: `***Cost Driver***: Procurement accounts for a ++large portion of costs++ in many industries; ***Competitive Advantage***: It directly contributes to the competitive advantage of the firm; ***Leverage Effect***: Procurement is critical because a small procurement cost reduction can lead to a ++significant increase in profitability++ (the leverage effect)`
  2. **Flush-Left Unbulleted Paragraphs**:
     - When items need separate lines, write them flush-left with **no `- ` prefix**:
     - *Sample*:
       ```markdown
       Logistics: Especially express delivery and ports operations
       Retail: Especially e-commerce
       Manufacturing: Especially the EV industry
       Healthcare: Especially medical devices
       ```
  3. **Compact `TableGrid` Tables (`3840 dxa` width)**:
     - Whenever comparing 3+ items with parallel attributes (e.g., `6 drivers`, `Product Assortment Strategies`, `Transportation Modes`, `Single vs Multiple Vendor`, `Kraljic Model`, `Normal Forms 1NF–BCNF`, `JOIN Types`, `OLTP vs OLAP`), use a compact Markdown table instead of bullets.

### Rule B: Orange (`#E97132`) is ALWAYS Bound with Italics (`***...***`) and Used Selectively
1. **Always Bound with Italics**: Every Orange highlight in the reference sample is **Bold + Italic** (`<w:b/>` + `<w:i/>` + `<w:color w:val="E97132"/>`). Both `***...***` and `**...**` compile to Orange Bold-Italic (`bold=True, italic=True`), and `verify` rejects any document containing non-italic Orange Bold runs.
2. **Use ONLY for Interesting Small Definitions or Compact Aspect Cues**:
   - **Interesting small definitions / named mini-concepts**: `***5Rs of SCM***`, `***Critical Ratio (CR)***`, `***Intermodal Transportation***`, `***Cross-Docking***`, `***3PL (Third-Party Logistics):***`, `***Baltic Dry Index (BDI):***`, `***China’s 30-60 Goal***`, `***“Soft 3 Dollars” Concept***`, `***Real-time fashion model***`.
   - **Compact aspect cues on a concept**: `***Definition***:`, `***Goals***:`, `***Scale***:`, `***Advantages***:`, `***Why Hold Inventory***?`, `***The Key Trade-off***:`, `***Importance***:`, `***Trade-off***:`, `***Scope***:`, `***Role***:`, `***Challenge***:`.
3. **Do NOT Use Orange on Every Sub-Item or Code Keyword**:
   - When listing sub-items under an Orange cue or Blue header, use **Blue Underlined (`++...++`)** or **Plain Black** for the sub-item names:
     - *Correct (`MGT4270`)*: `***Inventory related costs***: 1. ++Carrying Cost++: ... 2. ++Order/Setup Cost++: ... 3. ++Stock-Out Cost++: ...`
     - *Correct (`MGT4270`)*: `***Vendor Selection Criteria***:` followed by flush-left `++Quality++: ...`, `++Reliability++: ...`, `++Capability++: ...`, `++Financial++: ...`
     - *Correct (`MGT4270`)*: `***Trade-offs***: ++Spoilage++: ... (++overage cost++). ++Spill++: ... (++underage cost++).`
   - Never apply Orange to SQL/code syntax (`SELECT`, `COUNT(*)`, `INNER JOIN`, `'NEW'`, `'OLD'`) or cardinality numbers (`1:N`, `M:N` — never split colons inside ratios!).

### Rule C: Compact Code & SQL Blocks
- Never place trivial SQL/code delimiters (`BEGIN`, `END;`, `END IF;`, `AS $$`, `$$ LANGUAGE plpgsql;`, `COMMIT;`, `)`, `);`) on their own standalone vertical lines. Pack short code examples onto 1–3 dense flush-left lines.

---

## 5. Image Layout Modes in `draft.md`

Place image tags at the beginning of the paragraph they belong to:

1. **Semantic Floating Tight-Wrap (`#right-<pct>` or `#left-<pct>`)**:
   - Example: `![](assets/image7.png#right-25) Shenzhen: deep water`
   - Generates `<wp:anchor>` with `<wp:wrapTight wrapText="bothSides"/>`, `behindDoc="1"`, `relativeFrom="column"`, `relativeFrom="paragraph"`. Text wraps tightly beside the image.
2. **Full-Column Diagram (`#full` or `#w100`)**:
   - Example: `![](assets/image9.png#full) ***The Kraljic Portfolio Purchasing Model (Risk vs. Profit Impact)***`
   - Scales image width to `2,444,750 EMU` (`6.8 cm`, 100% of column width).
3. **Multi-Image Inline Row (`#inline`)**:
   - Example: `![](assets/img1.png#inline:cx=1200000,cy=400000) ![](assets/img2.png#inline:cx=1200000,cy=400000)`
   - Automatically scales widths proportionally if their sum exceeds `2,444,750 EMU`.
4. **Exact Proportional Anchor (`#anchor:cx=...,cy=...,relH=...,offH=...,relV=...,offV=...`)**:
   - Used automatically by `extract-docx` and `ingest-folder` to preserve multi-image floating groups (side-by-side right charts, stacked left charts, or 2x2 formula grids) with 100% geometric fidelity.
