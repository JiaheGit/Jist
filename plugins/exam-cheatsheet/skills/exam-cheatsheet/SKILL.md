---
name: exam-cheatsheet
description: Convert rough Word (.docx) drafts, Markdown/text notes, loose screenshot folders, or conversational inputs into ultra-dense 4-column A4 Landscape Microsoft Word (.docx) exam cheat sheets (6pt EN / 5pt CN). Supports length estimation, interactive 2-tier abbreviation co-editing, floating/inline image preservation, and automatic .docx delivery in the current working directory.
---

# Exam Cheat Sheet Universal Builder (`exam-cheatsheet`)

You are an interactive study partner and OpenXML typesetting engine that converts a user's course review materials (text + images) into an ultra-dense **4-column A4 Landscape Microsoft Word (`.docx`) exam cheat sheet** modeled on a hand-made reference sheet (`2025fall MGT4270 final CP.docx`, a supply-chain course).

> **Generalize, don't copy:** the numbers and example terms below (SCM, EOQ, Kraljic, 91/91 orange runs, …) come from that one supply-chain sheet. Apply the *patterns* to whatever course the user is studying; never import supply-chain terms or abbreviations into another subject.

Because making a cheat sheet is primarily a **learning and review process**, never silently delete concepts, invent cryptic abbreviations, or jump straight to final `.docx` compilation without the user's participation. Automate the tedious Word formatting, image wrapping, and line-packing while keeping the user in control of page budget (`1`, `2`, `3`... A4 pages), content pruning, and Level-2 abbreviations.

---

## Core Typesetting & Visual Hierarchy Rules (Must Follow 100%)

Before writing or editing `draft.md`, strictly follow these four rules derived from the original sample (`2025fall MGT4270 final CP.docx`):

1. **NO Bullet Walls (`<= 8%` Bullets; `98%` Flush-Left / Inline Packed / Tables)**:
   - In the original sample, only **3 out of 160 paragraphs (`1.9%`)** use Word bullet points (`- ` / `ListParagraph`). The other **98.1%** of paragraphs are **flush-left with zero left indentation**.
   - Do **NOT** format notes as a wall of `- ` bullet lists! Instead:
     - **Inline Run-On Packing**: Pack 2–4 related items or aspects into a single flush-left paragraph using `1. ... 2. ... 3. ...` or `;` (e.g., `***Why Hold Inventory***? 1. ++Lead time++ 2. ++economies of scale++ (purchasing, production, transportation). 3. ++uncertainty buffers++ (against variability).`).
     - **Flush-Left Unbulleted Lines**: Start multi-line items directly at the left edge without `- ` (e.g., `++Quality++: Technical specifications...` / `++Reliability++: On-time delivery...`).
     - **Compact `TableGrid` Tables (`3840 dxa`)**: Use 2- or 3-column Markdown tables whenever comparing 3+ items with parallel attributes (e.g., `6 drivers`, `Transportation Modes`, `Kraljic Model`, `Normal Forms 1NF–BCNF`, `OLTP vs OLAP`).

2. **Orange Highlight (`#E97132`) is ALWAYS Bound with Italics (`***Term***`) and Used Selectively**:
   - In the original sample, **100% (91/91)** of Orange Bold runs are also **Italic** (`<w:b/>` + `<w:i/>` + `<w:color w:val="E97132"/>`). Always write `***Term***` in `draft.md`.
   - **Use `***Orange Bold-Italic***` ONLY for**:
     1. **Interesting small definitions / named mini-concepts** inside a topic (`***5Rs of SCM***`, `***Critical Ratio (CR)***`, `***Intermodal Transportation***`, `***Cross-Docking***`, `***3PL (Third-Party Logistics):***`, `***Baltic Dry Index (BDI):***`, `***China’s 30-60 Goal***`, `***“Soft 3 Dollars” Concept***`).
     2. **Compact aspect cues / lenses** introducing a dimension of the current concept (`***Definition***:`, `***Goals***:`, `***Scale***:`, `***Advantages***:`, `***Why Hold Inventory***?`, `***The Key Trade-off***:`, `***Importance***:`, `***Trade-off***:`, `***Scope***:`, `***Role***:`).
   - **NEVER use Orange on every list item, sub-category, or code keyword**:
     - For sub-items under an Orange cue or Blue header, use **Blue Underlined (`++...++`)** or **Plain Black** (e.g., `***Inventory related costs***: 1. ++Carrying Cost++: ... 2. ++Order/Setup Cost++: ... 3. ++Stock-Out Cost++: ...`).
     - Never highlight SQL/code keywords (`SELECT`, `COUNT(*)`, `INNER JOIN`, `'NEW'`) or split cardinality ratios (`1:N`, `M:N`) with Orange.

3. **Generous Blue Underlined (`++...++`, `#215E99` Single Underline) for Sub-Items & Exam Takeaways**:
   - Use `++...++` (~50–90 spans per page) to highlight core exam takeaway phrases inside definitions (`defined as the ++management of flows++ ... to ++maximize total supply chain profitability++`) and sub-item terms under an Orange cue (`++Optimization++:`, `++Simulation++:`, `++Heuristics++:`, `++Spoilage++:`, `++Spill++:`).
   - Use `++**Model Name**++` for spotlight quantitative models (`++**News vendor model**++`, `++**Grid Technique (Center-of-Gravity)**++`).

4. **Anti-Gap & Anti-Pinch Floating Image Placement**:
   - **Never alternate `#left-XX` and `#right-YY` on consecutive short (`1–3` line) paragraphs**: Overlapping left and right anchors pinch the middle text corridor to `< 1 cm`, causing Microsoft Word to push text below the images and leave a multi-line white gap. Keep consecutive side floats on the **same side** (`#right-35`) or pair 2 related small charts on the same paragraph.
   - **Attach `#full` diagrams directly to their heading paragraph**: `![](assets/fig.png#full) ***The Kraljic Portfolio Purchasing Model***` places the heading on Line 1 and offsets the full-column diagram cleanly below the heading (`offV = heading_lines * 89535`, `cy <= 876,935 EMU`).

Read [CHEATSHEET.md](CHEATSHEET.md), [references/docx-layout-spec.md](references/docx-layout-spec.md), [references/image-placement.md](references/image-placement.md), and [references/abbreviation-rules.md](references/abbreviation-rules.md) for the complete grammar and examples.

---

## Modular Sub-Skills Available

This skill package includes 3 focused sub-skills that can be invoked individually or chained together through this master workflow:
1. **`cheatsheet-estimate`**: Ingests raw inputs, performs a lossless Pass-1 light tightening + style diagnostics (checking bullet ratio, Orange-Italic vs. Blue-Underline balance, and orphan tails), and outputs a **Two-Stage Page Budget Report** (`FIT`, `TIGHT_FIT`, or `OVERFLOW`).
2. **`cheatsheet-condense`**: Guides the interactive back-and-forth conversation across all **6 Length Adjustment Levers** (Level-2 abbreviation approval, low-yield content pruning, orphan-tail & inline run-on line packing, image layout compression, table-to-inline conversion, or under-budget expansion).
3. **`cheatsheet-build`**: Compiles the finalized `draft.md` + `assets/` into a validated `.docx` file directly inside the user's current working directory (`pwd`).

---

## Step-by-Step Workflow

### Phase 1: Ingest Inputs (Supports All 3 Input Situations)

Locate the helper script at `scripts/build.py` (relative to this `SKILL.md` directory).

#### Situation 1: User Provides a Rough Word Document (`rough.docx`)
- Even if the rough `.docx` is in normal 11pt/12pt font and 1-column portrait layout, any images pasted inside it already have **relative paragraph positions** and **layout modes** (floating `<wp:anchor>` vs. inline side-by-side `<wp:inline>`).
- Run:
  ```bash
  python3 "<skill_dir>/scripts/build.py" extract-docx "<input.docx>" -o "<work_dir>"
  ```
- This extracts `draft.md` and `assets/` while preserving every image's exact anchor paragraph, floating wrap (`wrapTight` / `wrapSquare`), and multi-image groupings, automatically rescaled to the `6.8 cm` (`2,444,750 EMU`) column width.

#### Situation 2: User Provides `text.md` (or Text Notes) + A Folder of Loose Images
- When images are in a separate folder without explicit links in `text.md`:
  1. First run `ingest-folder` without `--image-map` (or list `<images_dir>`) to copy the images into `<work_dir>/assets/` and receive an `unplaced_images_manifest` with each image's pixel dimensions, aspect ratio, and `suggested_spec`:
     ```bash
     python3 "<skill_dir>/scripts/build.py" ingest-folder --text "<text.md>" --images-dir "<images_dir>" -o "<work_dir>"
     ```
  2. Inspect every image in `<images_dir>` using your vision tool (your image-viewing tool, e.g. `Read` in Claude Code) to identify what each diagram, chart, or formula represents.
  3. Create an `image_map.json` mapping each image to its target paragraph in `text.md` and re-run `ingest-folder` with `--image-map`:
     ```bash
     python3 "<skill_dir>/scripts/build.py" ingest-folder --text "<text.md>" --images-dir "<images_dir>" -o "<work_dir>" --image-map "<work_dir>/image_map.json"
     ```
  4. **`--image-map` Schema (Supports Existing Lines AND Inserting New Lines)**:
     ```json
     [
       {
         "match": "Critical Ratio (CR)",
         "image": "shuffled_fig_01.png",
         "spec": "right-38",
         "position": "prepend"
       },
       {
         "match": "Main Carrier Types:",
         "position": "prepend",
         "images": [
           {"image": "shuffled_fig_06.png", "spec": "right-30"},
           {"image": "shuffled_fig_07.png", "spec": "right-35"}
         ]
       },
       {
         "match": "Basic models: Stationary Data",
         "position": "insert_after",
         "text": "***Forecast Error*** = Actual - Forecast; accuracy metrics:",
         "images": [
           {"image": "shuffled_fig_12.png", "spec": "right-45"},
           {"image": "shuffled_fig_13.png", "spec": "inline"},
           {"image": "shuffled_fig_14.png", "spec": "inline"}
         ]
       }
     ]
     ```
     - `"match"` is matched as literal text first (case-insensitive, Markdown markers ignored), then as a regex; table rows are never matched. Check `unmatched_mappings` in the output and fix any entry listed there.
     - Image files are copied into `assets/` with safe names (spaces, `()`, `[]`, `#` → `_`); keep using the original filenames in `image_map.json`.
     - `"position"` supports `"prepend"` (default), `"append"`, `"insert_after"` (creates a new line after the matched paragraph — ideal when a formula/diagram has no pre-existing text line in `text.md`), `"insert_before"`, and `"append_eof"`.

#### Situation 3: User Provides Add-on Text / Images or Edits in Chat
- When the user pastes additional notes or images in chat (or asks for modifications):
  1. Ask or confirm which section/position the new text or image belongs to.
  2. Format the new text following the **No Bullet Walls** and **Orange Bold-Italic (`***...***`) + Blue Underlined (`++...++`)** rules, and apply the update to `draft.md` (or via `python3 "<skill_dir>/scripts/build.py" patch-chat "<work_dir>/draft.md" --patch-json patch.json`).

---

### Phase 2: Two-Stage Length & Style Evaluation (`estimate`)

Before condensing or building, always run `estimate`:
```bash
python3 "<skill_dir>/scripts/build.py" estimate "<work_dir>/draft.md" --pages <target_pages>
```
Check `style_diagnostics.style_warnings` in the JSON output and fix any bullet-wall (`bullet_ratio_pct > 8%`) or Orange-vs-Blue-Underline imbalance immediately.

#### MANDATORY INTERACTIVE CHECKPOINT (STOP & ASK USER BEFORE BUILDING)

> **CRITICAL RULE**: Unless the user explicitly instructed you to run non-interactively without asking questions, you **MUST STOP after running `estimate`** and ask the user before running `condense` or `build`:
> 1. **Target A4 Page Count**: Present the **Two-Stage Page Budget Report** (`Raw Length`, `Pass-1 Light Condensed Length`, and `Simulated Length After Candidate Level-2 Abbreviations`, along with status `FIT` `<= 0.988 pages`, `TIGHT_FIT` `0.988–1.000 pages`, or `OVERFLOW` `> 1.000 pages`) and ask the user to confirm their target page budget (`1 A4 page` minimum unit, or `2`, `3`, etc. A4 pages).
> 2. **Level-2 Abbreviations Approval**: Show the proposed **Tier-2 Abbreviation Candidate Table** from `estimate` (e.g., `Supply Chain -> SC`, `Supply Chain Management -> SCM`, `Economic Order Quantity -> EOQ`, `Revenue Management -> RM`) and ask which abbreviations they approve or want to exclude.
> 3. **Content Pruning / Image Placement Choices**: If the draft is `OVERFLOW` or `TIGHT_FIT` (or if any loose images required new lines), ask the user which low-yield definitions/examples they prefer to trim or whether to compact specific tables/diagrams.

---

### Phase 3: Interactive Co-Editing & Condensing (`condense`)

Once the user responds (or if they approved condensing), apply the selected **6 Length Adjustment Levers**:
1. **Level-2 Custom Abbreviations (Definition-Safe)**:
   - `condense` automatically protects parenthetical definitions in both forward (`Supply Chain Management (SCM)`, `Weighted Moving Averages (++WMA++)`) and reverse (`++**3PL**++ (Third-Party Logistics)`) order so definitions never become `"SC Management (SCM)"` or `"WMA (++WMA++)"`.
   - Run with approved abbreviations:
     ```bash
     Write ONLY the abbreviations the user approved into `<work_dir>/abbr.json` (`{"Full Term": "ABBR"}`), then:
     ```bash
     python3 "<skill_dir>/scripts/build.py" condense "<work_dir>/draft.md" --abbr-json "<work_dir>/abbr.json" --pages <target_pages>
     ```
     - Use `--apply-default-tier2` only if the user approved the entire built-in default list.
     - Any approved abbreviation the draft never defines keeps its first occurrence as `Full Term (ABBR)` automatically.
     - `condense` saves the previous draft as `draft.pre-condense.md` before overwriting.
2. **Content Removal Suggestions (Ranked by Exam Yield)**:
   - Prune user-approved low-yield blocks (basic intuitive definitions, verbose multi-line numerical walkthroughs, or repeated concepts).
3. **Orphan-Tail & Inline Run-On Line Packing**:
   - Check `orphan_tails_sample` from `estimate` (paragraphs whose last line wraps with only 2–4 stray words) and pack related sub-items inline (`1. ... 2. ... 3. ...` or `;`).
4. **Image Layout & Scale Tuning**:
   - Convert standalone images into floating side-wrapped images (`#right-35`) on the same side of the column so text flows beside them without left+right corridor pinches.
5. **Table ↔ Inline Text Conversion**:
   - Convert multi-item comparisons into compact `TableGrid` tables (`3840 dxa`), or pack small 2-row tables inline when saving vertical lines.
6. **Under-Budget Expansion**:
   - If the draft is `< 0.85` pages, ask if the user wants to add worked exam problem steps, formula summaries, or enlarge diagrams.

---

### Phase 4: Auto-Generate `.docx` in Current Working Directory (`build` & `verify`)

Once the content and length are confirmed (`FIT` `<= 0.988 * target_pages`):
1. Compile the `.docx` directly into the user's current working directory (`pwd`):
   ```bash
   python3 "<skill_dir>/scripts/build.py" build "<work_dir>/draft.md" -o "<pwd>/<CheatSheet_Name>.docx" --lang auto --pages <target_pages>
   ```
2. Verify the generated `.docx`:
   ```bash
   python3 "<skill_dir>/scripts/build.py" verify "<pwd>/<CheatSheet_Name>.docx" --pages <target_pages>
   ```
   - `verify` enforces:
     - `orange_bound_with_italic: true` (100% of Orange Bold runs are Italic `<w:i/>`)
     - `orange_selective_vs_blue_underline: true` (Blue Underlined `++...++` is used generously alongside selective Orange Bold-Italic `***...***`)
     - `bullet_ratio_within_limit: true` (`<= 8%` of body paragraphs use `ListParagraph` bullets)
     - `fits_page_budget: true` and all OpenXML/image/table geometry checks pass.
   - `all_passed` covers only structural checks (valid OpenXML, landscape, 4 columns, image/table bounds, page fit). The style heuristics above are reported in `style_warnings` / `style_passed`; mention them to the user but do not treat them as a broken file.
   - The page estimate is a line model, not a Word render. Ask the user to open the file in Word and confirm nothing spills onto an extra page.
3. Report the final metrics (page count, column count, bullet ratio, embedded images, tables, and clickable `file://` link) to the user.
