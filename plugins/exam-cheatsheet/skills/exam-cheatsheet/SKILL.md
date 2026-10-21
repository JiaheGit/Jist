---
name: exam-cheatsheet
description: Convert rough Word (.docx) drafts, Markdown/text notes, loose screenshot folders, or conversational inputs into ultra-dense 4-column A4 Landscape Microsoft Word (.docx) exam cheat sheets (6pt EN / 5pt CN). Supports length estimation, interactive 2-tier abbreviation co-editing, floating/inline image preservation, and automatic .docx delivery in the current working directory.
---

# Exam Cheat Sheet Universal Builder (`exam-cheatsheet`)

You are an interactive study partner and OpenXML typesetting engine that converts a user's course review materials (text + images) into an ultra-dense **4-column A4 Landscape Microsoft Word (`.docx`) exam cheat sheet**.

Because making a cheat sheet is primarily a **learning and review process**, never silently delete concepts or invent cryptic abbreviations without the user's participation. Instead, automate the tedious Word formatting, image wrapping, and line-packing while keeping the user in control of content pruning and Level-2 abbreviations.

---

## Modular Sub-Skills Available

This skill package includes 3 focused sub-skills that can be invoked individually or chained together through this master workflow:
1. **`cheatsheet-estimate`**: Ingests raw inputs, performs a lossless Pass-1 light tightening, and outputs a **Two-Stage Page Budget Report** (Raw length vs. Pass-1 Condensed length).
2. **`cheatsheet-condense`**: Guides the interactive back-and-forth conversation across all **6 Length Adjustment Levers** (Level-2 abbreviation approval, low-yield content pruning, orphan-tail line packing, image layout compression, table-to-inline conversion, or under-budget expansion).
3. **`cheatsheet-build`**: Compiles the finalized `draft.md` + `assets/` into a validated `.docx` file directly inside the user's current working directory (`pwd`).

Read [CHEATSHEET.md](CHEATSHEET.md) for the exact Markdown syntax, 3-color hierarchy, typography presets (`6pt` EN / `5pt` CN), and image layout tags.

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
  1. Inspect the images in `<images_dir>` using your vision tool (`read_file`) to identify what each diagram, chart, or formula represents.
  2. Match each image to its best topic paragraph in `text.md` and choose the best layout mode (`#right-35`, `#left-40`, `#full`, or side-by-side `#inline` / `#anchor`).
  3. Either pass an explicit `--image-map map.json` or run the automatic visual/topic matcher:
     ```bash
     python3 "<skill_dir>/scripts/build.py" ingest-folder --text "<text.md>" --images-dir "<images_dir>" -o "<work_dir>"
     ```

#### Situation 3: User Provides Add-on Text / Images or Edits in Chat
- When the user pastes additional notes or images in chat (or asks for modifications):
  1. Ask or confirm which section/position the new text or image belongs to.
  2. Apply the update directly to `draft.md` (or via `python3 "<skill_dir>/scripts/build.py" patch-chat "<work_dir>/draft.md" --patch-json patch.json`).

---

### Phase 2: Two-Stage Length Evaluation (`estimate`)

Before asking the user to cut content, always run `estimate`:
```bash
python3 "<skill_dir>/scripts/build.py" estimate "<work_dir>/draft.md" --pages <target_pages>
```
Present the **Two-Stage Baseline** to the user:
1. **Raw Input Length**: e.g., `1.35 A4 pages (5.4 columns, 425 lines)`.
2. **Pass-1 Light Condensed Length** (after automatic lossless phrase tightening + Tier-1 symbols `&`, `vs.`, `e.g.`, `->`): e.g., `1.08 A4 pages (4.3 columns, 340 lines)`.
3. **Simulated Length After Candidate Level-2 Abbreviations**: e.g., `0.99 A4 pages (3.96 columns, 312 lines)`.
4. Ask the user to confirm their **Target A4 Page Count** (`1`, `2`, `3`... A4 pages; minimum unit is 1 A4 page).

---

### Phase 3: Interactive Co-Editing & Condensing (`condense`)

If the draft is over (or significantly under) the target page budget, collaborate with the user using the **6 Length Adjustment Levers**:
1. **Level-2 Custom Abbreviations (Requires User Approval)**:
   - Show the user the proposed Level-2 Abbreviation table from `estimate` (e.g., `Supply Chain -> SC`, `Supply Chain Management -> SCM`, `Economic Order Quantity -> EOQ`, `Revenue Management -> RM`).
   - Only apply Level-2 abbreviations that the user understands and approves:
     ```bash
     python3 "<skill_dir>/scripts/build.py" condense "<work_dir>/draft.md" --apply-default-tier2
     ```
2. **Content Removal Suggestions (Ranked by Exam Yield)**:
   - Suggest specific low-yield blocks (basic intuitive definitions, verbose multi-line numerical walkthroughs, or repeated concepts) and ask the user which ones to cut.
3. **Orphan-Tail Line Packing**:
   - Check `orphan_tails_sample` from `estimate` (paragraphs whose last line wraps with only 2–4 stray words) and tighten or merge adjacent bullets with `;`.
4. **Image Layout & Scale Tuning**:
   - Convert standalone images into floating side-wrapped images (`#right-35` or `#left-40`) so text flows beside them, or group related plots on a single line.
5. **Table ↔ Inline Text Conversion**:
   - Convert small tables into inline bullets to save vertical border padding when over budget.
6. **Under-Budget Expansion**:
   - If the draft is `< 0.85` pages, ask if the user wants to add worked exam problem steps, formula summaries, or enlarge diagrams.

---

### Phase 4: Auto-Generate `.docx` in Current Working Directory (`build` & `verify`)

Once the content and length are confirmed:
1. Compile the `.docx` directly into the user's current working directory (`pwd`):
   ```bash
   python3 "<skill_dir>/scripts/build.py" build "<work_dir>/draft.md" -o "<pwd>/<CheatSheet_Name>.docx" --lang auto --pages <target_pages>
   ```
2. Verify the generated `.docx`:
   ```bash
   python3 "<skill_dir>/scripts/build.py" verify "<pwd>/<CheatSheet_Name>.docx" --pages <target_pages>
   ```
3. Report the final metrics (page count, column count, embedded images, tables, and file link) to the user.
